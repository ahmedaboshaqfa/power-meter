# بينزّل البرامج الجاهزة اللي بتنحط بملف التثبيت من صفحاتها الرسمية على GitHub، وبيتأكد إن كل ملف مطابق للبصمة المكتوبة هون.
# Downloads the bundled third-party tools from their official GitHub releases and checks each one against a pinned SHA-256.
param([switch]$Force)
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
$app = Split-Path $PSScriptRoot -Parent
$cache = Join-Path $PSScriptRoot "deps-cache"; New-Item -ItemType Directory $cache -Force | Out-Null

$deps = @(
    @{ Name = 'LibreHardwareMonitor 0.9.6 (MPL-2.0)'
       Url  = 'https://github.com/LibreHardwareMonitor/LibreHardwareMonitor/releases/download/v0.9.6/LibreHardwareMonitor.zip'
       Sha  = '086d9f1b5a99e643edc2cfaaac16051685b551e4c5ac0b32a57c58c0e529c001'
       Zip  = 'LHM'; Marker = 'LHM\LibreHardwareMonitorLib.dll'; MarkerSha = '6ebc194316536ba61af5be24508ad9fcbb2ecc685e716c12e787c79530f66bf0' },
    @{ Name = 'PawnIO 2.2.0 (GPL-2.0)'
       Url  = 'https://github.com/namazso/PawnIO.Setup/releases/download/2.2.0/PawnIO_setup.exe'
       Sha  = '1f519a22e47187f70a1379a48ca604981c4fcf694f4e65b734aaa74a9fba3032'
       Dest = 'PawnIO\PawnIO_setup.exe' },
    @{ Name = 'PresentMon 2.6.1 (MIT)'
       Url  = 'https://github.com/GameTechDev/PresentMon/releases/download/v2.6.1/PresentMon-2.6.1-x64.exe'
       Sha  = '809c339627136cb618b1c702a330045614d90bed42a9a4c74f0d817d8142845a'
       Dest = 'PresentMon\PresentMon.exe' }
)

function Get-Sha([string]$path) { (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash.ToLowerInvariant() }

foreach ($d in $deps) {
    $target = Join-Path $app $(if ($d.Zip) { $d.Marker } else { $d.Dest })
    $want = if ($d.Zip) { $d.MarkerSha } else { $d.Sha }
    if (-not $Force -and (Test-Path -LiteralPath $target) -and (Get-Sha $target) -eq $want) { "ok (already here): $($d.Name)"; continue }

    $file = Join-Path $cache ([IO.Path]::GetFileName($d.Url))
    if (-not (Test-Path -LiteralPath $file) -or (Get-Sha $file) -ne $d.Sha) {
        "downloading: $($d.Name)"
        Invoke-WebRequest -Uri $d.Url -OutFile $file -UseBasicParsing
    }
    $got = Get-Sha $file
    if ($got -ne $d.Sha) { Remove-Item -LiteralPath $file -Force; throw "SHA-256 mismatch for $($d.Name): expected $($d.Sha), got $got" }

    if ($d.Zip) {
        # بس مكتبات LibreHardwareMonitor، بدون واجهته (build.ps1 كمان بيستثنيها)
        $x = Join-Path $cache "lhm-extract"; Remove-Item -LiteralPath $x -Recurse -Force -ErrorAction SilentlyContinue
        Expand-Archive -LiteralPath $file -DestinationPath $x -Force
        $out = Join-Path $app $d.Zip; New-Item -ItemType Directory $out -Force | Out-Null
        Get-ChildItem -LiteralPath $x -File -Filter *.dll | Where-Object { $_.Name -notmatch '^(Aga\.Controls|OxyPlot|Microsoft\.Win32\.TaskScheduler)' } | Copy-Item -Destination $out -Force
        Remove-Item -LiteralPath $x -Recurse -Force
        if ((Get-Sha $target) -ne $d.MarkerSha) { throw "LibreHardwareMonitorLib.dll does not match the pinned hash" }
    } else {
        New-Item -ItemType Directory (Split-Path $target -Parent) -Force | Out-Null
        Copy-Item -LiteralPath $file -Destination $target -Force
    }
    "ok (verified): $($d.Name)"
}
