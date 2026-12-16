# بيبني "تثبيت عداد الكهرباء.exe" من ملفات البرنامج الحالية. شغّله بعد أي تعديل على PowerMeter.ps1
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing, System.IO.Compression.FileSystem
$src = $PSScriptRoot; $app = Split-Path $src -Parent
$out = Join-Path $src "build"; Remove-Item $out -Recurse -Force -ErrorAction SilentlyContinue; New-Item -ItemType Directory $out | Out-Null
$csc = "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\csc.exe"

# 1) الأيقونة: برق على مربع كهرماني
function New-IconPng($size) {
    $b = New-Object Drawing.Bitmap $size, $size; $g = [Drawing.Graphics]::FromImage($b)
    $g.SmoothingMode = 'AntiAlias'; $g.Clear([Drawing.Color]::Transparent)
    $r = [single]($size * 0.2); $s = [single]($size - 1); $path = New-Object Drawing.Drawing2D.GraphicsPath
    $path.AddArc(0, 0, $r * 2, $r * 2, 180, 90); $path.AddArc($s - $r * 2, 0, $r * 2, $r * 2, 270, 90)
    $path.AddArc($s - $r * 2, $s - $r * 2, $r * 2, $r * 2, 0, 90); $path.AddArc(0, $s - $r * 2, $r * 2, $r * 2, 90, 90); $path.CloseFigure()
    $g.FillPath((New-Object Drawing.SolidBrush ([Drawing.ColorTranslator]::FromHtml('#1B2529'))), $path)
    $k = $size / 32.0
    $pts = @((18, 3), (7, 18), (15, 18), (13, 29), (25, 13), (17, 13), (18, 3)) | ForEach-Object { New-Object Drawing.PointF ([single]($_[0] * $k)), ([single]($_[1] * $k)) }
    $g.FillPolygon((New-Object Drawing.SolidBrush ([Drawing.ColorTranslator]::FromHtml('#E8B04A'))), [Drawing.PointF[]]$pts)
    $ms = New-Object IO.MemoryStream; $b.Save($ms, [Drawing.Imaging.ImageFormat]::Png); $g.Dispose(); $b.Dispose(); , $ms.ToArray()
}
$sizes = 16, 24, 32, 48, 256; $pngs = @($sizes | ForEach-Object { , (New-IconPng $_) })
$ico = New-Object IO.MemoryStream; $w = New-Object IO.BinaryWriter $ico
$w.Write([uint16]0); $w.Write([uint16]1); $w.Write([uint16]$sizes.Count); $off = 6 + 16 * $sizes.Count
for ($i = 0; $i -lt $sizes.Count; $i++) { $sz = $sizes[$i] % 256; $w.Write([byte]$sz); $w.Write([byte]$sz); $w.Write([byte]0); $w.Write([byte]0); $w.Write([uint16]1); $w.Write([uint16]32); $w.Write([uint32]$pngs[$i].Length); $w.Write([uint32]$off); $off += $pngs[$i].Length }
foreach ($pb in $pngs) { $w.Write($pb) }
[IO.File]::WriteAllBytes("$out\app.ico", $ico.ToArray())
# صورة الأيقونة للإشعارات (بتنحط بمجلد البرنامج)
[IO.File]::WriteAllBytes((Join-Path $app "app-icon.png"), $pngs[$pngs.Count - 1])

# 2) ملفات البرنامج اللي بتنحط جوا ملف التثبيت (بدون واجهة LibreHardwareMonitor)
$pay = Join-Path $out "payload"; New-Item -ItemType Directory "$pay\LHM", "$pay\PawnIO", "$pay\PresentMon" -Force | Out-Null
Copy-Item (Join-Path $app "PowerMeter.ps1"), (Join-Path $app "open.ps1"), (Join-Path $app "app-icon.png"), (Join-Path $app "LICENSE"), (Join-Path $app "THIRD-PARTY.txt") $pay
Copy-Item (Join-Path $src "install.ps1"), (Join-Path $src "uninstall.ps1") $pay
Copy-Item (Join-Path $app "PawnIO\PawnIO_setup.exe") "$pay\PawnIO"
Copy-Item (Join-Path $app "PresentMon\PresentMon.exe") "$pay\PresentMon"
Get-ChildItem (Join-Path $app "LHM") -File -Filter *.dll | Where-Object { $_.Name -notmatch '^(Aga\.Controls|OxyPlot|Microsoft\.Win32\.TaskScheduler)' } | Copy-Item -Destination "$pay\LHM"

# 3) اللانشر (بيفتح النافذة)
$ref = "/r:System.Windows.Forms.dll"
& $csc /nologo /target:winexe /codepage:65001 /optimize+ /win32icon:"$out\app.ico" $ref /out:"$pay\PowerMeter.exe" (Join-Path $src "Launcher.cs")
if ($LASTEXITCODE) { throw "launcher build failed" }

[IO.Compression.ZipFile]::CreateFromDirectory($pay, "$out\payload.zip")

# 4) ملف التثبيت (بيطلب صلاحيات أدمن)
$man = @"
<?xml version="1.0" encoding="utf-8"?>
<assembly manifestVersion="1.0" xmlns="urn:schemas-microsoft-com:asm.v1">
  <assemblyIdentity version="1.0.0.0" name="PowerMeter.Setup"/>
  <trustInfo xmlns="urn:schemas-microsoft-com:asm.v2"><security><requestedPrivileges xmlns="urn:schemas-microsoft-com:asm.v3">
    <requestedExecutionLevel level="LEVEL" uiAccess="false"/></requestedPrivileges></security></trustInfo>
  <compatibility xmlns="urn:schemas-microsoft-com:compatibility.v1"><application><supportedOS Id="{8e0f7a12-bfb3-4fe8-b9a5-48fd50a15a9a}"/></application></compatibility>
  <application xmlns="urn:schemas-microsoft-com:asm.v3"><windowsSettings><dpiAware xmlns="http://schemas.microsoft.com/SMI/2005/WindowsSettings">true</dpiAware></windowsSettings></application>
</assembly>
"@
foreach ($lvl in 'requireAdministrator', 'asInvoker') {
    [IO.File]::WriteAllText("$out\$lvl.manifest", $man.Replace('LEVEL', $lvl))
}
$refs = "/r:System.Windows.Forms.dll", "/r:System.Drawing.dll", "/r:System.IO.Compression.dll", "/r:System.IO.Compression.FileSystem.dll"
$final = Join-Path $out "تثبيت عداد الكهرباء.exe"; Push-Location $out
& $csc /nologo /target:winexe /codepage:65001 /optimize+ /win32icon:"$out\app.ico" /win32manifest:"$out\requireAdministrator.manifest" $refs /resource:payload.zip /out:"$out\Setup.exe" (Join-Path $src "Setup.cs")
if ($LASTEXITCODE) { throw "setup build failed" }
Move-Item "$out\Setup.exe" $final -Force
# نسخة تجريبية بدون طلب أدمن (للتجربة بس)
& $csc /nologo /target:winexe /codepage:65001 /win32icon:"$out\app.ico" /win32manifest:"$out\asInvoker.manifest" $refs /resource:payload.zip /out:"$out\SetupTest.exe" (Join-Path $src "Setup.cs")
Pop-Location
"built: $final  ($([math]::Round((Get-Item $final).Length/1MB,1)) MB)"