# يشتغل من ملف التثبيت (بصلاحيات أدمن) بعد ما ينفك كل إشي بمجلد البرنامج
param([string]$Dir, [string]$TaskName = "PowerMeter", [switch]$Test, [string]$Device = "", [string]$Lang = "")
$ErrorActionPreference = 'Continue'
Start-Transcript -Path (Join-Path $Dir "install-log.txt") -Force | Out-Null
$ps1 = Join-Path $Dir "PowerMeter.ps1"
$launcher = Join-Path $Dir "PowerMeter.exe"

# 0) نوع الجهاز (كمبيوتر/لابتوب) واللغة بينحفظوا بالإعدادات، وباقي الإعدادات القديمة بتضل
if ($Device -in 'PC', 'Laptop' -or $Lang -in 'ar', 'en') {
    $sp = Join-Path $Dir "settings.json"
    $cfg = $null
    if (Test-Path $sp) { try { $cfg = Get-Content $sp -Raw -Encoding UTF8 | ConvertFrom-Json } catch {} }
    if (-not $cfg) { $cfg = [pscustomobject]@{} }
    if ($Device -in 'PC', 'Laptop') { $cfg | Add-Member -NotePropertyName DeviceType -NotePropertyValue $Device -Force }
    if ($Lang -in 'ar', 'en') { $cfg | Add-Member -NotePropertyName Lang -NotePropertyValue $Lang -Force }
    [IO.File]::WriteAllText($sp, ($cfg | ConvertTo-Json -Depth 6), (New-Object Text.UTF8Encoding($true)))
    "device: $Device, lang: $Lang"
}

# 1) درايفر PawnIO (لقراءة حرارة المعالج)
if (-not $Test -and -not (Get-Service PawnIO -ErrorAction SilentlyContinue)) {
    $p = Start-Process (Join-Path $Dir "PawnIO\PawnIO_setup.exe") -ArgumentList '-install', '-silent' -Wait -PassThru
    "PawnIO exit: $($p.ExitCode)"
}

# 2) تشغيل تلقائي مع الويندوز بصلاحيات أدمن
$user = "$env:USERDOMAIN\$env:USERNAME"
$action = New-ScheduledTaskAction -Execute "$env:WINDIR\System32\WindowsPowerShell\v1.0\powershell.exe" -Argument "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$ps1`" -Tray" -WorkingDirectory $Dir
$trigger = New-ScheduledTaskTrigger -AtLogOn -User $user
$principal = New-ScheduledTaskPrincipal -UserId $user -LogonType Interactive -RunLevel $(if ($Test) { 'Limited' } else { 'Highest' })
$settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit ([TimeSpan]::Zero) -MultipleInstances IgnoreNew
Register-ScheduledTask -TaskName $TaskName -Description "Electricity meter" -Action $action -Trigger $trigger -Principal $principal -Settings $settings -Force | Out-Null
"task: " + (Get-ScheduledTask -TaskName $TaskName).State

$appName = if ($Lang -eq 'en') { "Power Meter" } else { "عداد الكهرباء" }
$oldName = if ($Lang -eq 'en') { "عداد الكهرباء" } else { "Power Meter" }
# 3) اختصارات سطح المكتب وقائمة ابدأ
function New-Shortcut($folder, $name) {
    $tmp = Join-Path $folder "pm_tmp_shortcut.lnk"
    $sh = New-Object -ComObject WScript.Shell
    $lnk = $sh.CreateShortcut($tmp)
    $lnk.TargetPath = $launcher; $lnk.WorkingDirectory = $Dir; $lnk.IconLocation = "$launcher,0"; $lnk.Description = $appName
    $lnk.Save()
    $final = Join-Path $folder $name
    if (Test-Path -LiteralPath $final) { Remove-Item -LiteralPath $final -Force }
    Rename-Item -LiteralPath $tmp -NewName $name
}
if (-not $Test) {
    foreach ($fd in 'Desktop', 'Programs') {
        $fp = [Environment]::GetFolderPath($fd)
        $ol = Join-Path $fp "$oldName.lnk"; if (Test-Path -LiteralPath $ol) { Remove-Item -LiteralPath $ol -Force }    # اختصار اللغة الثانية
        New-Shortcut $fp "$appName.lnk"
    }
    # 4) يظهر بقائمة البرامج بالويندوز، ومنها بتقدر تزيله
    $key = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\PowerMeterArabic"
    New-Item $key -Force | Out-Null
    $vals = @{ DisplayName = $appName; DisplayVersion = "1.2"; Publisher = $(if ($Lang -eq 'en') { "Eng. Ahmed Abo Shaqfa" } else { "م. أحمد أبو شقفة" }); DisplayIcon = "$launcher,0"; InstallLocation = $Dir; UninstallString = "`"$(Join-Path $Dir 'Uninstall.exe')`" /uninstall"; NoModify = 1; NoRepair = 1 }
    foreach ($k in $vals.Keys) { New-ItemProperty $key -Name $k -Value $vals[$k] -PropertyType $(if ($vals[$k] -is [int]) { 'DWord' } else { 'String' }) -Force | Out-Null }
}

# 5) شغّله هلأ وافتح النافذة
New-Item -ItemType File (Join-Path $Dir "show.flag") -Force | Out-Null
if (-not $Test) { Start-ScheduledTask -TaskName $TaskName }
Stop-Transcript | Out-Null
exit 0