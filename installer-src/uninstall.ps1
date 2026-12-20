# $Dir: السجلات والإعدادات، $AppDir: ملفات البرنامج (Program Files)
param([string]$Dir, [string]$AppDir = "", [switch]$DeleteData, [string]$TaskName = "PowerMeter")
$ErrorActionPreference = 'SilentlyContinue'
# إذا وضع التوفير شغّال: العدّاد بيرجّع السطوع والطاقة قبل ما ينحذف
$ecoOn = $false; try { $ecoOn = [bool](Get-Content -LiteralPath (Join-Path $Dir "settings.json") -Raw -Encoding UTF8 | ConvertFrom-Json).Eco.On } catch {}
if ($ecoOn) { $ef = Join-Path $Dir "eco-off.flag"; Set-Content -LiteralPath $ef "1"; for ($i = 0; $i -lt 20 -and (Test-Path -LiteralPath $ef); $i++) { Start-Sleep -Milliseconds 500 }; Remove-Item -LiteralPath $ef -Force }
Stop-ScheduledTask -TaskName $TaskName
Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false
Get-Process PresentMon -ErrorAction SilentlyContinue | Stop-Process -Force
Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" | Where-Object { $_.CommandLine -match 'PowerMeter\.ps1' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force }
Start-Sleep 1
foreach ($f in @([Environment]::GetFolderPath('Desktop'), [Environment]::GetFolderPath('Programs'))) { foreach ($nm in "عداد الكهرباء.lnk", "Power Meter.lnk") { Remove-Item -LiteralPath (Join-Path $f $nm) -Force } }
Remove-Item "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\PowerMeterArabic" -Recurse -Force
Remove-Item "HKCU:\Software\Classes\AppUserModelId\ArabicElectricityMeter" -Recurse -Force -ErrorAction SilentlyContinue
# مجلد البرنامج بينشال كله، بس إذا فعلاً فيه البرنامج (حماية من مسار غلط)
if ($AppDir -and $AppDir -ne $Dir -and ((Test-Path -LiteralPath (Join-Path $AppDir 'PowerMeter.ps1')) -or (Test-Path -LiteralPath (Join-Path $AppDir 'PowerMeter.exe')))) { Remove-Item -LiteralPath $AppDir -Recurse -Force }
# النسخ القديمة (1.2 وقبل) كانت تحط البرنامج مع البيانات بالمستندات
foreach ($n in "PowerMeter.ps1", "open.ps1", "install.ps1", "PowerMeter.exe", "Uninstall.exe", "show.flag", "install-log.txt", "app-icon.png", "LICENSE", "THIRD-PARTY.txt", "LHM", "PawnIO", "PresentMon") { Remove-Item -LiteralPath (Join-Path $Dir $n) -Recurse -Force }
if ($DeleteData) {
    Get-ChildItem -LiteralPath $Dir -File | Where-Object { $_.Name -ne 'uninstall.ps1' } | Remove-Item -Force
    if (-not (Get-ChildItem -LiteralPath $Dir -Force)) { Remove-Item -LiteralPath $Dir -Force }
}
exit 0