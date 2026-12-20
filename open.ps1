# بيفتح نافذة العدّاد. مجلد البيانات مسجّل بالريجستري من ملف التثبيت
$dataDir = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\PowerMeterArabic' -ErrorAction SilentlyContinue).DataLocation
if (-not $dataDir) { $dataDir = $PSScriptRoot }
New-Item -ItemType File -Path (Join-Path $dataDir "show.flag") -Force | Out-Null
if ((Get-ScheduledTask -TaskName PowerMeter).State -ne 'Running') { Start-ScheduledTask -TaskName PowerMeter }
