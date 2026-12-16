$flag = Join-Path $PSScriptRoot "show.flag"
New-Item -ItemType File -Path $flag -Force | Out-Null
if ((Get-ScheduledTask -TaskName PowerMeter).State -ne 'Running') { Start-ScheduledTask -TaskName PowerMeter }