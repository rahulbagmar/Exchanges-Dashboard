# Sets up the Windows scheduled task "Exchanges Dashboard daily": runs daily_pc.py every day at 08:00
# (and as soon as the PC is next on, if it was off at 08:00). Run once:
#   powershell -ExecutionPolicy Bypass -File setup_task.ps1
# Remove it later with:  Unregister-ScheduledTask -TaskName "Exchanges Dashboard daily"
$backend = Split-Path -Parent $MyInvocation.MyCommand.Path
$py = (Get-Command python -ErrorAction SilentlyContinue).Source
if (-not $py) { Write-Output "Python not found. Install it from python.org (tick 'Add python.exe to PATH'), then run this again."; exit 1 }
& $py -m pip install --quiet --upgrade openpyxl requests
$action = New-ScheduledTaskAction -Execute $py -Argument "`"$backend\daily_pc.py`"" -WorkingDirectory $backend
$trigger = New-ScheduledTaskTrigger -Daily -At 8:00am
$settings = New-ScheduledTaskSettingsSet -StartWhenAvailable -ExecutionTimeLimit (New-TimeSpan -Hours 1)
Register-ScheduledTask -TaskName "Exchanges Dashboard daily" -Action $action -Trigger $trigger -Settings $settings `
  -Description "Pulls NSE data from GitHub, fetches BSE, sends BSE to GitHub, rebuilds the Excel workbooks" -Force | Out-Null
Write-Output "Scheduled: 'Exchanges Dashboard daily' at 08:00 every day, using $py"
