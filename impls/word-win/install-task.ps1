# Registers the Word worker as a logon task in the interactive desktop session and starts it.
# Run once from any session as the user who will be logged on to the desktop.
$ErrorActionPreference = 'Stop'
$here = $PSScriptRoot
$exe = Join-Path $here '.venv\Scripts\word-win-worker.exe'
if (-not (Test-Path $exe)) { throw "missing $exe; run 'uv sync' in $here first" }
$user = (whoami).Trim()
$action = New-ScheduledTaskAction -Execute $exe -WorkingDirectory $here
$trigger = New-ScheduledTaskTrigger -AtLogOn -User $user
$principal = New-ScheduledTaskPrincipal -UserId $user -LogonType Interactive -RunLevel Limited
$settings = New-ScheduledTaskSettingsSet -ExecutionTimeLimit ([TimeSpan]::Zero) -RestartCount 999 `
  -RestartInterval (New-TimeSpan -Minutes 1) -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -MultipleInstances IgnoreNew
Register-ScheduledTask -TaskPath '\docloop\' -TaskName 'word-worker' -Action $action -Trigger $trigger `
  -Principal $principal -Settings $settings -Force | Out-Null
Start-ScheduledTask -TaskPath '\docloop\' -TaskName 'word-worker'
"registered and started \docloop\word-worker as $user"
