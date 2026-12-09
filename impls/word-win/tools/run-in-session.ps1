# Runs a command once in the interactive desktop session (via a temporary scheduled task) and waits for it.
# Usage: run-in-session.ps1 -Exe <path> -Arguments "<args>" [-TimeoutSeconds 300]
# Output goes wherever the command writes it; this script only reports the exit code.
param([Parameter(Mandatory)] [string]$Exe, [string]$Arguments = '', [int]$TimeoutSeconds = 300)
$ErrorActionPreference = 'Stop'
$name = 'run-in-session-' + [guid]::NewGuid().ToString('N').Substring(0, 8)
$user = (whoami).Trim()
$action = New-ScheduledTaskAction -Execute $Exe -Argument $Arguments -WorkingDirectory (Split-Path $Exe)
$principal = New-ScheduledTaskPrincipal -UserId $user -LogonType Interactive -RunLevel Limited
Register-ScheduledTask -TaskPath '\docloop\' -TaskName $name -Action $action -Principal $principal | Out-Null
try {
  Start-ScheduledTask -TaskPath '\docloop\' -TaskName $name
  $deadline = (Get-Date).AddSeconds($TimeoutSeconds)
  do { Start-Sleep -Milliseconds 500; $task = Get-ScheduledTask -TaskPath '\docloop\' -TaskName $name } while ($task.State -eq 'Running' -and (Get-Date) -lt $deadline)
  if ($task.State -eq 'Running') { Stop-ScheduledTask -TaskPath '\docloop\' -TaskName $name; throw "timed out after $TimeoutSeconds s" }
  "exit=" + (Get-ScheduledTaskInfo -TaskPath '\docloop\' -TaskName $name).LastTaskResult
} finally { Unregister-ScheduledTask -TaskPath '\docloop\' -TaskName $name -Confirm:$false }
