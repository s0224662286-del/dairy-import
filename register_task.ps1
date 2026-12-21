# register_task.ps1 -- ASCII only. Registers a daily 12:00 task that runs update_data.py.
# Missed runs (PC off at noon) are started as soon as possible afterwards.
$dir = $PSScriptRoot
$pyw = Join-Path (Split-Path (Get-Command python.exe).Source) 'pythonw.exe'
$act = New-ScheduledTaskAction -Execute $pyw -Argument ('"' + (Join-Path $dir 'update_data.py') + '" --push') -WorkingDirectory $dir
$trg = New-ScheduledTaskTrigger -Daily -At 12:00
$set = New-ScheduledTaskSettingsSet -StartWhenAvailable -RunOnlyIfNetworkAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Minutes 30)
Register-ScheduledTask -TaskName 'DairyImportDailyUpdate' -Action $act -Trigger $trg -Settings $set -Description 'Daily 12:00 check of MOA dairy import data' -Force | Out-Null
Get-ScheduledTask -TaskName 'DairyImportDailyUpdate' | Select-Object TaskName,State
(Get-ScheduledTaskInfo -TaskName 'DairyImportDailyUpdate').NextRunTime
