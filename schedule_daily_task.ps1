param(
    [string]$TaskName = "Oracle Patient Daily Report",
    [string]$Time = "07:30"
)

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$Runner = Join-Path $ScriptDir "run_agent.bat"

if (-not (Test-Path $Runner)) {
    throw "run_agent.bat was not found in $ScriptDir"
}

$Action = New-ScheduledTaskAction -Execute $Runner -WorkingDirectory $ScriptDir
$Trigger = New-ScheduledTaskTrigger -Daily -At $Time
$Settings = New-ScheduledTaskSettingsSet -StartWhenAvailable -MultipleInstances IgnoreNew

Register-ScheduledTask -TaskName $TaskName -Action $Action -Trigger $Trigger -Settings $Settings -Description "Creates the Oracle patient Excel report and emails it through Microsoft Graph." -Force

Write-Host "Scheduled task '$TaskName' created for $Time daily."
