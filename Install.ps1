#Requires -Version 5.1
#Requires -RunAsAdministrator

$ErrorActionPreference = 'Stop'
$taskName = 'LetterGuard'
$source = 'Celones LetterGuard'
$directory = Join-Path $env:ProgramW6432 'Celones\LetterGuard'
$scriptPath = Join-Path $directory 'LetterGuard.ps1'
$monitor = Join-Path $PSScriptRoot 'LetterGuard.ps1'

$action = New-ScheduledTaskAction -Execute "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe" `
    -Argument ('-NoLogo -NoProfile -NonInteractive -STA -WindowStyle Hidden -File "{0}"' -f $scriptPath) `
    -WorkingDirectory $directory

$task = @{
    TaskName  = $taskName
    TaskPath  = '\'
    Action    = $action
    Trigger   = New-ScheduledTaskTrigger -AtLogOn
    Principal = New-ScheduledTaskPrincipal -UserId 'SYSTEM' -LogonType ServiceAccount
    Settings  = New-ScheduledTaskSettingsSet -ExecutionTimeLimit ([TimeSpan]::Zero) -MultipleInstances IgnoreNew
}

if (-not (Test-Path -LiteralPath $monitor -PathType Leaf)) {
    throw "Monitor script not found: $monitor"
}

if (-not [System.Diagnostics.EventLog]::SourceExists($source)) {
    New-EventLog -LogName Application -Source $source
    Write-EventLog -LogName Application -Source $source -EntryType Information -EventId 1 `
        -Message 'The LetterGuard event source has been registered.'
}

[System.IO.Directory]::CreateDirectory($directory) | Out-Null
if (Get-ScheduledTask -TaskPath '\' | Where-Object TaskName -eq $taskName) {
    Stop-ScheduledTask -TaskName $taskName -TaskPath '\'
}
if ($monitor -ne $scriptPath) {
    Copy-Item -LiteralPath $monitor -Destination $scriptPath -Force
}

Register-ScheduledTask @task -Force | Out-Null
Start-ScheduledTask -TaskName $taskName -TaskPath '\'
Write-Output "LetterGuard installed in $directory."
