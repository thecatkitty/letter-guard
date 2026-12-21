#Requires -Version 5.1
#Requires -RunAsAdministrator

$ErrorActionPreference = 'Stop'
$taskName = 'LetterGuard'
$source = 'Celones LetterGuard'
$directory = Join-Path $env:ProgramW6432 'Celones\LetterGuard'
$scriptPath = Join-Path $directory 'LetterGuard.ps1'

if (Get-ScheduledTask -TaskPath '\' | Where-Object TaskName -eq $taskName) {
    Stop-ScheduledTask -TaskName $taskName -TaskPath '\'
    Unregister-ScheduledTask -TaskName $taskName -TaskPath '\' -Confirm:$false
}

if ([System.Diagnostics.EventLog]::SourceExists($source)) {
    Remove-EventLog -Source $source
}

if (Test-Path -LiteralPath $scriptPath -PathType Leaf) {
    Remove-Item -LiteralPath $scriptPath
}
if ((Test-Path -LiteralPath $directory -PathType Container) -and
    -not (Get-ChildItem -LiteralPath $directory -Force)) {
    [System.IO.Directory]::Delete($directory)
}

Write-Output 'LetterGuard uninstalled.'
