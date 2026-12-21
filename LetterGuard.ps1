#Requires -Version 5.1

function Write-LetterGuardEvent {
    param(
        [int] $EventId,
        [string] $Message,
        [System.Diagnostics.EventLogEntryType] $EntryType = 'Information'
    )

    Write-EventLog -LogName Application -Source 'Celones LetterGuard' -EventId $EventId -EntryType $EntryType -Message $Message
}

function Get-FreeDriveLetter {
    $used = (Get-Volume).DriveLetter
    foreach ($letter in 'DEFGHIJKLMNOPQRSTUVWXYZ'.ToCharArray()) {
        if ($letter -notin $used) {
            return $letter
        }
    }
}

function Switch-DriveLetter {
    param([char] $Current, [char] $Target)

    $spare = Get-FreeDriveLetter
    Set-Partition -DriveLetter $Target -NewDriveLetter $spare
    Set-Partition -DriveLetter $Current -NewDriveLetter $Target
    Set-Partition -DriveLetter $spare -NewDriveLetter $Current
}

function Sync-DriveLetters {
    $letters = (Get-Partition).DriveLetter | Where-Object { $_ -match '^[A-Z]$' }

    foreach ($current in $letters) {
        $path = "${current}:\LetterGuard.conf"
        $target = Get-Content -LiteralPath $path -ErrorAction SilentlyContinue
        if ($null -eq $target) {
            Write-Output "  Drive ${current}: is not configured. Skipping."
            continue
        }

        if ($target -eq $current) {
            Write-Output "  Drive letter ${current}: matches the configuration."
            continue
        }

        $reason = "Drive letter ${current}: does not match the configuration!"
        $details = "Requested drive letter '$target'. Current drive letter: '$current'."
        Write-Output "  $reason", "    $details"

        $swap = $target -in (Get-Partition).DriveLetter
        $action = if ($swap) {
            "Swapping drive letters ${target}: and ${current}:..."
        } else {
            "Assigning drive letter ${target}:..."
        }

        Write-LetterGuardEvent -EventId 21 -EntryType Warning -Message "$reason $details $action"
        Write-Output "    $action"

        if ($swap) {
            Switch-DriveLetter -Current $current -Target $target
        } else {
            Set-Partition -DriveLetter $current -NewDriveLetter $target
        }
    }
}

$source = 'LetterGuard.VolumeChange'
Write-LetterGuardEvent -EventId 10 -Message 'Service started. Checking drive letters.'
Write-Output "$(Get-Date) Starting..."
Sync-DriveLetters

Register-WmiEvent -Class Win32_VolumeChangeEvent -SourceIdentifier $source
while ($true) {
    $change = Wait-Event -SourceIdentifier $source
    Remove-Event -EventIdentifier $change.EventIdentifier
    $type = $change.SourceEventArgs.NewEvent.EventType
    $name = switch ($type) {
        1 { 'configuration change' }
        2 { 'device arrival' }
        3 { 'device removal' }
        4 { 'docking' }
    }

    Write-Output "$(Get-Date) Event detected: $name"
    if ($type -eq 2) {
        Start-Sleep -Seconds 3
        Write-LetterGuardEvent -EventId 11 -Message 'Media inserted. Checking drive letters.'
        Sync-DriveLetters
    }
}
Unregister-Event -SourceIdentifier $source
Write-LetterGuardEvent -EventId 15 -Message 'Service stopped.'
Write-Output "$(Get-Date) Stopped."
