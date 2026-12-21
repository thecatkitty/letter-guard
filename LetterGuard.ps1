#Requires -Version 5.1

function Get-Free-Letter {
    $letters = "DEFGHIJKLMNOPQRSTUVWXYZ"

    $i = 0
    while ($i -lt $letters.Length) {
        if (@(Get-Volume | Where-Object DriveLetter -eq $letters[$i]).Count -eq 0) {
            return $letters[$i]
        }
        $i++
    }
}

function Check-And-Reassign-Letters {
    foreach ($partition in @(Get-Partition | Where-Object DriveLetter)) {
        $letter = ($partition.DriveLetter + ":\") | Get-ChildItem | Where-Object Name -eq "LetterGuard.conf" | Get-Content

        if ($letter -eq $null) {
            Write-Output ("  Drive " + @($partition.DriveLetter) + ": is not configured. Skipping.")
        } elseif ($letter -eq $partition.DriveLetter) {
            Write-Output ("  Drive letter " + @($partition.DriveLetter) + ": matches the configuration.")
        } else {
            Write-Output ("  Drive letter " + @($partition.DriveLetter) + ": does not match the configuration!")
            Write-Output ("    Requested drive letter '" + $letter + "'. Current drive letter: '" + @($partition.DriveLetter) + "'.")

            $occupant = @(Get-Partition | Where-Object DriveLetter -eq $letter)
            if ($occupant.Count -ne 0) {
                $tmplet = @(Get-Free-Letter)
                $curlet = $partition.DriveLetter

                Write-EventLog -LogName Application -Source "Celones LetterGuard" -EntryType Warning -EventID 21 -Message ("Drive letter " + @($partition.DriveLetter) + ": does not match the configuration! Requested drive letter '" + $letter + "'. Current drive letter: '" + @($partition.DriveLetter) + "'. Swapping drive letters " + $letter + ": and " + $curlet + ":...")
                Write-Output ("    Swapping drive letters " + $letter + ": and " + $curlet + ":...")
                $occupant | Set-Partition -NewDriveLetter $tmplet
                $partition | Set-Partition -NewDriveLetter $letter
                $occupant | Set-Partition -NewDriveLetter $curlet
            } else {
                Write-EventLog -LogName Application -Source "Celones LetterGuard" -EntryType Warning -EventID 21 -Message ("Drive letter " + @($partition.DriveLetter) + ": does not match the configuration! Requested drive letter '" + $letter + "'. Current drive letter: '" + @($partition.DriveLetter) + "'. Assigning drive letter " + $letter + ":...")
                Write-Output ("    Assigning drive letter " + $letter + ":...")
                $partition | Set-Partition -NewDriveLetter $letter
            }
        }
    }
}

Write-EventLog -LogName Application -Source "Celones LetterGuard" -EntryType Information -EventID 10 -Message "Service started. Checking drive letters."
Write-Output ((Get-Date).ToString() + " Starting...")
Check-And-Reassign-Letters
Register-WmiEvent -Class Win32_VolumeChangeEvent -SourceIdentifier volumeChange
do {
    $newEvent = Wait-Event -SourceIdentifier volumeChange
    $eventType = $newEvent.SourceEventArgs.NewEvent.EventType
    $eventTypeName = switch ($eventType) {
        1 { "configuration change" }
        2 { "device arrival" }
        3 { "device removal" }
        4 { "docking" }
    }

    Write-Output ((Get-Date).ToString() + " Event detected: " + $eventTypeName)
    if ($eventType -eq 2) {
        Start-Sleep -Seconds 3
        Write-EventLog -LogName Application -Source "Celones LetterGuard" -EntryType Information -EventID 11 -Message "Media inserted. Checking drive letters."
        Check-And-Reassign-Letters
    }
    Remove-Event -SourceIdentifier volumeChange
} while (1 -eq 1)
Unregister-Event -SourceIdentifier volumeChange
Write-EventLog -LogName Application -Source "Celones LetterGuard" -EntryType Information -EventID 15 -Message "Service stopped."
Write-Output ((Get-Date).ToString() + " Stopped.")
