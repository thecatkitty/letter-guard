#Requires -version 2.0

Function Get-Free-Letter {
  $letters = "DEFGHIJKLMNOPQRSTUVWXYZ"
  
  $i = 0
  While($i -lt $letters.Length) {
    If(@(Get-Volume | Where DriveLetter -eq $letters[$i]).Count -eq 0) {
	  Return $letters[$i]
	}
	$i++
  }
}

Function Check-And-Reassign-Letters {
  ForEach($partition In @(Get-Partition | Where DriveLetter)) {
    $letter = ($partition.DriveLetter + ":\") | Get-ChildItem | Where Name -eq "LetterGuard.conf" | Get-Content
  
    If($letter -eq $null) {
      Write-Output ("  Drive " + @($partition.DriveLetter) + ": is not configured. Skipping.")
    } ElseIf($letter -eq $partition.DriveLetter) {
      Write-Output ("  Drive letter " + @($partition.DriveLetter) + ": matches the configuration.")
    } Else {
      Write-Output ("  Drive letter " + @($partition.DriveLetter) + ": does not match the configuration!")
	  Write-Output ("    Requested drive letter '" + $letter + "'. Current drive letter: '" + @($partition.DriveLetter) + "'.")
	
      $occupant = @(Get-Partition | Where DriveLetter -eq $letter)
	  If($occupant.Count -ne 0) {
	    $tmplet = @(Get-Free-Letter)
	    $curlet = $partition.DriveLetter
	  
        Write-EventLog -LogName Application -Source "Celones LetterGuard" -EntryType Warning -EventID 21 -Message ("Drive letter " + @($partition.DriveLetter) + ": does not match the configuration! Requested drive letter '" + $letter + "'. Current drive letter: '" + @($partition.DriveLetter) + "'. Swapping drive letters " + $letter + ": and " + $curlet + ":...")
	    Write-Output ("    Swapping drive letters " + $letter + ": and " + $curlet + ":...")
	    $occupant | Set-Partition -NewDriveLetter $tmplet
	    $partition | Set-Partition -NewDriveLetter $letter
	    $occupant | Set-Partition -NewDriveLetter $curlet
	  } Else {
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
Register-WmiEvent -Class win32_VolumeChangeEvent -SourceIdentifier volumeChange
Do {
  $newEvent = Wait-Event -SourceIdentifier volumeChange
  $eventType = $newEvent.SourceEventArgs.NewEvent.EventType
  $eventTypeName = Switch($eventType) {
    1 {"configuration change"}
    2 {"device arrival"}
    3 {"device removal"}
    4 {"docking"}
  }
  
  Write-Output ((Get-Date).ToString() + " Event detected: " + $eventTypeName)
  If($eventType -eq 2) {
    Start-Sleep -Seconds 3
	Write-EventLog -LogName Application -Source "Celones LetterGuard" -EntryType Information -EventID 11 -Message "Media inserted. Checking drive letters."
	Check-And-Reassign-Letters
  }
  Remove-Event -SourceIdentifier volumeChange
} While(1 -eq 1)
Unregister-Event -SourceIdentifier volumeChange
Write-EventLog -LogName Application -Source "Celones LetterGuard" -EntryType Information -EventID 15 -Message "Service stopped."
Write-Output ((Get-Date).ToString() + " Stopped.")
