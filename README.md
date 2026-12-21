# LetterGuard

LetterGuard keeps Windows drive letters consistent when you reconnect drives. Each drive carries its own preferred letter in a plain text file.

## Configure a drive

To give a drive currently mounted as `E:\` the letter `R`, create `E:\LetterGuard.conf` with just `R` in it. Use one letter from A to Z without a colon. Choose a different letter for each drive.

LetterGuard checks partitions that already have drive letters when it starts and three seconds after Windows reports a device arrival. It skips missing, empty, or invalid configuration files. Editing a file alone does not trigger a check.

If another partition already uses the requested letter, LetterGuard tries to swap the two letters, even if the other partition has no configuration file. A swap requires a free temporary letter from D to Z. If a step fails, LetterGuard attempts to undo the changes.

## Install or uninstall

Open **Windows PowerShell 5.1 as Administrator** in the repository folder and run the appropriate command.

| Command | What it does |
| --- | --- |
| `.\Install.ps1` | Copies `LetterGuard.ps1` to `%ProgramFiles%\Celones\LetterGuard`, registers the event source, creates or updates the scheduled task, and starts it. |
| `.\Uninstall.ps1` | Stops and removes the task, unregisters the event source, and removes the installed script. Drive letters and configuration files stay in place. |

The `LetterGuard` task runs in the background as `SYSTEM` at any user logon. Only one instance runs at a time. By default, the task stops on battery power and cannot start again until AC power is available.

## Diagnostics

Check the task state, recent events, and current drive letters in Windows PowerShell.

```powershell
Get-ScheduledTask -TaskName LetterGuard | Select-Object TaskName, State
Get-EventLog -LogName Application -Source 'Celones LetterGuard' -Newest 10 |
    Format-List TimeGenerated, EventID, Message
Get-Volume | Select-Object DriveLetter, FileSystemLabel
```

In **Event Viewer**, open **Windows Logs > Application** and filter by the source **Celones LetterGuard**.

| Event ID | Meaning |
| --- | --- |
| 1 | The installer registered the event source. |
| 10 | The monitor started its initial check. |
| 11 | A device arrived and the monitor started another check. |
| 15 | The monitor ran its shutdown routine. |
| 21 | A letter mismatch triggered an assignment or swap attempt. |

**Event 21 records the attempt before any letters change.** Verify the result with `Get-Volume`. If a swap failed, check for a free letter from D to Z. Configuration warnings and reassignment errors appear in PowerShell output only.

## Project history

The original 2018 LetterGuard script was modernized with help from OpenAI Codex, an AI coding assistant powered by a large language model.
