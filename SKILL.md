---
name: email-priorities
description: Install, repair, run, or explain the Windows Outlook desktop email-priority dashboard that scans flagged Outlook mail through COM/MAPI, writes a local Daily To-Do List HTML page, saves local email previews, and registers or fixes the "Daily Email Action Reminder Fallback" scheduled task. Use when the user asks to install the email priorities workflow on another computer, redirect the scheduled task, find the output, refresh the dashboard, or troubleshoot Outlook COM access.
---

# Email Priorities

## Overview

Use this skill to deploy and maintain the local Outlook desktop email-priority workflow. The bundled script `scripts/Run-DailyEmailActionReminder.ps1` uses the installed Outlook desktop application through COM/MAPI; it does not use the Outlook connector, webmail, Microsoft Graph, or direct `.ost` parsing.

## Preconditions

- Run on Windows with Outlook desktop installed and configured for the user.
- Outlook must be able to access the target mailbox through the user's existing Outlook profile.
- Run in the same Windows user context as the Outlook profile.
- Do not ask for the user's mailbox password. If login or MFA is needed, ask the user to complete it in Outlook.

## Install Or Repair

Default install location:

```powershell
C:\Codex\000. Codex Daily Tasks\tools
```

Install steps:

1. Create the target tools folder if it does not exist.
2. Copy `scripts/Run-DailyEmailActionReminder.ps1` into the target tools folder.
3. Create or update the Windows scheduled task named `Daily Email Action Reminder Fallback`.
4. Point the task action to:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "C:\Codex\000. Codex Daily Tasks\tools\Run-DailyEmailActionReminder.ps1"
```

5. Use an interactive-token task running as the current user. Do not configure stored credentials unless the user explicitly asks.
6. Schedule weekdays and allow "start when available" where possible.

Use this PowerShell pattern to update an existing task action:

```powershell
$scriptPath = "C:\Codex\000. Codex Daily Tasks\tools\Run-DailyEmailActionReminder.ps1"
$action = New-ScheduledTaskAction -Execute "powershell.exe" -Argument ('-NoProfile -ExecutionPolicy Bypass -File "{0}"' -f $scriptPath)
Set-ScheduledTask -TaskName "Daily Email Action Reminder Fallback" -Action $action
```

## Run And Verify

Run the task on demand:

```powershell
Start-ScheduledTask -TaskName "Daily Email Action Reminder Fallback"
```

Then check:

```powershell
Get-ScheduledTaskInfo -TaskName "Daily Email Action Reminder Fallback"
```

Success is `LastTaskResult = 0`.

## Outputs

The script writes output next to itself:

- `project-delivery-todo.html` - the main local dashboard.
- `daily-email-action-reminder.log` - run log and summary counts.
- `project-delivery-email-previews\` - local HTML previews of source emails.
- `project-delivery-email-links\` - saved `.msg` files for Outlook desktop.

The dashboard is browser-openable. Its email links are local preview pages or saved `.msg` files, not Outlook-on-the-web links.

## How Email Access Works

The script creates an Outlook desktop COM object:

```powershell
$outlook = New-Object -ComObject Outlook.Application
$namespace = $outlook.GetNamespace("MAPI")
```

It scans:

- default Inbox and Inbox subfolders recursively;
- default Sent Items.

It sorts recent items by received or sent time, checks the configured lookback window, skips reminder self-emails, and keeps only flagged/follow-up messages.

The default lookback is 14 days unless the script is run with a different `-LookbackDays` value.

## Troubleshooting

If the scheduled task fails:

1. Verify the task points to the script under `C:\Codex\000. Codex Daily Tasks\tools`.
2. Confirm the script exists at that path.
3. Read `daily-email-action-reminder.log`.
4. Confirm Outlook desktop opens normally for the same Windows user.
5. If the error includes `RPC_E_CALL_REJECTED` or "Call was rejected by callee", Outlook was busy or rejecting automation. Ask the user to close Outlook popups, wait, or restart Outlook, then rerun.
6. If the task returns a non-zero result and no fresh log entry appears, inspect the scheduled task action path first.

## Scope Boundaries

- Do not claim this workflow reads the mailbox through the Outlook connector.
- Do not claim it reads `.ost` files directly.
- Do not promise Outlook-on-the-web links from this script.
- Do not change Outlook mailbox state other than reading messages and saving local preview/export files.
