# Deployment and scheduling

Start with the guided installer in [the main README](../README.md). This document keeps the detailed manual recovery procedure for operators who need it.

The [maintained application](../README.md) previews Group Meetings and Induction emails without sending them. The live mailer and its institution-specific configuration are not part of current downloads. The [last layout containing the live mailer](https://github.com/g-damilano/group_meetings/tree/9a1e255c4a1248f4968fe76b4694ce4046dd73ba) remains recoverable. Git history does not replace a backup of local-only configuration, credentials or input files.

If an existing scheduled installation is still in use, **leave its directory and task unchanged**. Do not update that directory to current `main`. Use a separate checkout or ZIP for the maintained preview. Nothing in the preview app replaces the live sender.

## Set up a Group Meetings schedule on Windows

Use this procedure only to recreate or migrate a live installation on an authorised Windows host. Do not register a second enabled copy of a working schedule.

1. **Prepare the live installation.** Use a separate, fixed directory holding the historical launcher, its adjacent manager and dependencies. Verify the locally configured rota and reporting paths, the authorised Outlook desktop profile, and any synchronisation the installation relies on. Use the Windows account that can open that Outlook profile and the required files. Preview the rota separately with fictional data; do not use the real send action as a test.
2. **Create the task.** In Windows Task Scheduler, choose **Create Task**. Use a descriptive name such as `Group Meetings - recurring check`. Select the Outlook user's account and **Run only when user is logged on**. Do not choose a system account; the installed mailer needs the user's desktop Outlook profile.
3. **Set the trigger.** Match the existing job's days, time, repetition and end date if migrating. If there is no existing baseline, a starting profile is a weekly trigger on the working weekdays, repeating hourly through the hours in which the workflow may send. Include a check before the meeting if same-day reminders are needed. Set this on the host's intended local time. This is a proposed profile, not a record of anybody's current schedule.
4. **Set the action.** Choose **Start a program**. Program: `C:\Windows\System32\cscript.exe` (substitute the actual Windows directory, if different). Arguments: `//NoLogo "C:\OfficeAutomation\live\RunGroupMeetings.vbs"`. **Start in:** `C:\OfficeAutomation\live` (without quotes). Use the actual installed paths. Do not point the trigger at `Open Office Automation.cmd` or `automation/Scaffold.vbs`.
5. **Prevent overlaps and verify.** Under Settings, select **Do not start a new instance**. Keep the task or trigger disabled while checking the path, account, trigger and overlap policy. If replacing an existing job, disable the old job before enabling its replacement. Inspect the first scheduled result and the mailer's own log on the authorised host. A successful Scheduler exit alone does not prove a mail was sent. The mailer, not Task Scheduler, checks the rota and whether due messages are already queued or sent; do not add a second send action.

## Manage the recurring Group Meetings job

From the maintained checkout, open **Open Office Automation.cmd** and choose **S**.

- **L** lists visible tasks with one recognised Group Meetings script action. Jobs registered through another wrapper or inaccessible to your account may not appear.
- **V** accepts the full Windows task path and shows the scheduled launcher, trigger, last result and next run when visible. It does not test Outlook or delivery.
- **D** disables a recognised task; **R** removes it. Both require the exact task path and explicit confirmation. Running, queued and unrecognised jobs are not modified. These operations never start a job or retract messages already queued in Outlook.
- Creating or enabling a live task is done in Windows Task Scheduler. macOS launchd cannot run this Windows Script Host and Outlook mailer.

[Microsoft Task Scheduler documentation](https://learn.microsoft.com/en-us/windows/win32/taskschd/task-scheduler-start-page)
