# Existing Windows installations

The maintained offline planners now live under [automation/](../automation/). The existing live mailers, dependencies, and `scaffold/` are retained at their previous paths for compatibility. This repository change does not migrate any scheduled installation.

- Keep existing Task Scheduler actions and private configuration. Do not repoint a live job at the offline planner. It previews only and its watchdog is report-only.
- If you already prepared preview inputs in `scaffold/my-inputs/`, the previous launcher still reads them. Copy that folder locally to `automation/my-inputs/` to use the new launcher or pass the old paths explicitly using the [command reference](../docs/FUNCTION_INDEX.md). Nothing is moved or overwritten automatically.
- To distribute the reusable planner, use the [preview package export procedure](../automation/docs/RELEASE_EXPORT_PLAN.md), not a copy of the entire repository. Existing live materials are not part of that package.
- Before future live migration, confirm the task's script path, working directory, runtime and private configuration. Passing offline tests does not certify live Outlook behaviour.

## Manage the recurring Group Meetings job

Open **Open Office Automation.cmd**, choose **S**, then:

- **L** lists visible tasks with a single recognised Group Meetings script action. Jobs registered through a wrapper or inaccessible to your account may not be listed.
- **V** accepts the full task path from Windows Task Scheduler. It shows the next and last run, last result, enabled triggers, and whether a recognised script exists. It does not test sending or inspect Outlook.
- **D** disables a recognised job without deleting it. **R** removes it. Select by full task path and confirm by typing the exact operation and path. Running or queued jobs and unrecognised actions are not changed. No operation starts a task.
- To create or re-enable a job, use Windows Task Scheduler with the existing live installation and its Outlook account. Do not schedule the offline planner to send. Keep one live schedule per workflow and verify its account and working directory before enabling it.

The existing Windows engine checks the rota and mailing state when Task Scheduler invokes it; the menu does not duplicate that logic. The live mailer uses Windows Script Host and Outlook automation. macOS launchd cannot run this mailer; use the Windows host until there is a Mac-compatible mailer.