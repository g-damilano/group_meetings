# Find a function

Most people only need [Start Here](../scaffold/START-HERE.md). Use this page when you already know what you want to do.

## Preview messages

| Need | Menu or command | Where to look next |
| --- | --- | --- |
| See a result without running anything | [Worked Group Meetings example](../scaffold/examples/group-meetings-preview.md) | See the inputs, intended recipients and reasons. |
| Run the sample meeting or induction workflow | **1** or **2** in **Open Office Automation.cmd** | [Group Meetings](../scaffold/vbs/workflows/group_meetings/README.md) · [Induction](../scaffold/vbs/workflows/induction/README.md) |
| Prepare editable inputs | **3** | [Input locations and setup](../scaffold/START-HERE.md) |
| Preview a selected meeting date | **4** | [Rota and columns](../scaffold/docs/GROUP_MEETINGS_WORKBOOK_CONVENTIONS.md) |
| Preview your onboarding sequence | **5** | [Recipient and template inputs](../scaffold/vbs/workflows/induction/README.md) |
| See command syntax | **H** in the menu, or use `help` at a terminal | [Command reference below](#command-reference) |

## Maintain or troubleshoot

| Need | Go to |
| --- | --- |
| Change planning rules for one workflow | [Workflows](../scaffold/vbs/workflows/) |
| Change template rendering, address resolution or message identity | [Shared engine](../scaffold/vbs/core/README.md) |
| Check a release or run tests | [Validation runbook](../scaffold/docs/VALIDATION_RUNBOOK.md) |
| Understand safe diagnostics | [Watchdog sidecar](../scaffold/docs/WATCHDOG_SIDECAR.md) |
| Maintain a previously installed live mailer | [Existing Windows installations](EXISTING_INSTALLATIONS.md) |

## Command reference

From `scaffold/`. The interactive menu already handles the common cases.

| Action | Command after `cscript.exe //NoLogo Scaffold.vbs` |
| --- | --- |
| Read help | `help` |
| Preview meetings | `group-meetings --dry-run --preview --input <rota.csv> --directory <recipients.csv> [--date YYYY-MM-DD]` |
| Preview induction | `induction --dry-run --recipients <recipients.csv> --templates <manifest.csv>` |
| Check the package | `validate` |
| Get a report-only watchdog summary | `watchdog --report-only` |
| Check release readiness | `release-check` |

The two planners reject live operation. Administrative installation and live mailing are not offered here.

For the module layout, see the [architecture](../scaffold/docs/ARCHITECTURE.md).
