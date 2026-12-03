# Find a function

Most people only need [Start Here](../automation/START-HERE.md). Use this page when you already know what you want to do.

## Preview messages

| Need | Menu or command | Where to look next |
| --- | --- | --- |
| See a result without running anything | [Worked Group Meetings example](../automation/examples/group-meetings-preview.md) | See the inputs, intended recipients and reasons. |
| Run the sample meeting or induction workflow | **1** or **2** in **Open Office Automation.cmd** | [Group Meetings](../automation/workflows/group_meetings/README.md) · [Induction](../automation/workflows/induction/README.md) |
| Prepare editable inputs | **3** | [Input locations and setup](../automation/START-HERE.md) |
| Preview a selected meeting date | **4** | [Rota and columns](../automation/docs/GROUP_MEETINGS_WORKBOOK_CONVENTIONS.md) |
| Preview your onboarding sequence | **5** | [Recipient and template inputs](../automation/workflows/induction/README.md) |
| See command syntax | **H** in the menu, or **Open Commands.cmd** | [Command reference below](#command-reference) |

## Manage a recurring Group Meetings job

Choose **S** for existing Windows schedules. [Schedule guide](../deployment/README.md#manage-the-recurring-group-meetings-job) explains what is checked and which actions require confirmation.

## Maintain or troubleshoot

| Need | Go to |
| --- | --- |
| Change planning rules for one workflow | [Workflows](../automation/workflows/) |
| Change template rendering, address resolution or message identity | [Shared engine](../automation/engine/core/README.md) |
| Check a release or run tests | [Validation runbook](../automation/docs/VALIDATION_RUNBOOK.md) |
| Understand safe diagnostics | [Watchdog sidecar](../automation/docs/WATCHDOG_SIDECAR.md) |
| Maintain a previously installed live mailer | [Existing Windows installations](../deployment/README.md) |

## Command reference

From `automation/`. The interactive menu already handles the common cases.

| Action | Command after `cscript.exe //NoLogo Scaffold.vbs` |
| --- | --- |
| Open the interactive menu | `interactive` |
| Manage existing Windows schedules | `schedules` |
| Read help | `help` |
| Preview meetings | `group-meetings --dry-run --preview --input <rota.csv> --directory <recipients.csv> [--date YYYY-MM-DD]` |
| Preview induction | `induction --dry-run --recipients <recipients.csv> --templates <manifest.csv>` |
| Check the package | `validate` |
| Get a report-only watchdog summary | `watchdog --report-only` |
| Check release readiness | `release-check` |

The two planners reject live operation. Administrative installation and live mailing are not offered here.

<details>
<summary>Source tree and technical reference</summary>

```text
automation/
  workflows/group_meetings/  Rota and meeting notice rules
  workflows/induction/       Recipient and induction sequence rules
  engine/core/              Common Office and message primitives
  engine/entrypoints/       Route-specific launch adapters
  engine/watchdog/          Diagnostics and guarded repair primitives
  examples/                 Fictional onboarding and rota inputs
  contracts/ and fixtures/  Shared data schemas and reference cases
  tests/vbs/ and python/    Windows smoke tests and development validators
deployment/                Guidance for existing installations
docs/                      Documentation and routing
```

[Architecture](../automation/docs/ARCHITECTURE.md) · [Contracts](../automation/contracts/) · [Maintainer guide](MAINTAINERS.md)

</details>
