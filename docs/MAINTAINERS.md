# Maintain the reusable planner

Start at [the project front page](../README.md) and use the [runtime runbook](../automation/docs/VALIDATION_RUNBOOK.md) for exact Windows commands. The package under `automation/` is self-contained. All its paths in the release manifest are relative to that package root.

| Change | Edit | Verify |
|---|---|---|
| Meeting content, reminders or missing-rota behavior | [Group Meetings](../automation/workflows/group_meetings/) | Configured meeting, no-meeting and incomplete-row fixtures. |
| Induction order, personal/broadcast behavior or missing templates | [Induction Mailer](../automation/workflows/induction/) | Both recipient modes, invalid input, missing templates and attachments. |
| Template parsing, recipient handling or managed message identity | [Shared engine](../automation/engine/core/) | Both workflow routes and the shared contract fixtures. |
| Routing or operational checks | [Engine entry points](../automation/engine/entrypoints/) or the [report-only sidecar](../automation/engine/watchdog/) | Router and compatibility wrappers, including rejection of live flags. |
| Input examples and schemas | [Examples](../automation/examples/) and [contracts](../automation/contracts/) | CSV reports, schema and fixture parity. |

Dry-run and report-only are admission boundaries, not suggestions. Keep recipient data synthetic. Do not put private workbook paths, rosters, exports, credentials or production artefacts into examples or commits. A change to the folder tree also changes the module paths in the loaders, validation suite and release checks.

Target `automation/` for preview contributions. Legacy live files and prior `scaffold/` entrypoints are retained for existing installations, not as sources for the preview export.
