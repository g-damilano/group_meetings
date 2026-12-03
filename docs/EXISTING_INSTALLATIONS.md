# Existing Windows installations

New users should start with the [safe scaffold](../README.md). This document is for maintainers of an existing installation that uses the repository-root launchers. A fresh clone is not a configured production installation.

| Existing entry point | Role |
| --- | --- |
| `RunGroupMeetings.vbs` / `group_meetings_manager.vbs` | Reads the local rota and handles the original recurring group communication workflow. |
| `RunInductionMailer.vbs` / `InductionMailer.vbs` | The interactive induction launcher and template-driven Outlook mailer. |
| `OutlookWatchdog.vbs` | The original sidecar for a locally configured Office installation. It is not the scaffold's report-only route. |

**Schedule:** The current legacy Group Meetings manager skips weekend runs and rechecks the local date before managed sends and replacements. Weekend skips are not queued for Monday, and this does not control mail already queued in Outlook. This rule is specific to the original manager, not a claim that the scaffold implements all of its live scheduling rules.

**Induction templates:** The legacy mailer discovers templates recursively under `templates/`. Template metadata is read from a leading HTML comment or legacy `@-- … --` block. Use `Key: Value` entries such as `To`, `Cc`, `Bcc`, `Subject`, `Attachments`, `Stage`, `Code`, and `Delivery`. Personal mode can resolve name tokens per recipient; broadcast mode prepares one message for the targets. Keep relative attachments and sibling Outlook asset folders with the template. The legacy link map and template secrets belong in deployment configuration, not a public contribution. The original CLI defaults to message display; do not use a sending option during repository validation.

**Preservation:** The live scripts and expected configuration paths remain unchanged. Do not repoint Task Scheduler at the scaffold. The older Python port under `induction_mailer_py/` has [porting notes](../PORTING_NOTES.md), but is not the recommended quick start or a certified replacement for the Windows scripts. Runtime logs, cache files, spreadsheet lock files and duplicate archives are not source; removed tracked copies remain recoverable in Git history. This cleanup is not a privacy audit or a history rewrite. Review old laboratory and institution-specific material separately before treating the complete checkout as a portable release.
