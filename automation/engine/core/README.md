# Shared Office engine

Group Meetings and Induction Mailer decide *what* messages to propose. This layer handles *how* to resolve recipients, render a template, collect assets, and compose and identify each proposed message. Both workflows use the same core, avoiding separate Office implementations for each application.

- `contracts.vbs` describes shared data. `workflow_facade.vbs` connects workflow planners to the core.
- `recipient_resolver.vbs`, `template_engine.vbs`, `mail_assets.vbs` and `mail_composer.vbs` prepare message data.
- `managed_dispatch.vbs`, `outbox_inspector.vbs` and `health_diagnostics.vbs` support safe dispatch and diagnostics. The example routes do not send; the [watchdog sidecar](../watchdog/) is report-only on the public command route.

See the [architecture](../../docs/ARCHITECTURE.md), [contracts](../../contracts/), and [validation runbook](../../docs/VALIDATION_RUNBOOK.md). Use synthetic objects or fixtures; do not test against user mailboxes.

[Back to repository start](../../../README.md)
