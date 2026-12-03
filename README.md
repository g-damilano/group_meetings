# Group Meetings and Induction Mailer

Two Windows workflows for planning research-group communications: one turns a meeting rota into reminders and notices; the other turns an induction sequence into personalised or group messages. They share the same recipient, template and mail-planning code.

**New here? Start with the examples below.** They use fictional data, do not open Outlook and do not send email. The original scripts at the repository root are a separate operational setup; some can send mail.

## What lives where

| Part | Use it to | Start here |
| --- | --- | --- |
| Group Meetings | Turn a rota into a list of proposed meeting emails and reminders. | [Group Meetings guide](scaffold/vbs/workflows/group_meetings/README.md) |
| Induction Mailer | Preview messages from a recipient list and a template sequence. | [Induction Mailer guide](scaffold/vbs/workflows/induction/README.md) |
| Shared engine | Change how both workflows handle recipients, templates, message identity and diagnostics. | [Shared engine guide](scaffold/vbs/core/README.md) |

The [scaffold](scaffold/) contains the example inputs, safe command router and test suite. Python under that directory is for validation; the two example workflows use Windows Script Host (VBScript). If your Windows installation or administrator has disabled VBScript, the example commands cannot run; do not change security settings to run them.

## Try it without sending email

Open Command Prompt or PowerShell in the checkout, then run:

```text
cd scaffold
cscript.exe //NoLogo Scaffold.vbs help
cscript.exe //NoLogo Scaffold.vbs group-meetings --dry-run --input examples\workbooks\group_meetings_rota_example.csv
cscript.exe //NoLogo Scaffold.vbs induction --dry-run --recipients examples\workbooks\induction_recipients_example.csv --templates examples\workbooks\induction_template_manifest_example.csv
```

The workflow commands produce message plans using the included CSVs. If a plan needs more input, read the reported message or field and compare it with the example in the relevant workflow guide. No production rota, address book, templates or credentials are needed for these examples.

## Maintain or deploy

- [Architecture](scaffold/docs/ARCHITECTURE.md) explains routing, workflow decisions and shared Office components.
- [Validation runbook](scaffold/docs/VALIDATION_RUNBOOK.md) covers fixture checks, Windows smoke tests and release checks.
- [Existing installation guide](docs/EXISTING_INSTALLATIONS.md) distinguishes the original Windows scripts from the scaffold. Upgrading a scheduled installation is a separate step, not part of reorganising this repository.
- Keep real rotas, onboarding documents, contact data, exported messages and local logs outside public source control. Share the fictional examples, not files from a deployed instance.
