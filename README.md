# Group Meetings and Induction Mailer

This project previews two kinds of research-group email: meeting reminders based on a rota, and onboarding messages based on templates. Both workflows use the same recipient, template and message-planning engine. The supported routes in this checkout prepare **plans**, not emails in your Outlook account.

## Choose a workflow

| I want to… | Start here | What the example produces |
|---|---|---|
| Check reminders for a meeting before sending them | [Group Meetings](automation/workflows/group_meetings/README.md) | Six planned messages for one fictional meeting, including reminders and the regular distribution. |
| Check a new-starter email sequence | [Induction Mailer](automation/workflows/induction/README.md) | One group message and two personalised messages from two example templates. |
| Understand or change behavior shared by both | [Shared Office engine](automation/engine/core/README.md) | The rules and shared code for recipients, templates, attachments and message identity. |
| Maintain an installed scheduler or original mailer | [Existing installations](deployment/README.md) | The old layout and its migration boundary. The new checkout is not a drop-in update for a live task. |

## See the result first

[See the sample rota and six proposed messages](automation/examples/group-meetings-preview.md). To reproduce them, use [Start Here](automation/START-HERE.md): the portable Windows starter includes the fictional rota, recipient directory, and a double-click launcher. A second launcher prepares editable local inputs for your own rota.

## Try it on Windows

You need Windows Script Host with VBScript available. You do **not** need to connect Outlook, install Python, or supply an organisation's rota to run the two examples. From the repository root, use Command Prompt or PowerShell:

```text
cd automation
cscript.exe //NoLogo Scaffold.vbs help
cscript.exe //NoLogo Scaffold.vbs group-meetings --dry-run --input examples\workbooks\group_meetings_rota_example.csv
cscript.exe //NoLogo Scaffold.vbs induction --dry-run --recipients examples\workbooks\induction_recipients_example.csv --templates examples\workbooks\induction_template_manifest_example.csv
```

A successful run prints `state=COMPOSED`, `dry_run=true`, and the planned and composed counts. It sends nothing. For Group Meetings, the example defaults to the first date in the CSV; pass `--date YYYY-MM-DD` to select another row. If the planner prints `ACTION_REQUIRED`, read `reason` and check the input against the linked examples. If Windows Script Host is disabled, do not change your machine's security settings to run the examples.

## Find your way around

```text
automation/
  workflows/
    group_meetings/     Read the rota and decide which notices to plan
    induction/          Read recipients and templates; plan the sequence
  engine/
    core/               Shared templates, recipients, assets and message contracts
    entrypoints/        Connects the command router to each workflow
    watchdog/           Report-only entry point and guarded repair primitives
  examples/             Fictional CSVs, templates and report-only task example
  contracts/            Inputs, outputs and shared schema
  fixtures/             Reference cases for validators
  tests/vbs/             Windows smoke tests and synthetic test data
  python/               Development and release validators, plus their tests
  docs/                 Architecture and runtime reference
docs/                   Maintainer guide
deployment/             Guidance for the historical live installation
```

A run follows one path: **CSV inputs → workflow rules → shared message engine → dry-run result**. Group Meetings and Induction choose what to say independently. The shared engine resolves recipients, renders templates and assembles message data. The router rejects requests for live sending and destructive operations. The historical Outlook scripts are separate.

For changes, use the [maintainer guide](docs/MAINTAINERS.md), [architecture](automation/docs/ARCHITECTURE.md), and [validation runbook](automation/docs/VALIDATION_RUNBOOK.md). Keep real rotas, mail exports, address books and private deployment configuration out of this repository.
