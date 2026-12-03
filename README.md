# Group Meetings and Induction Mailer

Preview proposed meeting emails from a rota, or onboarding emails from a recipient list and templates. Nothing is sent and no Outlook account is needed.

| I want to… | Start here |
| --- | --- |
| **See a result now** | [Read the sample rota and its six proposed messages](automation/examples/group-meetings-preview.md). No installation or commands. |
| **Try it or use my own data** | [Start Here](automation/START-HERE.md). In your downloaded or cloned copy of this repository, double-click **Open Office Automation.cmd**. One menu handles both workflows. |
| **Manage a recurring Group Meetings job** | Choose **S** in the menu. [Windows schedule guide](deployment/README.md#manage-the-recurring-group-meetings-job). |
| **Find a command or understand a component** | [Function index](docs/FUNCTION_INDEX.md). Browse by task, not by script name. |

<details>
<summary>Requirements and limits</summary>

The menu needs Windows Script Host with VBScript enabled. It does not install packages, require administrator access, or change device settings. It produces offline previews, not Outlook drafts or scheduled sends. For an existing production mailer, read [Existing Windows installations](deployment/README.md) before moving or updating it.

</details>

[Maintainer guide](docs/MAINTAINERS.md) · [Tests and validation](automation/docs/VALIDATION_RUNBOOK.md)

The maintained planner lives in `automation/`. The older live Windows mailer is kept in Git history, not in current downloads. If you already operate it or need to recreate its recurring job, use the [deployment guide](deployment/README.md).
