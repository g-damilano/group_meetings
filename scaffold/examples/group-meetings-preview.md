# Sample output: Group Meetings

The fictional [rota](workbooks/group_meetings_rota_example.csv) and [recipient directory](workbooks/group_meetings_recipients_example.csv) describe a meeting on 29 May 2026. The row enables the reminders listed below. All addresses use the non-deliverable `example.invalid` domain.

| Order | Proposed message | Recipient | Why it appears |
| --- | --- | --- | --- |
| 1 | Literature presentation reminder | Literature presenter | The rota assigns a literature presentation and enables presenter reminders. |
| 2 | Results presentation reminder | Results presenter | The rota assigns a results presentation and enables presenter reminders. |
| 3 | Meeting lead reminder | Meeting lead | The meeting lead is listed and the lead reminder is enabled. |
| 4 | Lab management reminder | Lab manager | The lab manager is listed and the lab-manager reminder is enabled. |
| 5 | Same-day group meeting reminder | Group | The same-day reminder is enabled. |
| 6 | Regular group meeting notice | Group | The row is a scheduled meeting, not a cancellation. |

Expected summary: `state=COMPOSED` · `dry_run=true` · `planned_count=6` · `composed_count=6` · `failed_count=0`.

“Composed” means the planner prepared message data; it does not create an Outlook draft or send anything. The launcher shows the actual subjects and resolved addresses for the run. See [Start Here](../START-HERE.md) to reproduce it.
