# Group Meetings

This workflow reads a rota and plans communications about meetings, presenters, meeting leads, and related duties. Start with the CSV example; there is no requirement to connect a real workbook or Outlook to try it.

From the repository's `scaffold` directory:

```text
cscript.exe //NoLogo Scaffold.vbs group-meetings --dry-run --input examples\workbooks\group_meetings_rota_example.csv
```

- [Example rota](../../../examples/workbooks/group_meetings_rota_example.csv) shows the expected input; the [workbook conventions](../../../docs/GROUP_MEETINGS_WORKBOOK_CONVENTIONS.md) explain its fields and validation.
- `group_meetings_rota_adapter.vbs` reads and checks input. `group_meetings_message_plan.vbs` chooses which messages to propose. `group_meetings_runner.vbs` hands plans to the [shared engine](../../core/README.md).
- The [compatibility map](../../../docs/GROUP_MEETINGS_COMPATIBILITY_MAP.md) identifies differences from the original deployed script. A successful scaffold run is not a production send.

[Back to repository start](../../../../README.md)
