# Induction Mailer

This workflow plans a sequence of onboarding messages. It takes a recipient list and an ordered template manifest, then builds personalised or group message plans. The examples use fictional data and make no changes in Outlook.

From the repository's `scaffold` directory:

```text
cscript.exe //NoLogo Scaffold.vbs induction --dry-run --recipients examples\workbooks\induction_recipients_example.csv --templates examples\workbooks\induction_template_manifest_example.csv
```

- Start with the [recipient CSV](../../../examples/workbooks/induction_recipients_example.csv), [template manifest](../../../examples/workbooks/induction_template_manifest_example.csv) and [example templates](../../../examples/templates/).
- `induction_mailer_input_adapter.vbs` validates the inputs, `induction_mailer_message_plan.vbs` plans recipients and stages, and `induction_mailer_runner.vbs` hands plans to the [shared engine](../../core/README.md).
- For existing installations, [the legacy guide](../../../../docs/EXISTING_INSTALLATIONS.md) distinguishes the interactive Outlook-based mailer and its template format from this safe workflow.

[Back to repository start](../../../../README.md)
