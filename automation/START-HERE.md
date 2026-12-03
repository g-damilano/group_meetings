# Group Meetings quick start

1. To see the output without running anything, open the [worked example](examples/group-meetings-preview.md).
2. On Windows, extract the **whole ZIP** to a folder you can edit. Double-click **Start Group Meetings.cmd**. It should show six proposed messages, each with a subject, recipient and status. Nothing is sent.
3. Double-click **Preview My Rota.cmd** to create two editable CSVs in `my-inputs`. Replace the fictional data, leave the headers in place, close the files and double-click the same launcher again. It previews the first meeting in the rota. It never overwrites your input files. The examples include the columns needed by the planner and an editable list from names to email addresses.

Windows Script Host and VBScript must already be available. No administrator rights, network connection, Outlook account, Python, scheduled task or installation is needed for this pilot. If your organisation disables VBScript, use the saved preview and follow its IT policy.

To see the commands, double-click **Open Commands.cmd**. It shows the built-in help and keeps the command prompt open in this folder. For another date, use:

```text
cscript.exe //NoLogo Scaffold.vbs group-meetings --dry-run --preview --input my-inputs\rota.csv --directory my-inputs\recipients.csv --date YYYY-MM-DD
```

Keep real inputs and preview output local. This planner does not upgrade a legacy scheduled mailer and cannot send email. The [workflow guide](workflows/group_meetings/README.md) explains the inputs and limitations.
