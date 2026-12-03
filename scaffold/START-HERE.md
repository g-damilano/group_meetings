# Office Automation quick start

1. To see the output without running anything, open the [worked Group Meetings example](examples/group-meetings-preview.md).
2. On Windows, download or clone the repository to a folder you can edit. Double-click **Open Office Automation.cmd**. From the repository root it runs the supported `interactive` command and stays open. Choose **1** for the sample rota (six proposed messages) or **2** for sample induction (three proposed messages). Each run returns to the menu.
3. Choose **3** to create editable sample inputs under `my-inputs`. Replace the fictional data, keeping the headers, then choose **4** to preview your rota for a date or **5** to preview your induction inputs. You can edit the files while the menu is open. Setup does not overwrite existing inputs.
4. Choose **H** for the built-in command help, or **Q** to quit. To open the same menu from a terminal, run `cscript.exe //NoLogo .\\scaffold\\Scaffold.vbs interactive` from the repository root.

Windows Script Host and VBScript must already be available. No administrator rights, network connection, Outlook account, Python, scheduled task or installation is needed for the interactive preview. If your organisation disables VBScript, use the saved preview and follow its IT policy.

Keep real inputs and preview output local. This planner does not upgrade a legacy scheduled mailer and cannot send email. See the [Group Meetings guide](vbs/workflows/group_meetings/README.md) and [Induction Mailer guide](vbs/workflows/induction/README.md) for input columns and limitations.
