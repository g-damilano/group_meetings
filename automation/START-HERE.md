# Office Automation quick start

1. To see the output without running anything, open the [worked Group Meetings example](examples/group-meetings-preview.md).
2. On Windows, extract the **whole ZIP** to a folder you can edit. Double-click **Open Office Automation.cmd**. It opens one interactive session. Choose **1** for the sample rota (six proposed messages) or **2** for sample induction (three proposed messages). Each run returns to the menu.
3. Choose **U** for a guided installation, or choose **3** to create editable sample inputs under `my-inputs`. Replace the fictional data, keeping the headers, then choose **4** to preview your rota for a date or **5** to preview your induction inputs. You can edit the files while the menu is open. Setup does not overwrite existing inputs.
4. Choose **S** to validate or manage an existing Windows schedule. The preview itself does not need a schedule. Choose **H** for the built-in command help, or **Q** to quit. **Open Commands.cmd** is an optional shortcut for people who prefer to type commands themselves.

Windows Script Host and VBScript must already be available. No administrator rights, network connection, Outlook account, Python, scheduled task or installation is needed for the interactive preview. If your organisation disables VBScript, use the saved preview and follow its IT policy.

Keep real inputs and preview output local. This planner does not upgrade a legacy scheduled mailer and cannot send email. See the [Group Meetings guide](workflows/group_meetings/README.md) and [Induction Mailer guide](workflows/induction/README.md) for input columns and limitations.
