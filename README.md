# Office Automation: Group Meetings and Induction

Preview meeting emails from a rota and onboarding emails from a recipient list and templates. The preview does not open Outlook or send mail.

## Start here

1. Download or clone this repository on Windows and extract the whole ZIP if you downloaded it.
2. Double-click **Open Office Automation.cmd**. Choose **U** for guided setup, or **1** and **2** to preview the fictional examples immediately.
3. After setup, open the launcher in the folder shown on the receipt. Edit the starter files locally and use **4** or **5** to preview your own data.

Windows Script Host with VBScript must already be enabled. No Python, administrator access or Outlook profile is needed for preview. If your organisation disables VBScript, use the [worked example](automation/examples/group-meetings-preview.md) instead.

<details>
<summary><strong>Set up this PC and see what changed</strong></summary>

Choose **U → 1**. Select an existing local parent folder. The wizard shows the new <code>Office Automation</code> folder it will create and asks you to confirm. It installs the launcher and both preview workflows, prepares fictional editable inputs, and runs both previews from the installed copy. It prints the installed location and saves <code>SETUP-RECEIPT.txt</code> there. Setup puts the verified copy in the final folder only after both previews pass. It does not overwrite an existing installation or move data from another checkout.

Choose **3** to initialise editable files in the current copy without installing a separate one. Meeting inputs are <code>my-inputs\rota.csv</code> and <code>my-inputs\recipients.csv</code>; induction inputs are under <code>my-inputs\induction\</code>. Keep CSV headers intact. Keep real data and previews local.

</details>

<details>
<summary><strong>Prepare or inspect a recurring Group Meetings schedule</strong></summary>

**If a live job already works, keep its installation and task intact.** Use a separate checkout for this preview tool. Current downloads do not include the institution-specific sender; its [historical source](https://github.com/g-damilano/group_meetings/tree/9a1e255c4a1248f4968fe76b4694ce4046dd73ba) is recoverable, but local Outlook and workbook configuration must be supplied separately.

- **Prepare a new task:** Choose **U → 2**, select the authorised, already configured live folder, and enter the weekday start time and whether to repeat the check. The wizard shows the account, actual script path, working directory, recurrence and overlap policy. After confirmation, it registers a new **disabled** task through Windows Task Scheduler and checks the result. It never starts it, does not replace an existing task, and does not ask for Outlook credentials.
- **Check before enabling:** Verify the Outlook desktop profile and rota under the account shown, and make sure no other task serves that workflow. Match any required cadence of the old job, especially if it checks multiple times per day. Enable the new task in Windows Task Scheduler only after this review. Scheduler triggers the installed script; the script itself checks whether a message is due and already sent or queued.
- **Inspect or retire a task:** Choose **S** to list recognised tasks or validate an exact task path. Disabling and removal require a separate confirmation. A scheduler result does not prove email delivery. This is a Windows-only live workflow.

</details>

<details>
<summary><strong>Troubleshoot or use the command line</strong></summary>

- **Nothing installed:** If you cancelled or chose a folder that already contains Office Automation, the wizard leaves it unchanged. If setup failed before installation, keep the receipt from the temporary folder, fix the reported problem, and retry the same location. An existing installation is never overwritten.
- **Schedule not listed:** Use **S → V** and enter the full task path. Indirect wrapper actions and tasks you cannot read may not be listed.
- **Direct setup:** Run <code>&amp; ".\Open Office Automation.cmd" setup</code> in PowerShell from the downloaded repository. From <code>automation\</code>, use <code>cscript.exe //NoLogo Scaffold.vbs help</code> for the full command list.
- **Maintainers:** The maintained runtime is in <code>automation/</code>. [Source map](docs/MAINTAINERS.md) · [Validation runbook](automation/docs/VALIDATION_RUNBOOK.md). Use fictional inputs and fake Office objects.

</details>
