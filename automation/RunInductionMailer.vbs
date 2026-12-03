Option Explicit
SetLocale 1033

' Scaffold-local alternate for the legacy RunInductionMailer.vbs wrapper.
' Routes to the scaffold dry-run entrypoint and does not send mail.

Sub LoadScaffoldLauncher()
  Dim fso
  Set fso = CreateObject("Scripting.FileSystemObject")

  Dim scriptFolder
  scriptFolder = fso.GetParentFolderName(WScript.ScriptFullName)

  Dim launcherPath
  launcherPath = fso.BuildPath(scriptFolder, "engine\entrypoints\scaffold_launcher.vbs")
  If Not fso.FileExists(launcherPath) Then
    WScript.Echo "Fatal: scaffold launcher not found."
    WScript.Quit 1
  End If

  Dim ts
  Set ts = fso.OpenTextFile(launcherPath, 1)
  ExecuteGlobal ts.ReadAll
  ts.Close
End Sub

LoadScaffoldLauncher
SC_Launcher_QuitWithEntrypoint "engine\entrypoints\run_induction_mailer_dry_run.vbs", "scaffold induction mailer dry-run"
