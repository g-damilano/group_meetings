
Dim fs, shell, root, host, router
Set fs = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")
root = fs.GetParentFolderName(WScript.ScriptFullName)
shell.CurrentDirectory = root
host = fs.BuildPath(fs.GetParentFolderName(WScript.FullName), "cscript.exe")
router = fs.BuildPath(root, "Scaffold.vbs")

Function Q(value)
  Q = Chr(34) & CStr(value) & Chr(34)
End Function

Sub RunRoute(args)
  Dim job, launchError
  On Error Resume Next
  Set job = shell.Exec(Q(host) & " //NoLogo " & Q(router) & " " & args)
  launchError = Err.Description
  On Error GoTo 0
  If Len(launchError) > 0 Then
    WScript.Echo "Unable to run the preview: " & launchError
    Exit Sub
  End If
  job.StdIn.Close
  Do Until job.StdOut.AtEndOfStream
    WScript.Echo job.StdOut.ReadLine
  Loop
  Do Until job.StdErr.AtEndOfStream
    WScript.Echo job.StdErr.ReadLine
  Loop
  Do While job.Status = 0
    WScript.Sleep 25
  Loop
  If job.ExitCode <> 0 Then WScript.Echo "Needs attention. See the reason above (exit " & job.ExitCode & ")."
End Sub

Sub EnsureFolder(path)
  If Not fs.FolderExists(path) Then fs.CreateFolder path
End Sub

Sub CopyMissing(source, destination)
  If Not fs.FileExists(destination) Then fs.CopyFile source, destination, False
End Sub

Sub InitInputs()
  On Error Resume Next
  EnsureFolder "my-inputs"
  CopyMissing "examples\workbooks\group_meetings_rota_example.csv", "my-inputs\rota.csv"
  CopyMissing "examples\workbooks\group_meetings_recipients_example.csv", "my-inputs\recipients.csv"
  EnsureFolder "my-inputs\induction"
  EnsureFolder "my-inputs\induction\workbooks"
  CopyMissing "examples\workbooks\induction_recipients_example.csv", "my-inputs\induction\workbooks\recipients.csv"
  CopyMissing "examples\workbooks\induction_template_manifest_example.csv", "my-inputs\induction\workbooks\templates.csv"
  If Not fs.FolderExists("my-inputs\induction\templates") Then
    fs.CopyFolder "examples\templates", "my-inputs\induction\templates", False
  End If
  If Err.Number <> 0 Then
    WScript.Echo "Setup incomplete: " & Err.Description
    WScript.Echo "Extract the ZIP into a writable folder, then retry."
  Else
    WScript.Echo "Inputs ready in: " & fs.BuildPath(root, "my-inputs")
    WScript.Echo "Meetings: rota.csv and recipients.csv."
    WScript.Echo "Induction: induction\workbooks\recipients.csv and templates.csv."
    WScript.Echo "Existing files were not overwritten. Edit the copies and keep the headers."
  End If
  On Error GoTo 0
End Sub

Function Ask(prompt)
  WScript.StdOut.Write prompt
  If WScript.StdIn.AtEndOfStream Then
    Ask = "Q"
  Else
    Ask = Trim(WScript.StdIn.ReadLine)
  End If
End Function

Function IsIsoDate(value)
  Dim rx
  Set rx = New RegExp
  rx.Pattern = "^[0-9]{4}-[0-9]{2}-[0-9]{2}$"
  IsIsoDate = rx.Test(value)
End Function

Sub PreviewOwnMeeting()
  If Not fs.FileExists("my-inputs\rota.csv") Or Not fs.FileExists("my-inputs\recipients.csv") Then
    InitInputs
    WScript.Echo "Edit the new inputs before choosing this option again."
    Exit Sub
  End If
  Dim dateText, args
  dateText = Ask("Meeting date (YYYY-MM-DD; Enter for first row, Q to go back): ")
  If UCase(dateText) = "Q" Then Exit Sub
  If Len(dateText) > 0 And Not IsIsoDate(dateText) Then
    WScript.Echo "Enter a date in YYYY-MM-DD format."
    Exit Sub
  End If
  args = "group-meetings --dry-run --preview --input my-inputs\rota.csv --directory my-inputs\recipients.csv"
  If Len(dateText) > 0 Then args = args & " --date " & dateText
  RunRoute args
End Sub

Sub PreviewOwnInduction()
  If Not fs.FileExists("my-inputs\induction\workbooks\recipients.csv") Or Not fs.FileExists("my-inputs\induction\workbooks\templates.csv") Then
    InitInputs
    WScript.Echo "Edit the new inputs before choosing this option again."
    Exit Sub
  End If
  RunRoute "induction --dry-run --recipients my-inputs\induction\workbooks\recipients.csv --templates my-inputs\induction\workbooks\templates.csv"
End Sub

Sub SC_MenuMain()
Dim answer
WScript.Echo "Office Automation | interactive preview"
WScript.Echo "Offline only. No emails are sent and Outlook is not opened."
Do
  WScript.Echo ""
  WScript.Echo "1  Preview sample Group Meetings rota"
  WScript.Echo "2  Preview sample Induction Mailer"
  WScript.Echo "3  Set up my editable input files"
  WScript.Echo "4  Preview my rota"
  WScript.Echo "5  Preview my induction inputs"
  WScript.Echo "U  Guided local setup"
  WScript.Echo "S  Manage existing Windows schedules"
  WScript.Echo "H  Show all supported commands"
  WScript.Echo "Q  Quit"
  answer = UCase(Ask("Choose an option: "))
  Select Case answer
    Case "1": RunRoute "group-meetings --dry-run --preview --input examples\workbooks\group_meetings_rota_example.csv --directory examples\workbooks\group_meetings_recipients_example.csv"
    Case "2": RunRoute "induction --dry-run --recipients examples\workbooks\induction_recipients_example.csv --templates examples\workbooks\induction_template_manifest_example.csv"
    Case "3": InitInputs
    Case "4": PreviewOwnMeeting
    Case "5": PreviewOwnInduction
    Case "U": SC_RouterRunSetup
    Case "S": SC_RouterRunSchedules
    Case "H": RunRoute "help"
    Case "Q": Exit Do
    Case Else: WScript.Echo "Choose 1 to 5, U, S, H, or Q."
  End Select
Loop
WScript.Echo "Session closed. No mail was sent."
End Sub
