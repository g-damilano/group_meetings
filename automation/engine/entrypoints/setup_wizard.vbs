' Guided deployment. The operator sees the plan before any write.
Function SU_Input(prompt)
  WScript.StdOut.Write prompt
  If WScript.StdIn.AtEndOfStream Then
    SU_Input = ""
  Else
    SU_Input = Trim(WScript.StdIn.ReadLine)
  End If
End Function

Function SU_Path(raw)
  Dim path, rx
  SU_Path = ""
  path = Trim(raw)
  If Left(path, 1) = Chr(34) And Right(path, 1) = Chr(34) And Len(path) > 2 Then path = Mid(path, 2, Len(path) - 2)
  path = SC_ROUTER_SHELL.ExpandEnvironmentStrings(path)
  Set rx = New RegExp
  rx.Pattern = "^[A-Za-z]:\\[^""<>*?|:]*$"
  If Not rx.Test(path) Then Exit Function
  If InStr(path, vbTab) > 0 Then Exit Function
  On Error Resume Next
  SU_Path = SC_ROUTER_FSO.GetAbsolutePathName(path)
  On Error GoTo 0
End Function

Function SU_IsLocal(path)
  Dim drive
  SU_IsLocal = False
  If Len(path) = 0 Then Exit Function
  On Error Resume Next
  Set drive = SC_ROUTER_FSO.GetDrive(SC_ROUTER_FSO.GetDriveName(path))
  If Err.Number = 0 Then SU_IsLocal = drive.DriveType = 2
  On Error GoTo 0
End Function

Function SU_IsNested(path, root)
  If Right(root, 1) <> "\" Then root = root & "\"
  SU_IsNested = (LCase(Left(path & "\", Len(root))) = LCase(root))
End Function

Sub SU_CopyTree(source, dest)
  Dim file, folder, item, kind
  Set folder = SC_ROUTER_FSO.GetFolder(source)
  If (folder.Attributes And 1024) <> 0 Then Err.Raise 5, "setup", "A package directory is a link; copy the extracted release instead."
  SC_ROUTER_FSO.CreateFolder dest
  For Each file In folder.Files
    kind = LCase(SC_ROUTER_FSO.GetExtensionName(file.Name))
    Select Case kind
      Case "vbs", "cmd", "md", "txt", "csv", "json", "xml", "html", "htm", "png", "py"
        If (file.Attributes And 1024) <> 0 Then Err.Raise 5, "setup", "A package file is a link; copy the extracted release instead."
        SC_ROUTER_FSO.CopyFile file.Path, SC_ROUTER_FSO.BuildPath(dest, file.Name), False
    End Select
  Next
  For Each item In folder.SubFolders
    If LCase(item.Name) <> "__pycache__" And LCase(item.Name) <> "my-inputs" And LCase(item.Name) <> "legacy" Then
      SU_CopyTree item.Path, SC_ROUTER_FSO.BuildPath(dest, item.Name)
    End If
  Next
End Sub

Sub SU_WritePreview(source, dest, receipt)
  Dim p, scriptHost, child, outCode, line, checks
  For Each p In Array(".gitignore", "LICENSE", "README.md", "START-HERE.md", "Scaffold.vbs", "Open Office Automation.cmd", "Open Commands.cmd", "RunGroupMeetings.vbs", "RunInductionMailer.vbs", "OutlookWatchdog.vbs", "ValidateWorkflow.vbs", "Preview My Rota.cmd", "Start Group Meetings.cmd")
    SC_ROUTER_FSO.CopyFile SC_ROUTER_FSO.BuildPath(source, p), SC_ROUTER_FSO.BuildPath(dest, p), False
  Next
  For Each p In Array("engine", "workflows", "examples", "contracts", "fixtures", "migration", "tests", "python", "docs")
    SU_CopyTree SC_ROUTER_FSO.BuildPath(source, p), SC_ROUTER_FSO.BuildPath(dest, p)
  Next
  scriptHost = SC_ROUTER_FSO.BuildPath(SC_ROUTER_FSO.GetParentFolderName(WScript.FullName), "cscript.exe")
  Set child = SC_ROUTER_SHELL.Exec(SC_RouterQuoteArg(scriptHost) & " //NoLogo " & SC_RouterQuoteArg(SC_ROUTER_FSO.BuildPath(dest, "Scaffold.vbs")) & " interactive")
  child.StdIn.WriteLine "3"
  child.StdIn.WriteLine "4"
  child.StdIn.WriteLine ""
  child.StdIn.WriteLine "5"
  child.StdIn.WriteLine "Q"
  child.StdIn.Close
  checks = 0
  Do Until child.StdOut.AtEndOfStream
    line = child.StdOut.ReadLine
    receipt.WriteLine line
    If InStr(line, "dry_run=true") > 0 Then checks = checks + 1
    If InStr(line, "FAILED_SAFE") > 0 Or InStr(line, "Setup incomplete") > 0 Then checks = checks - 10
  Loop
  Do Until child.StdErr.AtEndOfStream
    receipt.WriteLine child.StdErr.ReadLine
  Loop
  Do While child.Status = 0
    WScript.Sleep 25
  Loop
  outCode = child.ExitCode
  receipt.WriteLine "Input setup and offline checks exit code: " & outCode
  receipt.WriteLine "Verified offline test routes: " & checks
  If outCode <> 0 Or checks <> 2 Then Err.Raise 5, "setup", "Starter input or preview verification failed. See SETUP-RECEIPT.txt."
End Sub

' Keep partial attempts separate until the package passes both previews.
Sub SU_StagePreview(source, stageFolder, dest)
  Dim stage, receipt, logPath, n, why
  stage = stageFolder.Path
  logPath = SC_ROUTER_FSO.BuildPath(stage, "SETUP-RECEIPT.txt")
  Set receipt = SC_ROUTER_FSO.CreateTextFile(logPath, False, True)
  receipt.WriteLine "Office Automation guided setup | " & Now
  receipt.WriteLine "Mode: offline preview"
  receipt.WriteLine "Install target: " & dest
  receipt.WriteLine "No Outlook login, scheduled job, or send was requested."
  On Error Resume Next
  SU_WritePreview source, stage, receipt
  n = Err.Number
  why = Err.Description
  On Error GoTo 0
  If n <> 0 Then
    receipt.WriteLine "Failed: " & why
    receipt.Close
    Err.Raise n, "setup", why
  End If
  receipt.WriteLine "Both offline previews passed. Open the launcher from the install target after setup succeeds."
  receipt.Close
  If SC_ROUTER_FSO.FolderExists(dest) Or SC_ROUTER_FSO.FileExists(dest) Then
    Err.Raise 58, "setup", "The final destination now exists; nothing there was changed."
  End If
  ' Rename within the chosen parent. Unlike copying into an existing folder, this
  ' fails on a same-name collision and cannot combine two installations.
  stageFolder.Name = SC_ROUTER_FSO.GetFileName(dest)
End Sub

Sub SU_Preview()
  Dim source, parent, dest, response, errText, number, stage, stageFolder
  source = SC_RouterRoot()
  parent = SU_Path(SU_Input("Existing local parent folder for Office Automation (Enter cancels): "))
  If Len(parent) = 0 Then
    WScript.Echo "No valid folder selected. Nothing changed."
    Exit Sub
  End If
  If Not SU_IsLocal(parent) Or Not SC_ROUTER_FSO.FolderExists(parent) Then
    WScript.Echo "Select an existing folder on a local Windows disk. Nothing changed."
    Exit Sub
  End If
  dest = SC_ROUTER_FSO.BuildPath(parent, "Office Automation")
  If SU_IsNested(dest, source) Or SC_ROUTER_FSO.FolderExists(dest) Or SC_ROUTER_FSO.FileExists(dest) Then
    WScript.Echo "That destination is in the source or already exists. No files overwritten."
    Exit Sub
  End If
  WScript.Echo "Install the preview launcher, both planners, help, examples and editable fictional inputs in:"
  WScript.Echo "  " & dest
  WScript.Echo "No existing files, accounts, scheduled jobs, Outlook, or mail will be changed."
  response = SU_Input("Type INSTALL to confirm, or press Enter to cancel: ")
  If response <> "INSTALL" Then
    WScript.Echo "Cancelled. Nothing changed."
    Exit Sub
  End If
  stage = SC_ROUTER_FSO.BuildPath(parent, ".Office-Automation-setup-" & SC_ROUTER_FSO.GetTempName)
  On Error Resume Next
  Set stageFolder = SC_ROUTER_FSO.CreateFolder(stage)
  If Err.Number = 0 Then SU_StagePreview source, stageFolder, dest
  number = Err.Number
  errText = Err.Description
  On Error GoTo 0
  If number <> 0 Then
    WScript.Echo "Setup did not finish: " & errText
    WScript.Echo "No existing files were replaced. If the target is still free, retry in the same parent after fixing the error."
    If IsObject(stageFolder) Then WScript.Echo "Attempt details: " & SC_ROUTER_FSO.BuildPath(stage, "SETUP-RECEIPT.txt")
  Else
    WScript.Echo "Installed: " & dest
    WScript.Echo "Editable starter files: " & SC_ROUTER_FSO.BuildPath(dest, "my-inputs")
    WScript.Echo "Setup receipt: " & SC_ROUTER_FSO.BuildPath(dest, "SETUP-RECEIPT.txt")
    WScript.Echo "Next: open Open Office Automation.cmd in the new folder. No mail sent."
  End If
End Sub

Function SU_ISO(ts)
  SU_ISO = Year(ts) & "-" & Right("0" & Month(ts), 2) & "-" & Right("0" & Day(ts), 2) & _
    "T" & Right("0" & Hour(ts), 2) & ":" & Right("0" & Minute(ts), 2) & ":00"
End Function

Function SU_CurrentUser()
  Dim net
  Set net = CreateObject("WScript.Network")
  SU_CurrentUser = net.UserDomain & "\" & net.UserName
End Function

Function SU_BuildTask(service, launcher, account, firstRun, repeatHourly)
  Dim d, action, trigger
  Set d = service.NewTask(0)
  d.RegistrationInfo.Description = "Group Meetings recurring check using a configured local sender. Created disabled by Office Automation guided setup."
  d.Principal.UserId = account
  d.Principal.LogonType = 3
  d.Principal.RunLevel = 0
  d.Settings.Enabled = False
  d.Settings.MultipleInstances = 2
  d.Settings.StartWhenAvailable = False
  d.Settings.ExecutionTimeLimit = "PT30M"
  d.Settings.DisallowStartIfOnBatteries = False
  d.Settings.StopIfGoingOnBatteries = False
  Set trigger = d.Triggers.Create(3)
  trigger.StartBoundary = SU_ISO(firstRun)
  trigger.DaysOfWeek = 62
  trigger.WeeksInterval = 1
  trigger.Enabled = True
  If repeatHourly Then
    trigger.Repetition.Interval = "PT1H"
    trigger.Repetition.Duration = "PT8H"
    trigger.Repetition.StopAtDurationEnd = False
  End If
  Set action = d.Actions.Create(0)
  action.Path = SC_ROUTER_FSO.BuildPath(SC_ROUTER_FSO.GetParentFolderName(WScript.FullName), "cscript.exe")
  action.Arguments = "//NoLogo " & SC_RouterQuoteArg(launcher)
  action.WorkingDirectory = SC_ROUTER_FSO.GetParentFolderName(launcher)
  Set SU_BuildTask = d
End Function

Sub SU_Live()
  Dim path, launcher, service, folder, name, account, raw, rx, frequency, repeatHourly, startDate, definition, checked, actual, errText, code, outlookClass, actualAction, actualTrigger
  WScript.Echo "This creates a DISABLED Windows task for an already configured live mailer."
  WScript.Echo "It does not install Outlook, log in, migrate workbooks, enable a task, or send mail."
  path = SU_Path(SU_Input("Existing authorised live mailer folder (Enter cancels): "))
  If Len(path) = 0 Or Not SU_IsLocal(path) Then
    WScript.Echo "No valid local live directory selected. Nothing changed."
    Exit Sub
  End If
  launcher = SC_ROUTER_FSO.BuildPath(path, "RunGroupMeetings.vbs")
  If Not SC_ROUTER_FSO.FileExists(launcher) Or Not SC_ROUTER_FSO.FileExists(SC_ROUTER_FSO.BuildPath(path, "group_meetings_manager.vbs")) Then
    WScript.Echo "The live launcher and its adjacent manager are required. Nothing changed."
    Exit Sub
  End If
  On Error Resume Next
  outlookClass = SC_ROUTER_SHELL.RegRead("HKCR\Outlook.Application\CLSID\")
  On Error GoTo 0
  If Len(outlookClass) = 0 Then
    WScript.Echo "Classic Outlook automation is not registered for this account. No schedule created."
    Exit Sub
  End If
  WScript.Echo "Classic Outlook automation is present. Mail profile and rota access are not tested."
  raw = SU_Input("Local weekday start time in HH:MM (Enter cancels): ")
  Set rx = New RegExp
  rx.Pattern = "^([01][0-9]|2[0-3]):[0-5][0-9]$"
  If Not rx.Test(raw) Then
    WScript.Echo "No valid time selected. Nothing changed."
    Exit Sub
  End If
  startDate = Date + 1 + TimeSerial(CInt(Left(raw, 2)), CInt(Right(raw, 2)), 0)
  frequency = SU_Input("1 = one check per weekday; 2 = repeat hourly for 8 hours (Enter cancels): ")
  If frequency <> "1" And frequency <> "2" Then
    WScript.Echo "No valid cadence selected. Nothing changed."
    Exit Sub
  End If
  repeatHourly = (frequency = "2")
  name = "Office Automation - Group Meetings"
  account = SU_CurrentUser()
  WScript.Echo "Task: \" & name
  WScript.Echo "Account: " & account & " (only while this user is signed in)"
  WScript.Echo "Trigger: weekdays at " & raw & " local time, starting no earlier than " & SU_ISO(startDate)
  If repeatHourly Then WScript.Echo "Repeat: every hour during an eight-hour weekday window."
  WScript.Echo "Action: Windows Script Host, //NoLogo " & SC_RouterQuoteArg(launcher)
  WScript.Echo "Working folder: " & path
  WScript.Echo "Do not start a second instance. Do not catch up a missed launch. Maximum run: 30 minutes."
  WScript.Echo "State: disabled. No existing task is overwritten. Verify Outlook/rota and check for duplicates before enabling."
  If SU_Input("Type CREATE DISABLED to register, or press Enter to cancel: ") <> "CREATE DISABLED" Then
    WScript.Echo "Cancelled. No schedule changed."
    Exit Sub
  End If
  On Error Resume Next
  Set service = CreateObject("Schedule.Service")
  If Err.Number = 0 Then service.Connect
  If Err.Number = 0 Then Set folder = service.GetFolder("\")
  If Err.Number = 0 Then Set definition = SU_BuildTask(service, launcher, account, startDate, repeatHourly)
  Set actual = Nothing
  ' Validate the definition through the native service before registering.
  If Err.Number = 0 Then Set checked = folder.RegisterTaskDefinition(name, definition, 1, account, Empty, 3)
  ' TASK_CREATE, not CREATE_OR_UPDATE. A conflicting name fails without changing the old task.
  If Err.Number = 0 Then Set checked = folder.RegisterTaskDefinition(name, definition, 2, account, Empty, 3)
  If Err.Number = 0 Then Set actual = folder.GetTask(name)
  code = Err.Number
  errText = Err.Description
  On Error GoTo 0
  If code <> 0 Or actual Is Nothing Then
    WScript.Echo "Could not verify registration: " & errText
    WScript.Echo "Check Task Scheduler for the exact name before retrying. Nothing was started."
    Exit Sub
  End If
  If actual.Enabled Or actual.Definition.Actions.Count <> 1 Or actual.Definition.Triggers.Count <> 1 Then
    WScript.Echo "Unexpected task readback. Inspect in Task Scheduler before proceeding."
    Exit Sub
  End If
  Set actualAction = actual.Definition.Actions.Item(1)
  Set actualTrigger = actual.Definition.Triggers.Item(1)
  If actualAction.Arguments <> "//NoLogo " & SC_RouterQuoteArg(launcher) Or _
     LCase(actualAction.WorkingDirectory) <> LCase(path) Or _
     actualTrigger.DaysOfWeek <> 62 Or _
     Left(actualTrigger.StartBoundary, 19) <> SU_ISO(startDate) Or _
     actual.Definition.Settings.MultipleInstances <> 2 Then
    WScript.Echo "Task settings did not match the plan. Inspect the disabled task before enabling it."
    Exit Sub
  End If
  If repeatHourly Then
    If actualTrigger.Repetition.Interval <> "PT1H" Or actualTrigger.Repetition.Duration <> "PT8H" Then
      WScript.Echo "Task repetition did not match the plan. Inspect the disabled task before enabling it."
      Exit Sub
    End If
  End If
  WScript.Echo "Verified: task exists and is disabled. " & actual.Path
  WScript.Echo "Nothing was launched. Account, rota, and first delivery still require verification."
End Sub

Sub SU_Setup()
  Dim choice
  WScript.Echo ""
  WScript.Echo "Guided setup | Windows"
  WScript.Echo "1  Install the offline preview and editable starter inputs"
  WScript.Echo "2  Register a disabled task for an existing configured live mailer"
  WScript.Echo "Enter  Go back without changes"
  choice = SU_Input("Choose: ")
  Select Case choice
    Case "1": SU_Preview
    Case "2": SU_Live
    Case "": WScript.Echo "Setup closed. Nothing changed."
    Case Else: WScript.Echo "Unknown option. Nothing changed."
  End Select
End Sub