' Windows Task Scheduler management. Never runs the scheduled action.
Function OS_Text(value)
  If IsNull(value) Or IsEmpty(value) Then
    OS_Text = ""
  Else
    OS_Text = CStr(value)
  End If
End Function

Function OS_ExeScriptPath(actionExe, actionArgs, workingDir)
  Dim fso, shell, exe, args, rx, name, cwd
  OS_ExeScriptPath = ""
  Set fso = CreateObject("Scripting.FileSystemObject")
  Set shell = CreateObject("WScript.Shell")
  exe = LCase(fso.GetFileName(Replace(OS_Text(actionExe), Chr(34), "")))
  If exe <> "cscript.exe" And exe <> "wscript.exe" Then Exit Function
  args = Trim(OS_Text(actionArgs))
  Set rx = New RegExp
  rx.IgnoreCase = True
  rx.Pattern = "^((//nologo|//b|//t:[0-9]+)[ \t]+)*"
  args = Trim(rx.Replace(args, ""))
  If Left(args, 1) = Chr(34) Then
    If Len(args) < 3 Or Right(args, 1) <> Chr(34) Then Exit Function
    args = Mid(args, 2, Len(args) - 2)
  ElseIf InStr(args, " ") > 0 Or InStr(args, vbTab) > 0 Then
    Exit Function
  End If
  If InStr(args, Chr(34)) > 0 Or InStr(args, "/") > 0 Then Exit Function
  args = shell.ExpandEnvironmentStrings(args)
  name = LCase(fso.GetFileName(args))
  If name <> "rungroupmeetings.vbs" And name <> "group_meetings_manager.vbs" Then Exit Function
  If Mid(args, 2, 2) <> ":\" And Left(args, 2) <> "\\" Then
    cwd = shell.ExpandEnvironmentStrings(OS_Text(workingDir))
    If Mid(cwd, 2, 2) <> ":\" And Left(cwd, 2) <> "\\" Then Exit Function
    args = fso.BuildPath(cwd, args)
  End If
  OS_ExeScriptPath = fso.GetAbsolutePathName(args)
End Function

Function OS_ScriptPath(action)
  OS_ScriptPath = ""
  If action.Type <> 0 Then Exit Function
  OS_ScriptPath = OS_ExeScriptPath(action.Path, action.Arguments, action.WorkingDirectory)
End Function

Function OS_Recognised(task)
  Dim a
  OS_Recognised = False
  If task.Definition.Actions.Count <> 1 Then Exit Function
  Set a = task.Definition.Actions.Item(1)
  OS_Recognised = (Len(OS_ScriptPath(a)) > 0)
End Function

Function OS_ChangeAllowed(task)
  Dim path
  OS_ChangeAllowed = False
  If Not OS_Recognised(task) Then Exit Function
  If task.State = 4 Or task.State = 2 Then Exit Function
  path = OS_ScriptPath(task.Definition.Actions.Item(1))
  OS_ChangeAllowed = InStr(1, path, "\automation\", vbTextCompare) = 0 And InStr(1, path, "\scaffold\", vbTextCompare) = 0
End Function

Sub OS_Collect(folder, found, missed)
  Dim tasks, children, task, child
  On Error Resume Next
  Set tasks = folder.GetTasks(1)
  If Err.Number <> 0 Then
    missed = missed + 1
    Err.Clear
  Else
    For Each task In tasks
      If OS_Recognised(task) Then found.Add task.Path, task
      If Err.Number <> 0 Then
        missed = missed + 1
        Err.Clear
      End If
    Next
  End If
  Set children = folder.GetFolders(0)
  If Err.Number <> 0 Then
    missed = missed + 1
    Err.Clear
  Else
    For Each child In children
      OS_Collect child, found, missed
      Err.Clear
    Next
  End If
  On Error GoTo 0
End Sub

Sub OS_Report(task)
  Dim a, fso, trigger, n, path, active
  Set fso = CreateObject("Scripting.FileSystemObject")
  WScript.Echo "Task: " & task.Path
  WScript.Echo "Enabled: " & task.Enabled & " | Next run: " & task.NextRunTime
  WScript.Echo "Last run: " & task.LastRunTime & " | Last task result: " & task.LastTaskResult
  WScript.Echo "Run account: " & task.Definition.Principal.UserId & " | Logon type: " & task.Definition.Principal.LogonType
  If OS_Recognised(task) Then
    Set a = task.Definition.Actions.Item(1)
    path = OS_ScriptPath(a)
    WScript.Echo "Group Meetings script: " & path
    WScript.Echo "Script exists: " & fso.FileExists(path)
    If InStr(1, path, "\automation\", vbTextCompare) > 0 Or InStr(1, path, "\scaffold\", vbTextCompare) > 0 Then
      WScript.Echo "Check the action: the maintained preview launchers do not send mail."
    End If
  Else
    WScript.Echo "Unrecognised action. Inspect it in Task Scheduler; changes are not offered here."
  End If
  active = 0
  n = 0
  For Each trigger In task.Definition.Triggers
    n = n + 1
    If trigger.Enabled Then active = active + 1
    WScript.Echo "Trigger " & n & ": enabled=" & trigger.Enabled & " | start=" & trigger.StartBoundary & " | type=" & trigger.Type & " | repeat=" & trigger.Repetition.Interval
    If trigger.Type = 3 Then WScript.Echo "  Weekly: interval " & trigger.WeeksInterval & ", days mask " & trigger.DaysOfWeek
  Next
  If active = 0 Then WScript.Echo "There are no enabled triggers."
  WScript.Echo "This checks the scheduled launch, not the rota, Outlook, or whether email was sent."
End Sub

Function OS_Asks(prompt)
  WScript.StdOut.Write prompt
  If WScript.StdIn.AtEndOfStream Then
    OS_Asks = ""
  Else
    OS_Asks = Trim(WScript.StdIn.ReadLine)
  End If
End Function

Sub OS_Read(taskService, mode)
  Dim tasks, missed, key, path, parent, name, folder, task, a, signature, answer, errText
  Set tasks = CreateObject("Scripting.Dictionary")
  missed = 0
  OS_Collect taskService.GetFolder("\"), tasks, missed
  WScript.Echo "Recognised Group Meetings schedules:"
  For Each key In tasks.Keys
    WScript.Echo "  " & key
  Next
  If tasks.Count = 0 Then WScript.Echo "  None visible with a recognised direct script action."
  If missed > 0 Then WScript.Echo "Some scheduler entries could not be read."
  If mode = "L" Then Exit Sub
  path = OS_Asks("Full task path shown in Windows Task Scheduler (Enter cancels): ")
  If Len(path) = 0 Then Exit Sub
  If Left(path, 1) <> "\" Or Right(path, 1) = "\" Then
    WScript.Echo "Use a full task path starting with \."
    Exit Sub
  End If
  parent = Left(path, InStrRev(path, "\"))
  If Len(parent) > 1 Then parent = Left(parent, Len(parent) - 1)
  name = Mid(path, InStrRev(path, "\") + 1)
  On Error Resume Next
  Set folder = Nothing
  Set task = Nothing
  Set folder = taskService.GetFolder(parent)
  If Not folder Is Nothing Then Set task = folder.GetTask(name)
  errText = Err.Description
  On Error GoTo 0
  If task Is Nothing Then
    If Len(errText) = 0 Then errText = "Task not found or not visible to this account."
    WScript.Echo "Task could not be read: " & errText
    Exit Sub
  End If
  OS_Report task
  If mode = "V" Then Exit Sub
  If Not OS_ChangeAllowed(task) Then
    WScript.Echo "This task is not eligible for changes here. No change was made."
    Exit Sub
  End If
  Set a = task.Definition.Actions.Item(1)
  signature = LCase(a.Path) & vbTab & a.Arguments & vbTab & a.WorkingDirectory
  If mode = "R" Then
    WScript.Echo "Removing this task stops future scheduled checks. Disable is reversible."
    answer = OS_Asks("Type REMOVE " & task.Path & " to confirm: ")
    If answer <> "REMOVE " & task.Path Then Exit Sub
  Else
    answer = OS_Asks("Type DISABLE " & task.Path & " to confirm: ")
    If answer <> "DISABLE " & task.Path Then Exit Sub
  End If
  On Error Resume Next
  Set task = Nothing
  Set task = folder.GetTask(name)
  errText = Err.Description
  On Error GoTo 0
  If task Is Nothing Then
    WScript.Echo "Could not verify the task again. No change was made."
    Exit Sub
  End If
  If Not OS_ChangeAllowed(task) Then Exit Sub
  Set a = task.Definition.Actions.Item(1)
  If (LCase(a.Path) & vbTab & a.Arguments & vbTab & a.WorkingDirectory) <> signature Then
    WScript.Echo "The task action changed. No change was made."
    Exit Sub
  End If
  On Error Resume Next
  If mode = "R" Then
    folder.DeleteTask name, 0
  Else
    task.Enabled = False
  End If
  errText = Err.Description
  On Error GoTo 0
  If Len(errText) > 0 Then
    WScript.Echo "Task Scheduler did not confirm the change: " & errText
  ElseIf mode = "R" Then
    WScript.Echo "Task Scheduler removed the task. No mail or local files were changed."
  Else
    WScript.Echo "Task Scheduler disabled the task. No mail or local files were changed."
  End If
End Sub

Sub OS_ScheduleMenu()
  Dim service, scope, errText, answer
  On Error Resume Next
  Set service = CreateObject("Schedule.Service")
  If Err.Number = 0 Then service.Connect
  If Err.Number = 0 Then Set scope = service.GetFolder("\")
  errText = Err.Description
  On Error GoTo 0
  If Len(errText) > 0 Then
    WScript.Echo "Windows Task Scheduler is not accessible: " & errText
    Exit Sub
  End If
  WScript.Echo "Manage an existing Windows Group Meetings schedule. No job is started here."
  Do
    answer = UCase(OS_Asks("[L] List  [V] Validate  [D] Disable  [R] Remove  [Enter] Back: "))
    Select Case answer
      Case "L", "V", "D", "R": OS_Read service, answer
      Case "", "Q": Exit Do
      Case Else: WScript.Echo "Choose L, V, D or R."
    End Select
  Loop
End Sub