Option Explicit
Dim fso, root, src
Set fso = CreateObject("Scripting.FileSystemObject")
root = fso.GetParentFolderName(fso.GetParentFolderName(fso.GetParentFolderName(WScript.ScriptFullName)))
Set src = fso.OpenTextFile(fso.BuildPath(root, "engine\entrypoints\schedule_menu.vbs"))
ExecuteGlobal src.ReadAll
src.Close

Sub Need(condition, label)
  If Not condition Then
    WScript.Echo "FAIL: " & label
    WScript.Quit 1
  End If
  WScript.Echo "OK: " & label
End Sub

Need OS_ExeScriptPath("cscript.exe", "//NoLogo ""C:\Office Automation\RunGroupMeetings.vbs""", "") = "C:\Office Automation\RunGroupMeetings.vbs", "quoted action resolves"
Need OS_ExeScriptPath("cscript.exe", "group_meetings_manager.vbs", "") = "", "relative script without working directory is blocked"
Need OS_ExeScriptPath("wscript.exe", "group_meetings_manager.vbs", "C:\Office Automation") = "C:\Office Automation\group_meetings_manager.vbs", "relative action resolves against the working directory"
Need OS_ExeScriptPath("cmd.exe", "group_meetings_manager.vbs", "C:\Office Automation") = "", "arbitrary shell actions are not inferred"
Need OS_ExeScriptPath("cscript.exe", """C:\Office Automation\RunGroupMeetings.vbs"" extra", "") = "", "an action with extra arguments cannot be modified"