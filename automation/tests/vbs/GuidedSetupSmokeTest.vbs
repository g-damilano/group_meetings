Option Explicit
Dim SC_ROUTER_FSO, SC_ROUTER_SHELL, root, input, service, def, account, expected, trigger, action
Set SC_ROUTER_FSO = CreateObject("Scripting.FileSystemObject")
Set SC_ROUTER_SHELL = CreateObject("WScript.Shell")
root = SC_ROUTER_FSO.GetParentFolderName(SC_ROUTER_FSO.GetParentFolderName(SC_ROUTER_FSO.GetParentFolderName(WScript.ScriptFullName)))
Set input = SC_ROUTER_FSO.OpenTextFile(SC_ROUTER_FSO.BuildPath(root, "engine\entrypoints\setup_wizard.vbs"))
ExecuteGlobal input.ReadAll
input.Close

Function SC_RouterRoot()
  SC_RouterRoot = root
End Function
Function SC_RouterQuoteArg(value)
  SC_RouterQuoteArg = Chr(34) & value & Chr(34)
End Function
Sub Need(value, subject)
  If Not value Then
    WScript.Echo "FAIL: " & subject
    WScript.Quit 1
  End If
  WScript.Echo "OK: " & subject
End Sub

Need SU_Path("\\server\share") = "", "a remote path is not admitted"
Need SU_Path("relative\folder") = "", "a relative destination is not admitted"
Need SU_IsNested("C:\Office\child", "C:\Office"), "a nested source target is recognised"
Need Not SU_IsNested("C:\Office2", "C:\Office"), "a sibling with the same prefix is not mistaken for a child"
Need SU_ISO(DateSerial(2026, 12, 7) + TimeSerial(8, 5, 0)) = "2026-12-07T08:05:00", "trigger uses local ISO date and time"

On Error Resume Next
Set service = CreateObject("Schedule.Service")
If Err.Number = 0 Then service.Connect
If Err.Number <> 0 Then
  WScript.Echo "SKIP: native schedule definition check; the Windows Task Scheduler service is not readable here."
  WScript.Quit 0
End If
On Error GoTo 0
account = SU_CurrentUser()
expected = SC_ROUTER_FSO.BuildPath(root, "RunGroupMeetings.vbs")
Set def = SU_BuildTask(service, expected, account, DateSerial(2026, 12, 7) + TimeSerial(8, 5, 0), True)
Set trigger = def.Triggers.Item(1)
Set action = def.Actions.Item(1)
Need Not def.Settings.Enabled, "task definition starts disabled"
Need def.Settings.MultipleInstances = 2, "overlapping runs are not queued"
Need def.Principal.LogonType = 3, "task uses the interactive logon type"
Need trigger.DaysOfWeek = 62, "trigger covers weekdays"
Need trigger.Repetition.Interval = "PT1H" And trigger.Repetition.Duration = "PT8H", "hourly option applies the visible repetition"
Need action.WorkingDirectory = root, "working directory binds to the explicit launcher"
Need action.Arguments = "//NoLogo " & SC_RouterQuoteArg(expected), "action quotes its launcher path"
WScript.Echo "Verified native task definition only. No task was registered or started."