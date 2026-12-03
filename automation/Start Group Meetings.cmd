@echo off
setlocal DisableDelayedExpansion
pushd "%~dp0" || exit /b 1
set "QUIET="
if /I "%~1"=="--check" set "QUIET=1"
if not exist "%SystemRoot%\System32\cscript.exe" goto nohost
echo Group Meetings: preview only. This cannot send email.
"%SystemRoot%\System32\cscript.exe" //NoLogo Scaffold.vbs group-meetings --dry-run --preview --input examples\workbooks\group_meetings_rota_example.csv --directory examples\workbooks\group_meetings_recipients_example.csv
set "RESULT=%ERRORLEVEL%"
if not "%RESULT%"=="0" echo The preview could not complete. Read the reason above. Windows Script Host with VBScript is required; contact your administrator if it is disabled.
goto done
:nohost
echo Windows Script Host was not found. Read START-HERE.md or open the saved sample preview. No system settings were changed.
set "RESULT=1"
:done
popd
if not defined QUIET pause
exit /b %RESULT%
