@echo off
setlocal DisableDelayedExpansion
pushd "%~dp0" || exit /b 1
set "RESULT=1"
if not exist "%SystemRoot%\System32\cscript.exe" goto missing
"%SystemRoot%\System32\cscript.exe" //NoLogo .\Scaffold.vbs help
set "RESULT=%ERRORLEVEL%"
if not "%RESULT%"=="0" echo If Windows Script Host or VBScript is disabled, use the offline example in START-HERE.md.
goto prompt
:missing
echo Windows Script Host was not found. Read START-HERE.md for the offline example.
:prompt
if /I not "%~1"=="--check" "%ComSpec%" /d /k
popd
exit /b %RESULT%
