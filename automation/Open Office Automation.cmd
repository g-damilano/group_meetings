@echo off
setlocal DisableDelayedExpansion
pushd "%~dp0" || exit /b 1
if not exist "%SystemRoot%\System32\cscript.exe" goto missing
set "ROUTE=interactive"
if /I "%~1"=="setup" set "ROUTE=setup"
"%SystemRoot%\System32\cscript.exe" //NoLogo .\Scaffold.vbs %ROUTE%
set "RESULT=%ERRORLEVEL%"
if "%RESULT%"=="0" goto done
echo Office Automation could not start. Windows Script Host with VBScript must already be available.
goto done
:missing
echo Windows Script Host was not found. Read START-HERE.md for the saved example.
set "RESULT=1"
:done
popd
if not "%RESULT%"=="0" if /I not "%~1"=="--check" pause
exit /b %RESULT%
