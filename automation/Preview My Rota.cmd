@echo off
setlocal DisableDelayedExpansion
pushd "%~dp0" || exit /b 1
set "QUIET="
if /I "%~1"=="--check" set "QUIET=1"
set "RESULT=0"
if not exist "%SystemRoot%\System32\cscript.exe" goto nohost
if not exist "my-inputs\" mkdir "my-inputs" || goto setupfail
if not exist "my-inputs\rota.csv" goto initialise
if not exist "my-inputs\recipients.csv" goto initialise
echo Previewing the first meeting in my-inputs\rota.csv. Nothing is sent.
"%SystemRoot%\System32\cscript.exe" //NoLogo Scaffold.vbs group-meetings --dry-run --preview --input my-inputs\rota.csv --directory my-inputs\recipients.csv
set "RESULT=%ERRORLEVEL%"
if not "%RESULT%"=="0" echo The preview needs attention. Read the reason above and check the examples in START-HERE.md.
goto done
:initialise
if not exist "my-inputs\rota.csv" copy /-Y "examples\workbooks\group_meetings_rota_example.csv" "my-inputs\rota.csv" >nul || goto setupfail
if not exist "my-inputs\recipients.csv" copy /-Y "examples\workbooks\group_meetings_recipients_example.csv" "my-inputs\recipients.csv" >nul || goto setupfail
echo Ready. Edit my-inputs\rota.csv and my-inputs\recipients.csv, keeping both header rows.
echo Open this launcher again to preview the first meeting. Existing files were not overwritten.
goto done
:nohost
echo Windows Script Host was not found. Read START-HERE.md or open the saved sample preview. No system settings were changed.
set "RESULT=1"
goto done
:setupfail
echo Could not initialise my-inputs. Extract the ZIP to a folder you can edit before running this launcher.
set "RESULT=1"
:done
popd
if not defined QUIET pause
exit /b %RESULT%
