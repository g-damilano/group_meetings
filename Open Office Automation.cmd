@echo off
setlocal DisableDelayedExpansion
pushd "%~dp0" || exit /b 1
if not exist "%SystemRoot%\System32\cscript.exe" goto missing
"%SystemRoot%\System32\cscript.exe" //NoLogo .\scaffold\Scaffold.vbs interactive
set "RESULT=%ERRORLEVEL%"
if "%RESULT%"=="0" goto done
echo Windows Script Host with VBScript is required. See README.md for the example.
goto done
:missing
echo Windows Script Host was not found. See README.md for the worked example.
set "RESULT=1"
:done
popd
if not "%RESULT%"=="0" if /I not "%~1"=="--check" pause
exit /b %RESULT%
