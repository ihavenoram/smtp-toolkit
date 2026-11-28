@echo off
REM ===========================================================================
REM  SMTP Toolkit - launcher
REM
REM  -STA is REQUIRED. WinForms will not run reliably in a multi-threaded
REM  apartment, and the failure is intermittent rather than obvious.
REM
REM  With no arguments the GUI is started detached, so the prompt you launched
REM  from (the Backstage CMD or PowerShell window) comes straight back and
REM  closing that window does not close the GUI.
REM    Launch-Smtp-Toolkit.cmd /wait    run in this console, to see a startup error
REM    Launch-Smtp-Toolkit.cmd <args>   passed to the script, run in this console
REM
REM  -WindowStyle Hidden is deliberately NOT used here: it hides the form as
REM  well as the console. The script hides its own console window in-process
REM  instead. Pass -NoHideConsole if you want to see the console for debugging.
REM
REM  -ExecutionPolicy Bypass is kept only for this launcher, so the tool still
REM  runs on an unknown machine and on a file carrying a mark-of-the-web.
REM  Full path to Windows PowerShell 5.1, so a powershell.exe in the current
REM  folder is never run.
REM ===========================================================================
setlocal
set "PS=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
set "SCRIPT=%~dp0Smtp-Toolkit.ps1"
if /i "%~1"=="/wait" goto :wait
if not "%~1"=="" goto :passthrough

if not exist "%SCRIPT%" goto :missing
start "SMTP Toolkit" "%PS%" -NoProfile -STA -ExecutionPolicy Bypass -File "%SCRIPT%"
exit /b 0

:wait
"%PS%" -NoProfile -STA -ExecutionPolicy Bypass -File "%SCRIPT%" -NoHideConsole
goto :check

:passthrough
"%PS%" -NoProfile -STA -ExecutionPolicy Bypass -File "%SCRIPT%" %*

:check
if errorlevel 1 (
  echo.
  echo The toolkit exited with an error. Re-run with the console visible to see it:
  echo   "%~f0" /wait
  echo.
  pause
  exit /b 1
)
exit /b 0

:missing
echo.
echo Smtp-Toolkit.ps1 is missing from "%~dp0".
echo Copy the whole smtp folder, not just this launcher.
pause
exit /b 1