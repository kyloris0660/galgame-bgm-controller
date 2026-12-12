@echo off
setlocal
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoLogo -NoProfile -File "%~dp0Update-Desktop-Shortcut.ps1"
set "result=%ERRORLEVEL%"
if not "%result%"=="0" echo Shortcut update failed. Check the message above.
pause
exit /b %result%
