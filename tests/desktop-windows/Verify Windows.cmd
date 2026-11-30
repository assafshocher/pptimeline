@echo off
setlocal
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoLogo -NoProfile -STA -File "%~dp0verify.ps1"
set "result=%errorlevel%"
pause
exit /b %result%
