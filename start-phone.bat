@echo off
rem One click: start the app and a phone-accessible Cloudflare tunnel.
rem Extra options go straight to the PowerShell script, e.g.  start-phone.bat -DebugMode
setlocal
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0deploy\start-phone.ps1" %*
if errorlevel 1 pause
endlocal
