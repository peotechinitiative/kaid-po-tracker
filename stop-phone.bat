@echo off
rem Stop the app and the tunnel if the start window was closed by mistake.
setlocal
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0deploy\stop-phone.ps1"
pause
endlocal
