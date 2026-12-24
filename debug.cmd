@echo off
setlocal
set "LAN_PRINT_DEBUG=1"
cd /d "%~dp0runtime"
"%~dp0runtime\print_server2.6.exe" %*
if errorlevel 1 pause
endlocal
