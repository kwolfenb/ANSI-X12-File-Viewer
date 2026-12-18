@echo off
setlocal
REM Unblocks scripts and creates a movable Desktop shortcut ("ANSI X12 Viewer")
REM pointing to this folder. No administrator rights required.
start "" powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -WindowStyle Hidden -File "%~dp0src\Install-Shortcut.ps1" %*
endlocal
