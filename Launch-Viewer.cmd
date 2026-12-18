@echo off
setlocal
REM Launches the ANSI X12 837P / 835 Viewer in STA mode without keeping a console window open.
REM You can also drag and drop 837P files directly onto this .cmd file.
start "" powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -WindowStyle Hidden -File "%~dp0src\Start-Viewer.ps1" %*
endlocal
