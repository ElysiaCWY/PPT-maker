@echo off
cd /d "%~dp0"

set "APP=dist\PPTDesktopAssistant\PPTDesktopAssistant.exe"
if not exist "%APP%" (
  echo Desktop EXE not found. Please run build_desktop_exe.cmd first.
  pause
  exit /b 1
)

start "" "%APP%"
exit /b 0
