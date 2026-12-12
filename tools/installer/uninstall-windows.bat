@echo off
rem WPS Table Assistant (wpstableassistant) uninstaller for WPS on Windows
rem Runs install-windows.ps1 as a command instead of a script file, so it also works when
rem script execution is disabled by policy or the file is marked as downloaded from the internet.
set "STA_HERE=%~dp0"
set "STA_SCRIPT=%~dp0install-windows.ps1"
if not exist "%STA_SCRIPT%" (
  echo install-windows.ps1 not found. Please extract the whole zip file first.
  goto end
)
powershell -NoProfile -ExecutionPolicy Bypass -Command "& ([scriptblock]::Create([IO.File]::ReadAllText($env:STA_SCRIPT, [Text.Encoding]::UTF8))) -Uninstall"
if errorlevel 1 (echo. & echo Failed. See the messages above.)
:end
echo.
pause
