@echo off
rem Removes Workbook Tabs for Excel for the current Windows user.
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0files\Uninstall.ps1"
echo.
pause
