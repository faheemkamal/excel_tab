@echo off
rem Installs Workbook Tabs for Excel for the current Windows user (no administrator rights needed).
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0files\Install.ps1"
echo.
pause
