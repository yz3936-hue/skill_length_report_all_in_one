@echo off
powershell.exe -NoLogo -NoProfile -STA -ExecutionPolicy Bypass -File "%~dp0Notify-LengthReport.ps1" -Message "Length Report notification test. Click OK to close." -LogPath "%TEMP%\LengthReport-notification-test.log"
if errorlevel 1 pause
