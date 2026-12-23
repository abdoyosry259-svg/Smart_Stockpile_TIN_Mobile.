@echo off
chcp 65001 >nul
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Smart_OneClick_Sync_v16.ps1"
echo.
pause
