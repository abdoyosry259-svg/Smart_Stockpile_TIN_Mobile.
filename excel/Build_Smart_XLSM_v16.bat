@echo off
chcp 65001 >nul
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Build_Smart_XLSM_v16.ps1"
echo.
pause
