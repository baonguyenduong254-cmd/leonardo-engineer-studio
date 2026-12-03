@echo off
title Leonardo Engineer Studio Installer
echo Installing Leonardo Engineer Studio v2.3.0 to Desktop...
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Install-LeonardoEngineerStudio.ps1"
if errorlevel 1 (
    echo.
    echo Installer failed. Check messages above.
    pause
    exit /b 1
)
exit /b 0
