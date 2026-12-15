@echo off
title OS Assignment Automation Engine - Start
cd /d "%~dp0"

if not exist "Templates" mkdir "Templates"
if not exist "Questions" mkdir "Questions"
if not exist "Assignments" mkdir "Assignments"
if not exist "Reports" mkdir "Reports"
if not exist "Labs" mkdir "Labs"
if not exist "Logs" mkdir "Logs"

powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Main.ps1"
if errorlevel 1 (
    echo.
    echo [ERROR] PowerShell exited with an error code. Check Logs\app.log
    pause
)
