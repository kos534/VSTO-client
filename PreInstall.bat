@echo off
REM PreInstall.bat - Batch file to run PowerShell pre-installation script
echo ========================================
echo PowerPoint Add-in Pre-Installation
echo ========================================
echo.

REM Check if PowerShell is available
powershell -Command "Get-Host" >nul 2>&1
if %errorlevel% neq 0 (
    echo ERROR: PowerShell is not available on this system.
    echo Please install PowerShell or run the script manually.
    pause
    exit /b 1
)

echo Running pre-installation cleanup...
echo.

REM Run the PowerShell script
powershell -ExecutionPolicy Bypass -File "%~dp0PreInstall.ps1"

echo.
echo Pre-installation script completed.
pause
