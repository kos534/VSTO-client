@echo off
REM UninstallOldVersion.bat - Simple batch uninstaller
echo ========================================
echo PowerPoint Add-in Uninstaller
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

echo This will remove ALL versions of the PowerPoint Add-in.
echo.
set /p confirm="Are you sure you want to continue? (Y/N): "
if /i not "%confirm%"=="Y" (
    echo Operation cancelled.
    pause
    exit /b 0
)

echo.
echo Running comprehensive uninstall...
echo.

REM Run the PowerShell script
powershell -ExecutionPolicy Bypass -File "%~dp0UninstallOldVersion.ps1"

echo.
echo Uninstall completed.
pause
