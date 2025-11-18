@echo off
REM InstallNewVersion.bat - Complete installation solution
echo ========================================
echo PowerPoint Add-in Installation Solution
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

echo This will:
echo 1. Remove any old versions completely
echo 2. Update the ClickOnce manifest
echo 3. Install the new version
echo.

set /p confirm="Do you want to continue? (Y/N): "
if /i not "%confirm%"=="Y" (
    echo Operation cancelled.
    pause
    exit /b 0
)

echo.
echo Step 1: Removing old versions...
echo ========================================
powershell -ExecutionPolicy Bypass -File "%~dp0UninstallOldVersion.ps1" -Force

echo.
echo Step 2: Updating ClickOnce manifest...
echo ========================================
powershell -ExecutionPolicy Bypass -File "%~dp0UpdateClickOnceManifest.ps1"

echo.
echo Step 3: Installing new version...
echo ========================================
if exist "publish\my-addin.vsto" (
    echo Installing from: publish\my-addin.vsto
    start "" "publish\my-addin.vsto"
) else (
    echo ERROR: Installer not found at publish\my-addin.vsto
    echo Please ensure the project has been published.
    pause
    exit /b 1
)

echo.
echo === Installation process completed ===
echo The new version should now install without errors.
pause
