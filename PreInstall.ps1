# PreInstall.ps1 - PowerShell script to remove old version before installation
param(
    [string]$ProductName = "my-addin",
    [string]$DisplayName = "PowerPoint Add-in Tools"
)

Write-Host "=== PowerPoint Add-in Pre-Installation Cleanup ===" -ForegroundColor Green
Write-Host "Removing old version of $DisplayName..." -ForegroundColor Yellow

# Function to safely remove registry entries
function Remove-RegistryEntry {
    param([string]$Path, [string]$Hive = "CurrentUser")
    
    try {
        if ($Hive -eq "CurrentUser") {
            $regPath = "HKCU:\$Path"
        } else {
            $regPath = "HKLM:\$Path"
        }
        
        if (Test-Path $regPath) {
            Remove-Item $regPath -Recurse -Force
            Write-Host "✓ Removed registry entry: $regPath" -ForegroundColor Green
        }
    }
    catch {
        Write-Host "⚠ Failed to remove registry entry $regPath : $($_.Exception.Message)" -ForegroundColor Yellow
    }
}

# Function to safely remove directories
function Remove-Directory {
    param([string]$Path)
    
    try {
        if (Test-Path $Path) {
            Remove-Item $Path -Recurse -Force
            Write-Host "✓ Cleaned up directory: $Path" -ForegroundColor Green
        }
    }
    catch {
        Write-Host "⚠ Failed to clean directory $Path : $($_.Exception.Message)" -ForegroundColor Yellow
    }
}

# 1. Remove Registry Entries
Write-Host "`n1. Cleaning registry entries..." -ForegroundColor Cyan

$registryPaths = @(
    "Software\Microsoft\Office\PowerPoint\Addins\$ProductName",
    "Software\Microsoft\VSTO\Security\Inclusion\$ProductName",
    "Software\Microsoft\Office\PowerPoint\Addins\$ProductName.PowerPointAddIn"
)

foreach ($path in $registryPaths) {
    Remove-RegistryEntry -Path $path -Hive "CurrentUser"
    Remove-RegistryEntry -Path $path -Hive "LocalMachine"
}

# 2. Remove from Programs and Features
Write-Host "`n2. Removing from Programs and Features..." -ForegroundColor Cyan

try {
    $products = Get-WmiObject -Class Win32_Product | Where-Object { 
        $_.Name -like "*$ProductName*" -or $_.Name -like "*$DisplayName*" 
    }
    
    foreach ($product in $products) {
        try {
            Write-Host "  Removing: $($product.Name)" -ForegroundColor Yellow
            $result = $product.Uninstall()
            if ($result.ReturnValue -eq 0) {
                Write-Host "  ✓ Successfully uninstalled: $($product.Name)" -ForegroundColor Green
            } else {
                Write-Host "  ⚠ Uninstall returned code: $($result.ReturnValue)" -ForegroundColor Yellow
            }
        }
        catch {
            Write-Host "  ⚠ Failed to uninstall $($product.Name) : $($_.Exception.Message)" -ForegroundColor Yellow
        }
    }
}
catch {
    Write-Host "⚠ Error accessing Programs and Features: $($_.Exception.Message)" -ForegroundColor Yellow
}

# 3. Clean up files and directories
Write-Host "`n3. Cleaning up files and directories..." -ForegroundColor Cyan

$pathsToClean = @(
    "$env:LOCALAPPDATA\$ProductName",
    "$env:APPDATA\$ProductName",
    "$env:LOCALAPPDATA\Microsoft\VSTO\Security\Inclusion\$ProductName",
    "$env:APPDATA\Microsoft\VSTO\Security\Inclusion\$ProductName",
    "$env:PROGRAMDATA\Microsoft\VSTO\Security\Inclusion\$ProductName"
)

foreach ($path in $pathsToClean) {
    Remove-Directory -Path $path
}

# 4. Clean up ClickOnce cache
Write-Host "`n4. Cleaning ClickOnce cache..." -ForegroundColor Cyan

$clickOncePaths = @(
    "$env:LOCALAPPDATA\Apps\2.0",
    "$env:APPDATA\Microsoft\Windows\Start Menu\Programs\Microsoft Office\my-addin*"
)

foreach ($path in $clickOncePaths) {
    try {
        if (Test-Path $path) {
            Get-ChildItem $path -Recurse | Where-Object { $_.Name -like "*$ProductName*" } | Remove-Item -Recurse -Force
            Write-Host "✓ Cleaned ClickOnce cache: $path" -ForegroundColor Green
        }
    }
    catch {
        Write-Host "⚠ Failed to clean ClickOnce cache $path : $($_.Exception.Message)" -ForegroundColor Yellow
    }
}

# 5. Kill any running PowerPoint processes (optional)
Write-Host "`n5. Checking for running PowerPoint processes..." -ForegroundColor Cyan

try {
    $powerPointProcesses = Get-Process -Name "POWERPNT" -ErrorAction SilentlyContinue
    if ($powerPointProcesses) {
        Write-Host "⚠ PowerPoint is running. Please close PowerPoint before installing the new version." -ForegroundColor Yellow
        Write-Host "  Running processes: $($powerPointProcesses.Count)" -ForegroundColor Yellow
    } else {
        Write-Host "✓ No PowerPoint processes running" -ForegroundColor Green
    }
}
catch {
    Write-Host "✓ No PowerPoint processes found" -ForegroundColor Green
}

Write-Host "`n=== Pre-installation cleanup completed ===" -ForegroundColor Green
Write-Host "You can now proceed with the installation of the new version." -ForegroundColor Green

# Pause to show results
Read-Host "Press Enter to continue..."
