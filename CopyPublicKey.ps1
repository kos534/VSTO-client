# Copy public key to the correct location for license validation
Write-Host "=== Copying Public Key to License Directory ===" -ForegroundColor Green
Write-Host ""

# Paths
$sourceKey = "Config\public.xml"
$targetDir = "C:\ProgramData\Expresto\PowerPointAddIn"
$targetKey = Join-Path $targetDir "public.xml"

Write-Host "Source: $sourceKey" -ForegroundColor Cyan
Write-Host "Target: $targetKey" -ForegroundColor Cyan
Write-Host ""

# Check if source exists
if (!(Test-Path $sourceKey)) {
    Write-Host "ERROR: Source public.xml not found!" -ForegroundColor Red
    Write-Host "Make sure you're running this from the project root directory" -ForegroundColor Yellow
    exit 1
}

# Create target directory if it doesn't exist
if (!(Test-Path $targetDir)) {
    Write-Host "Creating target directory..." -ForegroundColor Yellow
    New-Item -ItemType Directory -Path $targetDir -Force | Out-Null
    Write-Host "Created: $targetDir" -ForegroundColor Green
}

# Copy the file
Write-Host "Copying public key..." -ForegroundColor Cyan
Copy-Item -Path $sourceKey -Destination $targetKey -Force
Write-Host "Copied to: $targetKey" -ForegroundColor Green
Write-Host ""

# Verify the copy
if (Test-Path $targetKey) {
    Write-Host "SUCCESS: Public key is now in the correct location!" -ForegroundColor Green
    Write-Host ""
    Write-Host "Your license system should now work!" -ForegroundColor White
    Write-Host ""
    Write-Host "Next steps:" -ForegroundColor Cyan
    Write-Host "1. Build your add-in in Visual Studio" -ForegroundColor White
    Write-Host "2. Run PowerPoint (F5 in Visual Studio)" -ForegroundColor White
    Write-Host "3. The license dialog should now work correctly" -ForegroundColor White
} else {
    Write-Host "ERROR: Copy failed!" -ForegroundColor Red
    exit 1
}

Write-Host ""
Write-Host "Files in license directory:" -ForegroundColor Gray
Get-ChildItem $targetDir | ForEach-Object {
    Write-Host "  - $($_.Name)" -ForegroundColor Gray
}