# Generate RSA Key Pair for License System
Write-Host "=== Generating RSA Key Pair ==="
Write-Host ""

# Create RSA provider
$rsa = New-Object System.Security.Cryptography.RSACryptoServiceProvider(2048)

# Get XML strings
$publicKey = $rsa.ToXmlString($false)
$privateKey = $rsa.ToXmlString($true)

# Ensure Config directory exists
$configDir = "Config"
if (!(Test-Path $configDir)) {
    New-Item -ItemType Directory -Path $configDir | Out-Null
    Write-Host "Created Config directory"
}

# Save keys
$publicKeyPath = Join-Path $configDir "public.xml"
$privateKeyPath = Join-Path $configDir "private.xml"

Set-Content -Path $publicKeyPath -Value $publicKey -Encoding UTF8
Set-Content -Path $privateKeyPath -Value $privateKey -Encoding UTF8

Write-Host "RSA keys generated successfully!"
Write-Host ""
Write-Host "Public key saved to:  $publicKeyPath"
Write-Host "Private key saved to: $privateKeyPath"
Write-Host ""
Write-Host "IMPORTANT:"
Write-Host "- Include public.xml with your add-in distribution"
Write-Host "- Keep private.xml SECURE and NEVER distribute it"
Write-Host "- Use private.xml only for generating license keys"
Write-Host ""
