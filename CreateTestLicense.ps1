# Create a test license for the current machine
Write-Host "=== Creating Test License ===" -ForegroundColor Green
Write-Host ""

# Paths
$privateKeyPath = "Config\private.xml"
$licenseDir = "C:\ProgramData\Expresto\PowerPointAddIn"
$licenseKeyPath = Join-Path $licenseDir "license.key"

Write-Host "Private key: $privateKeyPath" -ForegroundColor Cyan
Write-Host "License directory: $licenseDir" -ForegroundColor Cyan
Write-Host ""

# Check if private key exists
if (!(Test-Path $privateKeyPath)) {
    Write-Host "ERROR: private.xml not found!" -ForegroundColor Red
    exit 1
}

# Create license directory if it doesn't exist
if (!(Test-Path $licenseDir)) {
    Write-Host "Creating license directory..." -ForegroundColor Yellow
    New-Item -ItemType Directory -Path $licenseDir -Force | Out-Null
}

# Load the license helper
Add-Type -Path "bin\Debug\my-addin.dll" -ErrorAction SilentlyContinue

# If that doesn't work, use inline C# code
if ($?) {
    Write-Host "Using compiled assembly..." -ForegroundColor Cyan
    $machineId = [my_addin.Utils.MachineIdHelper]::GetMachineId()
    $privateKeyXml = Get-Content $privateKeyPath -Raw
    $license = [my_addin.Utils.RsaLicenseHelper]::SignLicense($machineId, $privateKeyXml)
} else {
    Write-Host "Using inline C# code..." -ForegroundColor Cyan
    
    $csharpCode = @"
using System;
using System.Management;
using System.Security.Cryptography;
using System.Text;

public class LicenseCreator
{
    public static string GetMachineId()
    {
        string cpuId = GetCpuId();
        string motherboardId = GetMotherboardId();
        string diskId = GetDiskId();
        
        string combinedId = cpuId + "|" + motherboardId + "|" + diskId;
        
        using (SHA256 sha256 = SHA256.Create())
        {
            byte[] hashBytes = sha256.ComputeHash(Encoding.UTF8.GetBytes(combinedId));
            return BitConverter.ToString(hashBytes).Replace("-", "");
        }
    }
    
    private static string GetCpuId()
    {
        try
        {
            using (ManagementObjectSearcher searcher = new ManagementObjectSearcher("SELECT ProcessorId FROM Win32_Processor"))
            {
                foreach (ManagementObject obj in searcher.Get())
                    return obj["ProcessorId"]?.ToString() ?? "UNKNOWN_CPU";
            }
        }
        catch { }
        return "UNKNOWN_CPU";
    }
    
    private static string GetMotherboardId()
    {
        try
        {
            using (ManagementObjectSearcher searcher = new ManagementObjectSearcher("SELECT SerialNumber FROM Win32_BaseBoard"))
            {
                foreach (ManagementObject obj in searcher.Get())
                    return obj["SerialNumber"]?.ToString() ?? "UNKNOWN_MOTHERBOARD";
            }
        }
        catch { }
        return "UNKNOWN_MOTHERBOARD";
    }
    
    private static string GetDiskId()
    {
        try
        {
            using (ManagementObjectSearcher searcher = new ManagementObjectSearcher("SELECT SerialNumber FROM Win32_DiskDrive"))
            {
                foreach (ManagementObject obj in searcher.Get())
                    return obj["SerialNumber"]?.ToString() ?? "UNKNOWN_DISK";
            }
        }
        catch { }
        return "UNKNOWN_DISK";
    }
    
    public static string SignMachineId(string machineId, string privateKeyXml)
    {
        byte[] machineIdBytes = Encoding.UTF8.GetBytes(machineId);
        
        using (RSACryptoServiceProvider rsa = new RSACryptoServiceProvider(2048))
        {
            rsa.FromXmlString(privateKeyXml);
            byte[] signature = rsa.SignData(machineIdBytes, SHA256.Create());
            return Convert.ToBase64String(signature);
        }
    }
}
"@

    Add-Type -TypeDefinition $csharpCode -ReferencedAssemblies "System.Management"
    
    $machineId = [LicenseCreator]::GetMachineId()
    $privateKeyXml = Get-Content $privateKeyPath -Raw
    $license = [LicenseCreator]::SignMachineId($machineId, $privateKeyXml)
}

Write-Host "Machine ID: $machineId" -ForegroundColor Yellow
Write-Host ""

Write-Host "Generating license..." -ForegroundColor Cyan
Write-Host "License key: $($license.Substring(0, [Math]::Min(50, $license.Length)))..." -ForegroundColor Yellow
Write-Host ""

Write-Host "Saving license..." -ForegroundColor Cyan
Set-Content -Path $licenseKeyPath -Value $license -Encoding UTF8
Write-Host "Saved to: $licenseKeyPath" -ForegroundColor Green
Write-Host ""

Write-Host "=== SUCCESS ===" -ForegroundColor Green
Write-Host ""
Write-Host "Test license created for this machine!" -ForegroundColor White
Write-Host ""
Write-Host "Files in license directory:" -ForegroundColor Cyan
Get-ChildItem $licenseDir | ForEach-Object {
    Write-Host "  - $($_.Name)" -ForegroundColor Gray
}
Write-Host ""
Write-Host "Now test your add-in:" -ForegroundColor Cyan
Write-Host "1. Build in Visual Studio (Ctrl+Shift+B)" -ForegroundColor White
Write-Host "2. Run PowerPoint (F5)" -ForegroundColor White
Write-Host "3. Should activate WITHOUT license dialog!" -ForegroundColor White
