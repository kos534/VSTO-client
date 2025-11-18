using System;
using System.Threading.Tasks;
using my_addin.Models;

namespace my_addin.Services
{
    public interface ILicenseService
    {
        bool IsLicensed { get; }
        string CurrentLicenseKey { get; }
        event EventHandler<bool> LicenseStateChanged;
        
        Task<LicenseValidationResult> ValidateLicenseAsync(string licenseKey);
        Task<bool> ActivateLicenseAsync(string licenseKey);
        Task<bool> DeactivateLicenseAsync(string licenseKey);
        void CheckLicenseOnStartup();
        Task PingAsync();
    }
}
