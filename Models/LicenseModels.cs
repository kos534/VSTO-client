using System;

namespace my_addin.Models
{
    public class LicenseValidationResult
    {
        public bool IsValid { get; set; }
        public string ErrorMessage { get; set; }
        public string LicenseKey { get; set; }
        public string ProductType { get; set; }
        public string[] Features { get; set; }
        public DateTime? ExpiresAt { get; set; }
        public int MaxDevices { get; set; }
        public int UsedDevices { get; set; }
    }

    public class LicenseActivationRequest
    {
        public string LicenseKey { get; set; }
        public string MacAddress { get; set; }
        public string DeviceName { get; set; }
    }

    public class LicenseActivationResult
    {
        public bool Success { get; set; }
        public string ErrorMessage { get; set; }
        public string LicenseKey { get; set; }
        public string[] Features { get; set; }
    }
}
