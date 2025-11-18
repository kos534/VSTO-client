using my_addin.Core;
using my_addin.Models;
using my_addin.Utils;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using System;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Text;
using System.Threading.Tasks;

namespace my_addin.Services
{
    /// <summary>
    /// Option B client: user enters a short license_key; client POSTs it to /license/signature,
    /// receives RSA-SHA256 signature for the *exact* machine_id string, verifies locally with public.xml,
    /// and caches signature for offline checks on startup.
    /// </summary>
    public class LocalLicenseService : ILicenseService
    {
        private readonly IErrorHandlerService _errorHandler;
        private bool _isLicensed;
        private string _currentLicenseKey;
        private readonly string _licenseDataPath;
        private readonly string _licenseFilePath;
        private readonly string _publicKeyPath;

        public bool IsLicensed => _isLicensed;
        public string CurrentLicenseKey => _currentLicenseKey;

        public event EventHandler<bool> LicenseStateChanged;

        private readonly HttpClient _httpClient;
        private readonly string _apiBase; // e.g. https://localhost/api

        public LocalLicenseService(IErrorHandlerService errorHandler)
        {
            _errorHandler = errorHandler ?? throw new ArgumentNullException(nameof(errorHandler));

            var dir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData),
                "Expresto", "PowerPointAddIn");

            if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);

            _licenseDataPath = Path.Combine(dir, "license.json"); // stores license_key + signature
            _licenseFilePath = Path.Combine(dir, "license.key");  // last license key entered
            _publicKeyPath = Path.Combine(dir, "public.xml");   // RSA public key XML

            // Default HTTPS base; allow override with env var if you run a different port
            _apiBase = (Environment.GetEnvironmentVariable("Expresto_LICENSE_API") ?? "http://localhost/api").TrimEnd('/');

#pragma warning disable SYSLIB0039
            ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;
#pragma warning restore SYSLIB0039

#if DEBUG
            var handler = new HttpClientHandler
            {
                // Accept self-signed dev certs only in DEBUG
                ServerCertificateCustomValidationCallback = (msg, cert, chain, errors) => true
            };
            _httpClient = new HttpClient(handler);
#else
            _httpClient = new HttpClient();
#endif
            _httpClient.Timeout = TimeSpan.FromSeconds(10);

            _isLicensed = false;
            _currentLicenseKey = string.Empty;

            _errorHandler.LogInfo($"License API base: {_apiBase}");
        }

        public async Task<LicenseValidationResult> ValidateLicenseAsync(string licenseKey)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(licenseKey))
                    return Fail("License key cannot be empty.");

                licenseKey = licenseKey.Trim().ToUpperInvariant();
                _errorHandler.LogInfo($"Validating license key {Preview(licenseKey)} via /license/signature");

                // 1) Ask server for the signature corresponding to this license_key
                var signature = await GetSignatureFromServerAsync(licenseKey);
                if (string.IsNullOrWhiteSpace(signature))
                    return Fail("Failed to retrieve signature from server. Check your internet connection.");

                // 2) Verify locally against EXACT machine id string
                if (!File.Exists(_publicKeyPath))
                    return Fail("Public key not found (public.xml).");

                var machineIdRaw = MachineIdHelper.GetMachineId();
                if (string.IsNullOrWhiteSpace(machineIdRaw))
                    return Fail("Could not compute machine ID.");

                bool ok = RsaLicenseHelper.VerifyWithFallbacks(
                    machineIdRaw: machineIdRaw.Trim(),
                    signatureBase64OrUrl: signature,
                    publicKeyXmlPath: _publicKeyPath,
                    logInfo: m => _errorHandler.LogInfo($"Verify: {m}")
                );

                if (!ok)
                    return Fail("Signature verification failed. This key is not valid for this machine.");

                // 3) Persist for offline verification
                var result = new LicenseValidationResult
                {
                    IsValid = true,
                    LicenseKey = licenseKey,
                    ProductType = "Expresto PowerPoint Add-in",
                    Features = new[] { "PowerPoint Tools", "Color Palette", "All Features" },
                    ExpiresAt = DateTime.UtcNow.AddYears(1),
                    MaxDevices = 1,
                    UsedDevices = 1
                };

                SaveLicenseData(result, signature);
                SaveLicenseKeyToFile(licenseKey);

                _isLicensed = true;
                _currentLicenseKey = licenseKey;
                OnLicenseStateChanged(true);

                _errorHandler.LogInfo("License verified and cached for offline use.");
                return result;
            }
            catch (TaskCanceledException ex)
            {
                _errorHandler.LogError(ex, "Timeout contacting /license/signature");
                return Fail("Network timeout contacting license server.");
            }
            catch (HttpRequestException ex)
            {
                _errorHandler.LogError(ex, "HTTP error contacting /license/signature");
                return Fail("Network error contacting license server.");
            }
            catch (Exception ex)
            {
                _errorHandler.LogError(ex, "Unexpected error during validation");
                return Fail("Unexpected error during validation.");
            }
        }

        /// <summary>
        /// Ensures public.xml exists. If not, fetches it from /api/license/public-key and saves it.
        /// </summary>
        private async Task EnsurePublicKeyExistsAsync()
        {
            try
            {
                if (File.Exists(_publicKeyPath))
                {
                    _errorHandler.LogInfo("Public key file already exists.");
                    return;
                }

                _errorHandler.LogInfo("Public key file not found. Fetching from server...");
                var publicKey = await GetPublicKeyFromServerAsync();
                
                if (string.IsNullOrWhiteSpace(publicKey))
                {
                    _errorHandler.LogWarning("Failed to fetch public key from server.");
                    return;
                }

                // Ensure directory exists
                var dir = Path.GetDirectoryName(_publicKeyPath);
                if (!Directory.Exists(dir))
                {
                    Directory.CreateDirectory(dir);
                }

                // Save public key to file
                File.WriteAllText(_publicKeyPath, publicKey);
                _errorHandler.LogInfo($"Public key saved to {_publicKeyPath}");
            }
            catch (Exception ex)
            {
                _errorHandler.LogError(ex, "Error ensuring public key exists");
            }
        }

        /// <summary>
        /// GET {base}/license/public-key -> public key XML string
        /// </summary>
        private async Task<string> GetPublicKeyFromServerAsync()
        {
            var url = $"{_apiBase}/license/public-key";
            _errorHandler.LogInfo($"GET {url}");

            try
            {
                using (var resp = await _httpClient.GetAsync(url))
                {
                    var respBody = await resp.Content.ReadAsStringAsync();
                    _errorHandler.LogInfo($"Response {(int)resp.StatusCode} {resp.ReasonPhrase}: {Truncate(respBody, 512)}");

                    if (!resp.IsSuccessStatusCode)
                    {
                        _errorHandler.LogWarning($"Failed to get public key: {(int)resp.StatusCode} {resp.ReasonPhrase}");
                        return null;
                    }

                    try
                    {
                        var token = JToken.Parse(respBody);

                        // Try different response formats
                        // { "success": true, "public_key_xml": "..." } - actual API format
                        var pkXml = token["public_key_xml"]?.ToString();
                        if (!string.IsNullOrWhiteSpace(pkXml)) return pkXml;

                        // { "public_key": "..." }
                        var pk = token["public_key"]?.ToString();
                        if (!string.IsNullOrWhiteSpace(pk)) return pk;

                        // { "publicKey": "..." }
                        var pk2 = token["publicKey"]?.ToString();
                        if (!string.IsNullOrWhiteSpace(pk2)) return pk2;

                        // { "data": { "public_key_xml": "..." } }
                        var dataPkXml = token["data"]?["public_key_xml"]?.ToString();
                        if (!string.IsNullOrWhiteSpace(dataPkXml)) return dataPkXml;

                        // { "data": { "public_key": "..." } }
                        var dataPk = token["data"]?["public_key"]?.ToString();
                        if (!string.IsNullOrWhiteSpace(dataPk)) return dataPk;

                        // { "data": { "publicKey": "..." } }
                        var dataPk2 = token["data"]?["publicKey"]?.ToString();
                        if (!string.IsNullOrWhiteSpace(dataPk2)) return dataPk2;

                        // { "success": true, "public_key": "..." }
                        var success = token["success"];
                        if (success != null && success.Type == JTokenType.Boolean && success.Value<bool>())
                        {
                            var pk3 = token["public_key"]?.ToString();
                            if (!string.IsNullOrWhiteSpace(pk3)) return pk3;
                        }

                        // Fallback: treat raw string as public key XML
                        if (token.Type == JTokenType.String)
                            return token.Value<string>();
                    }
                    catch (Exception ex)
                    {
                        _errorHandler.LogWarning($"Non-JSON or unexpected JSON: {ex.Message}. Trying raw body as public key.");
                        if (!string.IsNullOrWhiteSpace(respBody))
                        {
                            // Check if it looks like XML
                            var trimmed = respBody.Trim();
                            if (trimmed.StartsWith("<") && trimmed.Contains("RSAKeyValue"))
                            {
                                return trimmed;
                            }
                        }
                    }
                }
            }
            catch (TaskCanceledException ex)
            {
                _errorHandler.LogError(ex, "Timeout contacting /license/public-key");
                return null;
            }
            catch (HttpRequestException ex)
            {
                _errorHandler.LogError(ex, "HTTP error contacting /license/public-key");
                return null;
            }
            catch (Exception ex)
            {
                _errorHandler.LogError(ex, "Unexpected error fetching public key");
                return null;
            }

            _errorHandler.LogWarning("Public key not found in response payload.");
            return null;
        }

        /// <summary>
        /// POST {base}/license/signature  { license_key }  -> { success, signature } | { signature } | { data: { signature } }
        /// </summary>
        private async Task<string> GetSignatureFromServerAsync(string licenseKey)
        {
            var url = $"{_apiBase}/license/signature";
            var body = new { license_key = licenseKey };
            var json = JsonConvert.SerializeObject(body);
            var content = new StringContent(json, Encoding.UTF8, "application/json");

            _errorHandler.LogInfo($"POST {url}");

            using (var req = new HttpRequestMessage(HttpMethod.Post, url))
            {
                req.Content = content;

                using (var resp = await _httpClient.SendAsync(req))
                {
                    var respBody = await resp.Content.ReadAsStringAsync();
                    _errorHandler.LogInfo($"Response {(int)resp.StatusCode} {resp.ReasonPhrase}: {Truncate(respBody, 512)}");

                    if (!resp.IsSuccessStatusCode)
                        return null;

                    try
                    {
                        var token = JToken.Parse(respBody);

                        // { "signature": "..." }
                        var sig = token["signature"]?.ToString();
                        if (!string.IsNullOrWhiteSpace(sig)) return sig;

                        // { "success": true, "signature": "..." }
                        var success = token["success"];
                        if (success != null && success.Type == JTokenType.Boolean && success.Value<bool>())
                        {
                            var sig2 = token["signature"]?.ToString();
                            if (!string.IsNullOrWhiteSpace(sig2)) return sig2;
                        }

                        // { "data": { "signature": "..." } }
                        var dataSig = token["data"]?["signature"]?.ToString();
                        if (!string.IsNullOrWhiteSpace(dataSig)) return dataSig;

                        // { "success": true, "data": { "signature": "..." } }
                        if (success != null && success.Type == JTokenType.Boolean && success.Value<bool>())
                        {
                            var sig3 = token["data"]?["signature"]?.ToString();
                            if (!string.IsNullOrWhiteSpace(sig3)) return sig3;
                        }

                        // Fallback: treat raw string as signature
                        if (token.Type == JTokenType.String)
                            return token.Value<string>();
                    }
                    catch (Exception ex)
                    {
                        _errorHandler.LogWarning($"Non-JSON or unexpected JSON: {ex.Message}. Trying raw body as signature.");
                        if (!string.IsNullOrWhiteSpace(respBody))
                            return respBody.Trim();
                    }
                }
            }

            _errorHandler.LogWarning("Signature not found in response payload.");
            return null;
        }

        public async Task<bool> ActivateLicenseAsync(string licenseKey)
        {
            var res = await ValidateLicenseAsync(licenseKey);
            return res.IsValid;
        }

        public async Task<bool> DeactivateLicenseAsync(string licenseKey)
        {
            try
            {
                _errorHandler.LogInfo($"Deactivating license {Preview(licenseKey)}");
                await Task.Delay(20);

                _isLicensed = false;
                _currentLicenseKey = string.Empty;

                ClearLicenseData();
                DeleteLicenseKeyFile();

                OnLicenseStateChanged(false);
                return true;
            }
            catch (Exception ex)
            {
                _errorHandler.LogError(ex, "Deactivate failed");
                return false;
            }
        }

        private void ClearLicenseData()
        {
            try
            {
                if (File.Exists(_licenseDataPath))
                {
                    File.Delete(_licenseDataPath);
                    _errorHandler.LogInfo("License data file deleted");
                }
            }
            catch (Exception ex)
            {
                _errorHandler.LogError(ex, "Error clearing license data");
            }
        }

        public void CheckLicenseOnStartup()
        {
            try
            {
                // Ensure public key exists before checking license
                EnsurePublicKeyExistsAsync().GetAwaiter().GetResult();

                if (!File.Exists(_publicKeyPath))
                {
                    _errorHandler.LogWarning("public.xml missing; cannot check offline.");
                    SetLicensed(false, null);
                    return;
                }

                var data = LoadLicenseData();
                if (data == null || !data.IsValid || string.IsNullOrWhiteSpace(data.LicenseKey))
                {
                    SetLicensed(false, null);
                    return;
                }

                string signature = GetStoredSignature();
                if (string.IsNullOrWhiteSpace(signature))
                {
                    SetLicensed(false, null);
                    return;
                }

                var machineIdRaw = MachineIdHelper.GetMachineId();
                if (string.IsNullOrWhiteSpace(machineIdRaw))
                {
                    SetLicensed(false, null);
                    return;
                }

                bool ok = RsaLicenseHelper.VerifyWithFallbacks(
                    machineIdRaw: machineIdRaw.Trim(),
                    signatureBase64OrUrl: signature,
                    publicKeyXmlPath: _publicKeyPath,
                    logInfo: m => _errorHandler.LogInfo($"Startup verify: {m}")
                );
                SetLicensed(ok, ok ? data.LicenseKey : null);
            }
            catch (Exception ex)
            {
                _errorHandler.LogError(ex, "Startup license check error");
                SetLicensed(false, null);
            }
        }

        public async Task PingAsync()
        {
            var url = $"{_apiBase}/ping";
            _errorHandler.LogInfo($"GET {url}");
            var r = await _httpClient.GetAsync(url);
            r.EnsureSuccessStatusCode();
        }

        // ---------- helpers ----------

        private LicenseValidationResult Fail(string msg)
            => new LicenseValidationResult { IsValid = false, ErrorMessage = msg };

        private void SetLicensed(bool yes, string key)
        {
            _isLicensed = yes;
            _currentLicenseKey = key ?? string.Empty;
            OnLicenseStateChanged(yes);
        }

        private void OnLicenseStateChanged(bool isLicensed)
        {
            // Ensure event handlers (which touch UI) run on UI thread
            my_addin.Utils.UiDispatcher.Run(() =>
            {
                try { LicenseStateChanged?.Invoke(this, isLicensed); }
                catch (Exception ex) { _errorHandler.LogError(ex, "Error firing LicenseStateChanged"); }
            });
        }

        private void SaveLicenseKeyToFile(string licenseKey)
        {
            try
            {
                var dir = Path.GetDirectoryName(_licenseFilePath);
                if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
                File.WriteAllText(_licenseFilePath, licenseKey ?? string.Empty);
            }
            catch (Exception ex) { _errorHandler.LogError(ex, "SaveLicenseKeyToFile error"); }
        }

        private void DeleteLicenseKeyFile()
        {
            try { if (File.Exists(_licenseFilePath)) File.Delete(_licenseFilePath); }
            catch (Exception ex) { _errorHandler.LogError(ex, "DeleteLicenseKeyFile error"); }
        }

        private void SaveLicenseData(LicenseValidationResult licenseData, string signatureB64)
        {
            try
            {
                var dir = Path.GetDirectoryName(_licenseDataPath);
                if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);

                var data = new
                {
                    LicenseKey = licenseData.LicenseKey,
                    Signature = signatureB64,
                    ProductType = licenseData.ProductType,
                    Features = licenseData.Features,
                    ExpiresAt = licenseData.ExpiresAt,
                    MaxDevices = licenseData.MaxDevices,
                    IsValid = licenseData.IsValid,
                    SavedAt = DateTime.UtcNow
                };

                File.WriteAllText(_licenseDataPath, JsonConvert.SerializeObject(data, Formatting.Indented));
            }
            catch (Exception ex) { _errorHandler.LogError(ex, "SaveLicenseData error"); }
        }

        private LicenseValidationResult LoadLicenseData()
        {
            try
            {
                if (!File.Exists(_licenseDataPath)) return null;
                dynamic data = JsonConvert.DeserializeObject(File.ReadAllText(_licenseDataPath));
                if (data?.IsValid == true)
                {
                    return new LicenseValidationResult
                    {
                        IsValid = true,
                        LicenseKey = data.LicenseKey?.ToString(),
                        ProductType = data.ProductType?.ToString(),
                        Features = data.Features?.ToObject<string[]>() ?? new string[0],
                        ExpiresAt = data.ExpiresAt != null ? DateTime.Parse((string)data.ExpiresAt) : (DateTime?)null,
                        MaxDevices = data.MaxDevices?.ToObject<int>() ?? 1
                    };
                }
                return null;
            }
            catch (Exception ex)
            {
                _errorHandler.LogError(ex, "LoadLicenseData error");
                return null;
            }
        }

        private string GetStoredSignature()
        {
            try
            {
                if (!File.Exists(_licenseDataPath)) return null;
                dynamic data = JsonConvert.DeserializeObject(File.ReadAllText(_licenseDataPath));
                return data?.Signature?.ToString();
            }
            catch (Exception ex)
            {
                _errorHandler.LogError(ex, "GetStoredSignature error");
                return null;
            }
        }

        private string Preview(string s)
        {
            if (string.IsNullOrEmpty(s)) return "<empty>";
            return s.Length <= 8 ? s : s.Substring(0, 8) + "�";
        }

        private string Truncate(string s, int n)
        {
            if (string.IsNullOrEmpty(s)) return s;
            return s.Length <= n ? s : s.Substring(0, n) + " �";
        }
    }
}
