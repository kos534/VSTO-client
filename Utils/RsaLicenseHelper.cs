using System;
using System.IO;
using System.Security.Cryptography;
using System.Text;

namespace my_addin.Utils
{
    /// <summary>
    /// RSA signature verification utilities for license checking.
    /// Uses PKCS#1 v1.5 with SHA-256 (RSA-SHA256).
    /// Accepts Base64 or Base64URL signatures (padding tolerant).
    /// </summary>
    public static class RsaLicenseHelper
    {
        public static bool VerifyLicenseSignature(string licenseData, string signatureBase64OrUrl, string publicKeyXmlPath)
        {
            if (string.IsNullOrWhiteSpace(licenseData))
                throw new ArgumentException("License data cannot be empty", nameof(licenseData));

            if (string.IsNullOrWhiteSpace(signatureBase64OrUrl))
                throw new ArgumentException("Signature cannot be empty", nameof(signatureBase64OrUrl));

            if (!File.Exists(publicKeyXmlPath))
                throw new FileNotFoundException("Public key file not found", publicKeyXmlPath);

            byte[] signatureBytes = DecodeBase64OrUrl(signatureBase64OrUrl);
            string publicKeyXml = File.ReadAllText(publicKeyXmlPath);

            using (var rsa = new RSACryptoServiceProvider(2048))
            using (var sha = SHA256.Create())
            {
                rsa.FromXmlString(publicKeyXml);
                var dataBytes = Encoding.UTF8.GetBytes(licenseData);
                return rsa.VerifyData(dataBytes, sha, signatureBytes);
            }
        }

        /// <summary>
        /// Tries several canonical forms of the machine string to avoid subtle mismatches.
        /// Order: raw -> UPPER -> UPPER (no hyphens).
        /// </summary>
        public static bool VerifyWithFallbacks(
            string machineIdRaw,
            string signatureBase64OrUrl,
            string publicKeyXmlPath,
            Action<string> logInfo = null)
        {
            var variants = new[]
            {
                machineIdRaw,
                CanonicalizeUpper(machineIdRaw),
                CanonicalizeUpperNoHyphen(machineIdRaw),
            };

            int i = 0;
            foreach (var v in variants)
            {
                i++;
                try
                {
                    bool ok = VerifyLicenseSignature(v, signatureBase64OrUrl, publicKeyXmlPath);
                    logInfo?.Invoke("Attempt #" + i + " " + (ok ? "OK" : "FAIL") + " for '" + Preview(v) + "'");
                    if (ok) return true;
                }
                catch (Exception ex)
                {
                    logInfo?.Invoke("Attempt #" + i + " threw: " + ex.Message);
                }
            }
            return false;
        }

        public static string CanonicalizeUpper(string s)
        {
            return (s ?? string.Empty).Trim().ToUpperInvariant();
        }

        public static string CanonicalizeUpperNoHyphen(string s)
        {
            return CanonicalizeUpper(s).Replace("-", string.Empty);
        }

        private static byte[] DecodeBase64OrUrl(string input)
        {
            string s = (input ?? string.Empty).Trim();

            // Convert Base64URL chars
            if (s.IndexOf('-') >= 0 || s.IndexOf('_') >= 0)
            {
                s = s.Replace('-', '+').Replace('_', '/');
            }

            // Add padding if missing
            int mod = s.Length % 4;
            if (mod == 2) s += "==";
            else if (mod == 3) s += "=";
            else if (mod == 1) throw new FormatException("Invalid Base64 length.");

            return Convert.FromBase64String(s);
        }

        private static string Preview(string s)
        {
            if (string.IsNullOrEmpty(s)) return "<empty>";
            return s.Length <= 16 ? s : s.Substring(0, 16) + "…";
        }

        // (Optional) Keep sign/generate helpers here if you use them in tooling:
        public static string SignLicense(string licenseData, string privateKeyXmlPath)
        {
            if (!File.Exists(privateKeyXmlPath))
                throw new FileNotFoundException("Private key file not found", privateKeyXmlPath);

            string privateKeyXml = File.ReadAllText(privateKeyXmlPath);
            using (var rsa = new RSACryptoServiceProvider(2048))
            using (var sha = SHA256.Create())
            {
                rsa.FromXmlString(privateKeyXml);
                var data = Encoding.UTF8.GetBytes(licenseData);
                var sig = rsa.SignData(data, sha);
                return Convert.ToBase64String(sig);
            }
        }

        public static void GenerateKeyPair(string publicKeyPath, string privateKeyPath)
        {
            using (var rsa = new RSACryptoServiceProvider(2048))
            {
                File.WriteAllText(publicKeyPath, rsa.ToXmlString(false)); // public
                File.WriteAllText(privateKeyPath, rsa.ToXmlString(true));  // private
            }
        }
    }
}
