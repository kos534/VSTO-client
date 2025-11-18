using System;
using System.Management;
using System.Numerics;
using System.Security.Cryptography;
using System.Text;

namespace my_addin.Utils
{
    /// <summary>
    /// Produces a stable, 25-char Base36 ID grouped as XXXXX-XXXXX-XXXXX-XXXXX-XXXXX from SHA-256 of CPU|MB|DISK.
    /// The exact machine string you display should be the exact one the server signs.
    /// </summary>
    public static class MachineIdHelper
    {
        public static string GetMachineId()
        {
            try
            {
                string cpuId = GetCpuId();
                string motherboardId = GetMotherboardId();
                string diskId = GetDiskId();

                string combined = (diskId ?? "") + "|" + (cpuId ?? "") + "|" + (motherboardId ?? "");
                byte[] hashBytes;
                using (SHA256 sha = SHA256.Create())
                {
                    hashBytes = sha.ComputeHash(Encoding.UTF8.GetBytes(combined));
                }

                return FormatMachineId(hashBytes);
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException("Failed to generate machine ID", ex);
            }
        }

        private static string FormatMachineId(byte[] hashBytes)
        {
            if (hashBytes == null || hashBytes.Length < 16)
                throw new ArgumentException("Hash must be at least 16 bytes", "hashBytes");

            // Use first 16 bytes (128-bit)
            byte[] first16 = new byte[16];
            Array.Copy(hashBytes, 0, first16, 0, 16);

            // Convert 16 bytes to BigInteger (big-endian)
            BigInteger value = 0;
            for (int i = 0; i < 16; i++)
            {
                value = (value << 8) | first16[i];
            }

            string base36 = ToBase36(value).ToUpperInvariant();
            if (base36.Length < 25) base36 = base36.PadLeft(25, '0');
            else if (base36.Length > 25) base36 = base36.Substring(0, 25);

            return base36.Substring(0, 5) + "-" +
                   base36.Substring(5, 5) + "-" +
                   base36.Substring(10, 5) + "-" +
                   base36.Substring(15, 5) + "-" +
                   base36.Substring(20, 5);
        }

        private static string ToBase36(BigInteger value)
        {
            if (value == 0) return "0";
            const string chars = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ";
            var sb = new StringBuilder();
            while (value > 0)
            {
                int idx = (int)(value % 36);
                sb.Insert(0, chars[idx]);
                value /= 36;
            }
            return sb.ToString();
        }

        private static string GetCpuId()
        {
            try
            {
                using (var searcher = new ManagementObjectSearcher("SELECT ProcessorId FROM Win32_Processor"))
                {
                    foreach (ManagementObject obj in searcher.Get())
                        return Convert.ToString(obj["ProcessorId"]);
                }
            }
            catch { }
            return "UNKNOWN_CPU";
        }

        private static string GetMotherboardId()
        {
            try
            {
                using (var searcher = new ManagementObjectSearcher("SELECT SerialNumber FROM Win32_BaseBoard"))
                {
                    foreach (ManagementObject obj in searcher.Get())
                        return Convert.ToString(obj["SerialNumber"]);
                }
            }
            catch { }
            return "UNKNOWN_MOTHERBOARD";
        }

        private static string GetDiskId()
        {
            try
            {
                using (var searcher = new ManagementObjectSearcher("SELECT SerialNumber FROM Win32_DiskDrive"))
                {
                    foreach (ManagementObject obj in searcher.Get())
                        return Convert.ToString(obj["SerialNumber"]);
                }
            }
            catch { }
            return "UNKNOWN_DISK";
        }

        // Optional helpers if you need full hash later:
        public static byte[] GetMachineIdHashBytes()
        {
            string cpuId = GetCpuId();
            string motherboardId = GetMotherboardId();
            string diskId = GetDiskId();

            string combined = (cpuId ?? "") + "|" + (motherboardId ?? "") + "|" + (diskId ?? "");
            using (SHA256 sha = SHA256.Create())
            {
                return sha.ComputeHash(Encoding.UTF8.GetBytes(combined));
            }
        }

        public static string GetMachineIdHex()
        {
            var b = GetMachineIdHashBytes();
            return BitConverter.ToString(b).Replace("-", "");
        }
    }
}
