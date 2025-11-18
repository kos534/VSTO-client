using System;
using System.Linq;
using System.Net.NetworkInformation;
using System.Net;

namespace my_addin.Core
{
    /// <summary>
    /// Utility class for network-related operations
    /// </summary>
    public static class NetworkUtils
    {
        /// <summary>
        /// Gets the MAC address of the primary network interface
        /// </summary>
        /// <returns>MAC address string or empty string if not found</returns>
        public static string GetMacAddress()
        {
            try
            {
                var networkInterfaces = NetworkInterface.GetAllNetworkInterfaces()
                    .Where(ni => ni.OperationalStatus == OperationalStatus.Up && 
                                ni.NetworkInterfaceType != NetworkInterfaceType.Loopback)
                    .OrderBy(ni => ni.NetworkInterfaceType)
                    .ToList();

                foreach (var ni in networkInterfaces)
                {
                    var macAddress = ni.GetPhysicalAddress();
                    if (macAddress != null && macAddress.ToString() != "000000000000")
                    {
                        return FormatMacAddress(macAddress.ToString());
                    }
                }

                return string.Empty;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Error getting MAC address: {ex.Message}");
                return string.Empty;
            }
        }

        /// <summary>
        /// Formats MAC address with colons (e.g., 00:11:22:33:44:55)
        /// </summary>
        private static string FormatMacAddress(string macAddress)
        {
            if (string.IsNullOrEmpty(macAddress) || macAddress.Length != 12)
                return macAddress;

            var formatted = string.Empty;
            for (int i = 0; i < macAddress.Length; i += 2)
            {
                if (i > 0) formatted += ":";
                formatted += macAddress.Substring(i, 2);
            }
            return formatted.ToUpper();
        }

        /// <summary>
        /// Gets the local IP address
        /// </summary>
        /// <returns>Local IP address or empty string if not found</returns>
        public static string GetLocalIpAddress()
        {
            try
            {
                var host = Dns.GetHostEntry(Dns.GetHostName());
                var ipAddress = host.AddressList
                    .FirstOrDefault(ip => ip.AddressFamily == System.Net.Sockets.AddressFamily.InterNetwork);
                
                return ipAddress?.ToString() ?? string.Empty;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Error getting IP address: {ex.Message}");
                return string.Empty;
            }
        }
    }
}
