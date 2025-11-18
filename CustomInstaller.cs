using System;
using System.Collections;
using System.ComponentModel;
using System.Configuration.Install;
using Microsoft.Win32;
using System.Diagnostics;
using System.IO;
using System.Management;

namespace my_addin
{
    [RunInstaller(true)]
    public class CustomInstaller : Installer
    {
        private const string ADDIN_NAME = "my-addin";
        private const string ADDIN_DISPLAY_NAME = "PowerPoint Add-in Tools";

        public override void Install(IDictionary stateSaver)
        {
            try
            {
                // Remove old version before installing new one
                RemoveOldVersion();
                base.Install(stateSaver);
            }
            catch (Exception ex)
            {
                // Log error but continue installation
                System.Diagnostics.Debug.WriteLine($"Error during installation: {ex.Message}");
                throw; // Re-throw to show error to user
            }
        }

        public override void Uninstall(IDictionary savedState)
        {
            try
            {
                // Clean up during uninstall
                CleanupInstallation();
                base.Uninstall(savedState);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Error during uninstall: {ex.Message}");
            }
        }

        private void RemoveOldVersion()
        {
            try
            {
                System.Diagnostics.Debug.WriteLine("Starting old version removal...");

                // Method 1: Remove from Registry
                RemoveFromRegistry();

                // Method 2: Remove from Programs and Features
                RemoveFromProgramsAndFeatures();

                // Method 3: Clean up old files
                CleanupOldFiles();

                System.Diagnostics.Debug.WriteLine("Old version removal completed successfully.");
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Error removing old version: {ex.Message}");
                // Don't throw here - continue with installation
            }
        }

        private void RemoveFromRegistry()
        {
            try
            {
                System.Diagnostics.Debug.WriteLine("Cleaning registry entries...");

                // Remove VSTO registry entries
                string[] registryPaths = {
                    $@"Software\Microsoft\Office\PowerPoint\Addins\{ADDIN_NAME}",
                    $@"Software\Microsoft\VSTO\Security\Inclusion\{ADDIN_NAME}",
                    $@"Software\Microsoft\Office\PowerPoint\Addins\{ADDIN_NAME}",
                    $@"Software\Microsoft\Office\PowerPoint\Addins\{ADDIN_NAME}.PowerPointAddIn"
                };

                foreach (string path in registryPaths)
                {
                    try
                    {
                        using (RegistryKey key = Registry.CurrentUser.OpenSubKey(path, true))
                        {
                            if (key != null)
                            {
                                Registry.CurrentUser.DeleteSubKeyTree(path);
                                System.Diagnostics.Debug.WriteLine($"Removed registry entry: {path}");
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        System.Diagnostics.Debug.WriteLine($"Failed to remove registry path {path}: {ex.Message}");
                    }
                }

                // Also check HKEY_LOCAL_MACHINE
                foreach (string path in registryPaths)
                {
                    try
                    {
                        using (RegistryKey key = Registry.LocalMachine.OpenSubKey(path, true))
                        {
                            if (key != null)
                            {
                                Registry.LocalMachine.DeleteSubKeyTree(path);
                                System.Diagnostics.Debug.WriteLine($"Removed HKLM registry entry: {path}");
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        System.Diagnostics.Debug.WriteLine($"Failed to remove HKLM registry path {path}: {ex.Message}");
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Registry cleanup error: {ex.Message}");
            }
        }

        private void RemoveFromProgramsAndFeatures()
        {
            try
            {
                System.Diagnostics.Debug.WriteLine("Removing from Programs and Features...");

                // Use WMI to find and uninstall old versions
                string query = $"SELECT * FROM Win32_Product WHERE Name LIKE '%{ADDIN_DISPLAY_NAME}%' OR Name LIKE '%{ADDIN_NAME}%'";
                
                using (var searcher = new ManagementObjectSearcher(query))
                {
                    var products = searcher.Get();
                    foreach (ManagementObject obj in products)
                    {
                        try
                        {
                            string productName = obj["Name"]?.ToString();
                            System.Diagnostics.Debug.WriteLine($"Found product to uninstall: {productName}");
                            
                            // Uninstall the product
                            var result = obj.InvokeMethod("Uninstall", null);
                            if (result != null)
                            {
                                System.Diagnostics.Debug.WriteLine($"Uninstall result: {result}");
                            }
                        }
                        catch (Exception ex)
                        {
                            System.Diagnostics.Debug.WriteLine($"Error uninstalling product: {ex.Message}");
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Programs cleanup error: {ex.Message}");
            }
        }

        private void CleanupOldFiles()
        {
            try
            {
                System.Diagnostics.Debug.WriteLine("Cleaning up old files...");

                // Clean up old installation files
                string[] pathsToClean = {
                    Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), ADDIN_NAME),
                    Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), ADDIN_NAME),
                    Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Microsoft", "VSTO", "Security", "Inclusion", ADDIN_NAME),
                    Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "Microsoft", "VSTO", "Security", "Inclusion", ADDIN_NAME)
                };

                foreach (string path in pathsToClean)
                {
                    try
                    {
                        if (Directory.Exists(path))
                        {
                            Directory.Delete(path, true);
                            System.Diagnostics.Debug.WriteLine($"Cleaned up directory: {path}");
                        }
                    }
                    catch (Exception ex)
                    {
                        System.Diagnostics.Debug.WriteLine($"Failed to clean directory {path}: {ex.Message}");
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"File cleanup error: {ex.Message}");
            }
        }

        private void CleanupInstallation()
        {
            try
            {
                System.Diagnostics.Debug.WriteLine("Cleaning up during uninstall...");
                CleanupOldFiles();
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Cleanup error: {ex.Message}");
            }
        }
    }
}
