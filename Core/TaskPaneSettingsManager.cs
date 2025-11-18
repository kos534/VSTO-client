using System;
using System.IO;
using System.Text.Json;
using my_addin.Models;

namespace my_addin.Core
{
    /// <summary>
    /// Manages saving and loading TaskPane settings
    /// </summary>
    public static class TaskPaneSettingsManager
    {
        private static readonly string SettingsDirectory = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
            "ExprestoAddin",
            "Settings"
        );

        private static readonly string SettingsFilePath = Path.Combine(SettingsDirectory, "taskpane_settings.json");

        /// <summary>
        /// Saves TaskPane settings to disk
        /// </summary>
        public static bool Save(TaskPaneSettings settings)
        {
            try
            {
                // Ensure directory exists
                if (!Directory.Exists(SettingsDirectory))
                {
                    Directory.CreateDirectory(SettingsDirectory);
                }

                // Serialize settings to JSON
                var options = new JsonSerializerOptions
                {
                    WriteIndented = true
                };
                
                string json = JsonSerializer.Serialize(settings, options);
                File.WriteAllText(SettingsFilePath, json);

                System.Diagnostics.Debug.WriteLine($"TaskPane settings saved to: {SettingsFilePath}");
                return true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Error saving TaskPane settings: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// Loads TaskPane settings from disk, or returns default if not found
        /// </summary>
        public static TaskPaneSettings Load()
        {
            try
            {
                if (!File.Exists(SettingsFilePath))
                {
                    System.Diagnostics.Debug.WriteLine("TaskPane settings file not found, returning default settings");
                    return TaskPaneSettings.CreateDefault();
                }

                string json = File.ReadAllText(SettingsFilePath);
                var settings = JsonSerializer.Deserialize<TaskPaneSettings>(json);

                if (settings == null)
                {
                    System.Diagnostics.Debug.WriteLine("Failed to deserialize TaskPane settings, returning default");
                    return TaskPaneSettings.CreateDefault();
                }

                // Ensure backward compatibility - initialize button dictionaries if they're null
                settings.EnsureInitialized();

                System.Diagnostics.Debug.WriteLine($"TaskPane settings loaded from: {SettingsFilePath}");
                return settings;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Error loading TaskPane settings: {ex.Message}");
                return TaskPaneSettings.CreateDefault();
            }
        }

        /// <summary>
        /// Resets settings to default
        /// </summary>
        public static bool ResetToDefault()
        {
            try
            {
                if (File.Exists(SettingsFilePath))
                {
                    File.Delete(SettingsFilePath);
                }

                return Save(TaskPaneSettings.CreateDefault());
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Error resetting TaskPane settings: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// Gets the path to the settings file
        /// </summary>
        public static string GetSettingsFilePath()
        {
            return SettingsFilePath;
        }
    }
}

