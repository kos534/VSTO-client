using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;

namespace my_addin.Core
{
    /// <summary>
    /// Manages company/user-specific color palette templates with CSV support
    /// </summary>
    public class CompanyTemplateManager
    {
        private const string TEMPLATES_DIR = "CompanyTemplates";
        private const string CSV_EXTENSION = ".csv";
        private const string JSON_EXTENSION = ".json";

        /// <summary>
        /// Represents a company template with metadata
        /// </summary>
        public class CompanyTemplate
        {
            public string CompanyName { get; set; }
            public string UserName { get; set; }
            public string TemplateName { get; set; }
            public DateTime CreatedDate { get; set; }
            public DateTime ModifiedDate { get; set; }
            public List<string> Colors { get; set; } = new List<string>();
            public string Description { get; set; }
            public bool IsDefault { get; set; }
        }

        /// <summary>
        /// Gets the templates directory path
        /// </summary>
        public static string GetTemplatesDirectory()
        {
            string baseDir = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            string addinDir = Path.Combine(baseDir, "my-addin");
            string templatesDir = Path.Combine(addinDir, TEMPLATES_DIR);
            
            try 
            { 
                if (!Directory.Exists(templatesDir)) 
                    Directory.CreateDirectory(templatesDir); 
            } 
            catch { }
            
            return templatesDir;
        }

        /// <summary>
        /// Gets the CSV file path for a company template
        /// </summary>
        public static string GetCsvFilePath(string companyName, string templateName)
        {
            string templatesDir = GetTemplatesDirectory();
            string fileName = $"{SanitizeFileName(companyName)}_{SanitizeFileName(templateName)}{CSV_EXTENSION}";
            return Path.Combine(templatesDir, fileName);
        }

        /// <summary>
        /// Gets the JSON file path for a company template
        /// </summary>
        public static string GetJsonFilePath(string companyName, string templateName)
        {
            string templatesDir = GetTemplatesDirectory();
            string fileName = $"{SanitizeFileName(companyName)}_{SanitizeFileName(templateName)}{JSON_EXTENSION}";
            return Path.Combine(templatesDir, fileName);
        }

        /// <summary>
        /// Sanitizes a string to be used as a filename
        /// </summary>
        private static string SanitizeFileName(string input)
        {
            if (string.IsNullOrWhiteSpace(input))
                return "Default";
            
            var invalidChars = Path.GetInvalidFileNameChars();
            var sanitized = new StringBuilder();
            
            foreach (char c in input)
            {
                if (invalidChars.Contains(c))
                    sanitized.Append('_');
                else
                    sanitized.Append(c);
            }
            
            return sanitized.ToString().Trim();
        }

        /// <summary>
        /// Saves a company template as both CSV and JSON
        /// </summary>
        public static bool SaveCompanyTemplate(CompanyTemplate template)
        {
            try
            {
                // Save as CSV for easy color code specification
                SaveAsCsv(template);
                
                // Save as JSON for metadata and full functionality
                SaveAsJson(template);
                
                return true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Failed to save company template: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// Saves template as CSV file with color codes
        /// </summary>
        private static void SaveAsCsv(CompanyTemplate template)
        {
            string csvPath = GetCsvFilePath(template.CompanyName, template.TemplateName);
            
            var csvLines = new List<string>
            {
                "# Company Color Palette Template",
                $"# Company: {template.CompanyName}",
                $"# Template: {template.TemplateName}",
                $"# Created: {template.CreatedDate:yyyy-MM-dd HH:mm:ss}",
                $"# Modified: {template.ModifiedDate:yyyy-MM-dd HH:mm:ss}",
                $"# Description: {template.Description ?? ""}",
                "# Color Codes (one per line):"
            };
            
            // Add color codes
            csvLines.AddRange(template.Colors);
            
            File.WriteAllLines(csvPath, csvLines, Encoding.UTF8);
        }

        /// <summary>
        /// Saves template as JSON file with full metadata
        /// </summary>
        private static void SaveAsJson(CompanyTemplate template)
        {
            string jsonPath = GetJsonFilePath(template.CompanyName, template.TemplateName);
            
            var json = new StringBuilder();
            json.AppendLine("{");
            json.AppendLine($"  \"CompanyName\": \"{EscapeJson(template.CompanyName)}\",");
            json.AppendLine($"  \"UserName\": \"{EscapeJson(template.UserName)}\",");
            json.AppendLine($"  \"TemplateName\": \"{EscapeJson(template.TemplateName)}\",");
            json.AppendLine($"  \"CreatedDate\": \"{template.CreatedDate:yyyy-MM-ddTHH:mm:ss}\",");
            json.AppendLine($"  \"ModifiedDate\": \"{template.ModifiedDate:yyyy-MM-ddTHH:mm:ss}\",");
            json.AppendLine($"  \"Description\": \"{EscapeJson(template.Description ?? "")}\",");
            json.AppendLine($"  \"IsDefault\": {template.IsDefault.ToString().ToLower()},");
            json.AppendLine("  \"Colors\": [");
            
            for (int i = 0; i < template.Colors.Count; i++)
            {
                json.Append($"    \"{EscapeJson(template.Colors[i])}\"");
                if (i < template.Colors.Count - 1)
                    json.AppendLine(",");
                else
                    json.AppendLine();
            }
            
            json.AppendLine("  ]");
            json.AppendLine("}");
            
            File.WriteAllText(jsonPath, json.ToString(), Encoding.UTF8);
        }

        /// <summary>
        /// Escapes JSON string values
        /// </summary>
        private static string EscapeJson(string input)
        {
            if (string.IsNullOrEmpty(input))
                return "";
            
            return input.Replace("\\", "\\\\")
                       .Replace("\"", "\\\"")
                       .Replace("\n", "\\n")
                       .Replace("\r", "\\r")
                       .Replace("\t", "\\t");
        }

        /// <summary>
        /// Loads a company template from CSV file
        /// </summary>
        public static CompanyTemplate LoadFromCsv(string companyName, string templateName)
        {
            try
            {
                string csvPath = GetCsvFilePath(companyName, templateName);
                if (!File.Exists(csvPath))
                    return null;

                var lines = File.ReadAllLines(csvPath, Encoding.UTF8);
                var colors = new List<string>();
                
                foreach (var line in lines)
                {
                    var trimmed = line.Trim();
                    if (!string.IsNullOrWhiteSpace(trimmed) && !trimmed.StartsWith("#"))
                    {
                        colors.Add(trimmed);
                    }
                }

                return new CompanyTemplate
                {
                    CompanyName = companyName,
                    TemplateName = templateName,
                    Colors = colors,
                    ModifiedDate = File.GetLastWriteTime(csvPath)
                };
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Failed to load CSV template: {ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// Loads a company template from JSON file
        /// </summary>
        public static CompanyTemplate LoadFromJson(string companyName, string templateName)
        {
            try
            {
                string jsonPath = GetJsonFilePath(companyName, templateName);
                if (!File.Exists(jsonPath))
                    return null;

                // Simple JSON parsing (for production, consider using Newtonsoft.Json)
                var jsonContent = File.ReadAllText(jsonPath, Encoding.UTF8);
                return ParseJsonTemplate(jsonContent);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Failed to load JSON template: {ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// Simple JSON parser for template files
        /// </summary>
        private static CompanyTemplate ParseJsonTemplate(string json)
        {
            var template = new CompanyTemplate();
            
            // Extract basic properties using simple string parsing
            template.CompanyName = ExtractJsonValue(json, "CompanyName");
            template.UserName = ExtractJsonValue(json, "UserName");
            template.TemplateName = ExtractJsonValue(json, "TemplateName");
            template.Description = ExtractJsonValue(json, "Description");
            
            // Parse dates
            var createdStr = ExtractJsonValue(json, "CreatedDate");
            if (DateTime.TryParse(createdStr, out DateTime created))
                template.CreatedDate = created;
            
            var modifiedStr = ExtractJsonValue(json, "ModifiedDate");
            if (DateTime.TryParse(modifiedStr, out DateTime modified))
                template.ModifiedDate = modified;
            
            // Parse colors array
            var colorsStart = json.IndexOf("\"Colors\": [") + 11;
            var colorsEnd = json.IndexOf("]", colorsStart);
            if (colorsStart > 10 && colorsEnd > colorsStart)
            {
                var colorsSection = json.Substring(colorsStart, colorsEnd - colorsStart);
                var colorLines = colorsSection.Split(',');
                
                foreach (var line in colorLines)
                {
                    var color = line.Trim().Trim('"', ' ', '\n', '\r', '\t');
                    if (!string.IsNullOrWhiteSpace(color))
                    {
                        template.Colors.Add(color);
                    }
                }
            }
            
            return template;
        }

        /// <summary>
        /// Extracts a JSON value by key
        /// </summary>
        private static string ExtractJsonValue(string json, string key)
        {
            var pattern = $"\"{key}\": \"";
            var start = json.IndexOf(pattern);
            if (start == -1) return "";
            
            start += pattern.Length;
            var end = json.IndexOf("\"", start);
            if (end == -1) return "";
            
            return json.Substring(start, end - start);
        }

        /// <summary>
        /// Gets all available company templates
        /// </summary>
        public static List<CompanyTemplate> GetAllTemplates()
        {
            var templates = new List<CompanyTemplate>();
            
            try
            {
                string templatesDir = GetTemplatesDirectory();
                if (!Directory.Exists(templatesDir))
                    return templates;

                var jsonFiles = Directory.GetFiles(templatesDir, $"*{JSON_EXTENSION}");
                
                foreach (var file in jsonFiles)
                {
                    try
                    {
                        var jsonContent = File.ReadAllText(file, Encoding.UTF8);
                        var template = ParseJsonTemplate(jsonContent);
                        if (template != null)
                        {
                            templates.Add(template);
                        }
                    }
                    catch { }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Failed to get all templates: {ex.Message}");
            }
            
            return templates.OrderBy(t => t.CompanyName).ThenBy(t => t.TemplateName).ToList();
        }

        /// <summary>
        /// Deletes a company template
        /// </summary>
        public static bool DeleteTemplate(string companyName, string templateName)
        {
            try
            {
                string csvPath = GetCsvFilePath(companyName, templateName);
                string jsonPath = GetJsonFilePath(companyName, templateName);
                
                bool deleted = false;
                
                if (File.Exists(csvPath))
                {
                    File.Delete(csvPath);
                    deleted = true;
                }
                
                if (File.Exists(jsonPath))
                {
                    File.Delete(jsonPath);
                    deleted = true;
                }
                
                return deleted;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Failed to delete template: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// Converts a CompanyTemplate to ColorPaletteDefinition
        /// </summary>
        public static ColorPaletteDefinition ToColorPaletteDefinition(CompanyTemplate template)
        {
            return new ColorPaletteDefinition
            {
                Name = $"{template.CompanyName} - {template.TemplateName}",
                Colors = new List<string>(template.Colors)
            };
        }

        /// <summary>
        /// Converts a ColorPaletteDefinition to CompanyTemplate
        /// </summary>
        public static CompanyTemplate FromColorPaletteDefinition(ColorPaletteDefinition palette, string companyName, string templateName, string userName = "")
        {
            return new CompanyTemplate
            {
                CompanyName = companyName,
                UserName = userName,
                TemplateName = templateName,
                Colors = new List<string>(palette.Colors),
                CreatedDate = DateTime.Now,
                ModifiedDate = DateTime.Now,
                Description = $"Template created from {palette.Name}"
            };
        }
    }
}
