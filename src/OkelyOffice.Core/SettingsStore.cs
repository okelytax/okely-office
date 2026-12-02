using System;
using System.IO;
using System.Web.Script.Serialization;

namespace OkelyOffice.Core
{
    public sealed class OkelySettings
    {
        public bool ExcelZuluUtc { get; set; } = false;
        public bool ExcelWrapText { get; set; } = false;
        public bool ExcelShowSeparateStyleShortcuts { get; set; } = false;
        public bool ExcelFullRightClickMenus { get; set; } = true;
        public bool OutlookZuluUtc { get; set; } = false;
        public string ProfilePath { get; set; } = string.Empty;
    }

    /// <summary>
    /// Isolated per-user JSON preference store under %LOCALAPPDATA%\OkelyOffice (or an injected disposable path).
    /// Never modifies Office registry policies or live user profiles.
    /// </summary>
    public sealed class SettingsStore
    {
        private readonly string _settingsFilePath;

        public SettingsStore(string settingsDirectory = null)
        {
            string dir = string.IsNullOrWhiteSpace(settingsDirectory)
                ? GetDefaultDataDirectory()
                : settingsDirectory;
            _settingsFilePath = Path.Combine(dir, "settings.json");
        }

        public string SettingsFilePath => _settingsFilePath;

        public static string GetDefaultDataDirectory()
        {
            string overrideDir = Environment.GetEnvironmentVariable("OKELY_OFFICE_DATA_DIR");
            if (!string.IsNullOrWhiteSpace(overrideDir))
            {
                return overrideDir;
            }
            string localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            return Path.Combine(localAppData, "OkelyOffice");
        }

        public OkelySettings Load()
        {
            try
            {
                if (!File.Exists(_settingsFilePath))
                {
                    return new OkelySettings();
                }
                string json = File.ReadAllText(_settingsFilePath);
                var serializer = new JavaScriptSerializer();
                return serializer.Deserialize<OkelySettings>(json) ?? new OkelySettings();
            }
            catch
            {
                return new OkelySettings();
            }
        }

        public void Save(OkelySettings settings)
        {
            if (settings == null)
            {
                throw new ArgumentNullException(nameof(settings));
            }
            string dir = Path.GetDirectoryName(_settingsFilePath);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
            {
                Directory.CreateDirectory(dir);
            }
            var serializer = new JavaScriptSerializer();
            string json = serializer.Serialize(settings);
            File.WriteAllText(_settingsFilePath, json);
        }

        public ProfileConfig LoadActiveProfile(OkelySettings settings = null)
        {
            OkelySettings effective = settings ?? Load();
            if (!string.IsNullOrWhiteSpace(effective.ProfilePath))
            {
                return ProfileConfig.LoadFromFile(effective.ProfilePath);
            }
            string defaultProfile = Path.Combine(Path.GetDirectoryName(_settingsFilePath) ?? string.Empty, "profile.json");
            if (File.Exists(defaultProfile))
            {
                return ProfileConfig.LoadFromFile(defaultProfile);
            }
            return ProfileConfig.CreateDefault();
        }
    }
}
