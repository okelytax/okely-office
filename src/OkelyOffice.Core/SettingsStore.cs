using System;
using System.IO;
using System.Web.Script.Serialization;

namespace OkelyOffice.Core
{
    public sealed class OkelySettings
    {
        public bool ExcelZuluUtc { get; set; } = false;
        public bool ExcelWrapText { get; set; } = true;
        public bool ExcelReplaceMatchingFormats { get; set; } = false;
        public bool ExcelReplaceAllSheets { get; set; } = false;
        public string ExcelFinanceFormatMode { get; set; } = string.Empty;
        public bool OutlookZuluUtc { get; set; } = false;
        public string OutlookRespondPromptLabel { get; set; } = string.Empty;
        public string OutlookReviewDraftPromptLabel { get; set; } = string.Empty;
        public string OutlookChangeDraftPromptLabel { get; set; } = string.Empty;
        public string ProfilePath { get; set; } = string.Empty;
    }

    /// <summary>
    /// Isolated per-user JSON preference store under %LOCALAPPDATA%\OkelyOffice (or an injected disposable path).
    /// Also discovers optional external profile definitions (OfficeProfile.ini or profile.json).
    /// Never modifies Office registry policies or live user profiles.
    /// </summary>
    public sealed class SettingsStore
    {
        private readonly string _settingsFilePath;
        private readonly bool _isCustomDirectory;

        public SettingsStore(string settingsDirectory = null)
        {
            bool envOverride = !string.IsNullOrWhiteSpace(Environment.GetEnvironmentVariable("OKELY_OFFICE_DATA_DIR"));
            _isCustomDirectory = !string.IsNullOrWhiteSpace(settingsDirectory) || envOverride;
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

        public static string GetLegacyIniProfilePath()
        {
            string appData = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
            return Path.Combine(appData, "Okely", "OfficeFormaters", "OfficeProfile.ini");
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
            // 1. Explicit environment override (useful for isolated integration tests and enterprise deployment)
            string envProfile = Environment.GetEnvironmentVariable("OKELY_OFFICE_PROFILE_PATH");
            if (!string.IsNullOrWhiteSpace(envProfile) && File.Exists(envProfile))
            {
                return ProfileConfig.LoadFromFile(envProfile);
            }

            // 2. Explicit setting in settings.json
            OkelySettings effective = settings ?? Load();
            if (!string.IsNullOrWhiteSpace(effective.ProfilePath))
            {
                return ProfileConfig.LoadFromFile(effective.ProfilePath);
            }

            // 3. profile.json or OfficeProfile.ini inside the active data directory
            string dir = Path.GetDirectoryName(_settingsFilePath) ?? string.Empty;
            string defaultJson = Path.Combine(dir, "profile.json");
            if (File.Exists(defaultJson))
            {
                return ProfileConfig.LoadFromFile(defaultJson);
            }
            string localIni = Path.Combine(dir, "OfficeProfile.ini");
            if (File.Exists(localIni))
            {
                return ProfileConfig.LoadFromFile(localIni);
            }

            // 4. Roaming %APPDATA%\Okely\OfficeFormaters\OfficeProfile.ini (skipped in isolated test directories)
            if (!_isCustomDirectory)
            {
                string roamingIni = GetLegacyIniProfilePath();
                if (File.Exists(roamingIni))
                {
                    return ProfileConfig.LoadFromFile(roamingIni);
                }
            }

            return ProfileConfig.CreateDefault();
        }
    }
}
