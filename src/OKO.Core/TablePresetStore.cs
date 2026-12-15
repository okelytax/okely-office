using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Web.Script.Serialization;

namespace OKO.Core
{
    /// <summary>
    /// Atomic per-user JSON storage for saved toolbar Table Presets (<c>table-presets.json</c>),
    /// per-host default table assignments, and cross-application Copy/Paste Table Format (<c>table-clipboard.json</c>).
    /// </summary>
    public sealed class TablePresetStore
    {
        public const int MaxImportFileBytes = 256 * 1024;

        private readonly string _dataDirectory;
        private readonly string _libraryPath;
        private readonly string _clipboardPath;

        public TablePresetStore(string dataDirectory = null)
        {
            _dataDirectory = string.IsNullOrWhiteSpace(dataDirectory)
                ? SettingsStore.GetDefaultDataDirectory()
                : dataDirectory;
            _libraryPath = Path.Combine(_dataDirectory, "table-presets.json");
            _clipboardPath = Path.Combine(_dataDirectory, "table-clipboard.json");
        }

        public string DataDirectory => _dataDirectory;
        public string LibraryFilePath => _libraryPath;
        public string ClipboardFilePath => _clipboardPath;

        public TablePresetLibrary LoadLibrary()
        {
            try
            {
                if (!File.Exists(_libraryPath))
                {
                    return new TablePresetLibrary();
                }
                string json = File.ReadAllText(_libraryPath, Encoding.UTF8);
                var ser = new JavaScriptSerializer { MaxJsonLength = 4 * 1024 * 1024 };
                var lib = ser.Deserialize<TablePresetLibrary>(json) ?? new TablePresetLibrary();
                NormalizeLibrary(lib);
                return lib;
            }
            catch
            {
                return new TablePresetLibrary();
            }
        }

        public void SaveLibrary(TablePresetLibrary library)
        {
            if (library == null) throw new ArgumentNullException(nameof(library));
            NormalizeLibrary(library);
            var ser = new JavaScriptSerializer { MaxJsonLength = 4 * 1024 * 1024 };
            string json = ser.Serialize(library);
            WriteFileAtomic(_libraryPath, json);
        }

        public TableFormatPreset UpsertPreset(TableFormatPreset preset)
        {
            if (preset == null) throw new ArgumentNullException(nameof(preset));
            if (string.IsNullOrWhiteSpace(preset.Name))
            {
                throw new ArgumentException("Preset name cannot be empty.", nameof(preset));
            }

            TablePresetLibrary lib = LoadLibrary();
            TableFormatPreset copy = preset.Clone();
            copy.Name = copy.Name.Trim();
            if (string.IsNullOrWhiteSpace(copy.CapturedUtc))
            {
                copy.CapturedUtc = DateTimeOffset.UtcNow.ToString("yyyy-MM-ddTHH:mm:ssZ");
            }

            // Match by existing Id first, or case-insensitive Name
            int existingIdx = -1;
            if (!string.IsNullOrWhiteSpace(copy.Id))
            {
                existingIdx = lib.Presets.FindIndex(p => string.Equals(p.Id, copy.Id, StringComparison.OrdinalIgnoreCase));
            }
            if (existingIdx < 0)
            {
                existingIdx = lib.Presets.FindIndex(p => string.Equals(p.Name, copy.Name, StringComparison.OrdinalIgnoreCase));
            }

            if (existingIdx >= 0)
            {
                copy.Id = lib.Presets[existingIdx].Id;
                lib.Presets[existingIdx] = copy;
            }
            else
            {
                if (string.IsNullOrWhiteSpace(copy.Id))
                {
                    copy.Id = BuildPresetId(copy.Name);
                }
                lib.Presets.Add(copy);
            }

            SaveLibrary(lib);
            return copy;
        }

        public bool RenamePreset(string presetId, string newName, out string error)
        {
            error = null;
            if (string.IsNullOrWhiteSpace(presetId) || string.IsNullOrWhiteSpace(newName))
            {
                error = "Enter a non-empty preset name.";
                return false;
            }
            string clean = newName.Trim();
            TablePresetLibrary lib = LoadLibrary();
            TableFormatPreset target = lib.FindById(presetId);
            if (target == null)
            {
                error = "The selected preset no longer exists.";
                return false;
            }
            if (lib.Presets.Exists(p => !string.Equals(p.Id, presetId, StringComparison.OrdinalIgnoreCase) &&
                                        string.Equals(p.Name, clean, StringComparison.OrdinalIgnoreCase)))
            {
                error = $"A preset named '{clean}' already exists.";
                return false;
            }
            target.Name = clean;
            SaveLibrary(lib);
            return true;
        }

        public bool DeletePreset(string presetId)
        {
            if (string.IsNullOrWhiteSpace(presetId)) return false;
            TablePresetLibrary lib = LoadLibrary();
            int removed = lib.Presets.RemoveAll(p => string.Equals(p.Id, presetId, StringComparison.OrdinalIgnoreCase));
            if (removed == 0) return false;

            foreach (TableHostKind host in new[] { TableHostKind.Outlook, TableHostKind.Word, TableHostKind.PowerPoint })
            {
                if (string.Equals(lib.GetDefaultId(host), presetId, StringComparison.OrdinalIgnoreCase))
                {
                    lib.SetDefaultId(host, string.Empty);
                }
            }
            SaveLibrary(lib);
            return true;
        }

        public TableFormatPreset GetDefaultPreset(TableHostKind host)
        {
            TablePresetLibrary lib = LoadLibrary();
            string id = lib.GetDefaultId(host);
            return string.IsNullOrWhiteSpace(id) ? null : lib.FindById(id);
        }

        public string GetDefaultPresetName(TableHostKind host)
        {
            TableFormatPreset p = GetDefaultPreset(host);
            return p != null ? p.Name : "Built-in OKO Default";
        }

        public void SetDefaultPreset(string presetId, bool setOutlook, bool setWord, bool setPowerPoint)
        {
            TablePresetLibrary lib = LoadLibrary();
            string cleanId = string.IsNullOrWhiteSpace(presetId) ? string.Empty : presetId.Trim();
            if (cleanId.Length > 0 && lib.FindById(cleanId) == null)
            {
                throw new InvalidOperationException("Selected preset was not found in the preset library.");
            }
            if (setOutlook) lib.SetDefaultId(TableHostKind.Outlook, cleanId);
            if (setWord) lib.SetDefaultId(TableHostKind.Word, cleanId);
            if (setPowerPoint) lib.SetDefaultId(TableHostKind.PowerPoint, cleanId);
            SaveLibrary(lib);
        }

        public void SaveClipboardPreset(TableFormatPreset preset)
        {
            if (preset == null) throw new ArgumentNullException(nameof(preset));
            var ser = new JavaScriptSerializer { MaxJsonLength = 4 * 1024 * 1024 };
            string json = ser.Serialize(preset);
            WriteFileAtomic(_clipboardPath, json);
        }

        public TableFormatPreset LoadClipboardPreset()
        {
            try
            {
                if (!File.Exists(_clipboardPath)) return null;
                string json = File.ReadAllText(_clipboardPath, Encoding.UTF8);
                var ser = new JavaScriptSerializer { MaxJsonLength = 4 * 1024 * 1024 };
                var preset = ser.Deserialize<TableFormatPreset>(json);
                if (preset == null) return null;
                NormalizePreset(preset);
                return preset;
            }
            catch
            {
                return null;
            }
        }

        public void ExportPresetToFile(TableFormatPreset preset, string destinationPath)
        {
            if (preset == null) throw new ArgumentNullException(nameof(preset));
            if (string.IsNullOrWhiteSpace(destinationPath)) throw new ArgumentException("Export path is empty.", nameof(destinationPath));
            var ser = new JavaScriptSerializer { MaxJsonLength = 4 * 1024 * 1024 };
            string json = ser.Serialize(preset);
            WriteFileAtomic(destinationPath, json);
        }

        public bool ImportPresetFromFile(string sourcePath, out TableFormatPreset imported, out string error)
        {
            imported = null;
            error = null;
            if (string.IsNullOrWhiteSpace(sourcePath) || !File.Exists(sourcePath))
            {
                error = "The selected preset file could not be found.";
                return false;
            }
            try
            {
                var info = new FileInfo(sourcePath);
                if (info.Length == 0 || info.Length > MaxImportFileBytes)
                {
                    error = $"Preset JSON must be non-empty and under {MaxImportFileBytes / 1024} KB.";
                    return false;
                }
                byte[] bytes = File.ReadAllBytes(sourcePath);
                for (int i = 0; i < bytes.Length; i++)
                {
                    if (bytes[i] == 0)
                    {
                        error = "The selected file does not appear to be valid UTF-8 JSON.";
                        return false;
                    }
                }
                string json = Encoding.UTF8.GetString(bytes);
                var ser = new JavaScriptSerializer { MaxJsonLength = 4 * 1024 * 1024 };
                TableFormatPreset parsed = ser.Deserialize<TableFormatPreset>(json);
                if (parsed == null || string.IsNullOrWhiteSpace(parsed.Name))
                {
                    error = "Preset JSON is missing a valid preset Name.";
                    return false;
                }
                NormalizePreset(parsed);
                imported = UpsertPreset(parsed);
                return true;
            }
            catch (Exception ex)
            {
                error = "Could not import table preset JSON: " + ex.Message;
                return false;
            }
        }

        private static string BuildPresetId(string name)
        {
            var sb = new StringBuilder();
            foreach (char c in (name ?? string.Empty).ToLowerInvariant())
            {
                if ((c >= 'a' && c <= 'z') || (c >= '0' && c <= '9')) sb.Append(c);
                else if (sb.Length > 0 && sb[sb.Length - 1] != '-') sb.Append('-');
                if (sb.Length >= 24) break;
            }
            string slug = sb.ToString().Trim('-');
            if (slug.Length == 0) slug = "preset";
            return slug + "-" + Guid.NewGuid().ToString("N").Substring(0, 6);
        }

        private static void NormalizeLibrary(TablePresetLibrary lib)
        {
            if (lib.Presets == null) lib.Presets = new List<TableFormatPreset>();
            lib.Presets.RemoveAll(p => p == null || string.IsNullOrWhiteSpace(p.Name));
            foreach (TableFormatPreset p in lib.Presets)
            {
                NormalizePreset(p);
                if (string.IsNullOrWhiteSpace(p.Id)) p.Id = BuildPresetId(p.Name);
            }
            // Clear dangling host defaults
            foreach (TableHostKind host in new[] { TableHostKind.Outlook, TableHostKind.Word, TableHostKind.PowerPoint })
            {
                string defId = lib.GetDefaultId(host);
                if (!string.IsNullOrWhiteSpace(defId) && lib.FindById(defId) == null)
                {
                    lib.SetDefaultId(host, string.Empty);
                }
            }
        }

        private static void NormalizePreset(TableFormatPreset p)
        {
            if (p.Borders == null) p.Borders = new TableBordersSpec();
            if (p.HeaderRow == null) p.HeaderRow = new TableZoneSpec();
            if (p.BodyOddRow == null) p.BodyOddRow = new TableZoneSpec();
            if (p.Options == null) p.Options = new TableApplyOptions();
        }

        private static void WriteFileAtomic(string path, string content)
        {
            string dir = Path.GetDirectoryName(path);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
            {
                Directory.CreateDirectory(dir);
            }
            string temp = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                File.WriteAllText(temp, content, new UTF8Encoding(false));
                if (File.Exists(path))
                {
                    File.Replace(temp, path, null);
                }
                else
                {
                    File.Move(temp, path);
                }
            }
            finally
            {
                try { if (File.Exists(temp)) File.Delete(temp); } catch { }
            }
        }
    }
}
