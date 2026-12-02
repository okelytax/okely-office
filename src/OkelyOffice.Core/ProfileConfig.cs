using System;
using System.Collections.Generic;
using System.IO;
using System.Web.Script.Serialization;

namespace OkelyOffice.Core
{
    public sealed class BulletProfilePreset
    {
        public double MarginToBulletCm { get; set; }
        public double BulletToTextCm { get; set; }
    }

    public sealed class ProfileQuickStyleSpec
    {
        public string Name { get; set; }
        public string FontName { get; set; }
        public double? FontSize { get; set; }
        public bool? Bold { get; set; }
        public bool? Italic { get; set; }
        public string FontColorHex { get; set; }
        public string FillColorHex { get; set; }
    }

    /// <summary>
    /// Optional external neutral profile definition. Absent or invalid profiles never impair the core add-in.
    /// </summary>
    public sealed class ProfileConfig
    {
        public string Label { get; set; } = "Neutral Default";
        public string DefaultCurrencySymbol { get; set; } = "$";
        public string PreferredFontFamily { get; set; }
        public double? PreferredBodyFontSizePt { get; set; }
        public ColorPalette Palette { get; set; } = ColorPalette.CreateNeutralDefault();
        public BulletProfilePreset BulletPreset { get; set; }
        public List<ProfileQuickStyleSpec> ExcelQuickStyles { get; set; } = new List<ProfileQuickStyleSpec>();

        public bool IsExternalProfileLoaded { get; private set; }
        public IList<string> ValidationErrors { get; private set; } = new List<string>();

        public bool HasValidBulletPreset =>
            IsExternalProfileLoaded &&
            ValidationErrors.Count == 0 &&
            BulletPreset != null &&
            BulletPreset.MarginToBulletCm >= 0 &&
            BulletPreset.BulletToTextCm >= 0 &&
            BulletPreset.MarginToBulletCm <= 15 &&
            BulletPreset.BulletToTextCm <= 15;

        public bool HasValidExcelQuickStyles =>
            IsExternalProfileLoaded &&
            ValidationErrors.Count == 0 &&
            ExcelQuickStyles != null &&
            ExcelQuickStyles.Count > 0;

        public static ProfileConfig CreateDefault()
        {
            return new ProfileConfig
            {
                Label = "Neutral Default",
                DefaultCurrencySymbol = "$",
                Palette = ColorPalette.CreateNeutralDefault(),
                IsExternalProfileLoaded = false,
                ValidationErrors = new List<string>()
            };
        }

        public static ProfileConfig LoadFromFile(string path)
        {
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
            {
                return CreateDefault();
            }

            try
            {
                string json = File.ReadAllText(path);
                return ParseJson(json);
            }
            catch (Exception ex)
            {
                ProfileConfig fallback = CreateDefault();
                fallback.ValidationErrors.Add("Failed to read profile file: " + ex.Message);
                return fallback;
            }
        }

        public static ProfileConfig ParseJson(string json)
        {
            ProfileConfig fallback = CreateDefault();
            if (string.IsNullOrWhiteSpace(json))
            {
                fallback.ValidationErrors.Add("Profile JSON is empty.");
                return fallback;
            }

            try
            {
                var serializer = new JavaScriptSerializer();
                var raw = serializer.Deserialize<Dictionary<string, object>>(json);
                if (raw == null)
                {
                    fallback.ValidationErrors.Add("Profile JSON root must be an object.");
                    return fallback;
                }

                var candidate = new ProfileConfig
                {
                    Label = GetString(raw, "label") ?? "Custom Profile",
                    DefaultCurrencySymbol = GetString(raw, "defaultCurrencySymbol") ?? "$",
                    PreferredFontFamily = GetString(raw, "preferredFontFamily"),
                    PreferredBodyFontSizePt = GetNullableDouble(raw, "preferredBodyFontSizePt"),
                    Palette = ColorPalette.CreateNeutralDefault(),
                    ExcelQuickStyles = new List<ProfileQuickStyleSpec>()
                };

                var errors = new List<string>();

                if (candidate.DefaultCurrencySymbol.Length == 0 || candidate.DefaultCurrencySymbol.Length > 5)
                {
                    errors.Add("defaultCurrencySymbol must be 1 to 5 characters.");
                }

                if (candidate.PreferredBodyFontSizePt.HasValue &&
                    (candidate.PreferredBodyFontSizePt.Value < 6.0 || candidate.PreferredBodyFontSizePt.Value > 72.0))
                {
                    errors.Add("preferredBodyFontSizePt must be between 6 and 72.");
                }

                if (raw.TryGetValue("palette", out object palObj) && palObj is Dictionary<string, object> palDict)
                {
                    ApplyPaletteField(palDict, "primary", v => candidate.Palette.Primary = v);
                    ApplyPaletteField(palDict, "accent", v => candidate.Palette.Accent = v);
                    ApplyPaletteField(palDict, "highlight", v => candidate.Palette.Highlight = v);
                    ApplyPaletteField(palDict, "darkAccent", v => candidate.Palette.DarkAccent = v);
                    ApplyPaletteField(palDict, "lightAccent", v => candidate.Palette.LightAccent = v);
                    ApplyPaletteField(palDict, "brightAccent", v => candidate.Palette.BrightAccent = v);
                    ApplyPaletteField(palDict, "positive", v => candidate.Palette.Positive = v);
                    ApplyPaletteField(palDict, "negative", v => candidate.Palette.Negative = v);
                    ApplyPaletteField(palDict, "ink", v => candidate.Palette.Ink = v);
                }

                foreach (string palErr in candidate.Palette.Validate())
                {
                    errors.Add(palErr);
                }

                if (raw.TryGetValue("bulletPreset", out object bpObj) && bpObj is Dictionary<string, object> bpDict)
                {
                    double? m = GetNullableDouble(bpDict, "marginToBulletCm");
                    double? g = GetNullableDouble(bpDict, "bulletToTextCm");
                    if (!m.HasValue || !g.HasValue || m.Value < 0 || g.Value < 0 || m.Value > 15 || g.Value > 15)
                    {
                        errors.Add("bulletPreset requires non-negative marginToBulletCm and bulletToTextCm (<= 15 cm).");
                    }
                    else
                    {
                        candidate.BulletPreset = new BulletProfilePreset
                        {
                            MarginToBulletCm = m.Value,
                            BulletToTextCm = g.Value
                        };
                    }
                }

                if (raw.TryGetValue("excelQuickStyles", out object qsObj) && qsObj is object[] qsArr)
                {
                    foreach (object item in qsArr)
                    {
                        if (!(item is Dictionary<string, object> specDict))
                        {
                            errors.Add("Each excelQuickStyles entry must be an object.");
                            continue;
                        }
                        string name = GetString(specDict, "name");
                        if (string.IsNullOrWhiteSpace(name))
                        {
                            errors.Add("excelQuickStyles entry missing name.");
                            continue;
                        }
                        var spec = new ProfileQuickStyleSpec
                        {
                            Name = name.Trim(),
                            FontName = GetString(specDict, "fontName"),
                            FontSize = GetNullableDouble(specDict, "fontSize"),
                            Bold = GetNullableBool(specDict, "bold"),
                            Italic = GetNullableBool(specDict, "italic"),
                            FontColorHex = GetString(specDict, "fontColorHex"),
                            FillColorHex = GetString(specDict, "fillColorHex")
                        };
                        if (!string.IsNullOrEmpty(spec.FontColorHex) && !ColorPalette.TryParseHex(spec.FontColorHex, out _))
                        {
                            errors.Add($"Invalid fontColorHex on quick style '{spec.Name}'.");
                        }
                        if (!string.IsNullOrEmpty(spec.FillColorHex) && !ColorPalette.TryParseHex(spec.FillColorHex, out _))
                        {
                            errors.Add($"Invalid fillColorHex on quick style '{spec.Name}'.");
                        }
                        candidate.ExcelQuickStyles.Add(spec);
                    }
                }

                if (errors.Count > 0)
                {
                    fallback.ValidationErrors = errors;
                    return fallback;
                }

                candidate.IsExternalProfileLoaded = true;
                candidate.ValidationErrors = errors;
                return candidate;
            }
            catch (Exception ex)
            {
                fallback.ValidationErrors.Add("Invalid profile JSON: " + ex.Message);
                return fallback;
            }
        }

        private static void ApplyPaletteField(Dictionary<string, object> dict, string key, Action<string> setter)
        {
            string val = GetString(dict, key);
            if (val != null)
            {
                setter(val);
            }
        }

        private static string GetString(Dictionary<string, object> dict, string key)
        {
            if (dict.TryGetValue(key, out object value) && value != null)
            {
                return value.ToString().Trim();
            }
            return null;
        }

        private static double? GetNullableDouble(Dictionary<string, object> dict, string key)
        {
            if (!dict.TryGetValue(key, out object value) || value == null)
            {
                return null;
            }
            if (double.TryParse(value.ToString(), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out double d) && !double.IsNaN(d) && !double.IsInfinity(d))
            {
                return d;
            }
            return null;
        }

        private static bool? GetNullableBool(Dictionary<string, object> dict, string key)
        {
            if (!dict.TryGetValue(key, out object value) || value == null)
            {
                return null;
            }
            if (value is bool b)
            {
                return b;
            }
            if (bool.TryParse(value.ToString(), out bool parsed))
            {
                return parsed;
            }
            return null;
        }
    }
}
