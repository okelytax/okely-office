using System;
using System.Collections.Generic;
using System.Globalization;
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
    /// Optional external profile definition supporting both JSON (%LOCALAPPDATA%\OkelyOffice\profile.json)
    /// and INI (%APPDATA%\Okely\OfficeFormaters\OfficeProfile.ini, Schema=1).
    /// Absent or invalid profiles never impair the core application; Brand/Profile Ribbon controls stay hidden until a valid profile is loaded.
    /// </summary>
    public sealed class ProfileConfig
    {
        public string Label { get; set; } = "Profile Colours";
        public string SourcePath { get; private set; }
        public string DefaultCurrencySymbol { get; set; } = "$";
        public string PreferredFontFamily { get; set; }
        public double? PreferredBodyFontSizePt { get; set; }
        public ColorPalette Palette { get; set; } = ColorPalette.CreateNeutralDefault();
        public Dictionary<SwatchKind, string> SwatchLabels { get; set; } = CreateDefaultSwatchLabels();
        public BulletProfilePreset BulletPreset { get; set; }
        public List<ProfileQuickStyleSpec> ExcelQuickStyles { get; set; } = new List<ProfileQuickStyleSpec>();

        // Optional Outlook draft & approval styling keys (safe neutral defaults when absent)
        public string TableHeaderHex { get; set; } = "#1E3A5F";
        public string TableHeaderTextHex { get; set; } = "#FFFFFF";
        public string TableGridHex { get; set; } = "#CBD5E1";
        public string PaperHex { get; set; } = "#FFFFFF";
        public string ApprovalGreeting { get; set; } = "Hi";
        public string ApprovalColourHex { get; set; } = "#1E3A5F";
        public string ApprovalBccPlaceholder { get; set; } = string.Empty;

        public bool IsExternalProfileLoaded { get; private set; }
        public IList<string> ValidationErrors { get; private set; } = new List<string>();

        /// <summary>
        /// True only when a valid external profile (.json or .ini) was successfully parsed with zero validation errors.
        /// Controls visibility of Brand Mode, Brand Colours, Profile bullet default, and Profile Quick Styles.
        /// </summary>
        public bool HasBrandProfile => IsExternalProfileLoaded && ValidationErrors.Count == 0;

        public bool HasValidBulletPreset =>
            HasBrandProfile &&
            BulletPreset != null &&
            BulletPreset.MarginToBulletCm >= 0 &&
            BulletPreset.BulletToTextCm >= 0 &&
            BulletPreset.MarginToBulletCm <= 15 &&
            BulletPreset.BulletToTextCm <= 15;

        public bool HasValidExcelQuickStyles =>
            HasBrandProfile &&
            ExcelQuickStyles != null &&
            ExcelQuickStyles.Count > 0;

        public string GetSwatchLabel(SwatchKind kind)
        {
            if (SwatchLabels != null && SwatchLabels.TryGetValue(kind, out string label) && !string.IsNullOrWhiteSpace(label))
            {
                return label;
            }
            return DefaultSwatchLabel(kind);
        }

        public static Dictionary<SwatchKind, string> CreateDefaultSwatchLabels()
        {
            return new Dictionary<SwatchKind, string>
            {
                { SwatchKind.Primary, "Primary" },
                { SwatchKind.Accent, "Accent" },
                { SwatchKind.Highlight, "Highlight" },
                { SwatchKind.DarkAccent, "Dark accent" },
                { SwatchKind.LightAccent, "Light accent" },
                { SwatchKind.BrightAccent, "Bright accent" },
                { SwatchKind.Positive, "Positive" },
                { SwatchKind.Negative, "Negative" },
                { SwatchKind.Ink, "Ink" }
            };
        }

        private static string DefaultSwatchLabel(SwatchKind kind)
        {
            switch (kind)
            {
                case SwatchKind.Primary: return "Primary";
                case SwatchKind.Accent: return "Accent";
                case SwatchKind.Highlight: return "Highlight";
                case SwatchKind.DarkAccent: return "Dark accent";
                case SwatchKind.LightAccent: return "Light accent";
                case SwatchKind.BrightAccent: return "Bright accent";
                case SwatchKind.Positive: return "Positive";
                case SwatchKind.Negative: return "Negative";
                case SwatchKind.Ink: return "Ink";
                default: return kind.ToString();
            }
        }

        public static ProfileConfig CreateDefault()
        {
            return new ProfileConfig
            {
                Label = "Neutral Default",
                DefaultCurrencySymbol = "$",
                Palette = ColorPalette.CreateNeutralDefault(),
                SwatchLabels = CreateDefaultSwatchLabels(),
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
                string content = File.ReadAllText(path);
                string ext = Path.GetExtension(path) ?? string.Empty;
                ProfileConfig parsed;
                if (string.Equals(ext, ".ini", StringComparison.OrdinalIgnoreCase) ||
                    (!content.TrimStart().StartsWith("{", StringComparison.Ordinal) && content.Contains("=")))
                {
                    parsed = ParseIni(content);
                }
                else
                {
                    parsed = ParseJson(content);
                }
                if (parsed.IsExternalProfileLoaded)
                {
                    parsed.SourcePath = path;
                }
                return parsed;
            }
            catch (Exception ex)
            {
                ProfileConfig fallback = CreateDefault();
                fallback.ValidationErrors.Add("Failed to read profile file: " + ex.Message);
                return fallback;
            }
        }

        /// <summary>
        /// Parses an OfficeProfile.ini file (Schema=1, ProfileLabel, Label.*, Colour.*, BulletIndentCm,
        /// MailFont, MailFontSize, TableHeader, TableHeaderText, TableGrid, ApprovalGreeting, ApprovalColour, ApprovalBccPlaceholder).
        /// </summary>
        public static ProfileConfig ParseIni(string iniText)
        {
            ProfileConfig fallback = CreateDefault();
            if (string.IsNullOrWhiteSpace(iniText))
            {
                fallback.ValidationErrors.Add("Profile INI is empty.");
                return fallback;
            }

            var values = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            using (var reader = new StringReader(iniText))
            {
                string line;
                while ((line = reader.ReadLine()) != null)
                {
                    string trimmed = line.Trim();
                    if (trimmed.Length == 0 || trimmed.StartsWith(";", StringComparison.Ordinal) ||
                        trimmed.StartsWith("#", StringComparison.Ordinal) ||
                        (trimmed.StartsWith("[", StringComparison.Ordinal) && trimmed.EndsWith("]", StringComparison.Ordinal)))
                    {
                        continue;
                    }
                    int eq = trimmed.IndexOf('=');
                    if (eq <= 0) continue;
                    string key = trimmed.Substring(0, eq).Trim();
                    string val = trimmed.Substring(eq + 1).Trim();
                    if (key.Length > 0)
                    {
                        values[key] = val;
                    }
                }
            }

            var errors = new List<string>();
            if (values.TryGetValue("Schema", out string schemaVal) && !string.Equals(schemaVal, "1", StringComparison.Ordinal))
            {
                errors.Add($"Unsupported OfficeProfile.ini Schema '{schemaVal}'. Expected Schema=1.");
            }
            if (!values.ContainsKey("Schema") && !values.ContainsKey("ProfileLabel") && !values.ContainsKey("Colour.primary"))
            {
                errors.Add("OfficeProfile.ini missing required header keys (Schema, ProfileLabel, or Colour.primary).");
            }

            var candidate = new ProfileConfig
            {
                Label = GetIni(values, "ProfileLabel") ?? GetIni(values, "Label") ?? "Profile Colours",
                DefaultCurrencySymbol = GetIni(values, "CurrencySymbol") ?? "$",
                PreferredFontFamily = GetIni(values, "MailFont") ?? GetIni(values, "PreferredFontFamily"),
                PreferredBodyFontSizePt = ParseNullableDouble(GetIni(values, "MailFontSize") ?? GetIni(values, "PreferredBodyFontSizePt")),
                Palette = ColorPalette.CreateNeutralDefault(),
                SwatchLabels = CreateDefaultSwatchLabels(),
                ExcelQuickStyles = new List<ProfileQuickStyleSpec>()
            };

            if (candidate.DefaultCurrencySymbol.Length == 0 || candidate.DefaultCurrencySymbol.Length > 5)
            {
                errors.Add("CurrencySymbol must be 1 to 5 characters.");
            }
            if (candidate.PreferredBodyFontSizePt.HasValue &&
                (candidate.PreferredBodyFontSizePt.Value < 6.0 || candidate.PreferredBodyFontSizePt.Value > 72.0))
            {
                errors.Add("MailFontSize must be between 6 and 72.");
            }

            // Colours
            ApplyIniColour(values, "Colour.primary", v => candidate.Palette.Primary = v);
            ApplyIniColour(values, "Colour.accent", v => candidate.Palette.Accent = v);
            ApplyIniColour(values, "Colour.highlight", v => candidate.Palette.Highlight = v);
            ApplyIniColour(values, "Colour.accentdark", v => candidate.Palette.DarkAccent = v);
            ApplyIniColour(values, "Colour.darkaccent", v => candidate.Palette.DarkAccent = v);
            ApplyIniColour(values, "Colour.accentlight", v => candidate.Palette.LightAccent = v);
            ApplyIniColour(values, "Colour.lightaccent", v => candidate.Palette.LightAccent = v);
            ApplyIniColour(values, "Colour.bright", v => candidate.Palette.BrightAccent = v);
            ApplyIniColour(values, "Colour.brightaccent", v => candidate.Palette.BrightAccent = v);
            ApplyIniColour(values, "Colour.positive", v => candidate.Palette.Positive = v);
            ApplyIniColour(values, "Colour.negative", v => candidate.Palette.Negative = v);
            ApplyIniColour(values, "Colour.ink", v => candidate.Palette.Ink = v);

            // Optional extended colour keys for draft tables & approval heading
            ApplyIniColour(values, "TableHeader", v => candidate.TableHeaderHex = v);
            ApplyIniColour(values, "Colour.tableheader", v => candidate.TableHeaderHex = v);
            ApplyIniColour(values, "TableHeaderText", v => candidate.TableHeaderTextHex = v);
            ApplyIniColour(values, "Colour.tableheadertext", v => candidate.TableHeaderTextHex = v);
            ApplyIniColour(values, "TableGrid", v => candidate.TableGridHex = v);
            ApplyIniColour(values, "Colour.tablegrid", v => candidate.TableGridHex = v);
            ApplyIniColour(values, "Colour.paper", v => candidate.PaperHex = v);
            ApplyIniColour(values, "ApprovalColour", v => candidate.ApprovalColourHex = v);
            ApplyIniColour(values, "Colour.approval", v => candidate.ApprovalColourHex = v);

            // Custom swatch labels
            ApplyIniLabel(values, "Label.primary", SwatchKind.Primary, candidate.SwatchLabels);
            ApplyIniLabel(values, "Label.accent", SwatchKind.Accent, candidate.SwatchLabels);
            ApplyIniLabel(values, "Label.highlight", SwatchKind.Highlight, candidate.SwatchLabels);
            ApplyIniLabel(values, "Label.accentdark", SwatchKind.DarkAccent, candidate.SwatchLabels);
            ApplyIniLabel(values, "Label.darkaccent", SwatchKind.DarkAccent, candidate.SwatchLabels);
            ApplyIniLabel(values, "Label.accentlight", SwatchKind.LightAccent, candidate.SwatchLabels);
            ApplyIniLabel(values, "Label.lightaccent", SwatchKind.LightAccent, candidate.SwatchLabels);
            ApplyIniLabel(values, "Label.bright", SwatchKind.BrightAccent, candidate.SwatchLabels);
            ApplyIniLabel(values, "Label.brightaccent", SwatchKind.BrightAccent, candidate.SwatchLabels);
            ApplyIniLabel(values, "Label.positive", SwatchKind.Positive, candidate.SwatchLabels);
            ApplyIniLabel(values, "Label.negative", SwatchKind.Negative, candidate.SwatchLabels);
            ApplyIniLabel(values, "Label.ink", SwatchKind.Ink, candidate.SwatchLabels);

            // Approval greeting & optional Bcc guard
            string greeting = GetIni(values, "ApprovalGreeting");
            if (!string.IsNullOrWhiteSpace(greeting)) candidate.ApprovalGreeting = greeting;
            string bccPlaceholder = GetIni(values, "ApprovalBccPlaceholder");
            if (!string.IsNullOrWhiteSpace(bccPlaceholder)) candidate.ApprovalBccPlaceholder = bccPlaceholder;

            // Bullet geometry (supports either single BulletIndentCm or explicit BulletMarkerCm + BulletGapCm)
            double? markerCm = ParseNullableDouble(GetIni(values, "BulletMarkerCm"));
            double? gapCm = ParseNullableDouble(GetIni(values, "BulletGapCm") ?? GetIni(values, "BulletIndentCm"));
            if (markerCm.HasValue || gapCm.HasValue)
            {
                double m = markerCm ?? 0.0;
                double g = gapCm ?? 0.63;
                if (m < 0 || g < 0 || m > 15 || g > 15)
                {
                    errors.Add("Bullet geometry in OfficeProfile.ini must be between 0 and 15 cm.");
                }
                else
                {
                    candidate.BulletPreset = new BulletProfilePreset
                    {
                        MarginToBulletCm = m,
                        BulletToTextCm = g
                    };
                }
            }

            foreach (string palErr in candidate.Palette.Validate()) errors.Add(palErr);
            ValidateOptionalHex(candidate.TableHeaderHex, "TableHeader", errors);
            ValidateOptionalHex(candidate.TableHeaderTextHex, "TableHeaderText", errors);
            ValidateOptionalHex(candidate.TableGridHex, "TableGrid", errors);
            ValidateOptionalHex(candidate.PaperHex, "Colour.paper", errors);
            ValidateOptionalHex(candidate.ApprovalColourHex, "ApprovalColour", errors);

            if (errors.Count > 0)
            {
                fallback.ValidationErrors = errors;
                return fallback;
            }

            candidate.IsExternalProfileLoaded = true;
            candidate.ValidationErrors = errors;
            return candidate;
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
                    Label = GetString(raw, "label") ?? "Profile Colours",
                    DefaultCurrencySymbol = GetString(raw, "defaultCurrencySymbol") ?? "$",
                    PreferredFontFamily = GetString(raw, "preferredFontFamily"),
                    PreferredBodyFontSizePt = GetNullableDouble(raw, "preferredBodyFontSizePt"),
                    Palette = ColorPalette.CreateNeutralDefault(),
                    SwatchLabels = CreateDefaultSwatchLabels(),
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

                if (raw.TryGetValue("swatchLabels", out object lblObj) && lblObj is Dictionary<string, object> lblDict)
                {
                    ApplyLabelField(lblDict, "primary", SwatchKind.Primary, candidate.SwatchLabels);
                    ApplyLabelField(lblDict, "accent", SwatchKind.Accent, candidate.SwatchLabels);
                    ApplyLabelField(lblDict, "highlight", SwatchKind.Highlight, candidate.SwatchLabels);
                    ApplyLabelField(lblDict, "darkAccent", SwatchKind.DarkAccent, candidate.SwatchLabels);
                    ApplyLabelField(lblDict, "lightAccent", SwatchKind.LightAccent, candidate.SwatchLabels);
                    ApplyLabelField(lblDict, "brightAccent", SwatchKind.BrightAccent, candidate.SwatchLabels);
                    ApplyLabelField(lblDict, "positive", SwatchKind.Positive, candidate.SwatchLabels);
                    ApplyLabelField(lblDict, "negative", SwatchKind.Negative, candidate.SwatchLabels);
                    ApplyLabelField(lblDict, "ink", SwatchKind.Ink, candidate.SwatchLabels);
                }

                string thHex = GetString(raw, "tableHeaderHex");
                if (!string.IsNullOrEmpty(thHex)) candidate.TableHeaderHex = NormalizeHex(thHex);
                string thtHex = GetString(raw, "tableHeaderTextHex");
                if (!string.IsNullOrEmpty(thtHex)) candidate.TableHeaderTextHex = NormalizeHex(thtHex);
                string tgHex = GetString(raw, "tableGridHex");
                if (!string.IsNullOrEmpty(tgHex)) candidate.TableGridHex = NormalizeHex(tgHex);
                string appGreeting = GetString(raw, "approvalGreeting");
                if (!string.IsNullOrEmpty(appGreeting)) candidate.ApprovalGreeting = appGreeting;
                string appColour = GetString(raw, "approvalColourHex");
                if (!string.IsNullOrEmpty(appColour)) candidate.ApprovalColourHex = NormalizeHex(appColour);
                string appBcc = GetString(raw, "approvalBccPlaceholder");
                if (!string.IsNullOrEmpty(appBcc)) candidate.ApprovalBccPlaceholder = appBcc;

                foreach (string palErr in candidate.Palette.Validate())
                {
                    errors.Add(palErr);
                }
                ValidateOptionalHex(candidate.TableHeaderHex, "tableHeaderHex", errors);
                ValidateOptionalHex(candidate.TableHeaderTextHex, "tableHeaderTextHex", errors);
                ValidateOptionalHex(candidate.TableGridHex, "tableGridHex", errors);
                ValidateOptionalHex(candidate.ApprovalColourHex, "approvalColourHex", errors);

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

        private static string NormalizeHex(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return raw;
            string t = raw.Trim();
            return t.StartsWith("#", StringComparison.Ordinal) ? t : "#" + t;
        }

        private static void ValidateOptionalHex(string hex, string keyName, List<string> errors)
        {
            if (!string.IsNullOrWhiteSpace(hex) && !ColorPalette.TryParseHex(hex, out _))
            {
                errors.Add($"Invalid hex colour for {keyName}: '{hex}'. Expected #RRGGBB or RRGGBB.");
            }
        }

        private static string GetIni(Dictionary<string, string> values, string key)
        {
            return values.TryGetValue(key, out string v) && !string.IsNullOrWhiteSpace(v) ? v.Trim() : null;
        }

        private static void ApplyIniColour(Dictionary<string, string> values, string key, Action<string> setter)
        {
            string val = GetIni(values, key);
            if (!string.IsNullOrEmpty(val))
            {
                setter(NormalizeHex(val));
            }
        }

        private static void ApplyIniLabel(Dictionary<string, string> values, string key, SwatchKind kind, Dictionary<SwatchKind, string> target)
        {
            string val = GetIni(values, key);
            if (!string.IsNullOrEmpty(val))
            {
                target[kind] = val;
            }
        }

        private static void ApplyLabelField(Dictionary<string, object> dict, string key, SwatchKind kind, Dictionary<SwatchKind, string> target)
        {
            string val = GetString(dict, key);
            if (!string.IsNullOrEmpty(val))
            {
                target[kind] = val;
            }
        }

        private static void ApplyPaletteField(Dictionary<string, object> dict, string key, Action<string> setter)
        {
            string val = GetString(dict, key);
            if (val != null)
            {
                setter(NormalizeHex(val));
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

        private static double? ParseNullableDouble(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return null;
            if (double.TryParse(raw.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out double d) &&
                !double.IsNaN(d) && !double.IsInfinity(d))
            {
                return d;
            }
            return null;
        }

        private static double? GetNullableDouble(Dictionary<string, object> dict, string key)
        {
            if (!dict.TryGetValue(key, out object value) || value == null)
            {
                return null;
            }
            return ParseNullableDouble(value.ToString());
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
