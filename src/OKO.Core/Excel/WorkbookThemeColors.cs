using System;
using System.Drawing;
using System.Text;

namespace OKO.Core.Excel
{
    public enum ModelStylesColorChoice
    {
        Cancel = 0,
        OverwriteWorkbookTheme = 1,
        AdoptWorkbookColors = 2,
        OkoProfileStylesOnly = 3
    }

    /// <summary>
    /// Pure-logic representation of Excel's 12 Page Layout -> Colors theme scheme slots
    /// (MsoThemeColorSchemeIndex 1..12: Dark1, Light1, Dark2, Light2, Accent1..Accent6, Hyperlink, FollowedHyperlink).
    /// Supports mapping from an OKO ProfileConfig, deriving an adopted ProfileConfig from a live workbook theme
    /// (keeping semantic modelling colours readable), generating DrawingML &lt;a:clrScheme&gt; XML, and backup round-tripping.
    /// </summary>
    public sealed class WorkbookThemeColors
    {
        public Color Dark1 { get; set; } = Color.FromArgb(0x11, 0x18, 0x27);
        public Color Light1 { get; set; } = Color.White;
        public Color Dark2 { get; set; } = Color.FromArgb(0x1A, 0x20, 0x2C);
        public Color Light2 { get; set; } = Color.FromArgb(0xED, 0xF2, 0xF7);
        public Color Accent1 { get; set; } = Color.FromArgb(0x1E, 0x3A, 0x5F);
        public Color Accent2 { get; set; } = Color.FromArgb(0x2B, 0x6C, 0xB0);
        public Color Accent3 { get; set; } = Color.FromArgb(0x0D, 0x94, 0x88);
        public Color Accent4 { get; set; } = Color.FromArgb(0x16, 0x65, 0x34);
        public Color Accent5 { get; set; } = Color.FromArgb(0x99, 0x1B, 0x1B);
        public Color Accent6 { get; set; } = Color.FromArgb(0x64, 0x74, 0x8B);
        public Color Hyperlink { get; set; } = Color.FromArgb(0x2B, 0x6C, 0xB0);
        public Color FollowedHyperlink { get; set; } = Color.FromArgb(0x15, 0x80, 0x3D);

        /// <summary>
        /// Returns the 12 colours in exact MsoThemeColorSchemeIndex order (1..12).
        /// </summary>
        public Color[] ToSlotArray()
        {
            return new[]
            {
                Dark1, Light1, Dark2, Light2,
                Accent1, Accent2, Accent3, Accent4, Accent5, Accent6,
                Hyperlink, FollowedHyperlink
            };
        }

        /// <summary>
        /// Builds a WorkbookThemeColors from 12 OLE RGB integers (MsoThemeColorSchemeIndex 1..12).
        /// </summary>
        public static WorkbookThemeColors FromOleSlots(int[] oleSlots)
        {
            if (oleSlots == null || oleSlots.Length < 12)
            {
                throw new ArgumentException("Expected 12 theme colour slots.", nameof(oleSlots));
            }
            return new WorkbookThemeColors
            {
                Dark1 = FromOleColor(oleSlots[0]),
                Light1 = FromOleColor(oleSlots[1]),
                Dark2 = FromOleColor(oleSlots[2]),
                Light2 = FromOleColor(oleSlots[3]),
                Accent1 = FromOleColor(oleSlots[4]),
                Accent2 = FromOleColor(oleSlots[5]),
                Accent3 = FromOleColor(oleSlots[6]),
                Accent4 = FromOleColor(oleSlots[7]),
                Accent5 = FromOleColor(oleSlots[8]),
                Accent6 = FromOleColor(oleSlots[9]),
                Hyperlink = FromOleColor(oleSlots[10]),
                FollowedHyperlink = FromOleColor(oleSlots[11])
            };
        }

        /// <summary>
        /// Maps an OKO ProfileConfig palette to Excel's 12 Page Layout -> Colors slots.
        /// </summary>
        public static WorkbookThemeColors FromProfile(ProfileConfig profile)
        {
            ProfileConfig p = profile ?? ProfileConfig.CreateDefault();
            ColorPalette pal = p.Palette ?? ColorPalette.CreateNeutralDefault();
            return new WorkbookThemeColors
            {
                Dark1 = pal.GetColor(SwatchKind.Ink),
                Light1 = p.ResolveColorOrDefault(pal.Paper, "#FFFFFF"),
                Dark2 = pal.GetColor(SwatchKind.DarkAccent),
                Light2 = pal.GetColor(SwatchKind.LightAccent),
                Accent1 = pal.GetColor(SwatchKind.Primary),
                Accent2 = pal.GetColor(SwatchKind.Accent),
                Accent3 = pal.GetColor(SwatchKind.BrightAccent),
                Accent4 = pal.GetColor(SwatchKind.Positive),
                Accent5 = pal.GetColor(SwatchKind.Negative),
                Accent6 = p.ResolveColorOrDefault(p.ModelMutedHex, "#64748B"),
                Hyperlink = p.ResolveColorOrDefault(p.ReferenceLinkHex, "#2B6CB0"),
                FollowedHyperlink = p.ResolveColorOrDefault(p.ModelLinkHex, "#15803D")
            };
        }

        /// <summary>
        /// Builds an ephemeral ProfileConfig that adopts this workbook's Page Layout -> Colors
        /// for Headings, Table, Output/Export, Borders, and Accents while preserving semantic
        /// financial-modelling colours (Good=green, Bad=red, Neutral=amber, Input=blue, Links=green).
        /// </summary>
        public ProfileConfig BuildAdoptedProfile(ProfileConfig baseProfile)
        {
            ProfileConfig src = baseProfile ?? ProfileConfig.CreateDefault();
            ProfileConfig neutral = ProfileConfig.CreateDefault();
            Color paper = Light1.IsEmpty ? Color.White : Light1;
            Color ink = Dark1.IsEmpty ? Color.FromArgb(0x11, 0x18, 0x27) : Dark1;

            var adopted = new ProfileConfig
            {
                Label = "Workbook Theme Colours",
                DefaultCurrencySymbol = src.DefaultCurrencySymbol,
                PreferredFontFamily = src.PreferredFontFamily,
                PreferredBodyFontSizePt = src.PreferredBodyFontSizePt,
                ModelBackupMarker = src.ModelBackupMarker,
                Palette = new ColorPalette
                {
                    Primary = ColorPalette.ToHex(Accent1),
                    Accent = ColorPalette.ToHex(Accent2),
                    Highlight = ColorPalette.ToHex(BlendToward(Accent3, paper, 0.80)),
                    DarkAccent = ColorPalette.ToHex(Dark2),
                    LightAccent = ColorPalette.ToHex(Light2),
                    BrightAccent = ColorPalette.ToHex(Accent3),
                    // Preserve recognizable semantic Positive / Negative colours
                    Positive = src.Palette != null ? src.Palette.Positive : neutral.Palette.Positive,
                    Negative = src.Palette != null ? src.Palette.Negative : neutral.Palette.Negative,
                    Ink = ColorPalette.ToHex(ink),
                    Paper = ColorPalette.ToHex(paper)
                },
                // Adopted structural/accent roles derived from workbook theme
                ModelMutedHex = ColorPalette.ToHex(BlendToward(ink, paper, 0.45)),
                ImportFillHex = ColorPalette.ToHex(BlendToward(Accent2, paper, 0.88)),
                ExportFillHex = ColorPalette.ToHex(BlendToward(Accent1, paper, 0.84)),
                CalcFillHex = ColorPalette.ToHex(BlendToward(Light2, paper, 0.50)),
                ReferenceLinkHex = ColorPalette.ToHex(Hyperlink),
                // Preserve recognizable semantic modelling roles (Good, Bad, Neutral/Note, Input, Links)
                InputFillHex = neutral.InputFillHex,
                ModelInputHex = neutral.ModelInputHex,
                PositiveFillHex = neutral.PositiveFillHex,
                NeutralFillHex = neutral.NeutralFillHex,
                ModelNeutralHex = neutral.ModelNeutralHex,
                NegativeFillHex = neutral.NegativeFillHex,
                NegativeInkHex = neutral.NegativeInkHex,
                ModelLinkHex = neutral.ModelLinkHex
            };
            return adopted;
        }

        /// <summary>
        /// Builds a standard DrawingML &lt;a:clrScheme&gt; XML file loadable by Excel's ThemeColorScheme.Load().
        /// </summary>
        public string BuildDrawingMlColorSchemeXml(string schemeName)
        {
            string safeName = EscapeXmlAttribute(string.IsNullOrWhiteSpace(schemeName) ? "OKO Theme" : schemeName.Trim());
            var sb = new StringBuilder();
            sb.AppendLine("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            sb.AppendLine($"<a:clrScheme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" name=\"{safeName}\">");
            AppendSlotXml(sb, "dk1", Dark1);
            AppendSlotXml(sb, "lt1", Light1);
            AppendSlotXml(sb, "dk2", Dark2);
            AppendSlotXml(sb, "lt2", Light2);
            AppendSlotXml(sb, "accent1", Accent1);
            AppendSlotXml(sb, "accent2", Accent2);
            AppendSlotXml(sb, "accent3", Accent3);
            AppendSlotXml(sb, "accent4", Accent4);
            AppendSlotXml(sb, "accent5", Accent5);
            AppendSlotXml(sb, "accent6", Accent6);
            AppendSlotXml(sb, "hlink", Hyperlink);
            AppendSlotXml(sb, "folHlink", FollowedHyperlink);
            sb.AppendLine("</a:clrScheme>");
            return sb.ToString();
        }

        public string SerializeToBackupAttribute()
        {
            Color[] slots = ToSlotArray();
            string[] hexes = new string[slots.Length];
            for (int i = 0; i < slots.Length; i++)
            {
                hexes[i] = ColorPalette.ToHex(slots[i]);
            }
            return string.Join(",", hexes);
        }

        public static bool TryParseBackupAttribute(string raw, out WorkbookThemeColors theme)
        {
            theme = null;
            if (string.IsNullOrWhiteSpace(raw)) return false;
            string[] parts = raw.Split(',');
            if (parts.Length != 12) return false;
            var colors = new Color[12];
            for (int i = 0; i < 12; i++)
            {
                if (!ColorPalette.TryParseHex(parts[i], out colors[i])) return false;
            }
            theme = new WorkbookThemeColors
            {
                Dark1 = colors[0],
                Light1 = colors[1],
                Dark2 = colors[2],
                Light2 = colors[3],
                Accent1 = colors[4],
                Accent2 = colors[5],
                Accent3 = colors[6],
                Accent4 = colors[7],
                Accent5 = colors[8],
                Accent6 = colors[9],
                Hyperlink = colors[10],
                FollowedHyperlink = colors[11]
            };
            return true;
        }

        public static Color FromOleColor(int oleColor)
        {
            int r = oleColor & 0xFF;
            int g = (oleColor >> 8) & 0xFF;
            int b = (oleColor >> 16) & 0xFF;
            return Color.FromArgb(r, g, b);
        }

        private static Color BlendToward(Color source, Color target, double targetWeight)
        {
            double w = Math.Max(0.0, Math.Min(1.0, targetWeight));
            int r = (int)Math.Round(source.R * (1.0 - w) + target.R * w);
            int g = (int)Math.Round(source.G * (1.0 - w) + target.G * w);
            int b = (int)Math.Round(source.B * (1.0 - w) + target.B * w);
            return Color.FromArgb(
                Math.Max(0, Math.Min(255, r)),
                Math.Max(0, Math.Min(255, g)),
                Math.Max(0, Math.Min(255, b)));
        }

        private static void AppendSlotXml(StringBuilder sb, string tag, Color color)
        {
            string rgb = $"{color.R:X2}{color.G:X2}{color.B:X2}";
            sb.AppendLine($"  <a:{tag}><a:srgbClr val=\"{rgb}\"/></a:{tag}>");
        }

        private static string EscapeXmlAttribute(string value)
        {
            return (value ?? string.Empty)
                .Replace("&", "&amp;")
                .Replace("\"", "&quot;")
                .Replace("<", "&lt;")
                .Replace(">", "&gt;");
        }
    }
}
