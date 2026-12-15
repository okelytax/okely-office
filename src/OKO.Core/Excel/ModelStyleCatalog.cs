using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;

namespace OKO.Core.Excel
{
    public enum BorderEdgeStyle
    {
        None,
        Thin,
        Medium,
        Double,
        DottedThin,
        DashedThin
    }

    public enum ModelColorRole
    {
        None,
        Primary,
        Paper,
        Ink,
        Accent,
        Positive,
        Negative,
        ModelMuted,
        InputFill,
        PositiveFill,
        ImportFill,
        ExportFill,
        CalcFill,
        NeutralFill,
        NegativeFill,
        NegativeInk,
        ModelNeutral,
        ModelLink,
        ModelInput,
        ReferenceLink
    }

    public sealed class ModelStyleDefinition
    {
        public string RoleKey { get; set; }
        public string CompactName { get; set; }
        public string UnprefixedName { get; set; }
        public bool OverwritesBuiltInStyle { get; set; }
        public string Category { get; set; } // "Heading" or "ModelRole"
        public double SizeOffsetPt { get; set; }
        public bool Bold { get; set; }
        public bool Italic { get; set; }
        public ModelColorRole FontColorRole { get; set; } = ModelColorRole.Ink;
        public ModelColorRole FillColorRole { get; set; } = ModelColorRole.None;
        public ModelColorRole BorderColorRole { get; set; } = ModelColorRole.Primary;
        public BorderEdgeStyle LeftBorder { get; set; } = BorderEdgeStyle.None;
        public BorderEdgeStyle TopBorder { get; set; } = BorderEdgeStyle.None;
        public BorderEdgeStyle BottomBorder { get; set; } = BorderEdgeStyle.None;
        public BorderEdgeStyle RightBorder { get; set; } = BorderEdgeStyle.None;

        // Back-compat convenience for unit tests inspecting default sizes
        public double FontSizePt => 11.0 + SizeOffsetPt;
        public string FontName => "Calibri";

        // Model styles ALWAYS preserve number format, alignment, wrapping, and protection!
        public bool IncludeNumber => false;
        public bool IncludeAlignment => false;
        public bool IncludeProtection => false;
        public bool IncludeFont => true;
        public bool IncludePatterns => true;
        public bool IncludeBorder => true;

        public Color? ResolveFillColor(ProfileConfig profile)
        {
            return ModelStyleCatalog.ResolveRoleColor(profile, FillColorRole);
        }

        public Color ResolveFontColor(ProfileConfig profile)
        {
            ProfileConfig effective = profile ?? ProfileConfig.CreateDefault();
            Color paper = ModelStyleCatalog.ResolveRoleColor(effective, ModelColorRole.Paper) ?? Color.White;
            Color background = ResolveFillColor(effective) ?? paper;

            if (FillColorRole == ModelColorRole.Primary)
            {
                Color fill = ModelStyleCatalog.ResolveRoleColor(effective, ModelColorRole.Primary) ?? Color.FromArgb(30, 58, 95);
                Color chosen = effective.Palette.ChooseContrastingTextColor(fill);
                return ColorPalette.EnsureReadableOnBackground(chosen, fill, 4.5);
            }

            Color raw = ModelStyleCatalog.ResolveRoleColor(effective, FontColorRole) ?? Color.FromArgb(17, 24, 39);
            return ColorPalette.EnsureReadableOnBackground(raw, background, 4.5);
        }

        public Color ResolveBorderColor(ProfileConfig profile)
        {
            ProfileConfig effective = profile ?? ProfileConfig.CreateDefault();
            Color paper = ModelStyleCatalog.ResolveRoleColor(effective, ModelColorRole.Paper) ?? Color.White;
            Color background = ResolveFillColor(effective) ?? paper;
            Color raw = ModelStyleCatalog.ResolveRoleColor(effective, BorderColorRole) ?? Color.FromArgb(30, 58, 95);
            // Enforce WCAG 2.1 non-text contrast (>= 3.0:1) against both cell fill and page background.
            Color readableOnFill = ColorPalette.EnsureReadableOnBackground(raw, background, 3.0);
            return ColorPalette.EnsureReadableOnBackground(readableOnFill, paper, 3.0);
        }
    }

    /// <summary>
    /// Built-in specification for one of the 19 Excel Quick Styles updated by Profile Quick Styles.
    /// </summary>
    public sealed class BuiltInQuickStyleSpec
    {
        public string Name { get; set; }
        public double SizeOffsetPt { get; set; }
        public bool Bold { get; set; }
        public bool Italic { get; set; }
        public ModelColorRole FontColorRole { get; set; } = ModelColorRole.Ink;
        public ModelColorRole FillColorRole { get; set; } = ModelColorRole.None;
        public ModelColorRole BorderColorRole { get; set; } = ModelColorRole.Primary;
        public BorderEdgeStyle LeftBorder { get; set; } = BorderEdgeStyle.None;
        public BorderEdgeStyle TopBorder { get; set; } = BorderEdgeStyle.None;
        public BorderEdgeStyle BottomBorder { get; set; } = BorderEdgeStyle.None;
        public BorderEdgeStyle RightBorder { get; set; } = BorderEdgeStyle.None;
        public bool Underline { get; set; }
    }

    /// <summary>
    /// Complete 27-style compact _ model-style catalog driven by workbook Normal font/size + profile colour roles,
    /// plus the 19 built-in Quick Styles specification for Profile Quick Styles.
    /// </summary>
    public static class ModelStyleCatalog
    {
        public const string DefaultPrefix = "_";
        public const string LegacyPrefix = "A_";

        private static readonly List<ModelStyleDefinition> Styles = new List<ModelStyleDefinition>
        {
            // Headings (6) — relative size offsets (+6, +4, +2, 0, 0, 0)
            new ModelStyleDefinition { RoleKey = "Title", CompactName = "_Title", UnprefixedName = "Title", OverwritesBuiltInStyle = true, Category = "Heading", SizeOffsetPt = 6, Bold = true, FontColorRole = ModelColorRole.Paper, FillColorRole = ModelColorRole.Primary },
            new ModelStyleDefinition { RoleKey = "H1", CompactName = "_H1", UnprefixedName = "Heading 1", OverwritesBuiltInStyle = true, Category = "Heading", SizeOffsetPt = 4, Bold = true, FontColorRole = ModelColorRole.Paper, FillColorRole = ModelColorRole.Primary },
            new ModelStyleDefinition { RoleKey = "H2", CompactName = "_H2", UnprefixedName = "Heading 2", OverwritesBuiltInStyle = true, Category = "Heading", SizeOffsetPt = 2, Bold = true, FontColorRole = ModelColorRole.Primary, BottomBorder = BorderEdgeStyle.Medium, BorderColorRole = ModelColorRole.Primary },
            new ModelStyleDefinition { RoleKey = "H3", CompactName = "_H3", UnprefixedName = "Heading 3", OverwritesBuiltInStyle = true, Category = "Heading", SizeOffsetPt = 0, Bold = true, FontColorRole = ModelColorRole.Primary, BottomBorder = BorderEdgeStyle.Thin, BorderColorRole = ModelColorRole.Primary },
            new ModelStyleDefinition { RoleKey = "H4", CompactName = "_H4", UnprefixedName = "Heading 4", OverwritesBuiltInStyle = true, Category = "Heading", SizeOffsetPt = 0, Bold = true, FontColorRole = ModelColorRole.Primary },
            new ModelStyleDefinition { RoleKey = "Table", CompactName = "_Table", UnprefixedName = "Table", Category = "Heading", SizeOffsetPt = 0, Bold = true, FontColorRole = ModelColorRole.Paper, FillColorRole = ModelColorRole.Primary },

            // Model roles (21)
            new ModelStyleDefinition { RoleKey = "Input", CompactName = "_Input", UnprefixedName = "Input", OverwritesBuiltInStyle = true, Category = "ModelRole", FontColorRole = ModelColorRole.ModelInput, FillColorRole = ModelColorRole.InputFill, LeftBorder = BorderEdgeStyle.Medium, BorderColorRole = ModelColorRole.ModelInput },
            new ModelStyleDefinition { RoleKey = "Import", CompactName = "_Import", UnprefixedName = "Import", Category = "ModelRole", FontColorRole = ModelColorRole.Accent, FillColorRole = ModelColorRole.ImportFill, LeftBorder = BorderEdgeStyle.Medium, BorderColorRole = ModelColorRole.Accent },
            new ModelStyleDefinition { RoleKey = "Output", CompactName = "_Output", UnprefixedName = "Output", OverwritesBuiltInStyle = true, Category = "ModelRole", Bold = true, FontColorRole = ModelColorRole.Primary, BottomBorder = BorderEdgeStyle.Medium, BorderColorRole = ModelColorRole.Primary },
            new ModelStyleDefinition { RoleKey = "Export", CompactName = "_Export", UnprefixedName = "Export", Category = "ModelRole", Bold = true, FontColorRole = ModelColorRole.Primary, FillColorRole = ModelColorRole.ExportFill },
            new ModelStyleDefinition { RoleKey = "Calculation", CompactName = "_Calculation", UnprefixedName = "Calculation", OverwritesBuiltInStyle = true, Category = "ModelRole", FontColorRole = ModelColorRole.Ink, FillColorRole = ModelColorRole.CalcFill, LeftBorder = BorderEdgeStyle.Thin, TopBorder = BorderEdgeStyle.Thin, BottomBorder = BorderEdgeStyle.Thin, RightBorder = BorderEdgeStyle.Thin, BorderColorRole = ModelColorRole.ModelMuted },
            new ModelStyleDefinition { RoleKey = "LinkSame", CompactName = "_Link Same", UnprefixedName = "Same-sheet Link", Category = "ModelRole", FontColorRole = ModelColorRole.ModelLink, BottomBorder = BorderEdgeStyle.DottedThin, BorderColorRole = ModelColorRole.ModelLink },
            new ModelStyleDefinition { RoleKey = "LinkSheet", CompactName = "_Link Sheet", UnprefixedName = "Other-sheet Link", Category = "ModelRole", FontColorRole = ModelColorRole.ModelLink, LeftBorder = BorderEdgeStyle.Thin, BorderColorRole = ModelColorRole.ModelLink },
            new ModelStyleDefinition { RoleKey = "LinkBook", CompactName = "_Link Book", UnprefixedName = "External-workbook Link", Category = "ModelRole", FontColorRole = ModelColorRole.ReferenceLink, LeftBorder = BorderEdgeStyle.Double, BorderColorRole = ModelColorRole.ReferenceLink },
            new ModelStyleDefinition { RoleKey = "Source", CompactName = "_Source", UnprefixedName = "Source Comment", Category = "ModelRole", Italic = true, FontColorRole = ModelColorRole.ModelMuted, BottomBorder = BorderEdgeStyle.DottedThin, BorderColorRole = ModelColorRole.ModelMuted },
            new ModelStyleDefinition { RoleKey = "Units", CompactName = "_Units", UnprefixedName = "Units", Category = "ModelRole", FontColorRole = ModelColorRole.ModelMuted },
            new ModelStyleDefinition { RoleKey = "Sensitivity", CompactName = "_Sensitivity", UnprefixedName = "Sensitivity Input", Category = "ModelRole", FontColorRole = ModelColorRole.Positive, FillColorRole = ModelColorRole.PositiveFill, LeftBorder = BorderEdgeStyle.DashedThin, BorderColorRole = ModelColorRole.Positive },
            new ModelStyleDefinition { RoleKey = "Subtotal", CompactName = "_Subtotal", UnprefixedName = "Subtotal", Category = "ModelRole", FontColorRole = ModelColorRole.Ink, TopBorder = BorderEdgeStyle.Thin, BorderColorRole = ModelColorRole.Primary },
            new ModelStyleDefinition { RoleKey = "Total", CompactName = "_Total", UnprefixedName = "Total", OverwritesBuiltInStyle = true, Category = "ModelRole", Bold = true, FontColorRole = ModelColorRole.Ink, TopBorder = BorderEdgeStyle.Medium, BottomBorder = BorderEdgeStyle.Double, BorderColorRole = ModelColorRole.Primary },
            new ModelStyleDefinition { RoleKey = "CloseBal", CompactName = "_Close Bal", UnprefixedName = "Closing Balance", Category = "ModelRole", FontColorRole = ModelColorRole.Ink, BottomBorder = BorderEdgeStyle.Double, BorderColorRole = ModelColorRole.Primary },
            new ModelStyleDefinition { RoleKey = "WIP", CompactName = "_WIP", UnprefixedName = "Work in Progress", Category = "ModelRole", FontColorRole = ModelColorRole.ModelInput, FillColorRole = ModelColorRole.InputFill, BottomBorder = BorderEdgeStyle.DashedThin, BorderColorRole = ModelColorRole.ModelInput },
            new ModelStyleDefinition { RoleKey = "CheckCell", CompactName = "_Check Cell", UnprefixedName = "Check Cell", OverwritesBuiltInStyle = true, Category = "ModelRole", FontColorRole = ModelColorRole.Accent, FillColorRole = ModelColorRole.ImportFill, BottomBorder = BorderEdgeStyle.Double, BorderColorRole = ModelColorRole.Accent },
            new ModelStyleDefinition { RoleKey = "Note", CompactName = "_Note", UnprefixedName = "Note", OverwritesBuiltInStyle = true, Category = "ModelRole", FontColorRole = ModelColorRole.ModelNeutral, FillColorRole = ModelColorRole.NeutralFill, LeftBorder = BorderEdgeStyle.Thin, TopBorder = BorderEdgeStyle.Thin, BottomBorder = BorderEdgeStyle.Thin, RightBorder = BorderEdgeStyle.Thin, BorderColorRole = ModelColorRole.ModelMuted },
            new ModelStyleDefinition { RoleKey = "Explanatory", CompactName = "_Explanatory", UnprefixedName = "Explanatory Text", OverwritesBuiltInStyle = true, Category = "ModelRole", Italic = true, FontColorRole = ModelColorRole.ModelMuted },
            new ModelStyleDefinition { RoleKey = "Good", CompactName = "_Good", UnprefixedName = "Good", OverwritesBuiltInStyle = true, Category = "ModelRole", FontColorRole = ModelColorRole.Positive, FillColorRole = ModelColorRole.PositiveFill },
            new ModelStyleDefinition { RoleKey = "Neutral", CompactName = "_Neutral", UnprefixedName = "Neutral", OverwritesBuiltInStyle = true, Category = "ModelRole", FontColorRole = ModelColorRole.ModelNeutral, FillColorRole = ModelColorRole.NeutralFill },
            new ModelStyleDefinition { RoleKey = "Bad", CompactName = "_Bad", UnprefixedName = "Bad", OverwritesBuiltInStyle = true, Category = "ModelRole", FontColorRole = ModelColorRole.NegativeInk, FillColorRole = ModelColorRole.NegativeFill }
        };

        /// <summary>
        /// The 19 built-in Excel Quick Styles updated when Profile Quick Styles is turned on.
        /// </summary>
        private static readonly List<BuiltInQuickStyleSpec> QuickStyles19 = new List<BuiltInQuickStyleSpec>
        {
            new BuiltInQuickStyleSpec { Name = "Normal", SizeOffsetPt = 0, FontColorRole = ModelColorRole.Ink },
            new BuiltInQuickStyleSpec { Name = "Title", SizeOffsetPt = 6, Bold = true, FontColorRole = ModelColorRole.Paper, FillColorRole = ModelColorRole.Primary },
            new BuiltInQuickStyleSpec { Name = "Heading 1", SizeOffsetPt = 4, Bold = true, FontColorRole = ModelColorRole.Paper, FillColorRole = ModelColorRole.Primary },
            new BuiltInQuickStyleSpec { Name = "Heading 2", SizeOffsetPt = 2, Bold = true, FontColorRole = ModelColorRole.Primary, BottomBorder = BorderEdgeStyle.Medium, BorderColorRole = ModelColorRole.Primary },
            new BuiltInQuickStyleSpec { Name = "Heading 3", SizeOffsetPt = 0, Bold = true, FontColorRole = ModelColorRole.Primary, BottomBorder = BorderEdgeStyle.Thin, BorderColorRole = ModelColorRole.Primary },
            new BuiltInQuickStyleSpec { Name = "Heading 4", SizeOffsetPt = 0, Bold = true, FontColorRole = ModelColorRole.Primary },
            new BuiltInQuickStyleSpec { Name = "Bad", SizeOffsetPt = 0, FontColorRole = ModelColorRole.NegativeInk, FillColorRole = ModelColorRole.NegativeFill },
            new BuiltInQuickStyleSpec { Name = "Good", SizeOffsetPt = 0, FontColorRole = ModelColorRole.Positive, FillColorRole = ModelColorRole.PositiveFill },
            new BuiltInQuickStyleSpec { Name = "Neutral", SizeOffsetPt = 0, FontColorRole = ModelColorRole.ModelNeutral, FillColorRole = ModelColorRole.NeutralFill },
            new BuiltInQuickStyleSpec { Name = "Calculation", SizeOffsetPt = 0, FontColorRole = ModelColorRole.Ink, FillColorRole = ModelColorRole.CalcFill, LeftBorder = BorderEdgeStyle.Thin, TopBorder = BorderEdgeStyle.Thin, BottomBorder = BorderEdgeStyle.Thin, RightBorder = BorderEdgeStyle.Thin, BorderColorRole = ModelColorRole.ModelMuted },
            new BuiltInQuickStyleSpec { Name = "Check Cell", SizeOffsetPt = 0, FontColorRole = ModelColorRole.Accent, FillColorRole = ModelColorRole.ImportFill, BottomBorder = BorderEdgeStyle.Double, BorderColorRole = ModelColorRole.Accent },
            new BuiltInQuickStyleSpec { Name = "Explanatory Text", SizeOffsetPt = 0, Italic = true, FontColorRole = ModelColorRole.ModelMuted },
            new BuiltInQuickStyleSpec { Name = "Hyperlink", SizeOffsetPt = 0, Underline = true, FontColorRole = ModelColorRole.ReferenceLink },
            new BuiltInQuickStyleSpec { Name = "Input", SizeOffsetPt = 0, FontColorRole = ModelColorRole.ModelInput, FillColorRole = ModelColorRole.InputFill, LeftBorder = BorderEdgeStyle.Medium, BorderColorRole = ModelColorRole.ModelInput },
            new BuiltInQuickStyleSpec { Name = "Linked Cell", SizeOffsetPt = 0, FontColorRole = ModelColorRole.ModelLink, BottomBorder = BorderEdgeStyle.DottedThin, BorderColorRole = ModelColorRole.ModelLink },
            new BuiltInQuickStyleSpec { Name = "Note", SizeOffsetPt = 0, FontColorRole = ModelColorRole.ModelNeutral, FillColorRole = ModelColorRole.NeutralFill, LeftBorder = BorderEdgeStyle.Thin, TopBorder = BorderEdgeStyle.Thin, BottomBorder = BorderEdgeStyle.Thin, RightBorder = BorderEdgeStyle.Thin, BorderColorRole = ModelColorRole.ModelMuted },
            new BuiltInQuickStyleSpec { Name = "Output", SizeOffsetPt = 0, Bold = true, FontColorRole = ModelColorRole.Primary, BottomBorder = BorderEdgeStyle.Medium, BorderColorRole = ModelColorRole.Primary },
            new BuiltInQuickStyleSpec { Name = "Total", SizeOffsetPt = 0, Bold = true, FontColorRole = ModelColorRole.Ink, TopBorder = BorderEdgeStyle.Medium, BottomBorder = BorderEdgeStyle.Double, BorderColorRole = ModelColorRole.Primary },
            new BuiltInQuickStyleSpec { Name = "Warning Text", SizeOffsetPt = 0, FontColorRole = ModelColorRole.Negative }
        };

        public static IReadOnlyList<ModelStyleDefinition> All => Styles;
        public static IReadOnlyList<ModelStyleDefinition> BuiltInOverlappingStyles => Styles.Where(s => s.OverwritesBuiltInStyle).ToList();
        public static IReadOnlyList<BuiltInQuickStyleSpec> BuiltInQuickStyles => QuickStyles19;

        public static ModelStyleDefinition FindByRoleKey(string roleKey)
        {
            return Styles.FirstOrDefault(s => string.Equals(s.RoleKey, roleKey, StringComparison.OrdinalIgnoreCase));
        }

        public static string GetStyleName(ModelStyleDefinition def, bool useUnprefixed)
        {
            return useUnprefixed ? def.UnprefixedName : def.CompactName;
        }

        /// <summary>
        /// Maps a legacy A_* model style name from an older workbook to its current compact _* equivalent
        /// so Insert Model Styles can migrate existing cells cleanly before deleting the legacy style.
        /// </summary>
        public static bool TryMapLegacyStyleToCompact(string styleName, out string newCompactName)
        {
            newCompactName = null;
            if (string.IsNullOrWhiteSpace(styleName) ||
                !styleName.StartsWith(LegacyPrefix, StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }
            string suffix = styleName.Substring(LegacyPrefix.Length);
            foreach (ModelStyleDefinition def in Styles)
            {
                string compactSuffix = def.CompactName.StartsWith(DefaultPrefix, StringComparison.Ordinal)
                    ? def.CompactName.Substring(DefaultPrefix.Length)
                    : def.CompactName;
                if (string.Equals(suffix, compactSuffix, StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(suffix, def.UnprefixedName, StringComparison.OrdinalIgnoreCase))
                {
                    newCompactName = def.CompactName;
                    return true;
                }
            }
            return false;
        }

        /// <summary>
        /// Resolves workbook style name from workbook property OKOModelStylePrefix:
        /// "_" maps to compact names; blank maps to unprefixed names; any other prefix is prepended to UnprefixedName.
        /// </summary>
        public static string GetStyleNameForPrefix(ModelStyleDefinition def, string prefix)
        {
            if (string.IsNullOrEmpty(prefix)) return def.UnprefixedName;
            if (string.Equals(prefix, DefaultPrefix, StringComparison.Ordinal)) return def.CompactName;
            return prefix + def.UnprefixedName;
        }

        public static Color? ResolveRoleColor(ProfileConfig profile, ModelColorRole role)
        {
            if (role == ModelColorRole.None) return null;
            ProfileConfig p = profile ?? ProfileConfig.CreateDefault();
            string hex;
            switch (role)
            {
                case ModelColorRole.Primary: hex = p.Palette.Primary; break;
                case ModelColorRole.Paper: hex = p.Palette.Paper; break;
                case ModelColorRole.Ink: hex = p.Palette.Ink; break;
                case ModelColorRole.Accent: hex = p.Palette.Accent; break;
                case ModelColorRole.Positive: hex = p.Palette.Positive; break;
                case ModelColorRole.Negative: hex = p.Palette.Negative; break;
                case ModelColorRole.ModelMuted: hex = p.ModelMutedHex; break;
                case ModelColorRole.InputFill: hex = p.InputFillHex; break;
                case ModelColorRole.PositiveFill: hex = p.PositiveFillHex; break;
                case ModelColorRole.ImportFill: hex = p.ImportFillHex; break;
                case ModelColorRole.ExportFill: hex = p.ExportFillHex; break;
                case ModelColorRole.CalcFill: hex = p.CalcFillHex; break;
                case ModelColorRole.NeutralFill: hex = p.NeutralFillHex; break;
                case ModelColorRole.NegativeFill: hex = p.NegativeFillHex; break;
                case ModelColorRole.NegativeInk: hex = p.NegativeInkHex; break;
                case ModelColorRole.ModelNeutral: hex = p.ModelNeutralHex; break;
                case ModelColorRole.ModelLink: hex = p.ModelLinkHex; break;
                case ModelColorRole.ModelInput: hex = p.ModelInputHex; break;
                case ModelColorRole.ReferenceLink: hex = p.ReferenceLinkHex; break;
                default: return null;
            }
            return ColorPalette.TryParseHex(hex, out Color c) ? c : (Color?)null;
        }
    }
}
