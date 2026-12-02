using System;
using System.Collections.Generic;
using System.Linq;

namespace OkelyOffice.Core.Excel
{
    public enum BorderEdgeStyle
    {
        None,
        Thin,
        Medium,
        Double
    }

    public sealed class ModelStyleDefinition
    {
        public string RoleKey { get; set; }
        public string CompactName { get; set; }
        public string UnprefixedName { get; set; }
        public string Category { get; set; } // "Heading" or "ModelRole"
        public string FontName { get; set; } = "Calibri";
        public double FontSizePt { get; set; } = 11.0;
        public bool Bold { get; set; }
        public bool Italic { get; set; }
        public string FontColorHex { get; set; } = "#111827";
        public string FillColorHex { get; set; } // null = no fill
        public BorderEdgeStyle TopBorder { get; set; } = BorderEdgeStyle.None;
        public BorderEdgeStyle BottomBorder { get; set; } = BorderEdgeStyle.None;
        public string BorderColorHex { get; set; } = "#1E3A5F";

        // Model styles ALWAYS preserve number format, alignment, wrapping, and protection!
        public bool IncludeNumber => false;
        public bool IncludeAlignment => false;
        public bool IncludeProtection => false;
        public bool IncludeFont => true;
        public bool IncludePatterns => true;
        public bool IncludeBorder => true;
    }

    /// <summary>
    /// Complete original 25-style compact A_ model-style catalog with neutral visual design
    /// and opt-in unprefixed equivalents.
    /// </summary>
    public static class ModelStyleCatalog
    {
        private static readonly List<ModelStyleDefinition> Styles = new List<ModelStyleDefinition>
        {
            // Headings (6)
            new ModelStyleDefinition { RoleKey = "Title", CompactName = "A_Title", UnprefixedName = "Title", Category = "Heading", FontSizePt = 16, Bold = true, FontColorHex = "#1E3A5F", BottomBorder = BorderEdgeStyle.Medium, BorderColorHex = "#1E3A5F" },
            new ModelStyleDefinition { RoleKey = "H1", CompactName = "A_H1", UnprefixedName = "Heading 1", Category = "Heading", FontSizePt = 13, Bold = true, FontColorHex = "#FFFFFF", FillColorHex = "#1E3A5F" },
            new ModelStyleDefinition { RoleKey = "H2", CompactName = "A_H2", UnprefixedName = "Heading 2", Category = "Heading", FontSizePt = 12, Bold = true, FontColorHex = "#1E3A5F", FillColorHex = "#E2E8F0", BottomBorder = BorderEdgeStyle.Thin, BorderColorHex = "#94A3B8" },
            new ModelStyleDefinition { RoleKey = "H3", CompactName = "A_H3", UnprefixedName = "Heading 3", Category = "Heading", FontSizePt = 11, Bold = true, FontColorHex = "#1E3A5F", BottomBorder = BorderEdgeStyle.Thin, BorderColorHex = "#CBD5E1" },
            new ModelStyleDefinition { RoleKey = "H4", CompactName = "A_H4", UnprefixedName = "Heading 4", Category = "Heading", FontSizePt = 11, Bold = true, Italic = true, FontColorHex = "#334155" },
            new ModelStyleDefinition { RoleKey = "Table", CompactName = "A_Table", UnprefixedName = "Table", Category = "Heading", FontSizePt = 11, Bold = true, FontColorHex = "#FFFFFF", FillColorHex = "#334155", BottomBorder = BorderEdgeStyle.Thin, BorderColorHex = "#0F172A" },

            // Model roles (19)
            new ModelStyleDefinition { RoleKey = "Input", CompactName = "A_Input", UnprefixedName = "Input", Category = "ModelRole", FontColorHex = "#1D4ED8", FillColorHex = "#EFF6FF" },
            new ModelStyleDefinition { RoleKey = "Import", CompactName = "A_Import", UnprefixedName = "Import", Category = "ModelRole", FontColorHex = "#0F766E", FillColorHex = "#F0FDFA" },
            new ModelStyleDefinition { RoleKey = "Calculation", CompactName = "A_Calculation", UnprefixedName = "Calculation", Category = "ModelRole", FontColorHex = "#111827", FillColorHex = null },
            new ModelStyleDefinition { RoleKey = "LinkSame", CompactName = "A_Link Same", UnprefixedName = "Same-sheet Link", Category = "ModelRole", FontColorHex = "#166534", FillColorHex = null },
            new ModelStyleDefinition { RoleKey = "LinkSheet", CompactName = "A_Link Sheet", UnprefixedName = "Other-sheet Link", Category = "ModelRole", FontColorHex = "#15803D", FillColorHex = "#F0FDF4" },
            new ModelStyleDefinition { RoleKey = "LinkBook", CompactName = "A_Link Book", UnprefixedName = "External-workbook Link", Category = "ModelRole", FontColorHex = "#6D28D9", FillColorHex = "#F5F3FF" },
            new ModelStyleDefinition { RoleKey = "Output", CompactName = "A_Output", UnprefixedName = "Output", Category = "ModelRole", Bold = true, FontColorHex = "#1E3A5F", FillColorHex = "#DBEAFE", TopBorder = BorderEdgeStyle.Thin, BottomBorder = BorderEdgeStyle.Thin, BorderColorHex = "#1E3A5F" },
            new ModelStyleDefinition { RoleKey = "Export", CompactName = "A_Export", UnprefixedName = "Export", Category = "ModelRole", Bold = true, FontColorHex = "#115E59", FillColorHex = "#CCFBF1", BottomBorder = BorderEdgeStyle.Thin, BorderColorHex = "#0D9488" },
            new ModelStyleDefinition { RoleKey = "Source", CompactName = "A_Source", UnprefixedName = "Source Comment", Category = "ModelRole", FontSizePt = 10, Italic = true, FontColorHex = "#475569" },
            new ModelStyleDefinition { RoleKey = "Units", CompactName = "A_Units", UnprefixedName = "Units", Category = "ModelRole", FontSizePt = 10, Italic = true, FontColorHex = "#334155", FillColorHex = "#F8FAFC" },
            new ModelStyleDefinition { RoleKey = "Total", CompactName = "A_Total", UnprefixedName = "Total", Category = "ModelRole", Bold = true, FontColorHex = "#111827", FillColorHex = "#F1F5F9", TopBorder = BorderEdgeStyle.Thin, BottomBorder = BorderEdgeStyle.Double, BorderColorHex = "#1E3A5F" },
            new ModelStyleDefinition { RoleKey = "Sensitivity", CompactName = "A_Sensitivity", UnprefixedName = "Sensitivity Input", Category = "ModelRole", Bold = true, FontColorHex = "#9A3412", FillColorHex = "#FFEDD5" },
            new ModelStyleDefinition { RoleKey = "Subtotal", CompactName = "A_Subtotal", UnprefixedName = "Subtotal", Category = "ModelRole", Bold = true, FontColorHex = "#1F2937", TopBorder = BorderEdgeStyle.Thin, BottomBorder = BorderEdgeStyle.Thin, BorderColorHex = "#64748B" },
            new ModelStyleDefinition { RoleKey = "CloseBal", CompactName = "A_Close Bal", UnprefixedName = "Closing Balance", Category = "ModelRole", Bold = true, FontColorHex = "#1E3A5F", FillColorHex = "#E2E8F0", TopBorder = BorderEdgeStyle.Thin, BottomBorder = BorderEdgeStyle.Double, BorderColorHex = "#1E3A5F" },
            new ModelStyleDefinition { RoleKey = "WIP", CompactName = "A_WIP", UnprefixedName = "Work in Progress", Category = "ModelRole", Bold = true, FontColorHex = "#92400E", FillColorHex = "#FEF3C7" },
            new ModelStyleDefinition { RoleKey = "CheckCell", CompactName = "A_Check Cell", UnprefixedName = "Check Cell", Category = "ModelRole", Bold = true, FontColorHex = "#1E293B", FillColorHex = "#E2E8F0", TopBorder = BorderEdgeStyle.Thin, BottomBorder = BorderEdgeStyle.Thin, BorderColorHex = "#475569" },
            new ModelStyleDefinition { RoleKey = "Good", CompactName = "A_Good", UnprefixedName = "Good", Category = "ModelRole", FontColorHex = "#166534", FillColorHex = "#DCFCE7" },
            new ModelStyleDefinition { RoleKey = "Neutral", CompactName = "A_Neutral", UnprefixedName = "Neutral", Category = "ModelRole", FontColorHex = "#854D0E", FillColorHex = "#FEF9C3" },
            new ModelStyleDefinition { RoleKey = "Bad", CompactName = "A_Bad", UnprefixedName = "Bad", Category = "ModelRole", FontColorHex = "#991B1B", FillColorHex = "#FEE2E2" }
        };

        public static IReadOnlyList<ModelStyleDefinition> All => Styles;

        public static ModelStyleDefinition FindByRoleKey(string roleKey)
        {
            return Styles.FirstOrDefault(s => string.Equals(s.RoleKey, roleKey, StringComparison.OrdinalIgnoreCase));
        }

        public static string GetStyleName(ModelStyleDefinition def, bool useUnprefixed)
        {
            return useUnprefixed ? def.UnprefixedName : def.CompactName;
        }
    }
}
