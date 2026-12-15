using System;
using System.Collections.Generic;
using System.Linq;

namespace OKO.Core.Excel
{
    public enum FinanceFormatSetupMode
    {
        Ask = 0,
        SilentNumberFormats = 1,
        FinanceStyles = 2,
        FormatSelectionOnly = 3
    }

    public sealed class FinanceStyleDefinition
    {
        public string Name { get; set; }
        public string NumberFormat { get; set; }
        public string Category { get; set; }

        // __ finance styles ONLY change the number format!
        public bool IncludeNumber => true;
        public bool IncludeFont => false;
        public bool IncludeAlignment => false;
        public bool IncludeBorder => false;
        public bool IncludePatterns => false;
        public bool IncludeProtection => false;
    }

    /// <summary>
    /// Complete 26-style __ number-only finance format style catalog.
    /// Applying any __ style modifies strictly the cell number format.
    /// </summary>
    public static class FinanceStyleCatalog
    {
        public static IReadOnlyList<FinanceStyleDefinition> Build(string currencySymbol = "$")
        {
            string curr = string.IsNullOrWhiteSpace(currencySymbol) ? "$" : currencySymbol.Trim();
            return new List<FinanceStyleDefinition>
            {
                // General and date (2)
                new FinanceStyleDefinition { Name = "__General", NumberFormat = "General", Category = "General" },
                new FinanceStyleDefinition { Name = "__YYYY-MM-DD", NumberFormat = "yyyy-mm-dd", Category = "Date" },

                // Amounts & negative conventions (6)
                new FinanceStyleDefinition { Name = "__0", NumberFormat = "#,##0_);(#,##0);\"-\"_);@_)", Category = "Number" },
                new FinanceStyleDefinition { Name = "__0.00", NumberFormat = "#,##0.00_);(#,##0.00);\"-\"_);@_)", Category = "Number" },
                new FinanceStyleDefinition { Name = "__(0)", NumberFormat = "#,##0_);(#,##0);\"-\"_);@_)", Category = "Number" },
                new FinanceStyleDefinition { Name = "__(0.00)", NumberFormat = "#,##0.00_);(#,##0.00);\"-\"_);@_)", Category = "Number" },
                new FinanceStyleDefinition { Name = "__-0", NumberFormat = "#,##0_);-#,##0;\"-\"_);@_)", Category = "Number" },
                new FinanceStyleDefinition { Name = "__-0.00", NumberFormat = "#,##0.00_);-#,##0.00;\"-\"_);@_)", Category = "Number" },

                // Movement arrows (2)
                new FinanceStyleDefinition { Name = "__▲0 ▼0", NumberFormat = "\"↑ \" #,##0_);\"↓ \" (#,##0);\"-\"_);@_)", Category = "Arrows" },
                new FinanceStyleDefinition { Name = "__▲0.00 ▼0.00", NumberFormat = "\"↑ \" #,##0.00_);\"↓ \" (#,##0.00);\"-\"_);@_)", Category = "Arrows" },

                // Currencies (2)
                new FinanceStyleDefinition { Name = "__$#,##0", NumberFormat = $"\"{curr}\"#,##0_);(\"{curr}\"#,##0);\"-\"_);@_)", Category = "Currency" },
                new FinanceStyleDefinition { Name = "__$#,##0.00", NumberFormat = $"\"{curr}\"#,##0.00_);(\"{curr}\"#,##0.00);\"-\"_);@_)", Category = "Currency" },

                // Percentages (2)
                new FinanceStyleDefinition { Name = "__0%", NumberFormat = "0%_);(0%);\"-\"_);@_)", Category = "Percent" },
                new FinanceStyleDefinition { Name = "__0.00%", NumberFormat = "0.00%_);(0.00%);\"-\"_);@_)", Category = "Percent" },

                // Basis points display styles (2)
                new FinanceStyleDefinition { Name = "__0 bps", NumberFormat = "#,##0\" bps\"_);(#,##0\" bps\");\"-\"_);@_)", Category = "BasisPoints" },
                new FinanceStyleDefinition { Name = "__0.00 bps", NumberFormat = "#,##0.00\" bps\"_);(#,##0.00\" bps\");\"-\"_);@_)", Category = "BasisPoints" },

                // Scaled compact lowercase (4)
                new FinanceStyleDefinition { Name = "__0.0k", NumberFormat = "#,##0.0,\"k\"_);(#,##0.0,\"k\");\"-\"_);@_)", Category = "Scaled" },
                new FinanceStyleDefinition { Name = "__0.0m", NumberFormat = "#,##0.0,,\"m\"_);(#,##0.0,,\"m\");\"-\"_);@_)", Category = "Scaled" },
                new FinanceStyleDefinition { Name = "__0.0b", NumberFormat = "#,##0.0,,,\"b\"_);(#,##0.0,,,\"b\");\"-\"_);@_)", Category = "Scaled" },
                new FinanceStyleDefinition { Name = "__0.0t", NumberFormat = "#,##0.0,,,,\"t\"_);(#,##0.0,,,,\"t\");\"-\"_);@_)", Category = "Scaled" },

                // Scaled variants (2)
                new FinanceStyleDefinition { Name = "__0.0 m", NumberFormat = "#,##0.0,,\" m\"_);(#,##0.0,,\" m\");\"-\"_);@_)", Category = "Scaled" },
                new FinanceStyleDefinition { Name = "__0.0M upper", NumberFormat = "#,##0.0,,\"M\"_);(#,##0.0,,\"M\");\"-\"_);@_)", Category = "Scaled" },

                // Scaled currencies (2)
                new FinanceStyleDefinition { Name = "__$0.0m", NumberFormat = $"\"{curr}\"#,##0.0,,\"m\"_);(\"{curr}\"#,##0.0,,\"m\");\"-\"_);@_)", Category = "ScaledCurrency" },
                new FinanceStyleDefinition { Name = "__$0.0 m", NumberFormat = $"\"{curr}\"#,##0.0,,\" m\"_);(\"{curr}\"#,##0.0,,\" m\");\"-\"_);@_)", Category = "ScaledCurrency" },

                // Debit / Credit accounting styles (2)
                new FinanceStyleDefinition { Name = "__DR 0.00 CR (0.00)", NumberFormat = "\"DR \" #,##0.00_);\"CR \" (#,##0.00);\"-\"_);@_)", Category = "DebitCredit" },
                new FinanceStyleDefinition { Name = "__CR 0.00 DR (0.00)", NumberFormat = "\"CR \" #,##0.00_);\"DR \" (#,##0.00);\"-\"_);@_)", Category = "DebitCredit" }
            };
        }

        public static bool IsRecognizedFinanceStyleName(string name)
        {
            if (string.IsNullOrWhiteSpace(name)) return false;
            return name.StartsWith("__", StringComparison.Ordinal);
        }

        public static IReadOnlyList<FinanceStyleDefinition> DefaultAll => Build("$");

        public static FinanceStyleDefinition FindByName(string name, string currencySymbol = "$")
        {
            return Build(currencySymbol).FirstOrDefault(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase));
        }

        /// <summary>
        /// Additional Ctrl+1 Custom number formats registered by Finance Silent beyond the 26 __* Cell Styles:
        /// thousands-comma percentages, 0dp/1dp/2dp scaled k/m/b/bn, 4dp precision, and 4-section
        /// [Black] positive / [Red] negative / [Black] "-" zero / [Magenta] text counterparts,
        /// normalized to OKO's standard _) right-edge alignment.
        /// </summary>
        private static readonly string[] SilentAdditionalNumberFormats =
        {
            // Monochrome additions (0dp/2dp unscaled and 1dp k/m/b/t already included from __* styles)
            "#,##0.00%_);(#,##0.00%);\"-\"_);@_)",
            "#,##0%_);(#,##0%);\"-\"_);@_)",
            "#,##0.00,\"k\"_);(#,##0.00,\"k\");\"-\"_);@_)",
            "#,##0,\"k\"_);(#,##0,\"k\");\"-\"_);@_)",
            "#,##0.00,,\"m\"_);(#,##0.00,,\"m\");\"-\"_);@_)",
            "#,##0,,\"m\"_);(#,##0,,\"m\");\"-\"_);@_)",
            "#,##0.00,,,\"b\"_);(#,##0.00,,,\"b\");\"-\"_);@_)",
            "#,##0,,,\"b\"_);(#,##0,,,\"b\");\"-\"_);@_)",
            "#,##0.00,,,\"bn\"_);(#,##0.00,,,\"bn\");\"-\"_);@_)",
            "#,##0.0,,,\"bn\"_);(#,##0.0,,,\"bn\");\"-\"_);@_)",
            "#,##0,,,\"bn\"_);(#,##0,,,\"bn\");\"-\"_);@_)",
            "#,##0.0000_);(#,##0.0000);\"-\"_);@_)",

            // 4-section coloured variants: [Black] positive ; [Red] negative ; [Black] "-" zero ; [Magenta] text
            "[Black]#,##0.00%_);[Red](#,##0.00%);[Black]\"-\"_);[Magenta]@_)",
            "[Black]#,##0%_);[Red](#,##0%);[Black]\"-\"_);[Magenta]@_)",
            "[Black]#,##0.00_);[Red](#,##0.00);[Black]\"-\"_);[Magenta]@_)",
            "[Black]#,##0_);[Red](#,##0);[Black]\"-\"_);[Magenta]@_)",
            "[Black]#,##0.00,\"k\"_);[Red](#,##0.00,\"k\");[Black]\"-\"_);[Magenta]@_)",
            "[Black]#,##0,\"k\"_);[Red](#,##0,\"k\");[Black]\"-\"_);[Magenta]@_)",
            "[Black]#,##0.00,,\"m\"_);[Red](#,##0.00,,\"m\");[Black]\"-\"_);[Magenta]@_)",
            "[Black]#,##0,,\"m\"_);[Red](#,##0,,\"m\");[Black]\"-\"_);[Magenta]@_)",
            "[Black]#,##0.00,,,\"b\"_);[Red](#,##0.00,,,\"b\");[Black]\"-\"_);[Magenta]@_)",
            "[Black]#,##0,,,\"b\"_);[Red](#,##0,,,\"b\");[Black]\"-\"_);[Magenta]@_)",
            "[Black]#,##0.00,,,\"bn\"_);[Red](#,##0.00,,,\"bn\");[Black]\"-\"_);[Magenta]@_)",
            "[Black]#,##0.0,,,\"bn\"_);[Red](#,##0.0,,,\"bn\");[Black]\"-\"_);[Magenta]@_)",
            "[Black]#,##0,,,\"bn\"_);[Red](#,##0,,,\"bn\");[Black]\"-\"_);[Magenta]@_)",
            "[Black]#,##0.0000_);[Red](#,##0.0000);[Black]\"-\"_);[Magenta]@_)"
        };

        /// <summary>
        /// Returns the distinct non-General number-format codes registered by Finance Silent into
        /// Excel's Format Cells (Ctrl+1 -> Custom) table without adding workbook Cell Styles:
        /// all distinct formats from the 26-style Finance catalog plus the expanded Ctrl+1 silent set.
        /// </summary>
        public static IReadOnlyList<string> BuildDistinctNumberFormats(string currencySymbol = "$")
        {
            var seen = new HashSet<string>(StringComparer.Ordinal);
            var list = new List<string>();
            foreach (FinanceStyleDefinition def in Build(currencySymbol))
            {
                if (string.IsNullOrWhiteSpace(def.NumberFormat) ||
                    string.Equals(def.NumberFormat.Trim(), "General", StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }
                if (seen.Add(def.NumberFormat))
                {
                    list.Add(def.NumberFormat);
                }
            }
            foreach (string extra in SilentAdditionalNumberFormats)
            {
                if (seen.Add(extra))
                {
                    list.Add(extra);
                }
            }
            return list;
        }

        public static FinanceFormatSetupMode ParseSetupMode(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return FinanceFormatSetupMode.Ask;
            switch (raw.Trim().ToLowerInvariant())
            {
                case "silent":
                case "numberformats":
                case "numberformatsonly":
                    return FinanceFormatSetupMode.SilentNumberFormats;
                case "styles":
                case "financestyles":
                    return FinanceFormatSetupMode.FinanceStyles;
                case "formatonly":
                case "formatselectiononly":
                case "skip":
                    return FinanceFormatSetupMode.FormatSelectionOnly;
                default:
                    return FinanceFormatSetupMode.Ask;
            }
        }

        public static string ToPersistedModeToken(FinanceFormatSetupMode mode)
        {
            switch (mode)
            {
                case FinanceFormatSetupMode.SilentNumberFormats: return "Silent";
                case FinanceFormatSetupMode.FinanceStyles: return "Styles";
                case FinanceFormatSetupMode.FormatSelectionOnly: return "FormatOnly";
                default: return string.Empty;
            }
        }
    }
}
