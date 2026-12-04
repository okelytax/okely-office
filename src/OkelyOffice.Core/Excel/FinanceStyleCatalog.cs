using System;
using System.Collections.Generic;
using System.Linq;

namespace OkelyOffice.Core.Excel
{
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
            return name.StartsWith("__", StringComparison.Ordinal) ||
                   name.StartsWith("Z_", StringComparison.OrdinalIgnoreCase) ||
                   name.StartsWith("FF ", StringComparison.OrdinalIgnoreCase);
        }

        public static IReadOnlyList<FinanceStyleDefinition> DefaultAll => Build("$");

        public static FinanceStyleDefinition FindByName(string name, string currencySymbol = "$")
        {
            if (name != null && name.StartsWith("Z_", StringComparison.OrdinalIgnoreCase))
                name = "__" + name.Substring(2);
            return Build(currencySymbol).FirstOrDefault(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase));
        }
    }
}
