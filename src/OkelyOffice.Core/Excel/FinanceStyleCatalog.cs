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

        // Z_ finance styles ONLY change the number format!
        public bool IncludeNumber => true;
        public bool IncludeFont => false;
        public bool IncludeAlignment => false;
        public bool IncludeBorder => false;
        public bool IncludePatterns => false;
        public bool IncludeProtection => false;
    }

    /// <summary>
    /// Complete 26-style Z_ number-only finance format style catalog.
    /// Applying any Z_ style modifies strictly the cell number format.
    /// </summary>
    public static class FinanceStyleCatalog
    {
        public static IReadOnlyList<FinanceStyleDefinition> Build(string currencySymbol = "$")
        {
            string curr = string.IsNullOrWhiteSpace(currencySymbol) ? "$" : currencySymbol.Trim();
            return new List<FinanceStyleDefinition>
            {
                // General and date (2)
                new FinanceStyleDefinition { Name = "Z_General", NumberFormat = "General", Category = "General" },
                new FinanceStyleDefinition { Name = "Z_YYYY-MM-DD", NumberFormat = "yyyy-mm-dd", Category = "Date" },

                // Amounts & negative conventions (6)
                new FinanceStyleDefinition { Name = "Z_0", NumberFormat = "#,##0;(#,##0);\"-\"_-;@", Category = "Number" },
                new FinanceStyleDefinition { Name = "Z_0.00", NumberFormat = "#,##0.00;(#,##0.00);\"-\"_-;@", Category = "Number" },
                new FinanceStyleDefinition { Name = "Z_(0)", NumberFormat = "#,##0_);(#,##0);\"-\"_-;@", Category = "Number" },
                new FinanceStyleDefinition { Name = "Z_(0.00)", NumberFormat = "#,##0.00_);(#,##0.00);\"-\"_-;@", Category = "Number" },
                new FinanceStyleDefinition { Name = "Z_-0", NumberFormat = "#,##0;-#,##0;\"-\"_-;@", Category = "Number" },
                new FinanceStyleDefinition { Name = "Z_-0.00", NumberFormat = "#,##0.00;-#,##0.00;\"-\"_-;@", Category = "Number" },

                // Movement arrows (2)
                new FinanceStyleDefinition { Name = "Z_▲0 ▼0", NumberFormat = "\"▲\"#,##0;\"▼\"#,##0;\"-\"_-;@", Category = "Arrows" },
                new FinanceStyleDefinition { Name = "Z_▲0.00 ▼0.00", NumberFormat = "\"▲\"#,##0.00;\"▼\"#,##0.00;\"-\"_-;@", Category = "Arrows" },

                // Currencies (2)
                new FinanceStyleDefinition { Name = "Z_$#,##0", NumberFormat = $"{curr}#,##0;({curr}#,##0);\"-\"_-;@", Category = "Currency" },
                new FinanceStyleDefinition { Name = "Z_$#,##0.00", NumberFormat = $"{curr}#,##0.00;({curr}#,##0.00);\"-\"_-;@", Category = "Currency" },

                // Percentages (2)
                new FinanceStyleDefinition { Name = "Z_0%", NumberFormat = "0%;(0%);\"-\"_-;@", Category = "Percent" },
                new FinanceStyleDefinition { Name = "Z_0.00%", NumberFormat = "0.00%;(0.00%);\"-\"_-;@", Category = "Percent" },

                // Basis points display styles (2)
                new FinanceStyleDefinition { Name = "Z_0 bps", NumberFormat = "#,##0\" bps\";(#,##0\" bps\");\"-\"_-;@", Category = "BasisPoints" },
                new FinanceStyleDefinition { Name = "Z_0.00 bps", NumberFormat = "#,##0.00\" bps\";(#,##0.00\" bps\");\"-\"_-;@", Category = "BasisPoints" },

                // Scaled compact lowercase (4)
                new FinanceStyleDefinition { Name = "Z_0.0k", NumberFormat = "#,##0.0,\"k\";(#,##0.0,\"k\");\"-\"_-;@", Category = "Scaled" },
                new FinanceStyleDefinition { Name = "Z_0.0m", NumberFormat = "#,##0.0,,\"m\";(#,##0.0,,\"m\");\"-\"_-;@", Category = "Scaled" },
                new FinanceStyleDefinition { Name = "Z_0.0b", NumberFormat = "#,##0.0,,,\"b\";(#,##0.0,,,\"b\");\"-\"_-;@", Category = "Scaled" },
                new FinanceStyleDefinition { Name = "Z_0.0t", NumberFormat = "#,##0.0,,,,\"t\";(#,##0.0,,,,\"t\");\"-\"_-;@", Category = "Scaled" },

                // Scaled variants (2)
                new FinanceStyleDefinition { Name = "Z_0.0 m", NumberFormat = "#,##0.0,,\" m\";(#,##0.0,,\" m\");\"-\"_-;@", Category = "Scaled" },
                new FinanceStyleDefinition { Name = "Z_0.0M upper", NumberFormat = "#,##0.0,,\"M\";(#,##0.0,,\"M\");\"-\"_-;@", Category = "Scaled" },

                // Scaled currencies (2)
                new FinanceStyleDefinition { Name = "Z_$0.0m", NumberFormat = $"{curr}#,##0.0,,\"m\";({curr}#,##0.0,,\"m\");\"-\"_-;@", Category = "ScaledCurrency" },
                new FinanceStyleDefinition { Name = "Z_$0.0 m", NumberFormat = $"{curr}#,##0.0,,\" m\";({curr}#,##0.0,,\" m\");\"-\"_-;@", Category = "ScaledCurrency" },

                // Debit / Credit accounting styles (2)
                new FinanceStyleDefinition { Name = "Z_DR 0.00 CR (0.00)", NumberFormat = "\"DR \"#,##0.00;\"CR \"(#,##0.00);\"-\"_-;@", Category = "DebitCredit" },
                new FinanceStyleDefinition { Name = "Z_CR 0.00 DR (0.00)", NumberFormat = "\"CR \"#,##0.00;\"DR \"(#,##0.00);\"-\"_-;@", Category = "DebitCredit" }
            };
        }

        public static IReadOnlyList<FinanceStyleDefinition> DefaultAll => Build("$");

        public static FinanceStyleDefinition FindByName(string name, string currencySymbol = "$")
        {
            return Build(currencySymbol).FirstOrDefault(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase));
        }
    }
}
