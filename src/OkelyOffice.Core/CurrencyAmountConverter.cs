using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace OkelyOffice.Core
{
    public enum AmountScaleUnit
    {
        K,
        M,
        B,
        T
    }

    public sealed class AmountConversionChange
    {
        public string Location { get; set; }
        public string Original { get; set; }
        public string Replacement { get; set; }
        public bool Converted { get; set; }
        public string Reason { get; set; }
    }

    public sealed class TextConversionPreview
    {
        public string ResultText { get; set; }
        public int ConvertedCount { get; set; }
        public int SkippedCount { get; set; }
        public List<AmountConversionChange> Changes { get; set; } = new List<AmountConversionChange>();
    }

    /// <summary>
    /// Converts identifiable currency-labelled amounts in text or eligible Excel numeric cells into scaled text
    /// (e.g., $1,250,000 -&gt; $1.25m) while strictly skipping dates, identifiers, percentages, already-scaled tokens, and unlabelled numbers.
    /// </summary>
    public static class CurrencyAmountConverter
    {
        // Matches currency-labelled amounts:
        //   $1,250,000 | -$1,250,000.50 | ($1,250,000) | A$500,000 | US$1,200,000 | AUD 2,500,000 | £750,000 | €3,200,000
        // Rejects tokens followed immediately by letters (already scaled like $1.2m or identifiers), % or / or -digits (dates/codes).
        private static readonly Regex CurrencyTokenRegex = new Regex(
            @"(?:(?<open>\()\s*)?(?:(?<sign>[-+−])\s*)?(?<curr>(?:AUD|USD|EUR|GBP|NZD|CAD|SGD|HKD|JPY|CHF)\s+|(?:A|AU|US|NZ|CA|HK|SG)?\$|£|€|¥)\s*(?<num>\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?)(?<suffix>[A-Za-z%]+)?(?<close>\))?",
            RegexOptions.Compiled);

        private static readonly Regex PlainNumericOrNonCurrencyTokenRegex = new Regex(
            @"\b(?:\d{4}-\d{2}-\d{2}|\d{1,2}/\d{1,2}/\d{2,4}|\d+(?:\.\d+)?%|0\d{2,}|\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?)\b",
            RegexOptions.Compiled);

        public static double GetDivisor(AmountScaleUnit unit)
        {
            switch (unit)
            {
                case AmountScaleUnit.K: return 1_000.0;
                case AmountScaleUnit.M: return 1_000_000.0;
                case AmountScaleUnit.B: return 1_000_000_000.0;
                case AmountScaleUnit.T: return 1_000_000_000_000.0;
                default: throw new ArgumentOutOfRangeException(nameof(unit));
            }
        }

        public static string GetLowerSuffix(AmountScaleUnit unit)
        {
            switch (unit)
            {
                case AmountScaleUnit.K: return "k";
                case AmountScaleUnit.M: return "m";
                case AmountScaleUnit.B: return "b";
                case AmountScaleUnit.T: return "t";
                default: throw new ArgumentOutOfRangeException(nameof(unit));
            }
        }

        public static bool ValidateDecimals(int decimals)
        {
            return decimals >= 0 && decimals <= 6;
        }

        public static string FormatScaledNumericValue(
            decimal value,
            AmountScaleUnit unit,
            int decimals,
            string currencyPrefix = "",
            bool useParenthesesForNegative = false)
        {
            if (!ValidateDecimals(decimals))
            {
                throw new ArgumentOutOfRangeException(nameof(decimals), "Decimals must be between 0 and 6.");
            }
            decimal divisor = (decimal)GetDivisor(unit);
            decimal scaled = value / divisor;
            decimal absScaled = Math.Abs(scaled);
            string format = decimals == 0 ? "#,##0" : "#,##0." + new string('0', decimals);
            string formattedNum = absScaled.ToString(format, CultureInfo.InvariantCulture);
            string suffix = GetLowerSuffix(unit);
            string prefix = currencyPrefix ?? string.Empty;

            if (scaled < 0)
            {
                return useParenthesesForNegative
                    ? $"({prefix}{formattedNum}{suffix})"
                    : $"-{prefix}{formattedNum}{suffix}";
            }
            return $"{prefix}{formattedNum}{suffix}";
        }

        /// <summary>
        /// Previews surgical replacement of currency-labelled amounts inside a plain text segment.
        /// For Word ranges containing fields, split the text around fields BEFORE passing non-field segments here.
        /// </summary>
        public static TextConversionPreview PreviewTextConversion(string text, AmountScaleUnit unit, int decimals, string locationLabel = "Selection")
        {
            if (!ValidateDecimals(decimals))
            {
                throw new ArgumentOutOfRangeException(nameof(decimals), "Decimals must be between 0 and 6.");
            }

            var preview = new TextConversionPreview { ResultText = text ?? string.Empty };
            if (string.IsNullOrEmpty(text))
            {
                return preview;
            }

            var occupiedSpans = new List<Tuple<int, int>>();
            var sb = new StringBuilder();
            int cursor = 0;

            foreach (Match m in CurrencyTokenRegex.Matches(text))
            {
                occupiedSpans.Add(Tuple.Create(m.Index, m.Index + m.Length));

                string raw = m.Value;
                string suffix = m.Groups["suffix"].Value;
                string open = m.Groups["open"].Value;
                string close = m.Groups["close"].Value;
                string sign = m.Groups["sign"].Value;
                string curr = m.Groups["curr"].Value;
                string numStr = m.Groups["num"].Value;

                // Reject mismatched parentheses like "($1,000" or "$1,000)" where paren belongs outside
                bool hasBalancedParens = !string.IsNullOrEmpty(open) && !string.IsNullOrEmpty(close);
                string leadingOuter = (!hasBalancedParens && !string.IsNullOrEmpty(open)) ? open : string.Empty;
                string trailingOuter = (!hasBalancedParens && !string.IsNullOrEmpty(close)) ? close : string.Empty;

                // Skip already-scaled tokens or percentage/unit tokens
                if (!string.IsNullOrEmpty(suffix))
                {
                    preview.SkippedCount++;
                    preview.Changes.Add(new AmountConversionChange
                    {
                        Location = locationLabel,
                        Original = raw,
                        Replacement = raw,
                        Converted = false,
                        Reason = $"Skipped token with existing suffix '{suffix}'."
                    });
                    continue;
                }

                // Check for leading zero identifier like $00123
                if (numStr.Length > 1 && numStr[0] == '0' && numStr[1] != '.')
                {
                    preview.SkippedCount++;
                    preview.Changes.Add(new AmountConversionChange
                    {
                        Location = locationLabel,
                        Original = raw,
                        Replacement = raw,
                        Converted = false,
                        Reason = "Skipped leading-zero identifier."
                    });
                    continue;
                }

                // Check surrounding character boundaries (avoid matching inside IDs like REF-$100-AB or dates)
                if (m.Index > 0 && char.IsLetterOrDigit(text[m.Index - 1]))
                {
                    preview.SkippedCount++;
                    preview.Changes.Add(new AmountConversionChange
                    {
                        Location = locationLabel,
                        Original = raw,
                        Replacement = raw,
                        Converted = false,
                        Reason = "Skipped ambiguous alphanumeric token."
                    });
                    continue;
                }
                int endIdx = m.Index + m.Length;
                if (endIdx < text.Length && (text[endIdx] == '/' || text[endIdx] == '-' && endIdx + 1 < text.Length && char.IsDigit(text[endIdx + 1])))
                {
                    preview.SkippedCount++;
                    preview.Changes.Add(new AmountConversionChange
                    {
                        Location = locationLabel,
                        Original = raw,
                        Replacement = raw,
                        Converted = false,
                        Reason = "Skipped ambiguous date/identifier token."
                    });
                    continue;
                }

                string cleanNum = numStr.Replace(",", string.Empty);
                if (!decimal.TryParse(cleanNum, NumberStyles.Number, CultureInfo.InvariantCulture, out decimal parsed))
                {
                    preview.SkippedCount++;
                    preview.Changes.Add(new AmountConversionChange
                    {
                        Location = locationLabel,
                        Original = raw,
                        Replacement = raw,
                        Converted = false,
                        Reason = "Could not parse numeric amount."
                    });
                    continue;
                }

                bool isNeg = hasBalancedParens || sign == "-" || sign == "−";
                if (isNeg)
                {
                    parsed = -Math.Abs(parsed);
                }

                string replacement = leadingOuter + FormatScaledNumericValue(parsed, unit, decimals, curr, hasBalancedParens) + trailingOuter;

                sb.Append(text, cursor, m.Index - cursor);
                sb.Append(replacement);
                cursor = m.Index + m.Length;

                preview.ConvertedCount++;
                preview.Changes.Add(new AmountConversionChange
                {
                    Location = locationLabel,
                    Original = raw,
                    Replacement = replacement,
                    Converted = true,
                    Reason = "Converted currency amount."
                });
            }

            sb.Append(text, cursor, text.Length - cursor);
            preview.ResultText = sb.ToString();

            // Count skipped non-currency numeric/date/id/percentage tokens for accurate preview reporting
            foreach (Match nm in PlainNumericOrNonCurrencyTokenRegex.Matches(text))
            {
                bool overlaps = false;
                foreach (var span in occupiedSpans)
                {
                    if (nm.Index < span.Item2 && (nm.Index + nm.Length) > span.Item1)
                    {
                        overlaps = true;
                        break;
                    }
                }
                if (!overlaps)
                {
                    preview.SkippedCount++;
                    preview.Changes.Add(new AmountConversionChange
                    {
                        Location = locationLabel,
                        Original = nm.Value,
                        Replacement = nm.Value,
                        Converted = false,
                        Reason = ClassifySkippedToken(nm.Value)
                    });
                }
            }

            return preview;
        }

        private static string ClassifySkippedToken(string token)
        {
            if (token.EndsWith("%", StringComparison.Ordinal)) return "Skipped percentage.";
            if (token.Contains("/") || token.Contains("-")) return "Skipped date or hyphenated identifier.";
            if (token.Length > 1 && token[0] == '0' && token[1] != '.') return "Skipped leading-zero identifier.";
            return "Skipped unlabelled number.";
        }
    }
}
