using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace OKO.Core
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
        public int StartIndex { get; set; }
        public int Length { get; set; }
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
    /// (e.g., $1,250,000 -&gt; $1.25m) using half-away-from-zero rounding while strictly skipping dates, identifiers,
    /// invoice/reference/account/ID/month-name contexts, percentages, already-scaled tokens, and unlabelled numbers.
    /// </summary>
    public static class CurrencyAmountConverter
    {
        // Matches currency-labelled amounts including balanced parentheses ($1,250,000) while flagging any trailing suffix.
        private static readonly Regex CurrencyTokenRegex = new Regex(
            @"(?:(?<open>\()\s*)?(?:(?<sign>[-+−])\s*)?(?<curr>(?:AUD|USD|EUR|GBP|NZD|CAD|SGD|HKD|JPY|CHF)\s+|(?:A|AU|US|NZ|CA|HK|SG)?\$|£|€|¥)\s*(?<num>\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?)(?<suffix>[A-Za-z%]+)?(?<close>\))?",
            RegexOptions.Compiled);

        private static readonly Regex PlainNumericOrNonCurrencyTokenRegex = new Regex(
            @"\b(?:\d{4}-\d{2}-\d{2}|\d{1,2}/\d{1,2}/\d{2,4}|\d+(?:\.\d+)?%|0\d{2,}|\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?)\b",
            RegexOptions.Compiled);

        // Preceding identifier/date context that disqualifies an immediately following token
        private static readonly Regex PrecedingContextRegex = new Regex(
            @"\b(?:invoice|inv\.?|reference|ref\.?|identifier|ident\.?|account|acct\.?|acc\.?|id|no\.?|number|code|order|ticket|case|jan|january|feb|february|mar|march|apr|april|may|jun|june|jul|july|aug|august|sep|sept|september|oct|october|nov|november|dec|december)\s*(?:[#:]|\s)*$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        // Immediately following month-name context (e.g., "$12 Jan")
        private static readonly Regex FollowingMonthRegex = new Regex(
            @"^\s+(?:jan|january|feb|february|mar|march|apr|april|may|jun|june|jul|july|aug|august|sep|sept|september|oct|october|nov|november|dec|december)\b",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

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

        /// <summary>
        /// Formats a scaled numeric value using midpoint rounding away from zero (matching Int(abs(scaled) * factor + 0.5)).
        /// </summary>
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
            decimal absRounded = Math.Round(Math.Abs(scaled), decimals, MidpointRounding.AwayFromZero);
            string format = decimals == 0 ? "#,##0" : "#,##0." + new string('0', decimals);
            string formattedNum = absRounded.ToString(format, CultureInfo.InvariantCulture);
            string suffix = GetLowerSuffix(unit);
            string prefix = currencyPrefix ?? string.Empty;

            if (scaled < 0 && absRounded > 0)
            {
                return useParenthesesForNegative
                    ? $"({prefix}{formattedNum}{suffix})"
                    : $"-{prefix}{formattedNum}{suffix}";
            }
            return $"{prefix}{formattedNum}{suffix}";
        }

        /// <summary>
        /// Previews surgical replacement of currency-labelled amounts inside a plain text segment.
        /// For Word ranges containing fields, guard or split around fields BEFORE passing non-field segments here.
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

                bool hasBalancedParens = !string.IsNullOrEmpty(open) && !string.IsNullOrEmpty(close);
                string leadingOuter = (!hasBalancedParens && !string.IsNullOrEmpty(open)) ? open : string.Empty;
                string trailingOuter = (!hasBalancedParens && !string.IsNullOrEmpty(close)) ? close : string.Empty;

                // Skip already-scaled tokens or percentage/unit tokens (e.g. $1.2m, ($1.2m), $(1.2m))
                if (!string.IsNullOrEmpty(suffix))
                {
                    AddSkip(preview, locationLabel, raw, $"Skipped token with existing suffix '{suffix}'.");
                    continue;
                }

                // Skip leading-zero identifier like $00123
                if (numStr.Length > 1 && numStr[0] == '0' && numStr[1] != '.')
                {
                    AddSkip(preview, locationLabel, raw, "Skipped leading-zero identifier.");
                    continue;
                }

                // Check surrounding character boundaries: reject alphanumeric, '/', ':', or '-' adjacency
                if (m.Index > 0)
                {
                    char prevChar = text[m.Index - 1];
                    if (char.IsLetterOrDigit(prevChar) || prevChar == '/' || prevChar == ':' || prevChar == '-')
                    {
                        AddSkip(preview, locationLabel, raw, "Skipped token adjacent to alphanumeric, '/', ':', or '-'.");
                        continue;
                    }
                }

                int endIdx = m.Index + m.Length;
                if (endIdx < text.Length)
                {
                    char nextChar = text[endIdx];
                    if (nextChar == '/' || nextChar == ':' || nextChar == '-' || char.IsDigit(nextChar) ||
                        (nextChar == '.' && endIdx + 1 < text.Length && char.IsDigit(text[endIdx + 1])))
                    {
                        AddSkip(preview, locationLabel, raw, "Skipped token adjacent to '/', ':', '-', or version/malformed numeric characters.");
                        continue;
                    }
                }

                // Check preceding invoice/reference/identifier/account/ID/month-name context
                int lookbackStart = Math.Max(0, m.Index - 32);
                string preceding = text.Substring(lookbackStart, m.Index - lookbackStart);
                if (PrecedingContextRegex.IsMatch(preceding))
                {
                    AddSkip(preview, locationLabel, raw, "Skipped token in invoice/reference/account/ID/month context.");
                    continue;
                }

                int lookaheadLen = Math.Min(20, text.Length - endIdx);
                if (lookaheadLen > 0 && FollowingMonthRegex.IsMatch(text.Substring(endIdx, lookaheadLen)))
                {
                    AddSkip(preview, locationLabel, raw, "Skipped token adjacent to a month name.");
                    continue;
                }

                string cleanNum = numStr.Replace(",", string.Empty);
                if (!decimal.TryParse(cleanNum, NumberStyles.Number, CultureInfo.InvariantCulture, out decimal parsed))
                {
                    AddSkip(preview, locationLabel, raw, "Could not parse numeric amount.");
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
                    StartIndex = m.Index,
                    Length = m.Length,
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
                    AddSkip(preview, locationLabel, nm.Value, ClassifySkippedToken(nm.Value));
                }
            }

            return preview;
        }

        private static void AddSkip(TextConversionPreview preview, string location, string raw, string reason)
        {
            preview.SkippedCount++;
            preview.Changes.Add(new AmountConversionChange
            {
                Location = location,
                Original = raw,
                Replacement = raw,
                Converted = false,
                Reason = reason
            });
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
