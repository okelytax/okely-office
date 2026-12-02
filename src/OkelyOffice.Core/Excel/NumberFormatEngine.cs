using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace OkelyOffice.Core.Excel
{
    public enum ScaleUnit
    {
        None = 0,
        Thousands = 1,
        Millions = 2,
        Billions = 3,
        Trillions = 4
    }

    public enum NegativeStyle
    {
        Parentheses,
        AdjacentMinus,
        LeftAlignedMinus
    }

    public enum CurrencyStyle
    {
        Adjacent,
        LeftAligned,
        None
    }

    public enum ZeroDisplayMode
    {
        Zero,
        Dash,
        Nil,
        Blank,
        Mixed
    }

    public enum DebitCreditStyle
    {
        Off,
        AdjacentDrCr,
        AdjacentCrDr,
        LeftAlignedDrCr,
        LeftAlignedCrDr
    }

    public enum MovementArrowStyle
    {
        Off,
        AdjacentUpDown,
        LeftAlignedUpDown,
        AdjacentDownUp,
        LeftAlignedDownUp
    }

    public enum ExplicitNumberFormatKind
    {
        FinanceDefault,
        General,
        Number0Dp,
        Number2Dp,
        Currency0Dp,
        Currency2Dp,
        Percent0Dp,
        Percent2Dp,
        DateIso
    }

    public sealed class FormatTransformResult
    {
        public bool Changed { get; set; }
        public bool Skipped { get; set; }
        public string OutputFormat { get; set; }
        public string Reason { get; set; }
    }

    public sealed class ScaleInspection
    {
        public ScaleUnit Unit { get; set; }
        public bool HasVisibleSuffix { get; set; }
        public bool Compatible { get; set; }
    }

    /// <summary>
    /// Surgical multi-section Excel number-format parser and transformer.
    /// Preserves unrelated sections (positive, negative, zero, text), colour tokens, currency symbols,
    /// grouping, and scaling wherever safe, and skips untransformable formats with an explicit reason.
    /// </summary>
    public static class NumberFormatEngine
    {
        private static readonly Regex ColorOrConditionToken = new Regex(@"^(\[[^\]]+\])+", RegexOptions.Compiled);
        private static readonly Regex DateTimeToken = new Regex(@"(?:yyyy|yy|mmmm|mmm|mm|dddd|ddd|dd|hh|ss|am/pm|a/p)", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex CurrencyPrefixRegex = new Regex(@"(?<sym>(?:\[\$[^\]]+\]|(?:AUD|USD|EUR|GBP|NZD|CAD)\s*|(?:A|AU|US|NZ)?\$|£|€|¥))(?<pad>\*\s*)?", RegexOptions.Compiled);

        public static List<string> SplitSections(string format)
        {
            var sections = new List<string>();
            if (string.IsNullOrEmpty(format))
            {
                sections.Add("General");
                return sections;
            }

            var sb = new StringBuilder();
            bool inQuotes = false;
            bool escaped = false;
            foreach (char ch in format)
            {
                if (escaped)
                {
                    sb.Append(ch);
                    escaped = false;
                    continue;
                }
                if (ch == '\\' && !inQuotes)
                {
                    sb.Append(ch);
                    escaped = true;
                    continue;
                }
                if (ch == '"')
                {
                    inQuotes = !inQuotes;
                    sb.Append(ch);
                    continue;
                }
                if (ch == ';' && !inQuotes)
                {
                    sections.Add(sb.ToString());
                    sb.Clear();
                    continue;
                }
                sb.Append(ch);
            }
            sections.Add(sb.ToString());
            return sections;
        }

        public static string JoinSections(IList<string> sections)
        {
            return string.Join(";", sections);
        }

        /// <summary>
        /// Strips quoted text literals and escaped chars so token inspection only sees active format codes.
        /// </summary>
        public static string StripLiteralsAndBrackets(string section)
        {
            if (string.IsNullOrEmpty(section)) return string.Empty;
            var sb = new StringBuilder(section.Length);
            bool inQuotes = false;
            bool inBrackets = false;
            bool escaped = false;
            foreach (char ch in section)
            {
                if (escaped) { escaped = false; continue; }
                if (ch == '\\' && !inQuotes) { escaped = true; continue; }
                if (ch == '"') { inQuotes = !inQuotes; continue; }
                if (!inQuotes && ch == '[') { inBrackets = true; continue; }
                if (!inQuotes && ch == ']') { inBrackets = false; continue; }
                if (!inQuotes && !inBrackets) sb.Append(ch);
            }
            return sb.ToString();
        }

        public static bool IsSafeNumericFormat(string format, out string skipReason)
        {
            skipReason = null;
            if (string.IsNullOrWhiteSpace(format) || string.Equals(format.Trim(), "General", StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
            if (format.Trim() == "@")
            {
                skipReason = "Text format '@' cannot be numerically transformed.";
                return false;
            }
            var sections = SplitSections(format);
            string activePos = StripLiteralsAndBrackets(sections[0]);
            if (DateTimeToken.IsMatch(activePos))
            {
                skipReason = "Date/time format is preserved and skipped by numeric format commands.";
                return false;
            }
            if (activePos.Contains("E+") || activePos.Contains("E-") || activePos.Contains("e+") || activePos.Contains("e-"))
            {
                skipReason = "Scientific notation format cannot be safely transformed.";
                return false;
            }
            if (activePos.Contains("/"))
            {
                skipReason = "Fraction format cannot be safely transformed.";
                return false;
            }
            if (!activePos.Contains("0") && !activePos.Contains("#") && !activePos.Contains("?"))
            {
                skipReason = "Custom format has no transformable numeric placeholder.";
                return false;
            }
            return true;
        }

        public static string GetExplicitFormat(ExplicitNumberFormatKind kind, string currencySymbol = "$")
        {
            string curr = string.IsNullOrWhiteSpace(currencySymbol) ? "$" : currencySymbol.Trim();
            switch (kind)
            {
                case ExplicitNumberFormatKind.FinanceDefault:
                    return "#,##0.00;(#,##0.00);\"-\"_-;@";
                case ExplicitNumberFormatKind.General:
                    return "General";
                case ExplicitNumberFormatKind.Number0Dp:
                    return "#,##0;(#,##0);\"-\"_-;@";
                case ExplicitNumberFormatKind.Number2Dp:
                    return "#,##0.00;(#,##0.00);\"-\"_-;@";
                case ExplicitNumberFormatKind.Currency0Dp:
                    return $"{curr}#,##0;({curr}#,##0);\"-\"_-;@";
                case ExplicitNumberFormatKind.Currency2Dp:
                    return $"{curr}#,##0.00;({curr}#,##0.00);\"-\"_-;@";
                case ExplicitNumberFormatKind.Percent0Dp:
                    return "0%;(0%);\"-\"_-;@";
                case ExplicitNumberFormatKind.Percent2Dp:
                    return "0.00%;(0.00%);\"-\"_-;@";
                case ExplicitNumberFormatKind.DateIso:
                    return "yyyy-mm-dd";
                default:
                    throw new ArgumentOutOfRangeException(nameof(kind));
            }
        }

        // -------------------------
        // DECIMALS (0 -> 1 -> 2 -> 0; mixed/General/other -> 2)
        // -------------------------

        public static int? DetectDecimalPlaces(string format)
        {
            if (string.IsNullOrWhiteSpace(format) || string.Equals(format.Trim(), "General", StringComparison.OrdinalIgnoreCase))
            {
                return null;
            }
            if (!IsSafeNumericFormat(format, out _))
            {
                return null;
            }
            var sections = SplitSections(format);
            string active = StripLiteralsAndBrackets(sections[0]);
            int dotIdx = active.IndexOf('.');
            if (dotIdx < 0) return 0;

            int count = 0;
            for (int i = dotIdx + 1; i < active.Length; i++)
            {
                char c = active[i];
                if (c == '0' || c == '#' || c == '?') count++;
                else break;
            }
            return count;
        }

        public static int GetNextDecimalTarget(IEnumerable<string> currentFormats)
        {
            var distinct = new HashSet<int?>();
            foreach (string fmt in currentFormats)
            {
                distinct.Add(DetectDecimalPlaces(fmt));
            }
            if (distinct.Count == 1)
            {
                int? only = distinct.First();
                if (only == 0) return 1;
                if (only == 1) return 2;
                if (only == 2) return 0;
            }
            return 2;
        }

        public static string GetNextDecimalLabel(IEnumerable<string> currentFormats)
        {
            int next = GetNextDecimalTarget(currentFormats);
            return next == 0 ? "Decimals (0)" : $"Decimals (.{new string('0', next)})";
        }

        public static FormatTransformResult SetDecimalPlaces(string format, int decimals)
        {
            if (!IsSafeNumericFormat(format, out string skipReason))
            {
                return new FormatTransformResult { Skipped = true, OutputFormat = format, Reason = skipReason };
            }

            if (string.IsNullOrWhiteSpace(format) || string.Equals(format.Trim(), "General", StringComparison.OrdinalIgnoreCase))
            {
                string core = decimals == 0 ? "#,##0" : "#,##0." + new string('0', decimals);
                return new FormatTransformResult
                {
                    Changed = true,
                    OutputFormat = $"{core};({core});\"-\"_-;@"
                };
            }

            var sections = SplitSections(format);
            for (int i = 0; i < Math.Min(2, sections.Count); i++)
            {
                sections[i] = RewriteSectionDecimals(sections[i], decimals);
            }
            // If section 3 is an explicit numeric zero (not "-", "nil", or ""), keep its decimals in sync too
            if (sections.Count >= 3 && DetectSectionZeroMode(sections[2]) == ZeroDisplayMode.Zero)
            {
                sections[2] = RewriteSectionDecimals(sections[2], decimals);
            }

            string result = JoinSections(sections);
            return new FormatTransformResult
            {
                Changed = !string.Equals(result, format, StringComparison.Ordinal),
                OutputFormat = result
            };
        }

        private static string RewriteSectionDecimals(string section, int decimals)
        {
            if (string.IsNullOrWhiteSpace(section)) return section;
            // Walk characters outside quotes & brackets to locate the numeric core (0/#/? with optional .00)
            bool inQuotes = false;
            bool inBrackets = false;
            bool escaped = false;
            int coreEnd = -1;
            int dotIndex = -1;
            int fracEnd = -1;

            for (int i = 0; i < section.Length; i++)
            {
                char ch = section[i];
                if (escaped) { escaped = false; continue; }
                if (ch == '\\' && !inQuotes) { escaped = true; continue; }
                if (ch == '"') { inQuotes = !inQuotes; continue; }
                if (!inQuotes && ch == '[') { inBrackets = true; continue; }
                if (!inQuotes && ch == ']') { inBrackets = false; continue; }
                if (inQuotes || inBrackets) continue;

                if (dotIndex < 0)
                {
                    if (ch == '0' || ch == '#' || ch == '?')
                    {
                        coreEnd = i;
                    }
                    else if (ch == '.' && coreEnd >= 0)
                    {
                        dotIndex = i;
                        fracEnd = i;
                    }
                }
                else
                {
                    if (ch == '0' || ch == '#' || ch == '?')
                    {
                        fracEnd = i;
                    }
                    else
                    {
                        break;
                    }
                }
            }

            if (coreEnd < 0) return section;

            string fracPart = decimals == 0 ? string.Empty : "." + new string('0', decimals);
            if (dotIndex >= 0)
            {
                return section.Substring(0, dotIndex) + fracPart + section.Substring(fracEnd + 1);
            }
            return section.Substring(0, coreEnd + 1) + fracPart + section.Substring(coreEnd + 1);
        }

        // -------------------------
        // SCALING (k / m / b / t / Unscaled)
        // -------------------------

        public static string GetScaleSuffix(ScaleUnit unit)
        {
            switch (unit)
            {
                case ScaleUnit.Thousands: return "k";
                case ScaleUnit.Millions: return "m";
                case ScaleUnit.Billions: return "b";
                case ScaleUnit.Trillions: return "t";
                default: return string.Empty;
            }
        }

        public static ScaleInspection InspectScale(string format)
        {
            if (string.IsNullOrWhiteSpace(format) || string.Equals(format.Trim(), "General", StringComparison.OrdinalIgnoreCase))
            {
                return new ScaleInspection { Unit = ScaleUnit.None, HasVisibleSuffix = false, Compatible = true };
            }
            if (!IsSafeNumericFormat(format, out _))
            {
                return new ScaleInspection { Unit = ScaleUnit.None, HasVisibleSuffix = false, Compatible = false };
            }

            var sections = SplitSections(format);
            string pos = sections[0];
            int trailingCommas = CountScalingCommas(pos);
            ScaleUnit unit = trailingCommas >= 1 && trailingCommas <= 4 ? (ScaleUnit)trailingCommas : ScaleUnit.None;
            bool hasSuffix = HasScaleSuffixLiteral(pos, unit);
            return new ScaleInspection
            {
                Unit = unit,
                HasVisibleSuffix = hasSuffix,
                Compatible = true
            };
        }

        public static Tuple<ScaleUnit, bool> DetermineNextScaleState(IEnumerable<string> formats, ScaleUnit clickedUnit)
        {
            if (clickedUnit == ScaleUnit.None)
            {
                return Tuple.Create(ScaleUnit.None, false);
            }

            var inspections = formats.Select(InspectScale).Where(x => x.Compatible).ToList();
            if (inspections.Count == 0)
            {
                return Tuple.Create(clickedUnit, true);
            }

            bool allSameUnitWithSuffix = inspections.All(x => x.Unit == clickedUnit && x.HasVisibleSuffix);
            bool allSameUnitNoSuffix = inspections.All(x => x.Unit == clickedUnit && !x.HasVisibleSuffix);

            if (allSameUnitWithSuffix)
            {
                return Tuple.Create(clickedUnit, false); // Step 2: scaled with no suffix (headed column)
            }
            if (allSameUnitNoSuffix)
            {
                return Tuple.Create(ScaleUnit.None, false); // Step 3: unscaled
            }
            return Tuple.Create(clickedUnit, true); // Step 1: scaled with visible suffix
        }

        public static string GetNextScaleLabel(IEnumerable<string> formats, ScaleUnit unit)
        {
            string baseName = unit.ToString();
            string suffix = GetScaleSuffix(unit);
            var next = DetermineNextScaleState(formats, unit);
            if (next.Item1 == ScaleUnit.None) return $"{baseName} (unscaled)";
            return next.Item2 ? $"{baseName} ({suffix})" : $"{baseName} (no suffix)";
        }

        public static FormatTransformResult ApplyScale(string format, ScaleUnit targetUnit, bool includeSuffix)
        {
            if (!IsSafeNumericFormat(format, out string skipReason))
            {
                return new FormatTransformResult { Skipped = true, OutputFormat = format, Reason = skipReason };
            }

            if (string.IsNullOrWhiteSpace(format) || string.Equals(format.Trim(), "General", StringComparison.OrdinalIgnoreCase))
            {
                if (targetUnit == ScaleUnit.None)
                {
                    return new FormatTransformResult { Changed = false, OutputFormat = "General" };
                }
                string commas = new string(',', (int)targetUnit);
                string suf = includeSuffix ? $"\"{GetScaleSuffix(targetUnit)}\"" : string.Empty;
                return new FormatTransformResult
                {
                    Changed = true,
                    OutputFormat = $"#,##0{commas}{suf};(#,##0{commas}{suf});\"-\"_-;@"
                };
            }

            var sections = SplitSections(format);
            for (int i = 0; i < Math.Min(2, sections.Count); i++)
            {
                sections[i] = RewriteSectionScale(sections[i], targetUnit, includeSuffix);
            }
            string result = JoinSections(sections);
            return new FormatTransformResult
            {
                Changed = !string.Equals(result, format, StringComparison.Ordinal),
                OutputFormat = result
            };
        }

        private static int CountScalingCommas(string section)
        {
            FindNumericCoreBounds(section, out int lastDigitIdx, out int afterCommasIdx);
            if (lastDigitIdx < 0) return 0;
            return afterCommasIdx - lastDigitIdx - 1;
        }

        private static void FindNumericCoreBounds(string section, out int lastDigitIdx, out int afterCommasIdx)
        {
            lastDigitIdx = -1;
            afterCommasIdx = -1;
            bool inQuotes = false;
            bool inBrackets = false;
            bool escaped = false;
            for (int i = 0; i < section.Length; i++)
            {
                char ch = section[i];
                if (escaped) { escaped = false; continue; }
                if (ch == '\\' && !inQuotes) { escaped = true; continue; }
                if (ch == '"') { inQuotes = !inQuotes; continue; }
                if (!inQuotes && ch == '[') { inBrackets = true; continue; }
                if (!inQuotes && ch == ']') { inBrackets = false; continue; }
                if (inQuotes || inBrackets) continue;

                if (ch == '0' || ch == '#' || ch == '?')
                {
                    lastDigitIdx = i;
                }
            }
            if (lastDigitIdx < 0) return;

            int j = lastDigitIdx + 1;
            while (j < section.Length && section[j] == ',')
            {
                j++;
            }
            afterCommasIdx = j;
        }

        private static bool HasScaleSuffixLiteral(string section, ScaleUnit unit)
        {
            if (unit == ScaleUnit.None) return false;
            FindNumericCoreBounds(section, out int lastDigitIdx, out int afterCommasIdx);
            if (lastDigitIdx < 0) return false;
            string tail = section.Substring(afterCommasIdx);
            string suf = GetScaleSuffix(unit);
            return Regex.IsMatch(tail, $"^\\s*(?:\"[ ]*{suf}\"|\\\\{suf}|{suf})", RegexOptions.IgnoreCase);
        }

        private static string RewriteSectionScale(string section, ScaleUnit targetUnit, bool includeSuffix)
        {
            FindNumericCoreBounds(section, out int lastDigitIdx, out int afterCommasIdx);
            if (lastDigitIdx < 0) return section;

            string prefix = section.Substring(0, lastDigitIdx + 1);
            string tail = section.Substring(afterCommasIdx);

            // Strip any existing scale suffix literal right after scaling commas (e.g., "k", " m", "M", \k)
            tail = Regex.Replace(tail, @"^(?:""\s*[kmbtKMBT]""|\\[kmbtKMBT])", string.Empty);

            string commas = targetUnit == ScaleUnit.None ? string.Empty : new string(',', (int)targetUnit);
            string suffix = (targetUnit != ScaleUnit.None && includeSuffix)
                ? $"\"{GetScaleSuffix(targetUnit)}\""
                : string.Empty;

            return prefix + commas + suffix + tail;
        }

        // -------------------------
        // NEGATIVES (Parentheses -> AdjacentMinus -> LeftAlignedMinus -> Parentheses)
        // -------------------------

        public static NegativeStyle DetectNegativeStyle(string format)
        {
            var sections = SplitSections(format);
            if (sections.Count < 2) return NegativeStyle.AdjacentMinus;
            string neg = sections[1];
            string active = StripLiteralsAndBrackets(neg);
            if (active.Contains("(") && active.Contains(")")) return NegativeStyle.Parentheses;
            if (active.Contains("-*")) return NegativeStyle.LeftAlignedMinus;
            return NegativeStyle.AdjacentMinus;
        }

        public static FormatTransformResult ApplyNegativeStyle(string format, NegativeStyle targetStyle)
        {
            if (!IsSafeNumericFormat(format, out string skipReason))
            {
                return new FormatTransformResult { Skipped = true, OutputFormat = format, Reason = skipReason };
            }

            if (string.IsNullOrWhiteSpace(format) || string.Equals(format.Trim(), "General", StringComparison.OrdinalIgnoreCase))
            {
                string pos = "#,##0.00";
                string neg = BuildNegativeSectionFromPositive(pos, targetStyle);
                string posAdjusted = targetStyle == NegativeStyle.Parentheses ? pos + "_)" : pos;
                return new FormatTransformResult { Changed = true, OutputFormat = $"{posAdjusted};{neg};\"-\"_-;@" };
            }

            var sections = SplitSections(format);
            string posSection = sections[0];
            string baseNeg = sections.Count >= 2 ? sections[1] : posSection;

            // Preserve leading colour/condition tokens on negative section (e.g. [Red])
            Match colorMatch = ColorOrConditionToken.Match(baseNeg);
            string negPrefixTokens = colorMatch.Success ? colorMatch.Value : string.Empty;
            string negBody = baseNeg.Substring(negPrefixTokens.Length);

            // Clean existing negative markers (-*, -, parentheses) from negBody
            negBody = StripNegativeMarkers(negBody);

            // Normalize positive trailing _) alignment token
            string cleanPos = posSection.EndsWith("_)", StringComparison.Ordinal)
                ? posSection.Substring(0, posSection.Length - 2)
                : posSection;

            string newPos;
            string newNeg;
            switch (targetStyle)
            {
                case NegativeStyle.Parentheses:
                    newPos = cleanPos + "_)";
                    newNeg = $"{negPrefixTokens}({negBody})";
                    break;
                case NegativeStyle.AdjacentMinus:
                    newPos = cleanPos;
                    newNeg = $"{negPrefixTokens}-{negBody}";
                    break;
                case NegativeStyle.LeftAlignedMinus:
                    newPos = cleanPos;
                    newNeg = $"{negPrefixTokens}-* {negBody}";
                    break;
                default:
                    throw new ArgumentOutOfRangeException(nameof(targetStyle));
            }

            sections[0] = newPos;
            if (sections.Count >= 2)
            {
                sections[1] = newNeg;
            }
            else
            {
                sections.Add(newNeg);
            }

            string result = JoinSections(sections);
            return new FormatTransformResult
            {
                Changed = !string.Equals(result, format, StringComparison.Ordinal),
                OutputFormat = result
            };
        }

        private static string BuildNegativeSectionFromPositive(string pos, NegativeStyle style)
        {
            switch (style)
            {
                case NegativeStyle.Parentheses: return $"({pos})";
                case NegativeStyle.AdjacentMinus: return $"-{pos}";
                case NegativeStyle.LeftAlignedMinus: return $"-* {pos}";
                default: return $"-{pos}";
            }
        }

        private static string StripNegativeMarkers(string negBody)
        {
            string s = negBody.Trim();
            if (s.StartsWith("(", StringComparison.Ordinal) && s.EndsWith(")", StringComparison.Ordinal) && s.Length >= 2)
            {
                s = s.Substring(1, s.Length - 2);
            }
            s = Regex.Replace(s, @"^-\*\s*", string.Empty);
            s = Regex.Replace(s, @"^-\s*", string.Empty);
            if (s.EndsWith("_)", StringComparison.Ordinal))
            {
                s = s.Substring(0, s.Length - 2);
            }
            return s;
        }

        // -------------------------
        // CURRENCY (Adjacent -> LeftAligned -> None)
        // -------------------------

        public static CurrencyStyle DetectCurrencyStyle(string format)
        {
            if (string.IsNullOrWhiteSpace(format) || string.Equals(format.Trim(), "General", StringComparison.OrdinalIgnoreCase))
            {
                return CurrencyStyle.None;
            }
            var sections = SplitSections(format);
            Match m = CurrencyPrefixRegex.Match(sections[0]);
            if (!m.Success) return CurrencyStyle.None;
            return m.Groups["pad"].Success && m.Groups["pad"].Length > 0
                ? CurrencyStyle.LeftAligned
                : CurrencyStyle.Adjacent;
        }

        public static CurrencyStyle GetNextCurrencyStyle(IEnumerable<string> formats)
        {
            var distinct = new HashSet<CurrencyStyle>(formats.Select(DetectCurrencyStyle));
            if (distinct.Count == 1)
            {
                CurrencyStyle only = distinct.First();
                if (only == CurrencyStyle.Adjacent) return CurrencyStyle.LeftAligned;
                if (only == CurrencyStyle.LeftAligned) return CurrencyStyle.None;
            }
            return CurrencyStyle.Adjacent;
        }

        public static FormatTransformResult ApplyCurrencyStyle(string format, CurrencyStyle targetStyle, string defaultCurrencySymbol = "$")
        {
            if (!IsSafeNumericFormat(format, out string skipReason))
            {
                return new FormatTransformResult { Skipped = true, OutputFormat = format, Reason = skipReason };
            }

            string symbol = string.IsNullOrWhiteSpace(defaultCurrencySymbol) ? "$" : defaultCurrencySymbol.Trim();
            if (string.IsNullOrWhiteSpace(format) || string.Equals(format.Trim(), "General", StringComparison.OrdinalIgnoreCase))
            {
                if (targetStyle == CurrencyStyle.None)
                {
                    return new FormatTransformResult { Changed = false, OutputFormat = "General" };
                }
                string currTok = targetStyle == CurrencyStyle.LeftAligned ? $"{symbol}* " : symbol;
                return new FormatTransformResult
                {
                    Changed = true,
                    OutputFormat = $"{currTok}#,##0.00;({currTok}#,##0.00);\"-\"_-;@"
                };
            }

            var sections = SplitSections(format);
            // Detect existing symbol if any, otherwise use neutral default
            Match existing = CurrencyPrefixRegex.Match(sections[0]);
            if (existing.Success)
            {
                symbol = existing.Groups["sym"].Value;
            }

            for (int i = 0; i < Math.Min(2, sections.Count); i++)
            {
                sections[i] = RewriteSectionCurrency(sections[i], targetStyle, symbol);
            }

            string result = JoinSections(sections);
            return new FormatTransformResult
            {
                Changed = !string.Equals(result, format, StringComparison.Ordinal),
                OutputFormat = result
            };
        }

        private static string RewriteSectionCurrency(string section, CurrencyStyle style, string symbol)
        {
            // Remove any existing currency symbol token
            string cleaned = CurrencyPrefixRegex.Replace(section, string.Empty, 1);
            if (style == CurrencyStyle.None)
            {
                return cleaned;
            }

            string insertion = style == CurrencyStyle.LeftAligned ? $"{symbol}* " : symbol;
            // Insert right after leading [Color], optional '(' or '-*' / '-'
            Match lead = Regex.Match(cleaned, @"^((?:\[[^\]]+\])*(?:\(|-\*\s*|-)?)");
            int idx = lead.Success ? lead.Length : 0;
            return cleaned.Insert(idx, insertion);
        }

        // -------------------------
        // ZEROS (0 / Dash / Nil / Blank / Mixed)
        // -------------------------

        public static ZeroDisplayMode DetectZeroMode(IEnumerable<string> formats)
        {
            var modes = new HashSet<ZeroDisplayMode>();
            foreach (string fmt in formats)
            {
                modes.Add(DetectZeroModeSingle(fmt));
            }
            return modes.Count == 1 ? modes.First() : ZeroDisplayMode.Mixed;
        }

        public static ZeroDisplayMode DetectZeroModeSingle(string format)
        {
            if (string.IsNullOrWhiteSpace(format) || string.Equals(format.Trim(), "General", StringComparison.OrdinalIgnoreCase))
            {
                return ZeroDisplayMode.Zero;
            }
            var sections = SplitSections(format);
            if (sections.Count < 3)
            {
                return ZeroDisplayMode.Zero;
            }
            return DetectSectionZeroMode(sections[2]);
        }

        private static ZeroDisplayMode DetectSectionZeroMode(string zeroSection)
        {
            string trimmed = (zeroSection ?? string.Empty).Trim();
            if (trimmed.Length == 0 || trimmed == "\"\"")
            {
                return ZeroDisplayMode.Blank;
            }
            if (Regex.IsMatch(trimmed, @"""\s*nil\s*""", RegexOptions.IgnoreCase))
            {
                return ZeroDisplayMode.Nil;
            }
            if (Regex.IsMatch(trimmed, @"""\s*[-–—]\s*""") || trimmed == "-" || trimmed == "\\-")
            {
                return ZeroDisplayMode.Dash;
            }
            string active = StripLiteralsAndBrackets(trimmed);
            if (active.Contains("0") || active.Contains("#"))
            {
                return ZeroDisplayMode.Zero;
            }
            return ZeroDisplayMode.Mixed;
        }

        public static FormatTransformResult SetZeroDisplayMode(string format, ZeroDisplayMode mode)
        {
            if (mode == ZeroDisplayMode.Mixed)
            {
                return new FormatTransformResult { Skipped = true, OutputFormat = format, Reason = "Mixed is read-only; choose 0, Dash, Nil, or Blank." };
            }
            if (!IsSafeNumericFormat(format, out string skipReason))
            {
                return new FormatTransformResult { Skipped = true, OutputFormat = format, Reason = skipReason };
            }

            List<string> sections;
            if (string.IsNullOrWhiteSpace(format) || string.Equals(format.Trim(), "General", StringComparison.OrdinalIgnoreCase))
            {
                sections = new List<string> { "#,##0.00", "(#,##0.00)", "\"-\"_-", "@" };
            }
            else
            {
                sections = SplitSections(format);
                if (sections.Count == 1)
                {
                    sections.Add("-" + sections[0]);
                }
                while (sections.Count < 3)
                {
                    sections.Add(sections[0]);
                }
            }

            switch (mode)
            {
                case ZeroDisplayMode.Zero:
                    int dp = DetectDecimalPlaces(sections[0]) ?? 0;
                    sections[2] = dp == 0 ? "0" : "0." + new string('0', dp);
                    break;
                case ZeroDisplayMode.Dash:
                    sections[2] = "\"-\"_-";
                    break;
                case ZeroDisplayMode.Nil:
                    sections[2] = "\"nil\"";
                    break;
                case ZeroDisplayMode.Blank:
                    sections[2] = string.Empty;
                    if (sections.Count == 3)
                    {
                        sections.Add("@");
                    }
                    break;
            }

            string result = JoinSections(sections);
            return new FormatTransformResult
            {
                Changed = !string.Equals(result, format, StringComparison.Ordinal),
                OutputFormat = result
            };
        }

        // -------------------------
        // DEBIT / CREDIT LABELS & MOVEMENT ARROWS
        // -------------------------

        public static DebitCreditStyle DetectDebitCreditStyle(string format)
        {
            var sections = SplitSections(format);
            if (sections.Count < 2) return DebitCreditStyle.Off;
            string pos = sections[0];
            string neg = sections[1];
            bool posDr = pos.IndexOf("\"DR", StringComparison.OrdinalIgnoreCase) >= 0 || pos.IndexOf(" DR\"", StringComparison.OrdinalIgnoreCase) >= 0;
            bool posCr = pos.IndexOf("\"CR", StringComparison.OrdinalIgnoreCase) >= 0 || pos.IndexOf(" CR\"", StringComparison.OrdinalIgnoreCase) >= 0;
            if (!posDr && !posCr) return DebitCreditStyle.Off;
            bool leftAligned = pos.Contains("\"* ") || pos.Contains("DR\"*") || pos.Contains("CR\"*");
            if (posDr) return leftAligned ? DebitCreditStyle.LeftAlignedDrCr : DebitCreditStyle.AdjacentDrCr;
            return leftAligned ? DebitCreditStyle.LeftAlignedCrDr : DebitCreditStyle.AdjacentCrDr;
        }

        public static DebitCreditStyle NextDebitCreditStyle(DebitCreditStyle current)
        {
            switch (current)
            {
                case DebitCreditStyle.Off: return DebitCreditStyle.AdjacentDrCr;
                case DebitCreditStyle.AdjacentDrCr: return DebitCreditStyle.AdjacentCrDr;
                case DebitCreditStyle.AdjacentCrDr: return DebitCreditStyle.LeftAlignedDrCr;
                case DebitCreditStyle.LeftAlignedDrCr: return DebitCreditStyle.LeftAlignedCrDr;
                case DebitCreditStyle.LeftAlignedCrDr: return DebitCreditStyle.Off;
                default: return DebitCreditStyle.AdjacentDrCr;
            }
        }

        public static FormatTransformResult ApplyDebitCreditStyle(string format, DebitCreditStyle target)
        {
            if (!IsSafeNumericFormat(format, out string skipReason))
            {
                return new FormatTransformResult { Skipped = true, OutputFormat = format, Reason = skipReason };
            }

            var sections = string.IsNullOrWhiteSpace(format) || string.Equals(format.Trim(), "General", StringComparison.OrdinalIgnoreCase)
                ? new List<string> { "#,##0.00", "(#,##0.00)", "\"-\"_-", "@" }
                : SplitSections(format);

            string cleanPos = StripDrCrAndArrows(sections[0]);
            string cleanNeg = sections.Count >= 2 ? StripNegativeMarkers(StripDrCrAndArrows(sections[1])) : cleanPos;
            string zeroSec = sections.Count >= 3 ? sections[2] : "\"-\"_-";
            string textSec = sections.Count >= 4 ? sections[3] : "@";

            string newPos;
            string newNeg;
            switch (target)
            {
                case DebitCreditStyle.AdjacentDrCr:
                    newPos = $"{cleanPos}\" DR\"";
                    newNeg = $"{cleanNeg}\" CR\"";
                    break;
                case DebitCreditStyle.AdjacentCrDr:
                    newPos = $"{cleanPos}\" CR\"";
                    newNeg = $"{cleanNeg}\" DR\"";
                    break;
                case DebitCreditStyle.LeftAlignedDrCr:
                    newPos = $"\"DR\"* {cleanPos}";
                    newNeg = $"\"CR\"* {cleanNeg}";
                    break;
                case DebitCreditStyle.LeftAlignedCrDr:
                    newPos = $"\"CR\"* {cleanPos}";
                    newNeg = $"\"DR\"* {cleanNeg}";
                    break;
                case DebitCreditStyle.Off:
                default:
                    newPos = cleanPos;
                    newNeg = $"({cleanNeg})";
                    break;
            }

            string result = JoinSections(new[] { newPos, newNeg, zeroSec, textSec });
            return new FormatTransformResult
            {
                Changed = !string.Equals(result, format, StringComparison.Ordinal),
                OutputFormat = result
            };
        }

        public static MovementArrowStyle DetectMovementArrowStyle(string format)
        {
            var sections = SplitSections(format);
            if (sections.Count < 2) return MovementArrowStyle.Off;
            string pos = sections[0];
            bool posUp = pos.Contains("▲");
            bool posDown = pos.Contains("▼");
            if (!posUp && !posDown) return MovementArrowStyle.Off;
            bool leftAligned = pos.Contains("▲\"*") || pos.Contains("▼\"*");
            if (posUp) return leftAligned ? MovementArrowStyle.LeftAlignedUpDown : MovementArrowStyle.AdjacentUpDown;
            return leftAligned ? MovementArrowStyle.LeftAlignedDownUp : MovementArrowStyle.AdjacentDownUp;
        }

        public static MovementArrowStyle NextMovementArrowStyle(MovementArrowStyle current)
        {
            switch (current)
            {
                case MovementArrowStyle.Off: return MovementArrowStyle.AdjacentUpDown;
                case MovementArrowStyle.AdjacentUpDown: return MovementArrowStyle.LeftAlignedUpDown;
                case MovementArrowStyle.LeftAlignedUpDown: return MovementArrowStyle.AdjacentDownUp;
                case MovementArrowStyle.AdjacentDownUp: return MovementArrowStyle.LeftAlignedDownUp;
                case MovementArrowStyle.LeftAlignedDownUp: return MovementArrowStyle.Off;
                default: return MovementArrowStyle.AdjacentUpDown;
            }
        }

        public static FormatTransformResult ApplyMovementArrowStyle(string format, MovementArrowStyle target)
        {
            if (!IsSafeNumericFormat(format, out string skipReason))
            {
                return new FormatTransformResult { Skipped = true, OutputFormat = format, Reason = skipReason };
            }

            var sections = string.IsNullOrWhiteSpace(format) || string.Equals(format.Trim(), "General", StringComparison.OrdinalIgnoreCase)
                ? new List<string> { "#,##0.00", "(#,##0.00)", "\"-\"_-", "@" }
                : SplitSections(format);

            string cleanPos = StripDrCrAndArrows(sections[0]);
            string cleanNeg = sections.Count >= 2 ? StripNegativeMarkers(StripDrCrAndArrows(sections[1])) : cleanPos;
            string zeroSec = sections.Count >= 3 ? sections[2] : "\"-\"_-";
            string textSec = sections.Count >= 4 ? sections[3] : "@";

            string newPos;
            string newNeg;
            switch (target)
            {
                case MovementArrowStyle.AdjacentUpDown:
                    newPos = $"\"▲\"{cleanPos}";
                    newNeg = $"\"▼\"{cleanNeg}";
                    break;
                case MovementArrowStyle.LeftAlignedUpDown:
                    newPos = $"\"▲\"* {cleanPos}";
                    newNeg = $"\"▼\"* {cleanNeg}";
                    break;
                case MovementArrowStyle.AdjacentDownUp:
                    newPos = $"\"▼\"{cleanPos}";
                    newNeg = $"\"▲\"{cleanNeg}";
                    break;
                case MovementArrowStyle.LeftAlignedDownUp:
                    newPos = $"\"▼\"* {cleanPos}";
                    newNeg = $"\"▲\"* {cleanNeg}";
                    break;
                case MovementArrowStyle.Off:
                default:
                    newPos = cleanPos;
                    newNeg = $"({cleanNeg})";
                    break;
            }

            string result = JoinSections(new[] { newPos, newNeg, zeroSec, textSec });
            return new FormatTransformResult
            {
                Changed = !string.Equals(result, format, StringComparison.Ordinal),
                OutputFormat = result
            };
        }

        public static FormatTransformResult ApplyBasisPointsDisplaySuffix(string format)
        {
            if (!IsSafeNumericFormat(format, out string skipReason))
            {
                return new FormatTransformResult { Skipped = true, OutputFormat = format, Reason = skipReason };
            }
            int dp = DetectDecimalPlaces(format) ?? 0;
            string core = dp == 0 ? "#,##0" : "#,##0." + new string('0', dp);
            return new FormatTransformResult
            {
                Changed = true,
                OutputFormat = $"{core}\" bps\";({core}\" bps\");\"-\"_-;@"
            };
        }

        public static string ConvertFormulaToBasisPoints(string formula, bool useBasisPointConstant)
        {
            if (string.IsNullOrWhiteSpace(formula) || !formula.StartsWith("=", StringComparison.Ordinal))
            {
                throw new ArgumentException("Formula must begin with '='.", nameof(formula));
            }
            string expr = formula.Substring(1).Trim();
            string factor = useBasisPointConstant ? "_BasisPoint" : "10000";
            return $"=({expr})*{factor}";
        }

        private static string StripDrCrAndArrows(string section)
        {
            string s = section;
            s = Regex.Replace(s, @"""(?:DR|CR)\s*""\*\s*", string.Empty, RegexOptions.IgnoreCase);
            s = Regex.Replace(s, @"""\s*(?:DR|CR)""", string.Empty, RegexOptions.IgnoreCase);
            s = Regex.Replace(s, @"""(?:DR|CR)\s*""", string.Empty, RegexOptions.IgnoreCase);
            s = Regex.Replace(s, @"""[▲▼]""\*\s*", string.Empty);
            s = Regex.Replace(s, @"""[▲▼]""", string.Empty);
            return s.Trim();
        }
    }
}
