using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace OKO.Core.Excel
{
    public sealed class RenameProposal
    {
        public string OldName { get; set; }
        public string ProposedName { get; set; }
        public bool HasCollision { get; set; }
        public string CollisionReason { get; set; }
    }

    public sealed class InlineFormulaResult
    {
        public bool Success { get; set; }
        public string OriginalFormula { get; set; }
        public string InlinedFormula { get; set; }
        public string Reason { get; set; }
    }

    /// <summary>
    /// Formula identifier scanner, safe prefix-removal rewriter ("Remove OKO"),
    /// and standalone formula inliner ("Embed Names") for Excel defined-name management.
    /// </summary>
    public static class FormulaTransformer
    {
        public const int MaxExcelFormulaLength = 8192;
        public const int DefaultMaxInlinePasses = 20;

        /// <summary>
        /// Checks whether an Excel formula references a specific defined-name identifier outside string literals.
        /// </summary>
        public static bool FormulaReferencesIdentifier(string formula, string identifier)
        {
            if (string.IsNullOrWhiteSpace(formula) || string.IsNullOrWhiteSpace(identifier))
            {
                return false;
            }
            if (!formula.StartsWith("=", StringComparison.Ordinal))
            {
                return false;
            }

            foreach (var tok in ScanIdentifiersOutsideStrings(formula))
            {
                if (string.Equals(tok.Item1, identifier, StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }
            return false;
        }

        /// <summary>
        /// Replaces exact identifier tokens outside string literals in an Excel formula.
        /// Preserves strings, unrelated identifiers, and formatting.
        /// </summary>
        public static string ReplaceIdentifierInFormula(string formula, string oldName, string newName)
        {
            if (string.IsNullOrWhiteSpace(formula) || !formula.StartsWith("=", StringComparison.Ordinal))
            {
                return formula;
            }

            var sb = new StringBuilder(formula.Length);
            bool inQuotes = false;
            bool inSingleQuotes = false;
            int bracketDepth = 0;
            int i = 0;
            while (i < formula.Length)
            {
                char ch = formula[i];
                if (!inSingleQuotes && bracketDepth == 0 && ch == '"')
                {
                    inQuotes = !inQuotes;
                    sb.Append(ch);
                    i++;
                    continue;
                }
                if (!inQuotes && bracketDepth == 0 && ch == '\'')
                {
                    if (inSingleQuotes && i + 1 < formula.Length && formula[i + 1] == '\'')
                    {
                        sb.Append("''");
                        i += 2;
                        continue;
                    }
                    inSingleQuotes = !inSingleQuotes;
                    sb.Append(ch);
                    i++;
                    continue;
                }
                if (!inQuotes && !inSingleQuotes)
                {
                    if (ch == '[') { bracketDepth++; sb.Append(ch); i++; continue; }
                    if (ch == ']' && bracketDepth > 0) { bracketDepth--; sb.Append(ch); i++; continue; }
                }
                if (!inQuotes && !inSingleQuotes && bracketDepth == 0 && IsIdentifierStart(ch))
                {
                    int start = i;
                    while (i < formula.Length && IsIdentifierPart(formula[i])) i++;
                    string ident = formula.Substring(start, i - start);
                    bool isSheetQualifier = i < formula.Length && formula[i] == '!';
                    if (!isSheetQualifier && string.Equals(ident, oldName, StringComparison.OrdinalIgnoreCase))
                    {
                        sb.Append(newName);
                    }
                    else
                    {
                        sb.Append(ident);
                    }
                    continue;
                }
                sb.Append(ch);
                i++;
            }
            return sb.ToString();
        }

        public static bool HasRemovableOkoPrefix(string name)
        {
            if (string.IsNullOrWhiteSpace(name)) return false;
            return name.StartsWith("OKO_", StringComparison.OrdinalIgnoreCase) ||
                   name.StartsWith("Okely_", StringComparison.OrdinalIgnoreCase);
        }

        public static string StripRemovableOkoPrefix(string name)
        {
            if (string.IsNullOrWhiteSpace(name)) return name;
            if (name.StartsWith("OKO_", StringComparison.OrdinalIgnoreCase))
            {
                return name.Substring("OKO_".Length);
            }
            if (name.StartsWith("Okely_", StringComparison.OrdinalIgnoreCase))
            {
                return name.Substring("Okely_".Length);
            }
            return name;
        }

        /// <summary>
        /// Builds collision-checked rename proposals stripping only the leading "OKO_" (or legacy "Okely_") prefix.
        /// </summary>
        public static List<RenameProposal> ProposeStripOkoPrefix(
            IEnumerable<string> selectedPrefixedNames,
            IEnumerable<string> allExistingWorkbookNames)
        {
            var existing = new HashSet<string>(allExistingWorkbookNames, StringComparer.OrdinalIgnoreCase);
            var proposedSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var proposals = new List<RenameProposal>();

            foreach (string name in selectedPrefixedNames)
            {
                if (!HasRemovableOkoPrefix(name))
                {
                    continue;
                }
                string stripped = StripRemovableOkoPrefix(name);
                bool blankTarget = string.IsNullOrWhiteSpace(stripped);
                bool collidesExisting = !blankTarget && existing.Contains(stripped);
                bool collidesBatch = !blankTarget && !proposedSet.Add(stripped);
                proposals.Add(new RenameProposal
                {
                    OldName = name,
                    ProposedName = stripped,
                    HasCollision = blankTarget || collidesExisting || collidesBatch,
                    CollisionReason = blankTarget
                        ? "Target name would be blank."
                        : collidesExisting
                            ? $"Workbook already contains a name '{stripped}'."
                            : collidesBatch
                                ? $"Duplicate proposed name '{stripped}' in selection."
                                : null
                });
            }
            return proposals;
        }

        /// <summary>
        /// Inlines supported library constant and LAMBDA function calls inside a formula
        /// into a standalone Excel formula over up to 20 passes, checking quote balance, circular
        /// dependencies, structured-reference clashes, and Excel's 8,192-character formula limit.
        /// </summary>
        public static InlineFormulaResult TryInlineLibraryCalls(
            string formula,
            IDictionary<string, string> installedNameFormulas,
            int maxDepth = DefaultMaxInlinePasses)
        {
            if (string.IsNullOrWhiteSpace(formula) || !formula.StartsWith("=", StringComparison.Ordinal))
            {
                return new InlineFormulaResult
                {
                    Success = false,
                    OriginalFormula = formula,
                    InlinedFormula = formula,
                    Reason = "Cell does not contain a formula."
                };
            }

            if (!HasBalancedQuotes(formula))
            {
                return new InlineFormulaResult
                {
                    Success = false,
                    OriginalFormula = formula,
                    InlinedFormula = formula,
                    Reason = "Formula has unbalanced quotation marks."
                };
            }

            // Detect circular definitions across the supplied name map
            var lookup = new Dictionary<string, string>(installedNameFormulas, StringComparer.OrdinalIgnoreCase);

            string current = formula;
            bool changedAny = false;
            var seenStates = new HashSet<string>(StringComparer.Ordinal) { current };

            for (int pass = 0; pass < maxDepth; pass++)
            {
                bool changedThisPass = false;
                var sb = new StringBuilder(current.Length * 2);
                bool inQuotes = false;
                int bracketDepth = 0;
                int i = 0;

                while (i < current.Length)
                {
                    char ch = current[i];
                    if (ch == '"')
                    {
                        inQuotes = !inQuotes;
                        sb.Append(ch);
                        i++;
                        continue;
                    }
                    if (!inQuotes)
                    {
                        if (ch == '[') { bracketDepth++; sb.Append(ch); i++; continue; }
                        if (ch == ']' && bracketDepth > 0) { bracketDepth--; sb.Append(ch); i++; continue; }
                    }
                    if (!inQuotes && ch == '\'')
                    {
                        // Excel escapes apostrophes in sheet/workbook names by doubling them.
                        sb.Append(ch); i++;
                        while (i < current.Length)
                        {
                            char quoted = current[i++];
                            sb.Append(quoted);
                            if (quoted != '\'') continue;
                            if (i < current.Length && current[i] == '\'') { sb.Append(current[i++]); continue; }
                            break;
                        }
                        continue;
                    }
                    if (!inQuotes && IsIdentifierStart(ch))
                    {
                        int start = i;
                        while (i < current.Length && IsIdentifierPart(current[i])) i++;
                        string ident = current.Substring(start, i - start);
                        char prevChar = start > 0 ? current[start - 1] : '\0';
                        char nextChar = i < current.Length ? current[i] : '\0';

                        if (lookup.TryGetValue(ident, out string defFormula) &&
                            !string.IsNullOrWhiteSpace(defFormula) &&
                            defFormula.StartsWith("=", StringComparison.Ordinal))
                        {
                            // Reject structured table references involving library names (e.g. Table[Name] or Name[Col])
                            if (bracketDepth > 0 || nextChar == '[')
                            {
                                return new InlineFormulaResult
                                {
                                    Success = false,
                                    OriginalFormula = formula,
                                    InlinedFormula = formula,
                                    Reason = $"Structured reference involving library name '{ident}' cannot be safely embedded."
                                };
                            }

                            // Reject sheet-qualified or workbook-qualified bindings (e.g. Sheet1!OKO_Foo)
                            if (prevChar == '!')
                            {
                                return new InlineFormulaResult
                                {
                                    Success = false,
                                    OriginalFormula = formula,
                                    InlinedFormula = formula,
                                    Reason = $"Qualified binding '!{ident}' cannot be safely embedded."
                                };
                            }

                            string body = StripXlfnPrefixesForDisplay(defFormula.Substring(1).Trim());
                            if (FormulaReferencesIdentifier("=" + body, ident))
                            {
                                return new InlineFormulaResult
                                {
                                    Success = false,
                                    OriginalFormula = formula,
                                    InlinedFormula = formula,
                                    Reason = $"Recursive defined name '{ident}' cannot be safely inlined."
                                };
                            }

                            sb.Append('(').Append(body).Append(')');
                            changedThisPass = true;
                            changedAny = true;
                            continue;
                        }
                        sb.Append(ident);
                        continue;
                    }
                    sb.Append(ch);
                    i++;
                }

                current = sb.ToString();
                if (current.Length > MaxExcelFormulaLength)
                {
                    return new InlineFormulaResult
                    {
                        Success = false,
                        OriginalFormula = formula,
                        InlinedFormula = formula,
                        Reason = $"Embedded formula exceeded Excel's {MaxExcelFormulaLength:N0}-character limit."
                    };
                }

                if (!changedThisPass) break;

                if (!seenStates.Add(current) || pass == maxDepth - 1)
                {
                    return new InlineFormulaResult
                    {
                        Success = false,
                        OriginalFormula = formula,
                        InlinedFormula = formula,
                        Reason = $"Circular or excessive dependency depth (>{maxDepth} passes) detected while embedding names."
                    };
                }
            }

            if (!changedAny)
            {
                return new InlineFormulaResult
                {
                    Success = false,
                    OriginalFormula = formula,
                    InlinedFormula = formula,
                    Reason = "Formula contains no supported library calls."
                };
            }

            return new InlineFormulaResult
            {
                Success = true,
                OriginalFormula = formula,
                InlinedFormula = current,
                Reason = "Converted supported library calls to standalone inline formula."
            };
        }

        public static bool HasBalancedQuotes(string formula)
        {
            if (string.IsNullOrEmpty(formula)) return true;
            int count = 0;
            foreach (char c in formula)
            {
                if (c == '"') count++;
            }
            return (count % 2) == 0;
        }

        public static string StripXlfnPrefixesForDisplay(string expression)
        {
            if (string.IsNullOrEmpty(expression)) return expression;
            return expression
                .Replace("_xlfn._xlws.", string.Empty)
                .Replace("_xlfn.", string.Empty)
                .Replace("_xlpm.", string.Empty);
        }

        private static IEnumerable<Tuple<string, int>> ScanIdentifiersOutsideStrings(string formula)
        {
            bool inQuotes = false;
            bool inSingleQuotes = false;
            int bracketDepth = 0;
            int i = 0;
            while (i < formula.Length)
            {
                char ch = formula[i];
                if (!inSingleQuotes && bracketDepth == 0 && ch == '"')
                {
                    inQuotes = !inQuotes;
                    i++;
                    continue;
                }
                if (!inQuotes && bracketDepth == 0 && ch == '\'')
                {
                    if (inSingleQuotes && i + 1 < formula.Length && formula[i + 1] == '\'') { i += 2; continue; }
                    inSingleQuotes = !inSingleQuotes;
                    i++;
                    continue;
                }
                if (!inQuotes && !inSingleQuotes)
                {
                    if (ch == '[') { bracketDepth++; i++; continue; }
                    if (ch == ']' && bracketDepth > 0) { bracketDepth--; i++; continue; }
                }
                if (!inQuotes && !inSingleQuotes && bracketDepth == 0 && IsIdentifierStart(ch))
                {
                    int start = i;
                    while (i < formula.Length && IsIdentifierPart(formula[i])) i++;
                    if (i >= formula.Length || formula[i] != '!')
                    {
                        yield return Tuple.Create(formula.Substring(start, i - start), start);
                    }
                    continue;
                }
                i++;
            }
        }

        private static bool IsIdentifierStart(char c) => char.IsLetter(c) || c == '_';
        private static bool IsIdentifierPart(char c) => char.IsLetterOrDigit(c) || c == '_' || c == '.';
    }
}
