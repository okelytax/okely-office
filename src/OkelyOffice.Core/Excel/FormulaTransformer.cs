using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace OkelyOffice.Core.Excel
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
    /// Formula identifier scanner, safe prefix-removal rewriter ("Remove Okely"),
    /// and standalone formula inliner ("Embed Names") for Excel defined-name management.
    /// </summary>
    public static class FormulaTransformer
    {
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
            int i = 0;
            while (i < formula.Length)
            {
                char ch = formula[i];
                if (ch == '"')
                {
                    inQuotes = !inQuotes;
                    sb.Append(ch);
                    i++;
                    continue;
                }
                if (!inQuotes && IsIdentifierStart(ch))
                {
                    int start = i;
                    while (i < formula.Length && IsIdentifierPart(formula[i])) i++;
                    string ident = formula.Substring(start, i - start);
                    if (string.Equals(ident, oldName, StringComparison.OrdinalIgnoreCase))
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

        /// <summary>
        /// Builds collision-checked rename proposals stripping only the leading "Okely_" prefix.
        /// </summary>
        public static List<RenameProposal> ProposeStripOkelyPrefix(
            IEnumerable<string> selectedOkelyNames,
            IEnumerable<string> allExistingWorkbookNames)
        {
            var existing = new HashSet<string>(allExistingWorkbookNames, StringComparer.OrdinalIgnoreCase);
            var proposedSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var proposals = new List<RenameProposal>();

            foreach (string name in selectedOkelyNames)
            {
                if (!name.StartsWith("Okely_", StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }
                string stripped = name.Substring("Okely_".Length);
                bool collidesExisting = existing.Contains(stripped);
                bool collidesBatch = !proposedSet.Add(stripped);
                proposals.Add(new RenameProposal
                {
                    OldName = name,
                    ProposedName = stripped,
                    HasCollision = collidesExisting || collidesBatch,
                    CollisionReason = collidesExisting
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
        /// into a standalone Excel formula using standard LET/LAMBDA invocation syntax:
        /// e.g. =Okely_SafeDivide(A1, B1, 0) -&gt; =(LAMBDA(num,den,fallback,...))(A1, B1, 0)
        /// expanding transitive dependencies as well.
        /// </summary>
        public static InlineFormulaResult TryInlineLibraryCalls(
            string formula,
            IDictionary<string, string> installedNameFormulas,
            int maxDepth = 5)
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

            string current = formula;
            bool changedAny = false;

            for (int pass = 0; pass < maxDepth; pass++)
            {
                bool changedThisPass = false;
                var sb = new StringBuilder(current.Length * 2);
                bool inQuotes = false;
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
                    if (!inQuotes && IsIdentifierStart(ch))
                    {
                        int start = i;
                        while (i < current.Length && IsIdentifierPart(current[i])) i++;
                        string ident = current.Substring(start, i - start);

                        if (installedNameFormulas.TryGetValue(ident, out string defFormula) &&
                            !string.IsNullOrWhiteSpace(defFormula) &&
                            defFormula.StartsWith("=", StringComparison.Ordinal))
                        {
                            string body = StripXlfnPrefixesForDisplay(defFormula.Substring(1).Trim());
                            // Verify it's not self-recursive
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
                if (!changedThisPass) break;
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
            int i = 0;
            while (i < formula.Length)
            {
                char ch = formula[i];
                if (ch == '"')
                {
                    inQuotes = !inQuotes;
                    i++;
                    continue;
                }
                if (!inQuotes && IsIdentifierStart(ch))
                {
                    int start = i;
                    while (i < formula.Length && IsIdentifierPart(formula[i])) i++;
                    yield return Tuple.Create(formula.Substring(start, i - start), start);
                    continue;
                }
                i++;
            }
        }

        private static bool IsIdentifierStart(char c) => char.IsLetter(c) || c == '_';
        private static bool IsIdentifierPart(char c) => char.IsLetterOrDigit(c) || c == '_' || c == '.';
    }
}
