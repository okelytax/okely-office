using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;

namespace OKO.Core.Outlook
{
    public enum DraftBlockKind
    {
        BodyText,
        Blank,
        ListItem,
        Table
    }

    public sealed class DraftBlockInfo
    {
        public int Index { get; set; }
        public DraftBlockKind Kind { get; set; }
        public string Text { get; set; }
        /// <summary>
        /// Identifier for the list to which this paragraph belongs (empty/null if not a list item).
        /// Adjacent ListItems sharing the same ListId stay tightly grouped with zero blank lines between them.
        /// </summary>
        public string ListId { get; set; }
    }

    public enum SeparatorActionKind
    {
        Keep,
        InsertBlankAfter,
        RemoveExtraBlank
    }

    public sealed class DraftSeparatorPlan
    {
        /// <summary>Indices of existing blocks after which one actual empty paragraph must be inserted.</summary>
        public List<int> InsertBlankAfterIndices { get; set; } = new List<int>();
        /// <summary>Indices of redundant consecutive empty paragraphs that should be collapsed to one blank separator.</summary>
        public List<int> RemoveBlankIndices { get; set; } = new List<int>();
    }

    /// <summary>
    /// Idempotent paragraph-separator planner for Classic Outlook Paste &amp; Format and Format Selection.
    /// Rules:
    /// - Two touching body blocks get one actual blank paragraph between them.
    /// - Existing single blank separators are preserved; multiple consecutive blanks collapse to one.
    /// - Adjacent list items in the same list never get gaps inserted between them.
    /// - Common sign-offs (Regards, Kind regards, Thank you, etc.) stay directly attached to the sender's name on the next line.
    /// - Body text immediately before or after a table gets one actual blank paragraph separator (never doubled on repeat).
    /// </summary>
    public static class DraftParagraphAnalyzer
    {
        private static readonly Regex SignOffRegex = new Regex(
            @"^(?:(?:kind|best|warm|many|with)\s+)?(?:regards|thanks(?:\s+again)?|thank\s+you|cheers|sincerely|yours\s+(?:sincerely|faithfully|truly)|best\s+wishes|all\s+the\s+best|best|rgds|thx)\s*[,!\.]*$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        public static bool IsSignOffLine(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return false;
            string cleaned = TableCleanupLogic.TrimLeadingPastedWhitespace(text).Trim();
            if (cleaned.Length == 0 || cleaned.Length > 40) return false;
            return SignOffRegex.IsMatch(cleaned);
        }

        public static bool LooksLikeSenderNameOrRoleLine(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return false;
            string cleaned = TableCleanupLogic.TrimLeadingPastedWhitespace(text).Trim();
            if (cleaned.Length == 0 || cleaned.Length > 80) return false;
            // A name/title line doesn't end with full sentence punctuation like '?' or long multi-clause prose
            if (cleaned.EndsWith("?", StringComparison.Ordinal)) return false;
            int words = cleaned.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries).Length;
            return words >= 1 && words <= 8;
        }

        public static bool IsBlankText(string text)
        {
            if (string.IsNullOrEmpty(text)) return true;
            foreach (char c in text)
            {
                if (c != '\r' && c != '\n' && c != '\a' && !TableCleanupLogic.IsLeadingPastedWhitespace(c))
                {
                    return false;
                }
            }
            return true;
        }

        public static DraftSeparatorPlan PlanSeparators(IList<DraftBlockInfo> blocks)
        {
            var plan = new DraftSeparatorPlan();
            if (blocks == null || blocks.Count == 0)
            {
                return plan;
            }

            // 1. Identify redundant consecutive blanks (keep at most one blank between non-blank blocks)
            for (int i = 0; i < blocks.Count; i++)
            {
                if (blocks[i].Kind == DraftBlockKind.Blank)
                {
                    if (i > 0 && blocks[i - 1].Kind == DraftBlockKind.Blank)
                    {
                        plan.RemoveBlankIndices.Add(blocks[i].Index);
                    }
                }
            }

            // 2. For every adjacent pair of non-blank blocks with no blank between them, decide whether a blank is required
            for (int i = 0; i < blocks.Count - 1; i++)
            {
                DraftBlockInfo curr = blocks[i];
                DraftBlockInfo next = blocks[i + 1];

                if (curr.Kind == DraftBlockKind.Blank || next.Kind == DraftBlockKind.Blank)
                {
                    continue;
                }

                if (NeedsBlankSeparatorBetween(curr, next))
                {
                    plan.InsertBlankAfterIndices.Add(curr.Index);
                }
            }

            return plan;
        }

        public static bool NeedsBlankSeparatorBetween(DraftBlockInfo current, DraftBlockInfo next)
        {
            if (current == null || next == null) return false;
            if (current.Kind == DraftBlockKind.Blank || next.Kind == DraftBlockKind.Blank) return false;

            // Keep items in the same list consecutive with zero inserted gaps
            if (current.Kind == DraftBlockKind.ListItem && next.Kind == DraftBlockKind.ListItem)
            {
                if (!string.IsNullOrEmpty(current.ListId) &&
                    string.Equals(current.ListId, next.ListId, StringComparison.Ordinal))
                {
                    return false;
                }
                // Even when Word list IDs are missing/identical plain list, adjacent list items stay grouped
                if (string.IsNullOrEmpty(current.ListId) && string.IsNullOrEmpty(next.ListId))
                {
                    return false;
                }
                return true;
            }

            // Keep sign-off attached to sender's name on the immediately following line
            if (current.Kind == DraftBlockKind.BodyText &&
                next.Kind == DraftBlockKind.BodyText &&
                IsSignOffLine(current.Text) &&
                LooksLikeSenderNameOrRoleLine(next.Text))
            {
                return false;
            }

            // Body <-> Table, Table <-> Body, List <-> Table, Table <-> Table, Body <-> List, Body <-> Body
            return true;
        }

        /// <summary>
        /// Pure simulation helper (used in unit tests to verify idempotency across repeated runs).
        /// </summary>
        public static List<DraftBlockInfo> ApplyPlanInMemory(IList<DraftBlockInfo> input)
        {
            var indexed = new List<DraftBlockInfo>(input.Count);
            for (int i = 0; i < input.Count; i++)
            {
                indexed.Add(new DraftBlockInfo
                {
                    Index = i,
                    Kind = input[i].Kind,
                    Text = input[i].Text,
                    ListId = input[i].ListId
                });
            }

            DraftSeparatorPlan plan = PlanSeparators(indexed);
            var removeSet = new HashSet<int>(plan.RemoveBlankIndices);
            var insertAfterSet = new HashSet<int>(plan.InsertBlankAfterIndices);

            var output = new List<DraftBlockInfo>();
            for (int i = 0; i < indexed.Count; i++)
            {
                if (removeSet.Contains(i)) continue;
                output.Add(indexed[i]);
                if (insertAfterSet.Contains(i))
                {
                    output.Add(new DraftBlockInfo { Kind = DraftBlockKind.Blank, Text = string.Empty });
                }
            }
            for (int i = 0; i < output.Count; i++) output[i].Index = i;
            return output;
        }

        /// <summary>
        /// Computes the exclusive end offset of content pasted into a Word document range,
        /// accounting for replaced selection length (including Ctrl+A selections that reach
        /// the un-deletable final paragraph mark at <paramref name="beforeDocEnd"/> - 1).
        /// </summary>
        public static int ComputeInsertedRangeEnd(int insertStart, int originalSelectionEnd, int beforeDocEnd, int afterDocEnd)
        {
            int safeStart = Math.Max(0, insertStart);
            int maxBeforeContentEnd = Math.Max(0, beforeDocEnd - 1);
            int effectiveOrigEnd = Math.Min(Math.Max(safeStart, originalSelectionEnd), maxBeforeContentEnd);
            int replacedLen = Math.Max(0, effectiveOrigEnd - safeStart);
            int computedEnd = safeStart + replacedLen + (afterDocEnd - beforeDocEnd);
            int maxAfterContentEnd = Math.Max(0, afterDocEnd - 1);
            return Math.Min(maxAfterContentEnd, Math.Max(safeStart, computedEnd));
        }
    }
}
