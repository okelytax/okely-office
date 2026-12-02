using System;
using System.Collections.Generic;
using System.Text;

namespace OkelyOffice.Core
{
    /// <summary>
    /// Shared idempotent table-cell text cleanup logic for Word, PowerPoint, and Classic Outlook.
    /// Trims leading pasted whitespace while preserving text after leading whitespace, bullet/list structure, and content.
    /// </summary>
    public static class TableCleanupLogic
    {
        public static bool IsLeadingPastedWhitespace(char c)
        {
            return c == ' '
                || c == '\t'
                || c == '\u00A0' // NBSP
                || c == '\u1680'
                || (c >= '\u2000' && c <= '\u200B') // en/em/thin/zero-width spaces
                || c == '\u202F' // narrow NBSP
                || c == '\u205F'
                || c == '\u3000' // ideographic space
                || c == '\uFEFF'; // BOM / ZWNBSP
        }

        /// <summary>
        /// Counts leading pasted whitespace characters at the start of a paragraph string,
        /// excluding trailing paragraph mark characters (\r, \n, \a).
        /// </summary>
        public static int CountLeadingPastedWhitespace(string paragraphText)
        {
            if (string.IsNullOrEmpty(paragraphText))
            {
                return 0;
            }
            int i = 0;
            while (i < paragraphText.Length && IsLeadingPastedWhitespace(paragraphText[i]))
            {
                i++;
            }
            return i;
        }

        /// <summary>
        /// Trims leading pasted whitespace from a single paragraph while preserving trailing line/cell markers and all text after leading whitespace.
        /// </summary>
        public static string TrimLeadingPastedWhitespace(string paragraphText)
        {
            if (string.IsNullOrEmpty(paragraphText))
            {
                return paragraphText ?? string.Empty;
            }
            int count = CountLeadingPastedWhitespace(paragraphText);
            return count == 0 ? paragraphText : paragraphText.Substring(count);
        }

        /// <summary>
        /// Applies TrimLeadingPastedWhitespace to every line of a multi-line cell string. Idempotent.
        /// </summary>
        public static string CleanMultiLineCellText(string cellText)
        {
            if (string.IsNullOrEmpty(cellText))
            {
                return cellText ?? string.Empty;
            }
            string[] lines = cellText.Split(new[] { "\r\n", "\r", "\n" }, StringSplitOptions.None);
            var sb = new StringBuilder(cellText.Length);
            string sep = cellText.Contains("\r\n") ? "\r\n" : (cellText.Contains("\r") ? "\r" : "\n");
            for (int i = 0; i < lines.Length; i++)
            {
                if (i > 0) sb.Append(sep);
                sb.Append(TrimLeadingPastedWhitespace(lines[i]));
            }
            return sb.ToString();
        }
    }
}
