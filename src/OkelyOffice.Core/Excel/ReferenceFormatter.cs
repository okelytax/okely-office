using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace OkelyOffice.Core.Excel
{
    /// <summary>
    /// Formats Excel sheet-and-cell relative A1 references and formula references.
    /// Always quotes sheet name, escapes embedded apostrophes, omits workbook prefix,
    /// and rejects multi-area ranges when single-contiguous-range mode is enforced.
    /// </summary>
    public static class ReferenceFormatter
    {
        public static string QuoteSheetName(string sheetName)
        {
            if (string.IsNullOrEmpty(sheetName))
            {
                throw new ArgumentException("Sheet name cannot be empty.", nameof(sheetName));
            }
            string escaped = sheetName.Replace("'", "''");
            return $"'{escaped}'";
        }

        public static string ToRelativeAddress(string address)
        {
            if (string.IsNullOrWhiteSpace(address))
            {
                throw new ArgumentException("Address cannot be empty.", nameof(address));
            }
            return address.Replace("$", string.Empty).Trim();
        }

        public static string FormatSingleAreaReference(string sheetName, string areaAddress, bool asFormula = false)
        {
            if (string.IsNullOrWhiteSpace(areaAddress))
            {
                throw new ArgumentException("A single contiguous range address is required.", nameof(areaAddress));
            }
            if (areaAddress.Contains(","))
            {
                throw new ArgumentException("Multi-area selections are not supported for reference copying.", nameof(areaAddress));
            }
            string quotedSheet = QuoteSheetName(sheetName);
            string refStr = $"{quotedSheet}!{ToRelativeAddress(areaAddress)}";
            return asFormula ? "=" + refStr : refStr;
        }

        public static string FormatSheetCellReference(string sheetName, IEnumerable<string> areaAddresses, bool asFormula = false)
        {
            if (areaAddresses == null)
            {
                throw new ArgumentNullException(nameof(areaAddresses));
            }
            var parts = areaAddresses
                .Where(a => !string.IsNullOrWhiteSpace(a))
                .ToList();

            if (parts.Count == 0)
            {
                throw new ArgumentException("At least one area address is required.", nameof(areaAddresses));
            }
            if (parts.Count > 1)
            {
                throw new ArgumentException("Multi-area selections are not supported for reference copying.", nameof(areaAddresses));
            }

            return FormatSingleAreaReference(sheetName, parts[0], asFormula);
        }

        /// <summary>
        /// Builds a clickable workbook range URL (<c>file:///...</c> for local/UNC paths or <c>https://...</c>
        /// fallback for web paths) with an unbroken <c>#'Sheet'!A1:B2</c> subaddress fragment.
        /// </summary>
        public static string BuildWorkbookRangeUrl(string workbookFullName, string sheetName, string areaAddress)
        {
            if (string.IsNullOrWhiteSpace(workbookFullName))
            {
                throw new ArgumentException("Workbook path cannot be empty.", nameof(workbookFullName));
            }

            string sheetAndCellRef = FormatSingleAreaReference(sheetName, areaAddress, asFormula: false);
            string escapedFragment = EscapeSubAddressFragment(sheetAndCellRef);
            string trimmed = workbookFullName.Trim();

            string baseUri;
            if (trimmed.StartsWith("https://", StringComparison.OrdinalIgnoreCase) ||
                trimmed.StartsWith("http://", StringComparison.OrdinalIgnoreCase))
            {
                int hashIdx = trimmed.IndexOf('#');
                string withoutFrag = hashIdx >= 0 ? trimmed.Substring(0, hashIdx) : trimmed;
                baseUri = withoutFrag.Replace(" ", "%20");
            }
            else
            {
                baseUri = new Uri(trimmed).AbsoluteUri;
            }

            return baseUri + "#" + escapedFragment;
        }

        private static string EscapeSubAddressFragment(string subAddress)
        {
            var sb = new StringBuilder(subAddress.Length + 8);
            foreach (char c in subAddress)
            {
                // Keep ', !, :, and alphanumeric/unreserved chars literal so Excel parses the #SubAddress
                // while percent-encoding spaces and URI delimiters so Outlook/Word/Teams keep one unbroken link.
                if (c <= ' ' || c == '%' || c == '#' || c == '?' || c == '"' || c == '<' || c == '>' ||
                    c == '\\' || c == '^' || c == '`' || c == '{' || c == '|' || c == '}' || c == '[' || c == ']')
                {
                    foreach (byte b in Encoding.UTF8.GetBytes(new[] { c }))
                    {
                        sb.Append('%').Append(b.ToString("X2"));
                    }
                }
                else
                {
                    sb.Append(c);
                }
            }
            return sb.ToString();
        }
    }
}
