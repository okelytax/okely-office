using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace OKO.Core.Excel
{
    /// <summary>
    /// Formats Excel sheet-and-cell relative A1 references (single or multi-area / multi-sheet) and formula references.
    /// Supports optional single-quoting of sheet names for copied text references while always keeping
    /// Excel-valid single quoting for formula references and workbook range URLs.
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

        public static string FormatSheetName(string sheetName, bool quoteSheetName = true)
        {
            if (string.IsNullOrEmpty(sheetName))
            {
                throw new ArgumentException("Sheet name cannot be empty.", nameof(sheetName));
            }
            return quoteSheetName ? QuoteSheetName(sheetName) : sheetName;
        }

        public static string ToRelativeAddress(string address)
        {
            if (string.IsNullOrWhiteSpace(address))
            {
                throw new ArgumentException("Address cannot be empty.", nameof(address));
            }
            return address.Replace("$", string.Empty).Trim();
        }

        public static string FormatSingleAreaReference(string sheetName, string areaAddress, bool asFormula = false, bool quoteSheetName = true)
        {
            if (string.IsNullOrWhiteSpace(areaAddress))
            {
                throw new ArgumentException("A single contiguous range address is required.", nameof(areaAddress));
            }
            if (areaAddress.Contains(","))
            {
                throw new ArgumentException("Multi-area selections are not supported for single-area reference copying.", nameof(areaAddress));
            }
            // Excel formulas must always quote sheet names so spaces/apostrophes remain valid syntax.
            string formattedSheet = FormatSheetName(sheetName, quoteSheetName: asFormula || quoteSheetName);
            string refStr = $"{formattedSheet}!{ToRelativeAddress(areaAddress)}";
            return asFormula ? "=" + refStr : refStr;
        }

        public static string FormatMultiAreaReference(string sheetName, IEnumerable<string> areaAddresses, bool quoteSheetName = true)
        {
            return FormatMultiAreaReference(new[] { sheetName }, areaAddresses, quoteSheetName);
        }

        /// <summary>
        /// Formats one or more worksheets and one or more (potentially non-contiguous) areas,
        /// repeating the sheet name on every area (e.g. <c>'Sheet1'!A1:B3, 'Sheet1'!D5</c> or <c>Sheet1!A1:B3, Sheet1!D5</c>).
        /// </summary>
        public static string FormatMultiAreaReference(IEnumerable<string> sheetNames, IEnumerable<string> areaAddresses, bool quoteSheetName = true)
        {
            if (sheetNames == null) throw new ArgumentNullException(nameof(sheetNames));
            if (areaAddresses == null) throw new ArgumentNullException(nameof(areaAddresses));

            var sheets = sheetNames
                .Where(s => !string.IsNullOrEmpty(s))
                .ToList();
            if (sheets.Count == 0)
            {
                throw new ArgumentException("At least one sheet name is required.", nameof(sheetNames));
            }

            var areas = new List<string>();
            foreach (string raw in areaAddresses)
            {
                if (string.IsNullOrWhiteSpace(raw)) continue;
                foreach (string part in raw.Split(','))
                {
                    if (!string.IsNullOrWhiteSpace(part))
                    {
                        areas.Add(ToRelativeAddress(part));
                    }
                }
            }
            if (areas.Count == 0)
            {
                throw new ArgumentException("At least one area address is required.", nameof(areaAddresses));
            }

            var entries = new List<string>(sheets.Count * areas.Count);
            foreach (string sheet in sheets)
            {
                string formattedSheet = FormatSheetName(sheet, quoteSheetName);
                foreach (string area in areas)
                {
                    entries.Add($"{formattedSheet}!{area}");
                }
            }
            return string.Join(", ", entries);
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
