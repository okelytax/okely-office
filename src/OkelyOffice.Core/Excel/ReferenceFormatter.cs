using System;
using System.Collections.Generic;
using System.Linq;

namespace OkelyOffice.Core.Excel
{
    /// <summary>
    /// Formats Excel sheet-and-cell relative A1 references and formula references.
    /// Always quotes sheet name, escapes embedded apostrophes, omits workbook prefix, and supports multi-area selections.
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

        public static string FormatSheetCellReference(string sheetName, IEnumerable<string> areaAddresses, bool asFormula = false)
        {
            if (areaAddresses == null)
            {
                throw new ArgumentNullException(nameof(areaAddresses));
            }
            string quotedSheet = QuoteSheetName(sheetName);
            var parts = areaAddresses
                .Where(a => !string.IsNullOrWhiteSpace(a))
                .Select(a => $"{quotedSheet}!{ToRelativeAddress(a)}")
                .ToList();

            if (parts.Count == 0)
            {
                throw new ArgumentException("At least one area address is required.", nameof(areaAddresses));
            }

            string joined = string.Join(",", parts);
            return asFormula ? "=" + joined : joined;
        }
    }
}
