using System;
using System.Collections.Generic;
using System.Linq;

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
    }
}
