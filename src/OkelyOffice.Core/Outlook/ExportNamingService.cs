using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;

namespace OkelyOffice.Core.Outlook
{
    public static class ExportNamingService
    {
        private static readonly HashSet<string> WindowsReservedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "CON", "PRN", "AUX", "NUL",
            "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9",
            "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9"
        };

        /// <summary>
        /// Sanitizes a Unicode subject or filename component for Windows paths without stripping valid Unicode letters.
        /// </summary>
        public static string SanitizeFileNameComponent(string input, string fallback = "Untitled", int maxLength = 100)
        {
            if (string.IsNullOrWhiteSpace(input))
            {
                return fallback;
            }

            var invalid = new HashSet<char>(Path.GetInvalidFileNameChars());
            var sb = new StringBuilder(input.Length);
            bool lastWasSpace = false;

            foreach (char ch in input.Trim())
            {
                if (invalid.Contains(ch) || char.IsControl(ch))
                {
                    if (!lastWasSpace && sb.Length > 0)
                    {
                        sb.Append(' ');
                        lastWasSpace = true;
                    }
                    continue;
                }
                if (char.IsWhiteSpace(ch))
                {
                    if (!lastWasSpace && sb.Length > 0)
                    {
                        sb.Append(' ');
                        lastWasSpace = true;
                    }
                    continue;
                }
                sb.Append(ch);
                lastWasSpace = false;
            }

            string cleaned = sb.ToString().Trim(' ', '.');
            if (cleaned.Length == 0)
            {
                cleaned = fallback;
            }
            if (WindowsReservedNames.Contains(cleaned))
            {
                cleaned = "_" + cleaned;
            }
            if (cleaned.Length > maxLength)
            {
                cleaned = cleaned.Substring(0, maxLength).Trim(' ', '.');
            }
            return cleaned.Length == 0 ? fallback : cleaned;
        }

        public static string BuildEmailExportFileName(
            DateTimeOffset timestampUtcOrLocal,
            string subject,
            bool useUtc,
            bool isUnsentDraftExport = false,
            string prefixTag = null,
            string extension = ".msg")
        {
            DateTimeOffset zoned = useUtc ? TimeService.ToUtc(timestampUtcOrLocal) : TimeService.ToPerth(timestampUtcOrLocal);
            string tzTag = useUtc ? "UTC" : "AWST";
            string stamp = zoned.ToString("yyyy-MM-dd HHmmss", CultureInfo.InvariantCulture);
            string draftTag = isUnsentDraftExport ? " [DraftExport]" : string.Empty;
            string prefix = string.IsNullOrWhiteSpace(prefixTag) ? string.Empty : SanitizeFileNameComponent(prefixTag, string.Empty, 24) + " - ";
            string safeSubject = SanitizeFileNameComponent(subject, "No Subject", 90);
            string ext = extension.StartsWith(".", StringComparison.Ordinal) ? extension : "." + extension;
            return $"{prefix}{stamp} {tzTag}{draftTag} - {safeSubject}{ext}";
        }

        /// <summary>
        /// Resolves a collision-free output path so existing files are never silently overwritten.
        /// </summary>
        public static string ResolveUniquePath(string directory, string fileName, Func<string, bool> existsCheck = null)
        {
            if (string.IsNullOrWhiteSpace(directory))
            {
                throw new ArgumentException("Directory is required.", nameof(directory));
            }
            if (string.IsNullOrWhiteSpace(fileName))
            {
                throw new ArgumentException("File name is required.", nameof(fileName));
            }

            Func<string, bool> fileExists = existsCheck ?? File.Exists;
            string candidate = Path.Combine(directory, fileName);
            if (!fileExists(candidate))
            {
                return candidate;
            }

            string stem = Path.GetFileNameWithoutExtension(fileName);
            string ext = Path.GetExtension(fileName);

            for (int n = 1; n <= 9999; n++)
            {
                string next = Path.Combine(directory, $"{stem} ({n}){ext}");
                if (!fileExists(next))
                {
                    return next;
                }
            }

            throw new IOException($"Could not determine a unique filename in '{directory}' for '{fileName}'.");
        }
    }
}
