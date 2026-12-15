using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;

namespace OKO.Core.Outlook
{
    public static class ExportNamingService
    {
        public const int DefaultMaxSubjectLength = 120;
        private const int SafeMaxPathLength = 248;

        private static readonly HashSet<string> WindowsReservedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "CON", "PRN", "AUX", "NUL",
            "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9",
            "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9"
        };

        /// <summary>
        /// Sanitizes a Unicode subject or filename component for Windows paths:
        /// retains Unicode characters, replaces invalid/control characters with '_', removes surrounding
        /// spaces and trailing periods, and caps at maxLength (default 120).
        /// </summary>
        public static string SanitizeFileNameComponent(string input, string fallback = "Untitled", int maxLength = DefaultMaxSubjectLength)
        {
            if (string.IsNullOrWhiteSpace(input))
            {
                return fallback;
            }

            var invalid = new HashSet<char>(Path.GetInvalidFileNameChars());
            var sb = new StringBuilder(input.Length);

            foreach (char ch in input.Trim())
            {
                if (invalid.Contains(ch) || char.IsControl(ch))
                {
                    sb.Append('_');
                }
                else
                {
                    sb.Append(ch);
                }
            }

            string cleaned = sb.ToString().Trim().TrimEnd('.');
            if (cleaned.Length == 0)
            {
                cleaned = fallback;
            }
            if (WindowsReservedNames.Contains(cleaned))
            {
                cleaned = "_" + cleaned;
            }
            if (maxLength > 0 && cleaned.Length > maxLength)
            {
                cleaned = cleaned.Substring(0, maxLength).Trim().TrimEnd('.');
            }
            return cleaned.Length == 0 ? fallback : cleaned;
        }

        public static string FormatExportTimestamp(DateTimeOffset timestampUtcOrLocal, bool useUtc, TimeZoneInfo timeZone = null)
        {
            if (useUtc)
            {
                DateTimeOffset utc = TimeService.ToUtc(timestampUtcOrLocal);
                return utc.ToString("yyyy-MM-dd'T'HHmmss'Z'", CultureInfo.InvariantCulture);
            }
            DateTimeOffset zoned = TimeService.ToZone(timestampUtcOrLocal, timeZone);
            return zoned.ToString("yyyy-MM-dd'T'HHmmss", CultureInfo.InvariantCulture) + TimeService.FormatOffsetCompact(zoned.Offset);
        }

        public static string BuildEmailExportFileName(
            DateTimeOffset timestampUtcOrLocal,
            string subject,
            bool useUtc,
            bool isUnsentDraftExport = false,
            string prefixTag = null,
            string extension = ".msg",
            TimeZoneInfo timeZone = null)
        {
            string stamp = FormatExportTimestamp(timestampUtcOrLocal, useUtc, timeZone);
            string safeSubject = SanitizeFileNameComponent(subject, "No Subject", DefaultMaxSubjectLength);
            string ext = extension.StartsWith(".", StringComparison.Ordinal) ? extension : "." + extension;

            if (!string.IsNullOrWhiteSpace(prefixTag))
            {
                string kind = isUnsentDraftExport ? "draft" : "email";
                string mode = SanitizeFileNameComponent(prefixTag, "prompt", 32).Replace(' ', '-').ToLowerInvariant();
                return $"{stamp}_{kind}_{safeSubject}_{mode}{ext}";
            }

            string draftSuffix = isUnsentDraftExport ? "_draft" : string.Empty;
            return $"{stamp}{draftSuffix}_{safeSubject}{ext}";
        }

        public static string BuildPromptExportFileName(
            DateTimeOffset timestampUtcOrLocal,
            bool isUnsentDraft,
            string subject,
            PromptExportKind modeKind,
            bool useUtc,
            string extension = ".msg",
            TimeZoneInfo timeZone = null)
        {
            string stamp = FormatExportTimestamp(timestampUtcOrLocal, useUtc, timeZone);
            string kind = isUnsentDraft ? "draft" : "email";
            string safeSubject = SanitizeFileNameComponent(subject, "No Subject", DefaultMaxSubjectLength);
            string mode;
            switch (modeKind)
            {
                case PromptExportKind.Respond: mode = "respond"; break;
                case PromptExportKind.ReviewDraft: mode = "review-draft"; break;
                case PromptExportKind.ChangeDraft: mode = "change-draft"; break;
                default: mode = "prompt"; break;
            }
            string ext = extension.StartsWith(".", StringComparison.Ordinal) ? extension : "." + extension;
            return $"{stamp}_{kind}_{safeSubject}_{mode}{ext}";
        }

        /// <summary>
        /// Resolves a collision-free output path respecting Windows path-length limits,
        /// starting collision suffixes at " (2)" and incrementing.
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
            string stem = Path.GetFileNameWithoutExtension(fileName);
            string ext = Path.GetExtension(fileName);

            // Enforce final stem length cap accounting for target folder length + collision suffix headroom (" (999)")
            int dirOverhead = directory.TrimEnd('\\', '/').Length + 1;
            int maxStemLen = Math.Max(12, SafeMaxPathLength - dirOverhead - ext.Length - 8);
            if (stem.Length > maxStemLen)
            {
                stem = stem.Substring(0, maxStemLen).Trim().TrimEnd('.');
                if (stem.Length == 0) stem = "export";
            }

            string candidate = Path.Combine(directory, stem + ext);
            if (!fileExists(candidate))
            {
                return candidate;
            }

            for (int n = 2; n <= 9999; n++)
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
