using System;
using System.Collections.Generic;
using System.Globalization;

namespace OKO.Core
{
    /// <summary>
    /// Deterministic civil-time formatting for the user's configured time zone
    /// (defaulting to the current Windows system time zone) and UTC/GMT.
    /// </summary>
    public static class TimeService
    {
        public const string SystemTimeZoneToken = "SYSTEM";

        private static readonly Dictionary<string, string> KnownTimeZoneShortLabels =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "W. Australia Standard Time", "Perth" },
                { "AUS Eastern Standard Time", "Sydney" },
                { "E. Australia Standard Time", "Brisbane" },
                { "Cen. Australia Standard Time", "Adelaide" },
                { "AUS Central Standard Time", "Darwin" },
                { "Tasmania Standard Time", "Hobart" },
                { "New Zealand Standard Time", "Auckland" },
                { "Singapore Standard Time", "Singapore" },
                { "Tokyo Standard Time", "Tokyo" },
                { "China Standard Time", "Beijing" },
                { "Korea Standard Time", "Seoul" },
                { "India Standard Time", "India" },
                { "Arabian Standard Time", "Dubai" },
                { "GMT Standard Time", "London" },
                { "UTC", "UTC" },
                { "Greenwich Standard Time", "GMT" },
                { "Romance Standard Time", "Paris" },
                { "W. Europe Standard Time", "Berlin" },
                { "Central Europe Standard Time", "Prague" },
                { "Central European Standard Time", "Warsaw" },
                { "South Africa Standard Time", "Johannesburg" },
                { "Eastern Standard Time", "New York" },
                { "Central Standard Time", "Chicago" },
                { "Mountain Standard Time", "Denver" },
                { "Pacific Standard Time", "Los Angeles" },
                { "US Mountain Standard Time", "Phoenix" },
                { "Alaskan Standard Time", "Anchorage" },
                { "Hawaiian Standard Time", "Honolulu" },
                { "Atlantic Standard Time", "Halifax" },
                { "E. South America Standard Time", "Sao Paulo" }
            };

        public static DateTimeOffset NowUtc => DateTimeOffset.UtcNow;

        /// <summary>
        /// Resolves a Windows TimeZoneInfo from a configured ID.
        /// Blank, "SYSTEM", or an unrecognised ID falls back cleanly to TimeZoneInfo.Local.
        /// </summary>
        public static TimeZoneInfo ResolveTimeZone(string timeZoneId)
        {
            if (string.IsNullOrWhiteSpace(timeZoneId) ||
                string.Equals(timeZoneId.Trim(), SystemTimeZoneToken, StringComparison.OrdinalIgnoreCase))
            {
                return TimeZoneInfo.Local;
            }
            try
            {
                return TimeZoneInfo.FindSystemTimeZoneById(timeZoneId.Trim());
            }
            catch
            {
                return TimeZoneInfo.Local;
            }
        }

        /// <summary>
        /// Returns a clean short display label (e.g. "Perth", "Sydney", "London", "New York", or "UTC+08:00")
        /// for the given time zone, honouring any non-blank user custom label override.
        /// </summary>
        public static string ResolveDisplayLabel(
            TimeZoneInfo timeZone,
            string customLabel = null,
            DateTimeOffset? referenceInstant = null)
        {
            if (!string.IsNullOrWhiteSpace(customLabel))
            {
                return customLabel.Trim();
            }

            TimeZoneInfo tz = timeZone ?? TimeZoneInfo.Local;
            if (!string.IsNullOrWhiteSpace(tz.Id) && KnownTimeZoneShortLabels.TryGetValue(tz.Id, out string mapped))
            {
                return mapped;
            }

            string display = tz.DisplayName ?? string.Empty;
            int closeParen = display.IndexOf(')');
            string remainder = closeParen >= 0 && closeParen + 1 < display.Length
                ? display.Substring(closeParen + 1).Trim()
                : display.Trim();

            if (!string.IsNullOrWhiteSpace(remainder))
            {
                if (remainder.StartsWith("Coordinated Universal Time", StringComparison.OrdinalIgnoreCase))
                {
                    return "UTC";
                }
                int sep = remainder.IndexOfAny(new[] { ',', ';', '/' });
                string firstToken = (sep > 0 ? remainder.Substring(0, sep) : remainder).Trim();
                if (!string.IsNullOrWhiteSpace(firstToken) &&
                    firstToken.Length <= 24 &&
                    !firstToken.StartsWith("UTC", StringComparison.OrdinalIgnoreCase))
                {
                    return firstToken;
                }
            }

            TimeSpan offset = tz.GetUtcOffset(referenceInstant ?? NowUtc);
            return offset == TimeSpan.Zero ? "UTC" : "UTC" + FormatOffsetColon(offset);
        }

        public static DateTimeOffset ToZone(DateTimeOffset instant, TimeZoneInfo timeZone = null)
        {
            TimeZoneInfo tz = timeZone ?? TimeZoneInfo.Local;
            return TimeZoneInfo.ConvertTime(instant, tz);
        }

        public static DateTimeOffset ToUtc(DateTimeOffset instant)
        {
            return instant.ToUniversalTime();
        }

        public static string FormatOffsetColon(TimeSpan offset)
        {
            string sign = offset < TimeSpan.Zero ? "-" : "+";
            TimeSpan abs = offset.Duration();
            return string.Format(CultureInfo.InvariantCulture, "{0}{1:00}:{2:00}", sign, (int)abs.TotalHours, abs.Minutes);
        }

        public static string FormatOffsetCompact(TimeSpan offset)
        {
            string sign = offset < TimeSpan.Zero ? "-" : "+";
            TimeSpan abs = offset.Duration();
            return string.Format(CultureInfo.InvariantCulture, "{0}{1:00}{2:00}", sign, (int)abs.TotalHours, abs.Minutes);
        }

        /// <summary>
        /// Converts a Windows/Office local or UTC DateTime into an explicit DateTimeOffset.
        /// When Kind is Unspecified, assumes local machine offset unless assumeUtc is true.
        /// </summary>
        public static DateTimeOffset NormalizeDateTime(DateTime value, bool assumeUtc = false)
        {
            // Guard DateTime.MinValue / unset dates before applying local UTC+ offsets (which would underflow DateTimeOffset.MinValue)
            if (value.Year <= 1 || value.Year >= 9999)
            {
                return new DateTimeOffset(DateTime.SpecifyKind(value, DateTimeKind.Utc), TimeSpan.Zero);
            }
            if (value.Kind == DateTimeKind.Utc)
            {
                return new DateTimeOffset(value, TimeSpan.Zero);
            }
            if (value.Kind == DateTimeKind.Local)
            {
                return new DateTimeOffset(value);
            }
            if (assumeUtc)
            {
                return new DateTimeOffset(DateTime.SpecifyKind(value, DateTimeKind.Utc), TimeSpan.Zero);
            }
            return new DateTimeOffset(DateTime.SpecifyKind(value, DateTimeKind.Local));
        }

        public static string FormatLocalDate(DateTimeOffset instant, TimeZoneInfo timeZone = null)
        {
            return ToZone(instant, timeZone).ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
        }

        public static string FormatLocalTimestamp(DateTimeOffset instant, TimeZoneInfo timeZone = null)
        {
            DateTimeOffset zoned = ToZone(instant, timeZone);
            return zoned.ToString("yyyy-MM-dd'T'HH:mm:ss", CultureInfo.InvariantCulture) + FormatOffsetColon(zoned.Offset);
        }

        public static string FormatUtcTimestamp(DateTimeOffset instant)
        {
            return ToUtc(instant).ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture);
        }

        public static string FormatClockTimestamp(DateTimeOffset instant, bool useUtc, TimeZoneInfo timeZone = null)
        {
            return useUtc ? FormatUtcTimestamp(instant) : FormatLocalTimestamp(instant, timeZone);
        }

        /// <summary>
        /// Period of day: morning (&lt;12), noon (12), afternoon (13..17), evening (18..23).
        /// </summary>
        public static string GetDayPeriod(int hour24)
        {
            if (hour24 < 0 || hour24 > 23)
            {
                throw new ArgumentOutOfRangeException(nameof(hour24));
            }
            if (hour24 < 12) return "morning";
            if (hour24 == 12) return "noon";
            if (hour24 < 18) return "afternoon";
            return "evening";
        }

        public static string FormatWeekdayAndPeriod(DateTimeOffset localInstant)
        {
            string weekday = localInstant.ToString("dddd", CultureInfo.InvariantCulture);
            string period = GetDayPeriod(localInstant.Hour);
            return $"{weekday} {period}";
        }

        public static bool IsPlausibleEventTime(DateTime value)
        {
            // Outlook uses 4501-01-01 as sentinel for unset/missing dates.
            return value.Year >= 1970 && value.Year <= 2200;
        }
    }
}
