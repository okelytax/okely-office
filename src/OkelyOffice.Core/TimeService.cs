using System;
using System.Globalization;

namespace OkelyOffice.Core
{
    /// <summary>
    /// Deterministic civil-time formatting for Perth (AWST, UTC+08:00, fixed offset) and UTC/GMT.
    /// </summary>
    public static class TimeService
    {
        public static readonly TimeSpan PerthOffset = TimeSpan.FromHours(8);

        public static DateTimeOffset NowUtc => DateTimeOffset.UtcNow;

        public static DateTimeOffset ToPerth(DateTimeOffset instant)
        {
            return instant.ToOffset(PerthOffset);
        }

        public static DateTimeOffset ToUtc(DateTimeOffset instant)
        {
            return instant.ToUniversalTime();
        }

        /// <summary>
        /// Converts a Windows/Office local or UTC DateTime into an explicit DateTimeOffset.
        /// When Kind is Unspecified, assumes local machine offset unless assumeUtc is true.
        /// </summary>
        public static DateTimeOffset NormalizeDateTime(DateTime value, bool assumeUtc = false)
        {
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

        public static string FormatPerthDate(DateTimeOffset instant)
        {
            return ToPerth(instant).ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
        }

        public static string FormatPerthTimestamp(DateTimeOffset instant)
        {
            return ToPerth(instant).ToString("yyyy-MM-dd'T'HH:mm:ss'+08:00'", CultureInfo.InvariantCulture);
        }

        public static string FormatUtcTimestamp(DateTimeOffset instant)
        {
            return ToUtc(instant).ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture);
        }

        public static string FormatClockTimestamp(DateTimeOffset instant, bool useUtc)
        {
            return useUtc ? FormatUtcTimestamp(instant) : FormatPerthTimestamp(instant);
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
