using System;
using System.IO;
using OKO.Core;

namespace OKO.Tests
{
    public static class TimeServiceTests
    {
        [Test]
        public static void ZonedMidnightDateBoundaryCrossesFromUtc1600()
        {
            // Explicit boundary case: 16:00 UTC on Thursday 1 Jan 2026 -> 00:00 Friday 2 Jan 2026 Perth (+08:00)
            TimeZoneInfo perth = TimeService.ResolveTimeZone("W. Australia Standard Time");
            var utc = new DateTimeOffset(2026, 1, 1, 16, 0, 0, TimeSpan.Zero);
            Assert.AreEqual("2026-01-02", TimeService.FormatLocalDate(utc, perth));
            Assert.AreEqual("2026-01-02T00:00:00+08:00", TimeService.FormatLocalTimestamp(utc, perth));
            Assert.AreEqual("2026-01-01T16:00:00Z", TimeService.FormatUtcTimestamp(utc));
            Assert.AreEqual("Friday morning", TimeService.FormatWeekdayAndPeriod(TimeService.ToZone(utc, perth)));
            Assert.AreEqual("Thursday afternoon", TimeService.FormatWeekdayAndPeriod(TimeService.ToUtc(utc)));

            // DST-aware Sydney: +11:00 in January (AEDT), +10:00 in July (AEST)
            TimeZoneInfo sydney = TimeService.ResolveTimeZone("AUS Eastern Standard Time");
            Assert.AreEqual("2026-01-02T03:00:00+11:00", TimeService.FormatLocalTimestamp(utc, sydney));
            var julyUtc = new DateTimeOffset(2026, 7, 1, 16, 0, 0, TimeSpan.Zero);
            Assert.AreEqual("2026-07-02T02:00:00+10:00", TimeService.FormatLocalTimestamp(julyUtc, sydney));

            // Negative offset New York (EST -05:00 in January)
            TimeZoneInfo ny = TimeService.ResolveTimeZone("Eastern Standard Time");
            Assert.AreEqual("2026-01-01T11:00:00-05:00", TimeService.FormatLocalTimestamp(utc, ny));
        }

        [Test]
        public static void ResolveTimeZoneAndDisplayLabelSupportSystemAutoPinnedAndCustomOverride()
        {
            Assert.AreEqual(TimeZoneInfo.Local.Id, TimeService.ResolveTimeZone(null).Id);
            Assert.AreEqual(TimeZoneInfo.Local.Id, TimeService.ResolveTimeZone("").Id);
            Assert.AreEqual(TimeZoneInfo.Local.Id, TimeService.ResolveTimeZone("SYSTEM").Id);
            Assert.AreEqual(TimeZoneInfo.Local.Id, TimeService.ResolveTimeZone("Not_A_Real_Zone").Id);

            TimeZoneInfo perth = TimeService.ResolveTimeZone("W. Australia Standard Time");
            TimeZoneInfo sydney = TimeService.ResolveTimeZone("AUS Eastern Standard Time");
            TimeZoneInfo london = TimeService.ResolveTimeZone("GMT Standard Time");
            TimeZoneInfo ny = TimeService.ResolveTimeZone("Eastern Standard Time");
            TimeZoneInfo utc = TimeService.ResolveTimeZone("UTC");

            Assert.AreEqual("Perth", TimeService.ResolveDisplayLabel(perth));
            Assert.AreEqual("Sydney", TimeService.ResolveDisplayLabel(sydney));
            Assert.AreEqual("London", TimeService.ResolveDisplayLabel(london));
            Assert.AreEqual("New York", TimeService.ResolveDisplayLabel(ny));
            Assert.AreEqual("UTC", TimeService.ResolveDisplayLabel(utc));
            Assert.AreEqual("AWST", TimeService.ResolveDisplayLabel(perth, " AWST "));

            // SettingsStore round-trips TimeZoneId and TimeZoneLabel cleanly
            string tempDir = Path.Combine(Path.GetTempPath(), "oko-tz-test-" + Guid.NewGuid().ToString("N"));
            try
            {
                var store = new SettingsStore(tempDir);
                var settings = store.Load();
                Assert.AreEqual(string.Empty, settings.TimeZoneId);
                Assert.AreEqual(string.Empty, settings.TimeZoneLabel);
                settings.TimeZoneId = "AUS Eastern Standard Time";
                settings.TimeZoneLabel = "Melbourne";
                store.Save(settings);

                var reloaded = store.Load();
                Assert.AreEqual("AUS Eastern Standard Time", reloaded.TimeZoneId);
                Assert.AreEqual("Melbourne", reloaded.TimeZoneLabel);
            }
            finally
            {
                try { Directory.Delete(tempDir, true); } catch { }
            }
        }

        [Test]
        public static void DayPeriodBoundariesMatchSpec()
        {
            Assert.AreEqual("morning", TimeService.GetDayPeriod(0));
            Assert.AreEqual("morning", TimeService.GetDayPeriod(11));
            Assert.AreEqual("noon", TimeService.GetDayPeriod(12));
            Assert.AreEqual("afternoon", TimeService.GetDayPeriod(13));
            Assert.AreEqual("afternoon", TimeService.GetDayPeriod(17));
            Assert.AreEqual("evening", TimeService.GetDayPeriod(18));
            Assert.AreEqual("evening", TimeService.GetDayPeriod(23));
        }

        [Test]
        public static void ImplausibleOutlookSentinelDatesAreRejected()
        {
            Assert.IsFalse(TimeService.IsPlausibleEventTime(new DateTime(4501, 1, 1)));
            Assert.IsFalse(TimeService.IsPlausibleEventTime(new DateTime(1601, 1, 1)));
            Assert.IsTrue(TimeService.IsPlausibleEventTime(new DateTime(2026, 12, 2, 10, 0, 0)));
        }

        [Test]
        public static void ClockTimestampRespectsZuluToggle()
        {
            TimeZoneInfo perth = TimeService.ResolveTimeZone("W. Australia Standard Time");
            var instant = new DateTimeOffset(2026, 5, 10, 4, 30, 15, TimeSpan.Zero);
            Assert.AreEqual("2026-05-10T12:30:15+08:00", TimeService.FormatClockTimestamp(instant, useUtc: false, perth));
            Assert.AreEqual("2026-05-10T04:30:15Z", TimeService.FormatClockTimestamp(instant, useUtc: true, perth));
        }
    }
}
