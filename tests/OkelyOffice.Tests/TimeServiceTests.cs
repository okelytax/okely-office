using System;
using OkelyOffice.Core;

namespace OkelyOffice.Tests
{
    public static class TimeServiceTests
    {
        [Test]
        public static void PerthMidnightDateBoundaryCrossesFromUtc1600()
        {
            // Spec explicit boundary case: 16:00 UTC on Thursday 1 Jan 2026 -> 00:00 Friday 2 Jan 2026 Perth
            var utc = new DateTimeOffset(2026, 1, 1, 16, 0, 0, TimeSpan.Zero);
            Assert.AreEqual("2026-01-02", TimeService.FormatPerthDate(utc));
            Assert.AreEqual("2026-01-02T00:00:00+08:00", TimeService.FormatPerthTimestamp(utc));
            Assert.AreEqual("2026-01-01T16:00:00Z", TimeService.FormatUtcTimestamp(utc));
            Assert.AreEqual("Friday morning", TimeService.FormatWeekdayAndPeriod(TimeService.ToPerth(utc)));
            Assert.AreEqual("Thursday afternoon", TimeService.FormatWeekdayAndPeriod(TimeService.ToUtc(utc)));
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
            var instant = new DateTimeOffset(2026, 5, 10, 4, 30, 15, TimeSpan.Zero);
            Assert.AreEqual("2026-05-10T12:30:15+08:00", TimeService.FormatClockTimestamp(instant, useUtc: false));
            Assert.AreEqual("2026-05-10T04:30:15Z", TimeService.FormatClockTimestamp(instant, useUtc: true));
        }
    }
}
