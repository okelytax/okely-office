using System;
using System.Globalization;

namespace OKO.Core.Outlook
{
    public sealed class CopyDetailResult
    {
        public bool Success { get; set; }
        public string ClipboardText { get; set; }
        public string ErrorMessage { get; set; }
    }

    public sealed class MailTimingInput
    {
        public bool IsSent { get; set; }
        public bool IsInSentFolder { get; set; }
        public string SenderDisplayName { get; set; }
        public DateTimeOffset? SentInstant { get; set; }
        public DateTimeOffset? ReceivedInstant { get; set; }
    }

    public sealed class AppointmentTimingInput
    {
        public string OrganiserDisplayName { get; set; }
        public DateTimeOffset? StartInstant { get; set; }
        public DateTime? AllDayCalendarDate { get; set; }
        public bool IsAllDay { get; set; }
        public bool IsRecurringSeriesMaster { get; set; }
    }

    /// <summary>
    /// Formats Classic Outlook Copy Details outputs (Email/Meeting time, Sender/Organiser + day, Sender/Organiser + time)
    /// enforcing strict validation, local/GMT boundary crossing, sent-vs-received rules, and all-day/recurring constraints.
    /// </summary>
    public static class ItemTimeFormatter
    {
        /// <summary>
        /// Email time: uses SentInstant for sent-folder copy, ReceivedInstant for received copy.
        /// Always outputs BOTH the configured local time zone and GMT regardless of the UTC preference. Excludes unsent email.
        /// </summary>
        public static CopyDetailResult FormatEmailTime(MailTimingInput mail, TimeZoneInfo timeZone = null, string zoneLabel = null)
        {
            if (mail == null)
            {
                return Fail("No email is selected.");
            }
            if (!mail.IsSent)
            {
                return Fail("Email time is unavailable for an unsent draft.");
            }

            DateTimeOffset? chosen = mail.IsInSentFolder ? mail.SentInstant : mail.ReceivedInstant;
            if (!chosen.HasValue || !TimeService.IsPlausibleEventTime(chosen.Value.UtcDateTime))
            {
                return Fail("Selected email does not have a valid event timestamp.");
            }

            return Ok(FormatDualZoneInstant(chosen.Value, timeZone, zoneLabel));
        }

        /// <summary>
        /// Meeting time: uses appointment start. Rejects recurring series master without specific occurrence.
        /// All-day events return the calendar date with an all-day label and no invented clock time or GMT instant.
        /// </summary>
        public static CopyDetailResult FormatMeetingTime(AppointmentTimingInput appt, TimeZoneInfo timeZone = null, string zoneLabel = null)
        {
            if (appt == null)
            {
                return Fail("No appointment is selected.");
            }
            if (appt.IsRecurringSeriesMaster)
            {
                return Fail("Select a specific occurrence rather than the recurring appointment series.");
            }

            if (appt.IsAllDay)
            {
                DateTime? date = appt.AllDayCalendarDate ?? appt.StartInstant?.Date;
                if (!date.HasValue || !TimeService.IsPlausibleEventTime(date.Value))
                {
                    return Fail("Selected all-day appointment does not have a valid calendar date.");
                }
                return Ok($"{date.Value.ToString("dddd, d MMMM yyyy", CultureInfo.InvariantCulture)} (all-day)");
            }

            if (!appt.StartInstant.HasValue || !TimeService.IsPlausibleEventTime(appt.StartInstant.Value.UtcDateTime))
            {
                return Fail("Selected appointment does not have a valid start timestamp.");
            }

            return Ok(FormatDualZoneInstant(appt.StartInstant.Value, timeZone, zoneLabel));
        }

        /// <summary>
        /// Sender + day: ALWAYS uses actual SentInstant for mail attribution even when Email time uses received time.
        /// Appends GMT weekday and period when includeUtc is enabled.
        /// </summary>
        public static CopyDetailResult FormatSenderAndDay(MailTimingInput mail, bool includeUtc, TimeZoneInfo timeZone = null, string zoneLabel = null)
        {
            if (mail == null) return Fail("No email is selected.");
            if (!mail.IsSent) return Fail("Sender attribution is unavailable for an unsent draft.");
            if (string.IsNullOrWhiteSpace(mail.SenderDisplayName)) return Fail("Selected email has no sender display name.");
            if (!mail.SentInstant.HasValue || !TimeService.IsPlausibleEventTime(mail.SentInstant.Value.UtcDateTime))
            {
                return Fail("Selected email has no valid sent timestamp.");
            }

            return Ok(FormatPersonAndDay(mail.SenderDisplayName.Trim(), mail.SentInstant.Value, includeUtc, timeZone, zoneLabel));
        }

        /// <summary>
        /// Sender + time: ALWAYS uses actual SentInstant for mail attribution.
        /// Appends GMT date and time when includeUtc is enabled.
        /// </summary>
        public static CopyDetailResult FormatSenderAndTime(MailTimingInput mail, bool includeUtc, TimeZoneInfo timeZone = null, string zoneLabel = null)
        {
            if (mail == null) return Fail("No email is selected.");
            if (!mail.IsSent) return Fail("Sender attribution is unavailable for an unsent draft.");
            if (string.IsNullOrWhiteSpace(mail.SenderDisplayName)) return Fail("Selected email has no sender display name.");
            if (!mail.SentInstant.HasValue || !TimeService.IsPlausibleEventTime(mail.SentInstant.Value.UtcDateTime))
            {
                return Fail("Selected email has no valid sent timestamp.");
            }

            return Ok(FormatPersonAndFullTime(mail.SenderDisplayName.Trim(), mail.SentInstant.Value, includeUtc, timeZone, zoneLabel));
        }

        public static CopyDetailResult FormatOrganiserAndDay(AppointmentTimingInput appt, bool includeUtc, TimeZoneInfo timeZone = null, string zoneLabel = null)
        {
            if (appt == null) return Fail("No appointment is selected.");
            if (appt.IsRecurringSeriesMaster) return Fail("Select a specific occurrence rather than the recurring appointment series.");
            if (string.IsNullOrWhiteSpace(appt.OrganiserDisplayName)) return Fail("Selected appointment has no organiser display name.");

            if (appt.IsAllDay)
            {
                DateTime? date = appt.AllDayCalendarDate ?? appt.StartInstant?.Date;
                if (!date.HasValue || !TimeService.IsPlausibleEventTime(date.Value))
                {
                    return Fail("Selected all-day appointment does not have a valid calendar date.");
                }
                string weekday = date.Value.ToString("dddd", CultureInfo.InvariantCulture);
                return Ok($"{appt.OrganiserDisplayName.Trim()} ({weekday}, all-day)");
            }

            if (!appt.StartInstant.HasValue || !TimeService.IsPlausibleEventTime(appt.StartInstant.Value.UtcDateTime))
            {
                return Fail("Selected appointment has no valid start timestamp.");
            }

            return Ok(FormatPersonAndDay(appt.OrganiserDisplayName.Trim(), appt.StartInstant.Value, includeUtc, timeZone, zoneLabel));
        }

        public static CopyDetailResult FormatOrganiserAndTime(AppointmentTimingInput appt, bool includeUtc, TimeZoneInfo timeZone = null, string zoneLabel = null)
        {
            if (appt == null) return Fail("No appointment is selected.");
            if (appt.IsRecurringSeriesMaster) return Fail("Select a specific occurrence rather than the recurring appointment series.");
            if (string.IsNullOrWhiteSpace(appt.OrganiserDisplayName)) return Fail("Selected appointment has no organiser display name.");

            if (appt.IsAllDay)
            {
                DateTime? date = appt.AllDayCalendarDate ?? appt.StartInstant?.Date;
                if (!date.HasValue || !TimeService.IsPlausibleEventTime(date.Value))
                {
                    return Fail("Selected all-day appointment does not have a valid calendar date.");
                }
                string fullDate = date.Value.ToString("dddd, d MMMM yyyy", CultureInfo.InvariantCulture);
                return Ok($"{appt.OrganiserDisplayName.Trim()} ({fullDate}, all-day)");
            }

            if (!appt.StartInstant.HasValue || !TimeService.IsPlausibleEventTime(appt.StartInstant.Value.UtcDateTime))
            {
                return Fail("Selected appointment has no valid start timestamp.");
            }

            return Ok(FormatPersonAndFullTime(appt.OrganiserDisplayName.Trim(), appt.StartInstant.Value, includeUtc, timeZone, zoneLabel));
        }

        private static string FormatDualZoneInstant(DateTimeOffset instant, TimeZoneInfo timeZone, string zoneLabel)
        {
            TimeZoneInfo tz = timeZone ?? TimeZoneInfo.Local;
            string label = TimeService.ResolveDisplayLabel(tz, zoneLabel, instant);
            DateTimeOffset gmt = TimeService.ToUtc(instant);
            DateTimeOffset local = TimeService.ToZone(instant, tz);
            string gmtText = gmt.ToString("dddd, d MMMM yyyy HH:mm 'GMT'", CultureInfo.InvariantCulture);
            string localText = local.ToString("dddd, d MMMM yyyy HH:mm", CultureInfo.InvariantCulture) + " " + label;
            return $"{localText} ({gmtText})";
        }

        private static string FormatPersonAndDay(string person, DateTimeOffset instant, bool includeUtc, TimeZoneInfo timeZone, string zoneLabel)
        {
            TimeZoneInfo tz = timeZone ?? TimeZoneInfo.Local;
            string label = TimeService.ResolveDisplayLabel(tz, zoneLabel, instant);
            DateTimeOffset local = TimeService.ToZone(instant, tz);
            string localPart = $"{TimeService.FormatWeekdayAndPeriod(local)} {label}";
            if (!includeUtc)
            {
                return $"{person} ({localPart})";
            }
            DateTimeOffset gmt = TimeService.ToUtc(instant);
            string gmtPart = $"{TimeService.FormatWeekdayAndPeriod(gmt)} GMT";
            return $"{person} ({localPart} / {gmtPart})";
        }

        private static string FormatPersonAndFullTime(string person, DateTimeOffset instant, bool includeUtc, TimeZoneInfo timeZone, string zoneLabel)
        {
            TimeZoneInfo tz = timeZone ?? TimeZoneInfo.Local;
            string label = TimeService.ResolveDisplayLabel(tz, zoneLabel, instant);
            DateTimeOffset local = TimeService.ToZone(instant, tz);
            string localPart = local.ToString("dddd, d MMMM yyyy HH:mm", CultureInfo.InvariantCulture) + " " + label;
            if (!includeUtc)
            {
                return $"{person} ({localPart})";
            }
            DateTimeOffset gmt = TimeService.ToUtc(instant);
            string gmtPart = gmt.ToString("dddd, d MMMM yyyy HH:mm 'GMT'", CultureInfo.InvariantCulture);
            return $"{person} ({localPart} / {gmtPart})";
        }

        private static CopyDetailResult Ok(string text) => new CopyDetailResult { Success = true, ClipboardText = text };
        private static CopyDetailResult Fail(string msg) => new CopyDetailResult { Success = false, ErrorMessage = msg };
    }
}
