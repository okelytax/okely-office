using System;
using OkelyOffice.ComInterop;
using OkelyOffice.ComInterop.Dialogs;
using OkelyOffice.Core;
using OkelyOffice.Core.Outlook;

namespace OkelyOffice.Outlook
{
    /// <summary>
    /// Implements Classic Outlook Copy Details commands across Mail Reading Window, Mail Explorer,
    /// Calendar Explorer, and Appointment/Recurring Occurrence Inspector windows.
    /// Guarantees single-window isolation, store-aware Sent Items detection, and clipboard protection on error.
    /// </summary>
    internal sealed class OutlookCopyDetailsCommands
    {
        private readonly OutlookController _ctrl;

        public OutlookCopyDetailsCommands(OutlookController ctrl)
        {
            _ctrl = ctrl;
        }

        public void Execute(string tag, object context)
        {
            if (!TryResolveSingleItemFromWindow(context, out dynamic item, out string err))
            {
                // Unavailable/ambiguous selection MUST NOT overwrite prior clipboard contents!
                UiPrompts.ShowWarning("Okely Office - Copy Details", err);
                return;
            }

            CopyDetailResult result;
            if (OutlookController.IsMailItem((object)item))
            {
                MailTimingInput input = BuildMailInput(item);
                if (tag == "ItemTime") result = ItemTimeFormatter.FormatEmailTime(input);
                else if (tag == "PersonDay") result = ItemTimeFormatter.FormatSenderAndDay(input, _ctrl.ZuluUtc);
                else result = ItemTimeFormatter.FormatSenderAndTime(input, _ctrl.ZuluUtc);
            }
            else if (OutlookController.IsAppointmentItem((object)item))
            {
                AppointmentTimingInput input = BuildAppointmentInput(item);
                if (tag == "ItemTime") result = ItemTimeFormatter.FormatMeetingTime(input);
                else if (tag == "PersonDay") result = ItemTimeFormatter.FormatOrganiserAndDay(input, _ctrl.ZuluUtc);
                else result = ItemTimeFormatter.FormatOrganiserAndTime(input, _ctrl.ZuluUtc);
            }
            else
            {
                UiPrompts.ShowWarning("Okely Office - Copy Details", "Selected item is neither an email nor an appointment.");
                return;
            }

            if (!result.Success)
            {
                UiPrompts.ShowWarning("Okely Office - Copy Details", result.ErrorMessage);
                return;
            }

            if (!ClipboardHelper.TrySetUnicodeText(result.ClipboardText, out string clipErr))
            {
                UiPrompts.ShowError("Okely Office - Clipboard", clipErr);
            }
        }

        private static bool TryResolveSingleItemFromWindow(object context, out dynamic item, out string err)
        {
            item = null;
            err = null;

            if (OutlookController.IsInspector(context))
            {
                dynamic insp = context;
                try
                {
                    item = insp.CurrentItem;
                    if (item != null) return true;
                }
                catch { }
                err = "Active window does not contain a readable item.";
                return false;
            }

            if (OutlookController.IsExplorer(context))
            {
                dynamic exp = context;
                try
                {
                    dynamic sel = exp.Selection;
                    int count = Convert.ToInt32(sel.Count);
                    if (count == 0)
                    {
                        err = "No item is selected in this window.";
                        return false;
                    }
                    if (count > 1)
                    {
                        err = $"Select exactly one item before copying details ({count} items selected). Clipboard was left unchanged.";
                        return false;
                    }
                    item = sel[1];
                    return item != null;
                }
                catch
                {
                    err = "Could not inspect selection in this window.";
                    return false;
                }
            }

            err = "No valid Outlook window context.";
            return false;
        }

        private static MailTimingInput BuildMailInput(dynamic mail)
        {
            bool isSent = OutlookController.IsItemSent((object)mail);
            bool inSent = IsInStoreSentFolder((object)mail);

            string sender = null;
            try { sender = Convert.ToString(mail.SenderName); } catch { }

            DateTimeOffset? sentInstant = null;
            try
            {
                DateTime s = Convert.ToDateTime(mail.SentOn);
                if (TimeService.IsPlausibleEventTime(s)) sentInstant = TimeService.NormalizeDateTime(s);
            }
            catch { }

            DateTimeOffset? receivedInstant = null;
            try
            {
                DateTime r = Convert.ToDateTime(mail.ReceivedTime);
                if (TimeService.IsPlausibleEventTime(r)) receivedInstant = TimeService.NormalizeDateTime(r);
            }
            catch { }

            return new MailTimingInput
            {
                IsSent = isSent,
                IsInSentFolder = inSent,
                SenderDisplayName = sender,
                SentInstant = sentInstant,
                ReceivedInstant = receivedInstant
            };
        }

        private static AppointmentTimingInput BuildAppointmentInput(dynamic appt)
        {
            string organiser = null;
            try { organiser = Convert.ToString(appt.Organizer); } catch { }

            bool allDay = false;
            try { allDay = Convert.ToBoolean(appt.AllDayEvent); } catch { }

            // RecurrenceState: 0=olApptNotRecurring, 1=olApptMaster (series!), 2=olApptOccurrence, 3=olApptException
            bool isSeriesMaster = false;
            try { isSeriesMaster = Convert.ToInt32(appt.RecurrenceState) == 1; } catch { }

            DateTimeOffset? startInstant = null;
            DateTime? allDayDate = null;
            try
            {
                DateTime st = Convert.ToDateTime(appt.Start);
                if (TimeService.IsPlausibleEventTime(st))
                {
                    if (allDay)
                    {
                        allDayDate = st.Date;
                    }
                    else
                    {
                        startInstant = TimeService.NormalizeDateTime(st);
                    }
                }
            }
            catch { }

            return new AppointmentTimingInput
            {
                OrganiserDisplayName = organiser,
                IsAllDay = allDay,
                AllDayCalendarDate = allDayDate,
                StartInstant = startInstant,
                IsRecurringSeriesMaster = isSeriesMaster
            };
        }

        /// <summary>
        /// Store-aware Sent Items folder detection (works on both primary and shared mailbox stores!).
        /// </summary>
        public static bool IsInStoreSentFolder(object mailObj)
        {
            try
            {
                dynamic mail = mailObj;
                dynamic parentFolder = mail.Parent;
                if (parentFolder == null) return false;
                string parentEntryId = Convert.ToString(parentFolder.EntryID);
                dynamic store = parentFolder.Store;
                if (store != null)
                {
                    dynamic sentFolder = store.GetDefaultFolder(5); // olFolderSentMail = 5
                    if (sentFolder != null)
                    {
                        string sentEntryId = Convert.ToString(sentFolder.EntryID);
                        if (string.Equals(parentEntryId, sentEntryId, StringComparison.OrdinalIgnoreCase))
                        {
                            return true;
                        }
                    }
                }
                string folderName = Convert.ToString(parentFolder.Name) ?? string.Empty;
                return string.Equals(folderName, "Sent Items", StringComparison.OrdinalIgnoreCase) ||
                       string.Equals(folderName, "Sent Mail", StringComparison.OrdinalIgnoreCase);
            }
            catch
            {
                return false;
            }
        }
    }
}
