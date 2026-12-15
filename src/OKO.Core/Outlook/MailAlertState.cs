using System;

namespace OKO.Core.Outlook
{
    /// <summary>
    /// Pure state machine tracking OKO-managed new-mail taskbar &amp; system-tray alerts.
    /// Zero mailbox mutations: tracks arrival counts from Outlook's <c>NewMailEx</c> event
    /// and clears both indicators on demand until the next email arrives.
    /// </summary>
    public sealed class MailAlertState
    {
        public const int MaxTrayTooltipLength = 63;

        public bool ManagedAlertEnabled { get; private set; }
        public bool AlertActive { get; private set; }
        public int NewMailCount { get; private set; }
        public DateTimeOffset? LastArrivalUtc { get; private set; }

        public MailAlertState(bool managedAlertEnabled = true)
        {
            ManagedAlertEnabled = managedAlertEnabled;
        }

        public bool SetManagedAlertEnabled(bool enabled)
        {
            ManagedAlertEnabled = enabled;
            if (!enabled)
            {
                bool wasActive = AlertActive;
                AlertActive = false;
                NewMailCount = 0;
                return wasActive;
            }
            return false;
        }

        /// <summary>
        /// Records incoming mail from Outlook's <c>NewMailEx(entryIdCollection)</c>.
        /// Returns true if the alert indicators should now be displayed.
        /// </summary>
        public bool OnNewMailArrived(string entryIdCollection, DateTimeOffset arrivalUtc)
        {
            if (!ManagedAlertEnabled)
            {
                return false;
            }

            int arrived = CountEntryIds(entryIdCollection);
            NewMailCount += arrived;
            LastArrivalUtc = arrivalUtc;
            AlertActive = true;
            return true;
        }

        /// <summary>
        /// Manually dismisses the active mail alert until the next incoming email arrives.
        /// </summary>
        public void ClearAlert()
        {
            AlertActive = false;
            NewMailCount = 0;
        }

        public string GetTrayTooltip()
        {
            string text = NewMailCount <= 1
                ? "OKO: New email arrived (right-click to clear)"
                : $"OKO: {NewMailCount} new emails arrived (right-click to clear)";
            return text.Length <= MaxTrayTooltipLength
                ? text
                : text.Substring(0, MaxTrayTooltipLength);
        }

        public string GetClearButtonSupertip()
        {
            if (!ManagedAlertEnabled)
            {
                return "Clear the unread mail badge from the Outlook taskbar button until the next email arrives without changing any email's Read/Unread status. Tick 'OKO Tray & Badge' to also manage the system tray envelope.";
            }
            if (AlertActive)
            {
                string countText = NewMailCount <= 1 ? "1 new email" : $"{NewMailCount} new emails";
                return $"Active alert ({countText}). Click to clear the envelope icon from both the Outlook taskbar button and the system tray until the next email arrives (never marks emails as read).";
            }
            return "Clear the unread mail envelope icon from both the Outlook taskbar button and the system tray until the next email arrives (never marks emails as read).";
        }

        public static int CountEntryIds(string entryIdCollection)
        {
            if (string.IsNullOrWhiteSpace(entryIdCollection))
            {
                return 1;
            }
            string[] parts = entryIdCollection.Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries);
            int count = 0;
            for (int i = 0; i < parts.Length; i++)
            {
                if (!string.IsNullOrWhiteSpace(parts[i])) count++;
            }
            return Math.Max(1, count);
        }
    }
}
