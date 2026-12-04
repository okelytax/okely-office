using System;

namespace OkelyOffice.Core.Outlook
{
    public enum FolderOutboxStatus
    {
        NotOutbox = 0,
        Outbox = 1,
        Unverifiable = 2
    }

    public enum InvokingWindowKind
    {
        None = 0,
        Inspector = 1,
        Explorer = 2,
        Unsupported = 3
    }

    public enum MailGuardDecision
    {
        Allow = 0,
        AllowTransientUnsavedCompose = 1,
        BlockSubmitted = 2,
        BlockPersistedOutbox = 3,
        BlockUnverifiable = 4,
        BlockInvalidComposeContext = 5,
        BlockExplorerOutboxFolder = 6
    }

    public sealed class FolderOutboxEvidence
    {
        public bool FolderReadable { get; set; }
        public bool FolderEntryIdReadable { get; set; }
        public string FolderEntryId { get; set; }
        public bool FolderNameReadable { get; set; }
        public string FolderName { get; set; }
        public bool StoreOutboxChecked { get; set; }
        public bool StoreOutboxEntryIdReadable { get; set; }
        public string StoreOutboxEntryId { get; set; }
        public bool StoreReportsNoOutboxFolder { get; set; }
        public int? DefaultItemType { get; set; }
    }

    public sealed class MailGuardEvidence
    {
        public bool MailItemPresent { get; set; }
        public bool IsMailClass { get; set; }

        public bool SubmittedReadable { get; set; }
        public bool Submitted { get; set; }

        public bool SentReadable { get; set; }
        public bool Sent { get; set; }

        public bool EntryIdReadable { get; set; }
        public string EntryId { get; set; }

        public FolderOutboxStatus ParentFolderStatus { get; set; } = FolderOutboxStatus.Unverifiable;
        public bool ParentStoreReportsNoOutboxFolder { get; set; }

        public InvokingWindowKind WindowKind { get; set; } = InvokingWindowKind.None;
        public bool WindowItemMatchesTarget { get; set; }

        public bool InspectorEditorTypeReadable { get; set; }
        public int InspectorEditorType { get; set; }
        public bool InspectorWordEditorReadable { get; set; }
        public bool InspectorHasWordEditor { get; set; }

        public FolderOutboxStatus ExplorerFolderStatus { get; set; } = FolderOutboxStatus.Unverifiable;
        public bool ExplorerStoreReportsNoOutboxFolder { get; set; }
        public bool ExplorerMatchesActiveInlineResponse { get; set; }
        public bool ExplorerInlineWordEditorReadable { get; set; }
        public bool ExplorerHasInlineWordEditor { get; set; }
    }

    public sealed class MailGuardResult
    {
        public MailGuardDecision Decision { get; }
        public bool IsAllowed => Decision == MailGuardDecision.Allow || Decision == MailGuardDecision.AllowTransientUnsavedCompose;
        public bool UsedTransientUnsavedComposeException => Decision == MailGuardDecision.AllowTransientUnsavedCompose;
        public string Reason { get; }

        public MailGuardResult(MailGuardDecision decision, string reason)
        {
            Decision = decision;
            Reason = reason ?? string.Empty;
        }
    }

    /// <summary>
    /// Fail-closed decision engine distinguishing genuine transient unsaved compose drafts
    /// from submitted, persisted Outbox, wrong-window, or unverifiable mail items.
    /// </summary>
    public static class MailOutboxGuard
    {
        public const int OlEditorWord = 4;
        public const int OlMailItemDefaultType = 0;

        public static FolderOutboxStatus ClassifyFolder(FolderOutboxEvidence ev)
        {
            if (ev == null || !ev.FolderReadable)
            {
                return FolderOutboxStatus.Unverifiable;
            }

            string folderId = ev.FolderEntryIdReadable ? (ev.FolderEntryId ?? string.Empty).Trim() : string.Empty;
            string outboxId = ev.StoreOutboxEntryIdReadable ? (ev.StoreOutboxEntryId ?? string.Empty).Trim() : string.Empty;
            string folderName = ev.FolderNameReadable ? (ev.FolderName ?? string.Empty).Trim() : string.Empty;

            // 1. Authoritative store-aware EntryID comparison (handles shared stores and localised Outbox names).
            if (folderId.Length > 0 && outboxId.Length > 0 &&
                string.Equals(folderId, outboxId, StringComparison.OrdinalIgnoreCase))
            {
                return FolderOutboxStatus.Outbox;
            }

            // 2. Defensive English name check.
            if (ev.FolderNameReadable && string.Equals(folderName, "Outbox", StringComparison.OrdinalIgnoreCase))
            {
                return FolderOutboxStatus.Outbox;
            }

            // 3. Positively verified non-Outbox only when both folder and store Outbox EntryIDs were read and did not match.
            if (ev.StoreOutboxChecked && folderId.Length > 0 && outboxId.Length > 0)
            {
                return FolderOutboxStatus.NotOutbox;
            }

            return FolderOutboxStatus.Unverifiable;
        }

        public static bool CanInspectExplorerItems(
            FolderOutboxEvidence folderEvidence,
            bool allowArchiveReadOnlyFallback,
            bool allowNonMailFolderFallback,
            out FolderOutboxStatus status,
            out string blockReason)
        {
            status = ClassifyFolder(folderEvidence);
            if (status == FolderOutboxStatus.NotOutbox)
            {
                blockReason = null;
                return true;
            }

            if (status == FolderOutboxStatus.Outbox)
            {
                blockReason = "This operation is blocked in the Outbox folder.";
                return false;
            }

            if (folderEvidence != null && folderEvidence.FolderReadable)
            {
                string folderName = folderEvidence.FolderNameReadable
                    ? (folderEvidence.FolderName ?? string.Empty).Trim()
                    : string.Empty;
                bool nameSafe = folderEvidence.FolderNameReadable &&
                    !string.Equals(folderName, "Outbox", StringComparison.OrdinalIgnoreCase);

                if (allowNonMailFolderFallback &&
                    nameSafe &&
                    folderEvidence.DefaultItemType.HasValue &&
                    folderEvidence.DefaultItemType.Value != OlMailItemDefaultType)
                {
                    blockReason = null;
                    return true;
                }

                if (allowArchiveReadOnlyFallback &&
                    nameSafe &&
                    folderEvidence.StoreReportsNoOutboxFolder &&
                    folderEvidence.FolderEntryIdReadable &&
                    !string.IsNullOrWhiteSpace(folderEvidence.FolderEntryId))
                {
                    blockReason = null;
                    return true;
                }
            }

            blockReason = "This operation is blocked because the active Outlook folder could not be verified.";
            return false;
        }

        public static MailGuardResult Evaluate(MailGuardEvidence ev)
        {
            if (ev == null || !ev.MailItemPresent || !ev.IsMailClass)
            {
                return new MailGuardResult(MailGuardDecision.BlockUnverifiable,
                    "Target item could not be verified as an email message.");
            }

            // 1. Submitted=True MUST ALWAYS remain blocked, regardless of EntryID, folder, or window.
            if (!ev.SubmittedReadable)
            {
                return new MailGuardResult(MailGuardDecision.BlockUnverifiable,
                    "Message submission state could not be verified.");
            }
            if (ev.Submitted)
            {
                return new MailGuardResult(MailGuardDecision.BlockSubmitted,
                    "Message is submitted for delivery.");
            }

            // 2. Sent state must be readable so sent/received vs unsent compose state cannot be guessed.
            if (!ev.SentReadable)
            {
                return new MailGuardResult(MailGuardDecision.BlockUnverifiable,
                    "Message sent state could not be verified.");
            }

            // 3. Window-level guards.
            if (ev.WindowKind == InvokingWindowKind.Unsupported)
            {
                return new MailGuardResult(MailGuardDecision.BlockInvalidComposeContext,
                    "Invoking Outlook window context is unsupported.");
            }

            if (ev.WindowKind == InvokingWindowKind.Inspector && !ev.WindowItemMatchesTarget)
            {
                return new MailGuardResult(MailGuardDecision.BlockInvalidComposeContext,
                    "Invoking Inspector does not match the target email.");
            }

            if (ev.WindowKind == InvokingWindowKind.Explorer)
            {
                if (ev.ExplorerFolderStatus == FolderOutboxStatus.Outbox)
                {
                    return new MailGuardResult(MailGuardDecision.BlockExplorerOutboxFolder,
                        "Active Outlook Explorer folder is an Outbox.");
                }

                if (ev.ExplorerFolderStatus == FolderOutboxStatus.Unverifiable)
                {
                    bool archiveReadOnly = ev.Sent && ev.EntryIdReadable &&
                        !string.IsNullOrWhiteSpace(ev.EntryId) && ev.ExplorerStoreReportsNoOutboxFolder;
                    if (!archiveReadOnly)
                    {
                        return new MailGuardResult(MailGuardDecision.BlockUnverifiable,
                            "Active Outlook Explorer folder could not be verified.");
                    }
                }
            }

            // 4. Parent folder status.
            if (ev.ParentFolderStatus == FolderOutboxStatus.NotOutbox)
            {
                return new MailGuardResult(MailGuardDecision.Allow, string.Empty);
            }

            if (ev.ParentFolderStatus == FolderOutboxStatus.Unverifiable)
            {
                bool archiveReadOnly = ev.Sent && ev.EntryIdReadable &&
                    !string.IsNullOrWhiteSpace(ev.EntryId) && ev.ParentStoreReportsNoOutboxFolder;
                if (archiveReadOnly)
                {
                    return new MailGuardResult(MailGuardDecision.Allow, string.Empty);
                }

                return new MailGuardResult(MailGuardDecision.BlockUnverifiable,
                    "Message parent folder or store Outbox identity could not be verified.");
            }

            // 5. ParentFolderStatus == Outbox:
            // Narrow transient unsaved-compose exception ONLY when ALL positive criteria hold without error.
            if (ev.Sent)
            {
                return new MailGuardResult(MailGuardDecision.BlockPersistedOutbox,
                    "Sent or received messages in Outbox are blocked.");
            }

            if (!ev.EntryIdReadable)
            {
                return new MailGuardResult(MailGuardDecision.BlockUnverifiable,
                    "Message EntryID could not be verified for an Outbox-parented item.");
            }

            if (!string.IsNullOrWhiteSpace(ev.EntryId))
            {
                return new MailGuardResult(MailGuardDecision.BlockPersistedOutbox,
                    "Persisted Outbox messages are blocked.");
            }

            // Empty EntryID alone is never sufficient: require a positively verified active compose context bound to THIS item.
            if (ev.WindowKind == InvokingWindowKind.Inspector)
            {
                if (!ev.WindowItemMatchesTarget ||
                    !ev.InspectorEditorTypeReadable || ev.InspectorEditorType != OlEditorWord ||
                    !ev.InspectorWordEditorReadable || !ev.InspectorHasWordEditor)
                {
                    return new MailGuardResult(MailGuardDecision.BlockInvalidComposeContext,
                        "An unsaved Outbox-parented item is allowed only in a verified compose Inspector with an active Word editor.");
                }

                return new MailGuardResult(MailGuardDecision.AllowTransientUnsavedCompose, string.Empty);
            }

            if (ev.WindowKind == InvokingWindowKind.Explorer)
            {
                if (ev.ExplorerFolderStatus != FolderOutboxStatus.NotOutbox ||
                    !ev.WindowItemMatchesTarget ||
                    !ev.ExplorerMatchesActiveInlineResponse ||
                    !ev.ExplorerInlineWordEditorReadable || !ev.ExplorerHasInlineWordEditor)
                {
                    return new MailGuardResult(MailGuardDecision.BlockInvalidComposeContext,
                        "An unsaved Outbox-parented item in Explorer is allowed only as an active inline compose response outside Outbox.");
                }

                return new MailGuardResult(MailGuardDecision.AllowTransientUnsavedCompose, string.Empty);
            }

            return new MailGuardResult(MailGuardDecision.BlockInvalidComposeContext,
                "An unsaved Outbox-parented item requires a verified invoking compose window.");
        }
    }
}
