using System;
using System.Collections.Generic;
using OkelyOffice.ComInterop;
using OkelyOffice.ComInterop.Dialogs;
using OkelyOffice.Core;

namespace OkelyOffice.Outlook
{
    internal sealed class EditableDraftContext
    {
        public dynamic MailItem { get; set; }
        public dynamic WordDocument { get; set; }
        public bool IsInlineResponse { get; set; }
    }

    /// <summary>
    /// Coordinates all Classic Outlook Ribbon actions with strict per-window context isolation
    /// (Inspector vs Explorer vs Inline Reply vs Reading Window vs Calendar).
    /// </summary>
    internal sealed class OutlookController
    {
        private readonly dynamic _app;
        private readonly SettingsStore _settingsStore;
        private readonly OkelySettings _settings;
        private readonly ProfileConfig _profile;
        private readonly List<IRibbonUI> _ribbons = new List<IRibbonUI>();
        private readonly OutlookDraftFormatter _draftFormatter;
        private readonly OutlookWordEditorCommands _editorCommands;
        private readonly OutlookExportAndApprovalCommands _exportCommands;
        private readonly OutlookCopyDetailsCommands _copyDetails;
        private readonly OutlookExplorerEventManager _explorerEvents;

        private bool _colorText = true;
        private bool _colorFill = false;

        // Session-only export folder: defaults to OS Downloads (including redirected) and resets on next Outlook session!
        private string _sessionExportFolder;

        public OutlookController(object application)
        {
            _app = application;
            _settingsStore = new SettingsStore();
            _settings = _settingsStore.Load();
            _profile = _settingsStore.LoadActiveProfile(_settings);
            _sessionExportFolder = KnownFolderHelper.GetDownloadsFolder();

            _draftFormatter = new OutlookDraftFormatter(this);
            _editorCommands = new OutlookWordEditorCommands(this);
            _exportCommands = new OutlookExportAndApprovalCommands(this);
            _copyDetails = new OutlookCopyDetailsCommands(this);
            _explorerEvents = new OutlookExplorerEventManager(this);
        }

        public dynamic App => _app;
        public ProfileConfig Profile => _profile;
        public bool ZuluUtc => _settings.OutlookZuluUtc;
        public bool ColorTextMode => _colorText;
        public bool ColorFillMode => _colorFill;
        public bool HasValidBulletPreset => _profile.HasValidBulletPreset;
        public bool HasBrandProfile => _profile.HasBrandProfile;

        public string GetProfileGroupLabel()
        {
            return string.IsNullOrWhiteSpace(_profile.Label) ? "Profile Colours" : _profile.Label;
        }

        public string GetSwatchLabel(string tag)
        {
            return Enum.TryParse(tag, true, out SwatchKind kind) ? _profile.GetSwatchLabel(kind) : tag;
        }

        public string GetSaveFolderSupertip()
        {
            return $"Current folder: {SessionExportFolder}. Applies to MSG and prompt exports for this session only; resets to Downloads when Outlook restarts.";
        }

        public void InitializeHostHooks()
        {
            _explorerEvents.Start(_app);
        }

        public void CleanupHostHooks()
        {
            _explorerEvents.Dispose();
        }

        public bool IsEditableDraftAvailable(object context)
        {
            return TryResolveEditableDraft(context, out _, out _);
        }

        public bool IsInlineDraftAvailable(object context)
        {
            return TryResolveEditableDraft(context, out EditableDraftContext ctx, out _) && ctx.IsInlineResponse;
        }

        public string SessionExportFolder
        {
            get => _sessionExportFolder;
            set => _sessionExportFolder = string.IsNullOrWhiteSpace(value) ? KnownFolderHelper.GetDownloadsFolder() : value;
        }

        public void OnRibbonLoad(IRibbonUI ribbon)
        {
            if (ribbon != null && !_ribbons.Contains(ribbon))
            {
                _ribbons.Add(ribbon);
            }
        }

        public void InvalidateAllRibbons()
        {
            for (int i = _ribbons.Count - 1; i >= 0; i--)
            {
                try { _ribbons[i].Invalidate(); }
                catch { _ribbons.RemoveAt(i); }
            }
        }

        public void SetZuluUtc(bool pressed)
        {
            _settings.OutlookZuluUtc = pressed;
            _settingsStore.Save(_settings);
            InvalidateAllRibbons();
        }

        public void SetColorTextMode(bool pressed) { _colorText = pressed; InvalidateAllRibbons(); }
        public void SetColorFillMode(bool pressed) { _colorFill = pressed; InvalidateAllRibbons(); }
        public string GetBuildIndicatorLabel() => BuildMetadata.FormatIndicatorLabel("Build");

        // ---- Strict Window/Context Resolution (NEVER crosses windows!) ----

        public static bool IsInspector(object context)
        {
            try
            {
                if (context == null) return false;
                dynamic d = context;
                return Convert.ToInt32(d.Class) == 35; // olInspector = 35
            }
            catch { return false; }
        }

        public static bool IsExplorer(object context)
        {
            try
            {
                if (context == null) return false;
                dynamic d = context;
                return Convert.ToInt32(d.Class) == 34; // olExplorer = 34
            }
            catch { return false; }
        }

        /// <summary>
        /// Resolves an editable HTML or RTF unsent draft strictly from the invoking window context.
        /// Rejects sent mail, read-only mail, plain-text drafts, and cross-window fallbacks!
        /// </summary>
        public bool TryResolveEditableDraft(object context, out EditableDraftContext draftCtx, out string reason)
        {
            draftCtx = null;
            reason = null;

            if (context == null)
            {
                reason = "No active Outlook compose window or inline reply context.";
                return false;
            }

            dynamic mail = null;
            dynamic wordDoc = null;
            bool isInline = false;

            if (IsInspector(context))
            {
                dynamic insp = context;
                try { mail = insp.CurrentItem; } catch { }
                if (mail == null || !IsMailItem((object)mail))
                {
                    reason = "This command requires an editable email draft.";
                    return false;
                }
                if (IsItemSent((object)mail))
                {
                    reason = "Formatting cannot be applied to a sent or received email.";
                    return false;
                }
                if (IsSubmittedOrInOutbox((object)mail))
                {
                    reason = "Formatting is blocked for submitted or Outbox messages.";
                    return false;
                }
                int bodyFmt = GetMailBodyFormat((object)mail);
                if (bodyFmt == 1) // olFormatPlain
                {
                    reason = "Formatting requires an HTML or Rich Text draft. Plain-text drafts are not modified.";
                    return false;
                }
                try
                {
                    if (Convert.ToInt32(insp.EditorType) == 4) // olEditorWord = 4
                    {
                        wordDoc = insp.WordEditor;
                    }
                }
                catch { }
            }
            else if (IsExplorer(context))
            {
                dynamic exp = context;
                isInline = true;
                try { mail = exp.ActiveInlineResponse; } catch { }
                if (mail == null || !IsMailItem((object)mail))
                {
                    reason = "Open an inline reply or compose window first. Selected received mail cannot be edited.";
                    return false;
                }
                if (IsItemSent((object)mail))
                {
                    reason = "Formatting cannot be applied to a sent or received email.";
                    return false;
                }
                if (IsSubmittedOrInOutbox((object)mail))
                {
                    reason = "Formatting is blocked for submitted or Outbox messages.";
                    return false;
                }
                int bodyFmt = GetMailBodyFormat((object)mail);
                if (bodyFmt == 1)
                {
                    reason = "Formatting requires an HTML or Rich Text draft. Plain-text drafts are not modified.";
                    return false;
                }
                try { wordDoc = exp.ActiveInlineResponseWordEditor; } catch { }
            }
            else
            {
                reason = "Unsupported Outlook window context.";
                return false;
            }

            if (wordDoc == null)
            {
                reason = "The Word editor is not currently active for this draft.";
                return false;
            }

            draftCtx = new EditableDraftContext
            {
                MailItem = mail,
                WordDocument = wordDoc,
                IsInlineResponse = isInline
            };
            return true;
        }

        public static bool IsMailItem(object item)
        {
            try
            {
                if (item == null) return false;
                dynamic d = item;
                return Convert.ToInt32(d.Class) == 43; // olMail = 43
            }
            catch { return false; }
        }

        public static bool IsAppointmentItem(object item)
        {
            try
            {
                if (item == null) return false;
                dynamic d = item;
                return Convert.ToInt32(d.Class) == 26; // olAppointment = 26
            }
            catch { return false; }
        }

        public static bool IsItemSent(object mailItem)
        {
            try
            {
                dynamic m = mailItem;
                return Convert.ToBoolean(m.Sent);
            }
            catch { return true; }
        }

        /// <summary>
        /// Returns true if the mail item is submitted for delivery or resides in its store's Outbox folder
        /// (blocks edits, approvals, and exports on queued/submitted messages).
        /// </summary>
        public static bool IsSubmittedOrInOutbox(object mailItem)
        {
            if (mailItem == null) return false;
            dynamic m = mailItem;
            try
            {
                if (Convert.ToBoolean(m.Submitted)) return true;
            }
            catch { }

            try
            {
                dynamic parent = m.Parent;
                if (parent != null)
                {
                    string parentId = Convert.ToString(parent.EntryID) ?? string.Empty;
                    try
                    {
                        dynamic store = parent.Store;
                        if (store != null)
                        {
                            dynamic outbox = store.GetDefaultFolder(4); // olFolderOutbox = 4
                            if (outbox != null)
                            {
                                string outboxId = Convert.ToString(outbox.EntryID) ?? string.Empty;
                                if (!string.IsNullOrEmpty(parentId) &&
                                    string.Equals(parentId, outboxId, StringComparison.OrdinalIgnoreCase))
                                {
                                    return true;
                                }
                            }
                        }
                    }
                    catch { }

                    string folderName = Convert.ToString(parent.Name) ?? string.Empty;
                    if (string.Equals(folderName, "Outbox", StringComparison.OrdinalIgnoreCase))
                    {
                        return true;
                    }
                }
            }
            catch { }

            return false;
        }

        public static int GetMailBodyFormat(object mailItem)
        {
            try
            {
                dynamic m = mailItem;
                return Convert.ToInt32(m.BodyFormat); // 1=Plain, 2=HTML, 3=RTF
            }
            catch { return 0; }
        }

        public string GetExplorerCopyLabel(object context, string mailLabel, string calendarLabel)
        {
            try
            {
                if (IsExplorer(context))
                {
                    dynamic exp = context;
                    int defaultType = Convert.ToInt32(exp.CurrentFolder.DefaultItemType);
                    if (defaultType == 1) // olAppointmentItem = 1
                    {
                        return calendarLabel;
                    }
                }
            }
            catch { }
            return mailLabel;
        }

        // ---- Command Routing ----

        public void ExecuteDraftAction(string tag, object context) => _draftFormatter.Execute(tag, context);
        public void ExecuteEditorAction(string tag, object context) => _editorCommands.ExecuteEditorAction(tag, context);
        public void ExecuteMarginAction(string tag, object context) => _editorCommands.ExecuteMarginAction(tag, context);
        public void ExecuteBulletAction(string tag, object context) => _editorCommands.ExecuteBulletAction(tag, context);
        public void ExecuteAlignmentAction(string tag, object context) => _editorCommands.ExecuteAlignmentAction(tag, context);
        public void ApplySwatch(string tag, object context) => _editorCommands.ApplySwatch(tag, context);
        public void ExecuteExportOrApprovalAction(string tag, object context) => _exportCommands.Execute(tag, context);
        public void ExecuteCopyDetailAction(string tag, object context) => _copyDetails.Execute(tag, context);

        public void ExecuteTimeOrAboutAction(string tag)
        {
            switch (tag)
            {
                case "Date":
                    CopyText(TimeService.FormatPerthDate(TimeService.NowUtc));
                    break;
                case "Time":
                    CopyText(TimeService.FormatClockTimestamp(TimeService.NowUtc, ZuluUtc));
                    break;
                case "UtcFixed":
                    CopyText(TimeService.FormatUtcTimestamp(TimeService.NowUtc));
                    break;
                case "BuildInfo":
                    UiPrompts.ShowInfo("Okely Office - Build Info",
                        BuildMetadata.FormatBuildInfoText("Classic Microsoft Outlook (Desktop Windows)", "Microsoft 365, Office 2024, Office 2021, Office 2019 (Classic Outlook)"));
                    break;
            }
        }

        private static void CopyText(string text)
        {
            if (!ClipboardHelper.TrySetUnicodeText(text, out string err))
            {
                UiPrompts.ShowError("Okely Office - Clipboard", err);
            }
        }

        public string FormatWordEditorDocumentForTest(object wordDoc)
        {
            return _draftFormatter.FormatWordDocumentDirect(wordDoc);
        }

        public string InvokeCommandForAutomation(string commandId, string arg, object contextObj)
        {
            try
            {
                object ctx = contextObj ?? (object)_app.ActiveInspector() ?? (object)_app.ActiveExplorer();
                switch (commandId)
                {
                    case "Draft": ExecuteDraftAction(arg, ctx); return "OK";
                    case "Editor": ExecuteEditorAction(arg, ctx); return "OK";
                    case "Margin": ExecuteMarginAction(arg, ctx); return "OK";
                    case "Bullet": ExecuteBulletAction(arg, ctx); return "OK";
                    case "Align": ExecuteAlignmentAction(arg, ctx); return "OK";
                    case "SetColorModes":
                        var p = arg.Split(',');
                        _colorText = bool.Parse(p[0]);
                        _colorFill = bool.Parse(p[1]);
                        return "OK";
                    case "Swatch": ApplySwatch(arg, ctx); return "OK";
                    case "Export": ExecuteExportOrApprovalAction(arg, ctx); return "OK";
                    case "CopyDetail": ExecuteCopyDetailAction(arg, ctx); return "OK";
                    case "SetZulu": SetZuluUtc(bool.Parse(arg)); return "OK";
                    case "SetSessionFolder": SessionExportFolder = arg; return "OK";
                    case "Time": ExecuteTimeOrAboutAction(arg); return "OK";
                    default: return "UNKNOWN:" + commandId;
                }
            }
            catch (Exception ex)
            {
                return "ERROR:" + ex.Message;
            }
        }
    }
}
