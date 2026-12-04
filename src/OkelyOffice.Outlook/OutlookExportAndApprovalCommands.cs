using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;
using OkelyOffice.ComInterop;
using OkelyOffice.ComInterop.Dialogs;
using OkelyOffice.Core;
using OkelyOffice.Core.Outlook;

namespace OkelyOffice.Outlook
{
    /// <summary>
    /// Implements Prompts &amp; Approval (Approval, Respond, Review draft, Change draft)
    /// and Save Email (Save Email, Subject, Save Folder) using detached .oft/.msg snapshots,
    /// editable external Prompt_*.txt templates, untrusted-source boundaries, attachment parity checks,
    /// idempotent Approval markers, and zero live-item mutations or auto-sending.
    /// </summary>
    internal sealed class OutlookExportAndApprovalCommands
    {
        private const int OlTemplate = 2;
        private const int OlMsgUnicode = 9;
        private const int OlFolderDrafts = 16;
        private const int OlTo = 1;
        private const int OlCC = 2;
        private const int OlBCC = 3;
        private const int OlFormatPlain = 1;
        private const int OlFormatHtml = 2;
        private const int OlFormatRichText = 3;
        private const int OlUserPropertyYesNo = 6;

        private readonly OutlookController _ctrl;

        public OutlookExportAndApprovalCommands(OutlookController ctrl)
        {
            _ctrl = ctrl;
        }

        public void Execute(string tag, object context)
        {
            switch (tag)
            {
                case "Approval":
                    RunApprovalDraft(context);
                    break;
                case "Respond":
                    RunPromptExport(PromptExportKind.Respond, context);
                    break;
                case "ReviewDraft":
                    RunPromptExport(PromptExportKind.ReviewDraft, context);
                    break;
                case "ChangeDraft":
                    RunPromptExport(PromptExportKind.ChangeDraft, context);
                    break;
                case "SaveEmail":
                    RunSaveEmail(context, promptSubject: false);
                    break;
                case "SaveEmailSubject":
                    RunSaveEmail(context, promptSubject: true);
                    break;
                case "SaveFolder":
                    RunChooseSaveFolder();
                    break;
            }
        }

        // ---- Save Folder (session-only, defaults to OS redirected Downloads) ----

        private void RunChooseSaveFolder()
        {
            string defaultDownloads = KnownFolderHelper.GetDownloadsFolder();
            SaveFolderChoice choice = UiPrompts.PromptSaveFolder(_ctrl.SessionExportFolder, defaultDownloads);
            if (choice == null || choice.Cancelled) return;
            _ctrl.SessionExportFolder = choice.ResetToDownloads ? defaultDownloads : choice.SelectedFolder;
            _ctrl.InvalidateAllRibbons();
        }

        // ---- Approval (supports BOTH unsent draft via .oft snapshot AND sent/received mail via Forward) ----

        private void RunApprovalDraft(object context)
        {
            if (!TryResolveSingleMail(context, preferInlineDraft: true, out dynamic source, out dynamic sourceWordEditor, out string err))
            {
                UiPrompts.ShowWarning("Okely Office - Approval", err);
                return;
            }

            dynamic target = null;
            dynamic targetInspector = null;
            dynamic targetDoc = null;
            bool completed = false;
            try
            {
                MailGuardResult guard = OutlookController.EvaluateMailGuard((object)source, context);
                if (!guard.IsAllowed)
                {
                    UiPrompts.ShowWarning("Okely Office - Approval", OutlookController.FormatGuardBlockReason("Approval drafts", guard));
                    return;
                }

                if (!OutlookController.TryReadItemSent((object)source, out bool isSentMail))
                {
                    UiPrompts.ShowWarning("Okely Office - Approval", "Approval drafts cannot be prepared because message sent state could not be verified.");
                    return;
                }
                string currentText = string.Empty;
                if (!isSentMail)
                {
                    currentText = ReadLiveText(source, sourceWordEditor);
                    if (IsAlreadyPreparedApproval(source, currentText))
                    {
                        UiPrompts.ShowInfo("Okely Office - Approval", "This draft has already been prepared for approval.");
                        return;
                    }
                }

                string proposedTo = GetRecipientDisplayList(source, OlTo);
                string proposedCc = GetRecipientDisplayList(source, OlCC);
                if (isSentMail)
                {
                    // For a sent/received email, propose replying to its sender with original To+Cc in Cc
                    var ccParts = new List<string>();
                    if (!string.IsNullOrWhiteSpace(proposedTo)) ccParts.Add(proposedTo);
                    if (!string.IsNullOrWhiteSpace(proposedCc)) ccParts.Add(proposedCc);
                    proposedCc = string.Join("; ", ccParts);
                    proposedTo = FormatDisplayAddress(
                        SafeGetString(() => Convert.ToString(source.SenderName)),
                        OutlookCopyDetailsCommands.ResolveSenderSmtpAddress(source));
                }

                int expectedAttachments = SafeGetInt(() => Convert.ToInt32(source.Attachments.Count));

                // Re-verify guard immediately before creating the detached copy or forwarding.
                MailGuardResult preCopyGuard = OutlookController.EvaluateMailGuard((object)source, context);
                if (!preCopyGuard.IsAllowed ||
                    !OutlookController.TryReadItemSent((object)source, out bool currentSent) ||
                    currentSent != isSentMail)
                {
                    UiPrompts.ShowWarning("Okely Office - Approval", OutlookController.FormatGuardBlockReason("Approval drafts", preCopyGuard));
                    return;
                }

                // Create detached copy (Forward for sent mail; OFT snapshot for unsent draft so original draft is never modified)
                target = isSentMail
                    ? source.Forward()
                    : CreateDetachedDraftCopyViaOft(source);

                // Clear all live recipients before displaying Inspector
                ClearAllRecipients(target);

                // Always populate the non-send Bcc safety placeholder so Approval drafts cannot be accidentally dispatched
                {
                    string guardAddr = !string.IsNullOrWhiteSpace(_ctrl.Profile.ApprovalBccPlaceholder)
                        ? _ctrl.Profile.ApprovalBccPlaceholder.Trim()
                        : PromptTemplates.DefaultBccGuardValue;
                    dynamic placeholder = target.Recipients.Add(guardAddr);
                    placeholder.Type = OlBCC;
                    ComHelper.SafeRelease((object)placeholder);
                }

                target.Subject = PromptTemplates.FormatApprovalSubject(SafeGetString(() => Convert.ToString(source.Subject)));

                // Capture snapshot body BEFORE Display(false) so Outlook cannot inject a duplicate default signature
                int bodyFormat = OutlookController.GetMailBodyFormat((object)target);
                string snapHtmlOrText = null;
                byte[] snapRtf = null;
                if (!isSentMail)
                {
                    if (bodyFormat == OlFormatHtml) snapHtmlOrText = SafeGetString(() => Convert.ToString(target.HTMLBody));
                    else if (bodyFormat == OlFormatRichText) { try { snapRtf = target.RTFBody as byte[]; } catch { } }
                    else snapHtmlOrText = SafeGetString(() => Convert.ToString(target.Body));
                }

                target.Display(false);

                if (!isSentMail)
                {
                    if (bodyFormat == OlFormatHtml && snapHtmlOrText != null) target.HTMLBody = snapHtmlOrText;
                    else if (snapRtf != null) target.RTFBody = snapRtf;
                    else if (snapHtmlOrText != null) target.Body = snapHtmlOrText;
                }

                targetInspector = target.GetInspector;
                try { targetDoc = targetInspector.WordEditor; } catch { }

                if (!isSentMail)
                {
                    int actualAttachments = SafeGetInt(() => Convert.ToInt32(target.Attachments.Count));
                    if (actualAttachments != expectedAttachments)
                    {
                        throw new InvalidOperationException("The detached draft copy did not preserve all attachments. Save the source draft and retry.");
                    }
                    if (targetDoc != null)
                    {
                        string copiedText = SafeGetString(() => Convert.ToString(targetDoc.Content.Text));
                        if (!string.Equals(NormaliseLineEndings(currentText), NormaliseLineEndings(copiedText), StringComparison.Ordinal))
                        {
                            throw new InvalidOperationException("The detached draft copy did not match the latest editor text. Save the source draft and retry.");
                        }
                    }
                }

                string greeting = _ctrl.Profile.ApprovalGreeting;
                string headingText = PromptTemplates.BuildApprovalHeadingText(greeting, proposedTo, proposedCc, isSentMail);

                if (targetDoc != null)
                {
                    dynamic ins = targetDoc.Range(0, 0);
                    ins.InsertBefore(headingText);

                    if (bodyFormat != OlFormatPlain)
                    {
                        int introLen = PromptTemplates.GetApprovalIntroLength(greeting);
                        int headingEnd = Math.Max(introLen, headingText.Length - (isSentMail ? 4 : 2));
                        dynamic headingRange = targetDoc.Range(introLen, headingEnd);
                        Color accent = ColorPalette.TryParseHex(_ctrl.Profile.ApprovalColourHex, out Color ac)
                            ? ac
                            : _ctrl.Profile.Palette.GetColor(SwatchKind.Primary);
                        headingRange.Font.Color = ColorPalette.ToOleColor(accent);
                        headingRange.Font.Bold = -1; // msoTrue / wdToggle bold
                        headingRange.ParagraphFormat.SpaceBefore = 0f;
                        headingRange.ParagraphFormat.SpaceAfter = 0f;
                        ComHelper.SafeRelease((object)headingRange);
                    }

                    dynamic caret = targetDoc.Range(headingText.Length, headingText.Length);
                    caret.Select();
                    ComHelper.SafeRelease((object)caret);
                    ComHelper.SafeRelease((object)ins);
                }
                else if (bodyFormat == OlFormatHtml)
                {
                    string headerHtml = PromptTemplates.BuildApprovalHeaderHtml(proposedTo, proposedCc, string.Empty, SafeGetString(() => Convert.ToString(source.Subject)));
                    target.HTMLBody = InjectHtmlIntoBody(SafeGetString(() => Convert.ToString(target.HTMLBody)), headerHtml, string.Empty);
                }
                else
                {
                    target.Body = headingText + SafeGetString(() => Convert.ToString(target.Body));
                }

                // Stamp idempotency UserProperty and save the separate unsent approval draft (NEVER send!)
                try
                {
                    dynamic props = target.UserProperties;
                    dynamic marker = props.Add(PromptTemplates.ApprovalMarkerProperty, OlUserPropertyYesNo, false, Type.Missing);
                    marker.Value = true;
                    ComHelper.SafeRelease((object)marker);
                    ComHelper.SafeRelease((object)props);
                }
                catch { }

                target.Save();
                completed = true;
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("Okely Office - Approval", "Could not prepare approval draft: " + ex.Message);
            }
            finally
            {
                ComHelper.SafeRelease((object)targetDoc);
                if (target != null && !completed)
                {
                    try { target.Close(1); } catch { } // olDiscard = 1
                }
                ComHelper.SafeRelease((object)targetInspector);
                ComHelper.SafeRelease((object)target);
            }
        }

        private dynamic CreateDetachedDraftCopyViaOft(dynamic source)
        {
            string tempDir = Path.Combine(SettingsStore.GetDefaultDataDirectory(), "Temp", "Approval_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);
            string oftPath = Path.Combine(tempDir, "draft.oft");
            dynamic session = null;
            dynamic draftsFolder = null;
            try
            {
                source.SaveAs(oftPath, OlTemplate);
                session = _ctrl.App.Session;
                draftsFolder = session.GetDefaultFolder(OlFolderDrafts);
                return _ctrl.App.CreateItemFromTemplate(oftPath, draftsFolder);
            }
            finally
            {
                ComHelper.SafeRelease((object)draftsFolder);
                ComHelper.SafeRelease((object)session);
                try { if (File.Exists(oftPath)) File.Delete(oftPath); } catch { }
                try { if (Directory.Exists(tempDir)) Directory.Delete(tempDir, true); } catch { }
            }
        }

        private bool IsAlreadyPreparedApproval(dynamic mail, string currentText)
        {
            try
            {
                dynamic props = mail.UserProperties;
                dynamic marker = props.Find(PromptTemplates.ApprovalMarkerProperty, true);
                if (marker != null && Convert.ToBoolean(marker.Value))
                {
                    ComHelper.SafeRelease((object)marker);
                    ComHelper.SafeRelease((object)props);
                    return true;
                }
                ComHelper.SafeRelease((object)marker);
                ComHelper.SafeRelease((object)props);
            }
            catch { }

            return PromptTemplates.IsAlreadyPreparedApprovalText(currentText, _ctrl.Profile.ApprovalGreeting);
        }

        // ---- Prompt Exports (Respond, Review draft, Change draft -> detached Unicode .msg with editable Prompt_*.txt + source boundary) ----

        private void RunPromptExport(PromptExportKind kind, object context)
        {
            bool requiresDraft = kind == PromptExportKind.ReviewDraft || kind == PromptExportKind.ChangeDraft;
            if (!TryResolveSingleMail(context, preferInlineDraft: requiresDraft, out dynamic srcMail, out dynamic srcWordDoc, out string err))
            {
                UiPrompts.ShowWarning("Okely Office - Prompt Export", err);
                return;
            }

            MailGuardResult guard = OutlookController.EvaluateMailGuard((object)srcMail, context);
            if (!guard.IsAllowed)
            {
                UiPrompts.ShowWarning("Okely Office - Prompt Export", OutlookController.FormatGuardBlockReason("Prompt export", guard));
                return;
            }

            if (!OutlookController.TryReadItemSent((object)srcMail, out bool isSent))
            {
                UiPrompts.ShowWarning("Okely Office - Prompt Export", "Prompt export is blocked because message sent state could not be verified.");
                return;
            }
            if (requiresDraft && isSent)
            {
                UiPrompts.ShowWarning("Okely Office - Prompt Export", $"{PromptTemplates.GetPrefixTag(kind)} requires an unsent draft.");
                return;
            }

            string folder = EnsureExportFolder();
            if (folder == null) return;

            string promptText = LoadExternalOrDefaultPrompt(kind);
            DateTimeOffset stamp = ResolveMailExportTimestamp(srcMail, out bool isUnsentExport);
            string subject = SafeGetString(() => Convert.ToString(srcMail.Subject));
            string fileName = ExportNamingService.BuildPromptExportFileName(
                stamp,
                isUnsentExport,
                subject,
                kind,
                _ctrl.ZuluUtc);
            string destPath = ExportNamingService.ResolveUniquePath(folder, fileName);

            try
            {
                int attachCount = ExportPromptViaDetachedMsg(srcMail, srcWordDoc, context, requiresDraft, promptText, stamp, isUnsentExport, destPath);
                if (!File.Exists(destPath) || new FileInfo(destPath).Length == 0)
                {
                    throw new IOException("Exported MSG file is missing or empty.");
                }
                UiPrompts.ShowExportResult("Okely Office - Prompt Export",
                    $"Exported Unicode .msg with task prompt and source boundary ({attachCount} attachment(s) retained; original email untouched):\n{destPath}", folder, destPath);
            }
            catch (Exception ex)
            {
                try { if (File.Exists(destPath)) File.Delete(destPath); } catch { }
                UiPrompts.ShowError("Okely Office - Prompt Export", "Export failed: " + ex.Message);
            }
        }

        private int ExportPromptViaDetachedMsg(
            dynamic srcMail,
            dynamic srcWordDoc,
            object invokingContext,
            bool requiresDraft,
            string promptText,
            DateTimeOffset timestamp,
            bool isUnsent,
            string outputPath)
        {
            string tempDir = Path.Combine(SettingsStore.GetDefaultDataDirectory(), "Temp", "Prompt_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);
            string snapshotPath = Path.Combine(tempDir, "source.msg");

            dynamic copy = null;
            dynamic copyInspector = null;
            dynamic copyDoc = null;
            try
            {
                int expectedAttachments = SafeGetInt(() => Convert.ToInt32(srcMail.Attachments.Count));

                // Re-verify guard immediately before serialising the source email.
                MailGuardResult preExportGuard = OutlookController.EvaluateMailGuard((object)srcMail, invokingContext);
                if (!preExportGuard.IsAllowed)
                {
                    throw new InvalidOperationException(OutlookController.FormatGuardBlockReason("Prompt export", preExportGuard));
                }
                if (requiresDraft && OutlookController.IsItemSent((object)srcMail))
                {
                    throw new InvalidOperationException("Source draft is no longer unsent; export stopped.");
                }

                // SaveAs serializes the mailbox item to a local detached MSG without modifying or saving the mailbox item
                srcMail.SaveAs(snapshotPath, OlMsgUnicode);
                copy = _ctrl.App.Session.OpenSharedItem(snapshotPath);
                if (copy == null || !OutlookController.IsMailItem((object)copy))
                {
                    throw new InvalidOperationException("Could not open detached MSG snapshot.");
                }
                int snapshotAttachments = SafeGetInt(() => Convert.ToInt32(copy.Attachments.Count));
                if (snapshotAttachments != expectedAttachments)
                {
                    throw new InvalidOperationException("Attachment inventory did not match the source email.");
                }

                string boundaryId = PromptTemplates.CreateSourceBoundaryId();
                string metadata = BuildPromptMetadata(srcMail, timestamp, isUnsent);
                string headerText = PromptTemplates.BuildPromptBoundaryHeaderText(promptText, metadata, boundaryId);
                string footerText = PromptTemplates.BuildPromptBoundaryFooterText(boundaryId);

                int bodyFmt = OutlookController.GetMailBodyFormat((object)copy);
                if (srcWordDoc != null || bodyFmt == OlFormatRichText)
                {
                    copy.Display(false);
                    copyInspector = copy.GetInspector;
                    copyDoc = copyInspector.WordEditor;
                    if (copyDoc == null)
                    {
                        throw new InvalidOperationException("Word editor unavailable for detached export copy.");
                    }
                    if (srcWordDoc != null)
                    {
                        string liveTxt = NormaliseLineEndings(SafeGetString(() => Convert.ToString(srcWordDoc.Content.Text)));
                        string copyTxt = NormaliseLineEndings(SafeGetString(() => Convert.ToString(copyDoc.Content.Text)));
                        if (!string.Equals(liveTxt, copyTxt, StringComparison.Ordinal))
                        {
                            throw new InvalidOperationException("Snapshot did not match current unsaved draft text. Save or pop out the draft and retry.");
                        }
                    }

                    dynamic startRange = copyDoc.Range(0, 0);
                    startRange.InsertBefore(headerText);
                    int endPos = Math.Max(0, Convert.ToInt32(copyDoc.Content.End) - 1);
                    dynamic endRange = copyDoc.Range(endPos, endPos);
                    endRange.InsertAfter(footerText);
                    ComHelper.SafeRelease((object)startRange);
                    ComHelper.SafeRelease((object)endRange);
                }
                else if (bodyFmt == OlFormatHtml)
                {
                    string beforeHtml = PromptTemplates.BuildPromptBoundaryHeaderHtml(promptText, metadata, boundaryId);
                    string afterHtml = PromptTemplates.BuildPromptBoundaryFooterHtml(boundaryId);
                    copy.HTMLBody = InjectHtmlIntoBody(SafeGetString(() => Convert.ToString(copy.HTMLBody)), beforeHtml, afterHtml);
                }
                else
                {
                    copy.Body = headerText + SafeGetString(() => Convert.ToString(copy.Body)) + footerText;
                }

                int finalAttachments = SafeGetInt(() => Convert.ToInt32(copy.Attachments.Count));
                if (finalAttachments != expectedAttachments)
                {
                    throw new InvalidOperationException("Attachment inventory changed during prompt insertion; export stopped.");
                }

                copy.SaveAs(outputPath, OlMsgUnicode);
                return finalAttachments;
            }
            finally
            {
                ComHelper.SafeRelease((object)copyDoc);
                if (copy != null)
                {
                    try { copy.Close(1); } catch { } // olDiscard = 1
                }
                ComHelper.SafeRelease((object)copyInspector);
                ComHelper.SafeRelease((object)copy);
                try { if (File.Exists(snapshotPath)) File.Delete(snapshotPath); } catch { }
                try { if (Directory.Exists(tempDir)) Directory.Delete(tempDir, true); } catch { }
            }
        }

        private string LoadExternalOrDefaultPrompt(PromptExportKind kind)
        {
            string loc = typeof(OutlookExportAndApprovalCommands).Assembly.Location;
            string dllDir = string.IsNullOrEmpty(loc) ? string.Empty : (Path.GetDirectoryName(loc) ?? string.Empty);
            string promptsSubDir = string.IsNullOrEmpty(dllDir) ? string.Empty : Path.Combine(dllDir, "Prompts");
            string userPromptsDir = Path.Combine(SettingsStore.GetDefaultDataDirectory(), "Prompts");
            return PromptTemplates.LoadPromptText(kind, userPromptsDir, dllDir, promptsSubDir);
        }

        private string BuildPromptMetadata(dynamic mail, DateTimeOffset timestamp, bool isUnsent)
        {
            string timeLabel = isUnsent
                ? "Draft export time: "
                : OutlookCopyDetailsCommands.IsSentCopyForTiming((object)mail)
                    ? "Sent event time: "
                    : "Received event time: ";
            string stampText = TimeService.FormatClockTimestamp(timestamp, _ctrl.ZuluUtc);
            return
                "Status: " + (isUnsent ? "Unsent draft" : "Sent/Received email") + "\r\n" +
                "From: " + SafeGetString(() => Convert.ToString(mail.SenderName)) + "\r\n" +
                timeLabel + stampText + "\r\n" +
                "To: " + SafeGetString(() => Convert.ToString(mail.To)) + "\r\n" +
                "Cc: " + SafeGetString(() => Convert.ToString(mail.CC)) + "\r\n" +
                "Subject: " + SafeGetString(() => Convert.ToString(mail.Subject));
        }

        // ---- Save Email & Save Email (Subject) ----

        private void RunSaveEmail(object context, bool promptSubject)
        {
            List<dynamic> items = ResolveMailsForSave(context, out string err);
            if (items.Count == 0)
            {
                UiPrompts.ShowWarning("Okely Office - Save Email", err ?? "Select one or more emails to save.");
                return;
            }

            string folder = EnsureExportFolder();
            if (folder == null) return;

            var completed = new List<string>();
            var skipped = new List<string>();

            foreach (dynamic mail in items)
            {
                string origSubject = SafeGetString(() => Convert.ToString(mail.Subject));
                string exportSubject = origSubject;

                MailGuardResult initialGuard = OutlookController.EvaluateMailGuard((object)mail, context);
                if (!initialGuard.IsAllowed)
                {
                    skipped.Add($"{origSubject}: {OutlookController.FormatGuardBlockReason("Save Email", initialGuard)}");
                    continue;
                }

                if (promptSubject)
                {
                    string custom = UiPrompts.PromptTextInput(
                        "Okely Office - Export Filename Subject",
                        "Enter a readable subject for the exported filename (original email subject will NOT be changed):",
                        origSubject);
                    if (custom == null)
                    {
                        skipped.Add($"{origSubject}: Cancelled by user.");
                        continue;
                    }
                    exportSubject = custom;
                }

                try
                {
                    MailGuardResult postPromptGuard = OutlookController.EvaluateMailGuard((object)mail, context);
                    if (!postPromptGuard.IsAllowed)
                    {
                        skipped.Add($"{origSubject}: {OutlookController.FormatGuardBlockReason("Save Email", postPromptGuard)}");
                        continue;
                    }

                    if (!OutlookController.TryReadItemSent((object)mail, out bool isSent))
                    {
                        skipped.Add($"{origSubject}: Blocked because message sent state could not be verified.");
                        continue;
                    }

                    object effectiveContext = context;
                    dynamic exportItem = mail;
                    string expectedDraftText = null;
                    int expectedDraftAttachments = -1;
                    if (!isSent)
                    {
                        dynamic editor = null;
                        if (OutlookController.IsExplorer(context))
                        {
                            if (!OutlookController.TryValidateExplorerFolderBeforeItemAccess(
                                context,
                                allowArchiveReadOnlyFallback: false,
                                allowNonMailFolderFallback: false,
                                out _,
                                out string folderErr))
                            {
                                throw new InvalidOperationException(folderErr);
                            }

                            dynamic inline = ((dynamic)context).ActiveInlineResponse;
                            if (inline != null && OutlookController.SameComIdentity((object)inline, (object)mail))
                            {
                                editor = ((dynamic)context).ActiveInlineResponseWordEditor;
                                if (editor == null) throw new InvalidOperationException("The inline editor is unavailable. Pop out the draft and retry.");
                                expectedDraftText = Convert.ToString(editor.Content.Text);
                                mail.Display(false);
                                dynamic inspector = mail.GetInspector;
                                if (inspector == null || !OutlookController.SameComIdentity((object)inspector.CurrentItem, (object)mail))
                                    throw new InvalidOperationException("The popped-out draft identity could not be verified.");
                                editor = inspector.WordEditor;
                                if (editor == null || NormaliseLineEndings(Convert.ToString(editor.Content.Text)) != NormaliseLineEndings(expectedDraftText))
                                    throw new InvalidOperationException("The popped-out draft does not match the latest inline text. No MSG was exported.");
                                effectiveContext = (object)inspector;
                            }
                        }
                        if (editor == null)
                        {
                            dynamic inspector = OutlookController.IsInspector(effectiveContext)
                                ? (dynamic)effectiveContext
                                : mail.GetInspector;
                            if (inspector == null || !OutlookController.SameComIdentity((object)inspector.CurrentItem, (object)mail))
                                throw new InvalidOperationException("The draft Inspector identity could not be verified.");
                            editor = inspector.WordEditor;
                        }
                        if (editor == null) throw new InvalidOperationException("The draft editor is unavailable. Open the draft and retry.");
                        expectedDraftText = Convert.ToString(editor.Content.Text);
                        expectedDraftAttachments = Convert.ToInt32(mail.Attachments.Count);
                        MailGuardResult preSaveGuard = OutlookController.EvaluateMailGuard((object)mail, effectiveContext);
                        if (!preSaveGuard.IsAllowed)
                            throw new InvalidOperationException(OutlookController.FormatGuardBlockReason("Save Email", preSaveGuard));
                        exportItem.Save();
                        if (NormaliseLineEndings(Convert.ToString(exportItem.Body)) != NormaliseLineEndings(expectedDraftText))
                            throw new InvalidOperationException("Saved draft text does not match the editor. No MSG was exported.");
                    }

                    DateTimeOffset stamp = ResolveMailExportTimestamp(exportItem, out bool isUnsentExport);
                    string fileName = ExportNamingService.BuildEmailExportFileName(
                        stamp,
                        exportSubject,
                        _ctrl.ZuluUtc,
                        isUnsentDraftExport: isUnsentExport);
                    string destPath = ExportNamingService.ResolveUniquePath(folder, fileName);

                    MailGuardResult preSaveAsGuard = OutlookController.EvaluateMailGuard((object)exportItem, effectiveContext);
                    if (!preSaveAsGuard.IsAllowed)
                    {
                        throw new InvalidOperationException(OutlookController.FormatGuardBlockReason("Save Email", preSaveAsGuard));
                    }

                    exportItem.SaveAs(destPath, OlMsgUnicode);
                    if (!File.Exists(destPath) || new FileInfo(destPath).Length == 0)
                    {
                        throw new IOException("Exported MSG file is empty.");
                    }
                    if (expectedDraftText != null)
                    {
                        try { VerifySavedDraftExport(destPath, expectedDraftText, expectedDraftAttachments); }
                        catch { try { File.Delete(destPath); } catch { } throw; }
                    }
                    completed.Add(destPath);
                }
                catch (Exception ex)
                {
                    skipped.Add($"{origSubject}: {ex.Message}");
                }
            }

            var sb = new StringBuilder();
            if (completed.Count > 0)
            {
                sb.AppendLine($"Saved {completed.Count} email(s):");
                foreach (string p in completed) sb.AppendLine("  " + p);
            }
            if (skipped.Count > 0)
            {
                sb.AppendLine($"Skipped {skipped.Count} item(s):");
                foreach (string s in skipped) sb.AppendLine("  " + s);
            }
            if (sb.Length > 0)
            {
                if (completed.Count > 0)
                    UiPrompts.ShowExportResult("Okely Office - Save Email", sb.ToString().TrimEnd(), folder, completed.Count == 1 ? completed[0] : null);
                else UiPrompts.ShowInfo("Okely Office - Save Email", sb.ToString().TrimEnd());
            }
        }

        // ---- Helpers ----

        private void VerifySavedDraftExport(string file, string expectedText, int expectedAttachments)
        {
            dynamic detached = null;
            try
            {
                detached = _ctrl.App.Session.OpenSharedItem(file);
                if (detached == null || !OutlookController.IsMailItem((object)detached) ||
                    NormaliseLineEndings(Convert.ToString(detached.Body)) != NormaliseLineEndings(expectedText) ||
                    Convert.ToInt32(detached.Attachments.Count) != expectedAttachments)
                    throw new InvalidOperationException("The exported MSG did not preserve the latest draft text and attachment count.");
            }
            finally
            {
                if (detached != null) { try { detached.Close(1); } catch { } ComHelper.SafeRelease((object)detached); }
            }
        }

        private string EnsureExportFolder()
        {
            string folder = _ctrl.SessionExportFolder;
            try
            {
                if (string.IsNullOrWhiteSpace(folder) || !Path.IsPathRooted(folder) || !Directory.Exists(folder))
                {
                    UiPrompts.ShowError("Okely Office - Export Folder",
                        $"The selected export folder '{folder ?? "(empty)"}' is unavailable. Choose an existing folder via Save Folder before exporting.");
                    return null;
                }
                return folder;
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("Okely Office - Export Folder", $"Cannot access export folder '{folder}': {ex.Message}");
                return null;
            }
        }

        private DateTimeOffset ResolveMailExportTimestamp(dynamic mail, out bool isUnsentDraftExport)
        {
            bool isSent = OutlookController.IsItemSent((object)mail);
            if (!isSent)
            {
                isUnsentDraftExport = true;
                return TimeService.NowUtc;
            }

            isUnsentDraftExport = false;
            bool sentCopy = OutlookCopyDetailsCommands.IsSentCopyForTiming((object)mail);
            DateTimeOffset? mapiUtc = OutlookCopyDetailsCommands.TryReadMailEventUtc((object)mail, sentCopy);
            if (mapiUtc.HasValue)
            {
                return mapiUtc.Value;
            }
            isUnsentDraftExport = true;
            return TimeService.NowUtc;
        }

        private static bool TryResolveSingleMail(object context, bool preferInlineDraft, out dynamic mail, out dynamic wordEditor, out string err)
        {
            mail = null;
            wordEditor = null;
            err = null;

            if (OutlookController.IsInspector(context))
            {
                dynamic insp = context;
                try
                {
                    dynamic item = insp.CurrentItem;
                    if (OutlookController.IsMailItem((object)item))
                    {
                        mail = item;
                        if (OutlookController.TryReadItemSent((object)item, out bool isSent) && !isSent)
                        {
                            try { wordEditor = insp.WordEditor; } catch { }
                        }
                        return true;
                    }
                }
                catch { }
                err = "Active window does not contain an email item.";
                return false;
            }

            if (OutlookController.IsExplorer(context))
            {
                // Inspect Explorer folder identity BEFORE touching ActiveInlineResponse or Selection.
                if (!OutlookController.TryValidateExplorerFolderBeforeItemAccess(
                    context,
                    allowArchiveReadOnlyFallback: true,
                    allowNonMailFolderFallback: false,
                    out FolderOutboxStatus folderStatus,
                    out string folderErr))
                {
                    err = folderStatus == FolderOutboxStatus.Outbox
                        ? "This operation is blocked for submitted or Outbox messages."
                        : folderErr;
                    return false;
                }

                dynamic exp = context;
                if (preferInlineDraft)
                {
                    try
                    {
                        dynamic inline = exp.ActiveInlineResponse;
                        if (inline != null && OutlookController.IsMailItem((object)inline))
                        {
                            mail = inline;
                            try { wordEditor = exp.ActiveInlineResponseWordEditor; } catch { }
                            return true;
                        }
                    }
                    catch { }
                }

                try
                {
                    dynamic sel = exp.Selection;
                    int count = Convert.ToInt32(sel.Count);
                    if (count != 1)
                    {
                        err = $"Select exactly one email item ({count} selected).";
                        return false;
                    }
                    dynamic single = sel[1];
                    if (OutlookController.IsMailItem((object)single))
                    {
                        mail = single;
                        return true;
                    }
                    err = "The selected item is not an email.";
                    return false;
                }
                catch
                {
                    err = "Could not inspect selection in the active Outlook window.";
                    return false;
                }
            }

            err = "No valid Outlook window context.";
            return false;
        }

        private static List<dynamic> ResolveMailsForSave(object context, out string err)
        {
            var list = new List<dynamic>();
            err = null;

            if (OutlookController.IsInspector(context))
            {
                dynamic insp = context;
                try
                {
                    dynamic item = insp.CurrentItem;
                    if (OutlookController.IsMailItem((object)item)) list.Add(item);
                    else err = "Active window does not contain an email.";
                }
                catch { err = "Unable to read active item."; }
                return list;
            }

            if (OutlookController.IsExplorer(context))
            {
                // Inspect Explorer folder identity BEFORE touching ActiveInlineResponse or Selection.
                if (!OutlookController.TryValidateExplorerFolderBeforeItemAccess(
                    context,
                    allowArchiveReadOnlyFallback: true,
                    allowNonMailFolderFallback: false,
                    out FolderOutboxStatus folderStatus,
                    out string folderErr))
                {
                    err = folderStatus == FolderOutboxStatus.Outbox
                        ? "Save Email is blocked for submitted or Outbox messages."
                        : folderErr;
                    return list;
                }

                dynamic exp = context;
                try
                {
                    dynamic inline = exp.ActiveInlineResponse;
                    if (inline != null && OutlookController.IsMailItem((object)inline))
                    {
                        list.Add(inline);
                        return list;
                    }
                }
                catch { }

                try
                {
                    dynamic sel = exp.Selection;
                    int count = Convert.ToInt32(sel.Count);
                    for (int i = 1; i <= count; i++)
                    {
                        dynamic item = sel[i];
                        if (OutlookController.IsMailItem((object)item)) list.Add(item);
                    }
                    if (list.Count == 0) err = "No email items are selected.";
                }
                catch { err = "Could not read selected items."; }
                return list;
            }

            err = "No valid Outlook window context.";
            return list;
        }

        private static void ClearAllRecipients(dynamic mail)
        {
            try
            {
                dynamic recips = mail.Recipients;
                while (Convert.ToInt32(recips.Count) > 0)
                {
                    recips.Remove(Convert.ToInt32(recips.Count));
                }
                ComHelper.SafeRelease((object)recips);
            }
            catch
            {
                try { mail.To = string.Empty; mail.CC = string.Empty; mail.BCC = string.Empty; } catch { }
            }
        }

        private static string GetRecipientDisplayList(dynamic mail, int recipientType)
        {
            var parts = new List<string>();
            try
            {
                dynamic recips = mail.Recipients;
                int count = Convert.ToInt32(recips.Count);
                for (int i = 1; i <= count; i++)
                {
                    dynamic r = recips[i];
                    if (Convert.ToInt32(r.Type) != recipientType) continue;
                    string name = SafeGetString(() => Convert.ToString(r.Name));
                    string addr = ResolveRecipientSmtp(r);
                    string formatted = FormatDisplayAddress(name, addr);
                    if (!string.IsNullOrWhiteSpace(formatted)) parts.Add(formatted);
                }
            }
            catch { }

            if (parts.Count > 0) return string.Join("; ", parts);
            return recipientType == OlTo
                ? SafeGetString(() => Convert.ToString(mail.To))
                : SafeGetString(() => Convert.ToString(mail.CC));
        }

        private static string ResolveRecipientSmtp(dynamic recipient)
        {
            try
            {
                dynamic entry = recipient.AddressEntry;
                if (entry != null)
                {
                    if (string.Equals(SafeGetString(() => Convert.ToString(entry.Type)), "EX", StringComparison.OrdinalIgnoreCase))
                    {
                        dynamic exUser = null;
                        try { exUser = entry.GetExchangeUser(); } catch { }
                        if (exUser != null)
                        {
                            string smtp = SafeGetString(() => Convert.ToString(exUser.PrimarySmtpAddress));
                            if (!string.IsNullOrWhiteSpace(smtp)) return smtp;
                        }
                        dynamic exDl = null;
                        try { exDl = entry.GetExchangeDistributionList(); } catch { }
                        if (exDl != null)
                        {
                            string smtp = SafeGetString(() => Convert.ToString(exDl.PrimarySmtpAddress));
                            if (!string.IsNullOrWhiteSpace(smtp)) return smtp;
                        }
                    }
                    string raw = SafeGetString(() => Convert.ToString(entry.Address));
                    if (raw.IndexOf('@') > 0) return raw;
                }
            }
            catch { }
            string fallback = SafeGetString(() => Convert.ToString(recipient.Address));
            return fallback.IndexOf('@') > 0 ? fallback : string.Empty;
        }

        private static string FormatDisplayAddress(string name, string smtp)
        {
            string n = (name ?? string.Empty).Trim();
            string a = (smtp ?? string.Empty).Trim();
            if (n.Length == 0) return a;
            if (a.Length == 0 || string.Equals(n, a, StringComparison.OrdinalIgnoreCase)) return n;
            return $"{n} <{a}>";
        }

        private static string ReadLiveText(dynamic mail, dynamic wordEditor)
        {
            if (wordEditor != null)
            {
                try { return Convert.ToString(wordEditor.Content.Text) ?? string.Empty; } catch { }
            }
            return SafeGetString(() => Convert.ToString(mail.Body));
        }

        private static string NormaliseLineEndings(string text)
        {
            return (text ?? string.Empty).Replace("\r\n", "\n").Replace("\r", "\n").TrimEnd('\n');
        }

        private static string InjectHtmlIntoBody(string existingHtml, string headerHtml, string footerHtml)
        {
            string html = existingHtml ?? string.Empty;
            Match bodyOpen = Regex.Match(html, "<body\\b[^>]*>", RegexOptions.IgnoreCase);
            if (!bodyOpen.Success)
            {
                return "<html><body>" + headerHtml + html + footerHtml + "</body></html>";
            }
            html = html.Insert(bodyOpen.Index + bodyOpen.Length, headerHtml);
            if (!string.IsNullOrEmpty(footerHtml))
            {
                int bodyClose = html.LastIndexOf("</body>", StringComparison.OrdinalIgnoreCase);
                html = bodyClose >= 0 ? html.Insert(bodyClose, footerHtml) : html + footerHtml;
            }
            return html;
        }

        private static string SafeGetString(Func<string> getter)
        {
            try { return getter() ?? string.Empty; } catch { return string.Empty; }
        }

        private static int SafeGetInt(Func<int> getter)
        {
            try { return getter(); } catch { return 0; }
        }
    }
}
