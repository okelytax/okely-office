using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using OkelyOffice.ComInterop;
using OkelyOffice.ComInterop.Dialogs;
using OkelyOffice.Core;
using OkelyOffice.Core.Outlook;

namespace OkelyOffice.Outlook
{
    /// <summary>
    /// Implements Prompts &amp; Approval (Approval, Respond, Review draft, Change draft)
    /// and Save Email (Save Email, Subject, Save Folder) with Unicode .msg export,
    /// regular + inline attachment preservation, collision-safe filenames, and zero live-item mutations.
    /// </summary>
    internal sealed class OutlookExportAndApprovalCommands
    {
        private const string PrAttachContentId = "http://schemas.microsoft.com/mapi/proptag/0x3712001F";
        private const string PrAttachHidden = "http://schemas.microsoft.com/mapi/proptag/0x7FFE000B";
        private const int OlMsgUnicode = 9;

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
        }

        // ---- Approval (creates separate UNSENT draft with blank To/Cc/Bcc and copied attachments) ----

        private void RunApprovalDraft(object context)
        {
            if (!TryResolveSingleMail(context, preferInlineDraft: true, out dynamic sourceDraft, out string err))
            {
                UiPrompts.ShowWarning("Okely Office - Approval", err);
                return;
            }
            if (OutlookController.IsItemSent((object)sourceDraft))
            {
                UiPrompts.ShowWarning("Okely Office - Approval", "Approval requires an unsent working draft.");
                return;
            }

            try
            {
                string intendedTo = Convert.ToString(sourceDraft.To) ?? string.Empty;
                string intendedCc = Convert.ToString(sourceDraft.CC) ?? string.Empty;
                string intendedBcc = Convert.ToString(sourceDraft.BCC) ?? string.Empty;
                string proposedSubj = Convert.ToString(sourceDraft.Subject) ?? string.Empty;
                string sourceHtml = ExtractBodyHtml(sourceDraft);

                // Create a brand new, separate UNSENT mail item with BLANK recipient headers!
                dynamic approval = _ctrl.App.CreateItem(0); // olMailItem = 0
                approval.To = string.Empty;
                approval.CC = string.Empty;
                approval.BCC = string.Empty;
                approval.Subject = string.IsNullOrWhiteSpace(proposedSubj)
                    ? "Approval Request"
                    : "Approval Request: " + proposedSubj;
                approval.BodyFormat = 2; // olFormatHTML

                string headerHtml = PromptTemplates.BuildApprovalHeaderHtml(intendedTo, intendedCc, intendedBcc, proposedSubj);
                approval.HTMLBody = PrependHtmlIntoBody(sourceHtml, headerHtml);

                // Copy both regular and inline attachments cleanly via temp staging directory (deleted immediately)
                int copiedCount;
                string attachWarning;
                CopyAttachments(sourceDraft, approval, out copiedCount, out attachWarning);

                // Leave unsent under the user's control!
                approval.Display(false);

                string note = $"Created separate unsent approval draft with blank To/Cc/Bcc ({copiedCount} attachment(s) copied). Original draft was left unchanged.";
                if (!string.IsNullOrEmpty(attachWarning)) note += Environment.NewLine + attachWarning;
                UiPrompts.ShowInfo("Okely Office - Approval Draft Ready", note);
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("Okely Office - Approval", "Could not prepare approval draft: " + ex.Message);
            }
        }

        // ---- Prompt Exports (Respond, Review draft, Change draft -> ONE Unicode .msg with brief + attachments) ----

        private void RunPromptExport(PromptExportKind kind, object context)
        {
            bool requiresDraft = kind == PromptExportKind.ReviewDraft || kind == PromptExportKind.ChangeDraft;
            if (!TryResolveSingleMail(context, preferInlineDraft: requiresDraft, out dynamic srcMail, out string err))
            {
                UiPrompts.ShowWarning("Okely Office - Prompt Export", err);
                return;
            }

            bool isSent = OutlookController.IsItemSent((object)srcMail);
            if (requiresDraft && isSent)
            {
                UiPrompts.ShowWarning("Okely Office - Prompt Export", $"{PromptTemplates.GetPrefixTag(kind)} requires an unsent draft.");
                return;
            }

            string folder = EnsureExportFolder();
            if (folder == null) return;

            dynamic tempItem = null;
            try
            {
                string subject = Convert.ToString(srcMail.Subject) ?? string.Empty;
                string meta = isSent
                    ? $"From: {Convert.ToString(srcMail.SenderName)}"
                    : $"Draft To: {Convert.ToString(srcMail.To)}";

                // Build standalone export message preserving formatting and ALL attachments (no sidecars)
                tempItem = _ctrl.App.CreateItem(0); // olMailItem
                tempItem.BodyFormat = 2; // olFormatHTML
                tempItem.Subject = $"{PromptTemplates.GetPrefixTag(kind)}: {subject}";

                string briefHtml = PromptTemplates.BuildPromptBriefHtml(kind, subject, meta);
                string bodyHtml = ExtractBodyHtml(srcMail);
                tempItem.HTMLBody = PrependHtmlIntoBody(bodyHtml, briefHtml);

                CopyAttachments(srcMail, tempItem, out int attachCount, out string attachWarn);

                DateTimeOffset stamp = ResolveMailExportTimestamp(srcMail, out bool isUnsentExport);
                string fileName = ExportNamingService.BuildEmailExportFileName(
                    stamp,
                    subject,
                    _ctrl.ZuluUtc,
                    isUnsentDraftExport: isUnsentExport,
                    prefixTag: PromptTemplates.GetPrefixTag(kind));
                string destPath = ExportNamingService.ResolveUniquePath(folder, fileName);

                tempItem.SaveAs(destPath, OlMsgUnicode);

                string msg = $"Exported Unicode .msg ({attachCount} attachment(s) embedded):\n{destPath}";
                if (!string.IsNullOrEmpty(attachWarn)) msg += Environment.NewLine + attachWarn;
                UiPrompts.ShowInfo("Okely Office - Prompt Export", msg);
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("Okely Office - Prompt Export", "Export failed: " + ex.Message);
            }
            finally
            {
                if (tempItem != null)
                {
                    try { tempItem.Close(1); } catch { } // olDiscard = 1 (leaves no clutter in Drafts/Deleted Items!)
                    ComHelper.SafeRelease(tempItem);
                }
            }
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
                string origSubject = Convert.ToString(mail.Subject) ?? string.Empty;
                string exportSubject = origSubject;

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
                    DateTimeOffset stamp = ResolveMailExportTimestamp(mail, out bool isUnsentExport);
                    string fileName = ExportNamingService.BuildEmailExportFileName(
                        stamp,
                        exportSubject,
                        _ctrl.ZuluUtc,
                        isUnsentDraftExport: isUnsentExport);
                    string destPath = ExportNamingService.ResolveUniquePath(folder, fileName);

                    mail.SaveAs(destPath, OlMsgUnicode);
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
                UiPrompts.ShowInfo("Okely Office - Save Email", sb.ToString().TrimEnd());
            }
        }

        // ---- Helpers ----

        private string EnsureExportFolder()
        {
            string folder = _ctrl.SessionExportFolder;
            try
            {
                if (!Directory.Exists(folder))
                {
                    Directory.CreateDirectory(folder);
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
            bool inSentFolder = OutlookCopyDetailsCommands.IsInStoreSentFolder((object)mail);
            DateTime raw = inSentFolder
                ? Convert.ToDateTime(mail.SentOn)
                : Convert.ToDateTime(mail.ReceivedTime);

            if (!TimeService.IsPlausibleEventTime(raw))
            {
                DateTime fallback = inSentFolder ? Convert.ToDateTime(mail.ReceivedTime) : Convert.ToDateTime(mail.SentOn);
                if (TimeService.IsPlausibleEventTime(fallback))
                {
                    return TimeService.NormalizeDateTime(fallback);
                }
                isUnsentDraftExport = true;
                return TimeService.NowUtc;
            }
            return TimeService.NormalizeDateTime(raw);
        }

        private bool TryResolveSingleMail(object context, bool preferInlineDraft, out dynamic mail, out string err)
        {
            mail = null;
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
                        return true;
                    }
                }
                catch { }
                err = "Active window does not contain an email item.";
                return false;
            }

            if (OutlookController.IsExplorer(context))
            {
                dynamic exp = context;
                if (preferInlineDraft)
                {
                    try
                    {
                        dynamic inline = exp.ActiveInlineResponse;
                        if (inline != null && OutlookController.IsMailItem((object)inline))
                        {
                            mail = inline;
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
                        err = count == 0
                            ? "Select an email first."
                            : $"Select exactly one email for this command ({count} items selected).";
                        return false;
                    }
                    dynamic item = sel[1];
                    if (!OutlookController.IsMailItem((object)item))
                    {
                        err = "Selected item is not an email.";
                        return false;
                    }
                    mail = item;
                    return true;
                }
                catch
                {
                    err = "Could not resolve selected email.";
                    return false;
                }
            }

            err = "No active Outlook mail window.";
            return false;
        }

        private List<dynamic> ResolveMailsForSave(object context, out string err)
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
                catch { err = "Could not inspect active window item."; }
                return list;
            }

            if (OutlookController.IsExplorer(context))
            {
                dynamic exp = context;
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

            err = "No active Outlook mail window.";
            return list;
        }

        private static string ExtractBodyHtml(dynamic mail)
        {
            try
            {
                int fmt = OutlookController.GetMailBodyFormat((object)mail);
                if (fmt == 2) // HTML
                {
                    string html = Convert.ToString(mail.HTMLBody);
                    if (!string.IsNullOrEmpty(html)) return html;
                }
                string plain = Convert.ToString(mail.Body) ?? string.Empty;
                return "<html><body><pre style=\"font-family:Calibri,Arial,sans-serif;white-space:pre-wrap;\">" +
                       System.Net.WebUtility.HtmlEncode(plain) + "</pre></body></html>";
            }
            catch
            {
                return "<html><body></body></html>";
            }
        }

        private static string PrependHtmlIntoBody(string existingHtml, string prependFragment)
        {
            if (string.IsNullOrEmpty(existingHtml))
            {
                return $"<html><body>{prependFragment}</body></html>";
            }
            int bodyIdx = existingHtml.IndexOf("<body", StringComparison.OrdinalIgnoreCase);
            if (bodyIdx >= 0)
            {
                int closeBracket = existingHtml.IndexOf('>', bodyIdx);
                if (closeBracket >= 0)
                {
                    return existingHtml.Insert(closeBracket + 1, prependFragment);
                }
            }
            return prependFragment + existingHtml;
        }

        private static void CopyAttachments(dynamic sourceMail, dynamic destMail, out int copiedCount, out string warning)
        {
            copiedCount = 0;
            warning = null;
            int total = 0;
            try { total = Convert.ToInt32(sourceMail.Attachments.Count); } catch { return; }
            if (total == 0) return;

            string tempDir = Path.Combine(Path.GetTempPath(), "OkelyOffice_Attach_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);
            var failedNames = new List<string>();

            try
            {
                for (int i = 1; i <= total; i++)
                {
                    dynamic att = sourceMail.Attachments[i];
                    string fileName = "attachment_" + i;
                    try { fileName = ExportNamingService.SanitizeFileNameComponent(Convert.ToString(att.FileName), fileName, 120); } catch { }

                    string cid = null;
                    bool isHidden = false;
                    try { cid = Convert.ToString(att.PropertyAccessor.GetProperty(PrAttachContentId)); } catch { }
                    try { isHidden = Convert.ToBoolean(att.PropertyAccessor.GetProperty(PrAttachHidden)); } catch { }

                    string tmpPath = ExportNamingService.ResolveUniquePath(tempDir, fileName);
                    try
                    {
                        att.SaveAsFile(tmpPath);
                        dynamic added = destMail.Attachments.Add(tmpPath, 1, Type.Missing, fileName); // olByValue = 1
                        if (!string.IsNullOrEmpty(cid))
                        {
                            try { added.PropertyAccessor.SetProperty(PrAttachContentId, cid); } catch { }
                        }
                        if (isHidden)
                        {
                            try { added.PropertyAccessor.SetProperty(PrAttachHidden, true); } catch { }
                        }
                        copiedCount++;
                    }
                    catch
                    {
                        failedNames.Add(fileName);
                    }
                }
            }
            finally
            {
                try { Directory.Delete(tempDir, true); } catch { }
            }

            if (failedNames.Count > 0)
            {
                warning = "Some attachments could not be copied: " + string.Join(", ", failedNames);
            }
        }
    }
}
