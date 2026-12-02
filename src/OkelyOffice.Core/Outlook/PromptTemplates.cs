using System;
using System.Net;

namespace OkelyOffice.Core.Outlook
{
    public enum PromptExportKind
    {
        Respond,
        ReviewDraft,
        ChangeDraft
    }

    /// <summary>
    /// Original, neutral task briefs for Classic Outlook prompt exports and Approval draft generation.
    /// Contains zero company identifiers, personal details, or pre-populated policy positions.
    /// </summary>
    public static class PromptTemplates
    {
        public static string GetPrefixTag(PromptExportKind kind)
        {
            switch (kind)
            {
                case PromptExportKind.Respond: return "Respond";
                case PromptExportKind.ReviewDraft: return "Review Draft";
                case PromptExportKind.ChangeDraft: return "Change Draft";
                default: throw new ArgumentOutOfRangeException(nameof(kind));
            }
        }

        public static string BuildPromptBriefHtml(PromptExportKind kind, string subject, string senderOrRecipients)
        {
            string title;
            string instructions;
            switch (kind)
            {
                case PromptExportKind.Respond:
                    title = "Response Task Brief";
                    instructions =
                        "Prepare a clear, concise reply to the message below. " +
                        "Address each question or action item directly, keep facts grounded in the supplied context and attachments, " +
                        "note any open items requiring user confirmation, and preserve a professional, neutral tone.";
                    break;
                case PromptExportKind.ReviewDraft:
                    title = "Draft Review Brief";
                    instructions =
                        "Review the working draft below for accuracy, clarity, completeness, structure, and tone. " +
                        "Identify any ambiguities, missing details, internal inconsistencies, or formatting issues, " +
                        "and list suggested edits separately without altering factual commitments.";
                    break;
                case PromptExportKind.ChangeDraft:
                    title = "Draft Revision Brief";
                    instructions =
                        "Revise the working draft below to improve clarity, flow, and conciseness while preserving all factual details, " +
                        "figures, dates, and hyperlinks. Highlight any assumptions or points that need author sign-off before sending.";
                    break;
                default:
                    throw new ArgumentOutOfRangeException(nameof(kind));
            }

            string escSubj = WebUtility.HtmlEncode(subject ?? "(No subject)");
            string escMeta = WebUtility.HtmlEncode(senderOrRecipients ?? string.Empty);

            return
                "<div style=\"font-family:Calibri,Arial,sans-serif;font-size:11pt;color:#111827;border-left:3px solid #1E3A5F;padding:8px 12px;margin-bottom:14px;background-color:#F8FAFC;\">" +
                $"<p style=\"margin:0 0 6px 0;font-weight:bold;color:#1E3A5F;\">{WebUtility.HtmlEncode(title)}</p>" +
                $"<p style=\"margin:0 0 6px 0;\">{WebUtility.HtmlEncode(instructions)}</p>" +
                $"<p style=\"margin:0;font-size:9.5pt;color:#475569;\">Subject: {escSubj}" +
                (string.IsNullOrEmpty(escMeta) ? string.Empty : $" | Context: {escMeta}") +
                "</p></div>" +
                "<hr style=\"border:none;border-top:1px solid #CBD5E1;margin:12px 0;\" />";
        }

        public static string BuildApprovalHeaderHtml(string intendedTo, string intendedCc, string intendedBcc, string proposedSubject)
        {
            string toVal = string.IsNullOrWhiteSpace(intendedTo) ? "(none)" : WebUtility.HtmlEncode(intendedTo.Trim());
            string ccVal = string.IsNullOrWhiteSpace(intendedCc) ? "(none)" : WebUtility.HtmlEncode(intendedCc.Trim());
            string bccVal = string.IsNullOrWhiteSpace(intendedBcc) ? "(none)" : WebUtility.HtmlEncode(intendedBcc.Trim());
            string subjVal = string.IsNullOrWhiteSpace(proposedSubject) ? "(No subject)" : WebUtility.HtmlEncode(proposedSubject.Trim());

            return
                "<div style=\"font-family:Calibri,Arial,sans-serif;font-size:11pt;color:#111827;border:1px solid #CBD5E1;padding:10px 12px;margin-bottom:14px;background-color:#F8FAFC;\">" +
                "<p style=\"margin:0 0 6px 0;font-weight:bold;color:#1E3A5F;\">Approval Request (Unsent Draft)</p>" +
                "<p style=\"margin:0 0 8px 0;\">Please review and confirm approval for the proposed email below. Recipient headers on this approval draft are intentionally blank.</p>" +
                $"<p style=\"margin:0 0 2px 0;\"><strong>Intended To:</strong> {toVal}</p>" +
                $"<p style=\"margin:0 0 2px 0;\"><strong>Intended Cc:</strong> {ccVal}</p>" +
                $"<p style=\"margin:0 0 2px 0;\"><strong>Intended Bcc:</strong> {bccVal}</p>" +
                $"<p style=\"margin:0;\"><strong>Proposed Subject:</strong> {subjVal}</p>" +
                "</div>" +
                "<hr style=\"border:none;border-top:1px solid #CBD5E1;margin:12px 0;\" />";
        }
    }
}
