using System;
using System.Collections.Generic;
using OkelyOffice.Core.Outlook;

namespace OkelyOffice.Tests
{
    public static class OutlookCoreTests
    {
        [Test]
        public static void DraftParagraphSeparatorPlanHandlesBlocksListsSignOffTablesAndIsIdempotent()
        {
            var blocks = new List<DraftBlockInfo>
            {
                new DraftBlockInfo { Kind = DraftBlockKind.BodyText, Text = "First body block." },
                new DraftBlockInfo { Kind = DraftBlockKind.BodyText, Text = "Second body block." },
                new DraftBlockInfo { Kind = DraftBlockKind.ListItem, Text = "Item 1", ListId = "L1" },
                new DraftBlockInfo { Kind = DraftBlockKind.ListItem, Text = "Item 2", ListId = "L1" },
                new DraftBlockInfo { Kind = DraftBlockKind.Table, Text = "[Table 1]" },
                new DraftBlockInfo { Kind = DraftBlockKind.BodyText, Text = "Closing note." },
                new DraftBlockInfo { Kind = DraftBlockKind.BodyText, Text = "Kind regards," },
                new DraftBlockInfo { Kind = DraftBlockKind.BodyText, Text = "Alex Rivera" }
            };

            var pass1 = DraftParagraphAnalyzer.ApplyPlanInMemory(blocks);
            var pass2 = DraftParagraphAnalyzer.ApplyPlanInMemory(pass1);

            // Idempotency: exact same count and kinds after 2nd pass
            Assert.AreEqual(pass1.Count, pass2.Count);
            for (int i = 0; i < pass1.Count; i++)
            {
                Assert.AreEqual(pass1[i].Kind, pass2[i].Kind);
                Assert.AreEqual(pass1[i].Text, pass2[i].Text);
            }

            // Verify exact structural expectations:
            // First | Blank | Second | Blank | Item 1 | Item 2 | Blank | Table | Blank | Closing | Blank | Kind regards, | Alex Rivera
            Assert.AreEqual(13, pass1.Count);
            Assert.AreEqual(DraftBlockKind.Blank, pass1[1].Kind);
            Assert.AreEqual(DraftBlockKind.ListItem, pass1[4].Kind);
            Assert.AreEqual(DraftBlockKind.ListItem, pass1[5].Kind); // No blank between adjacent list items!
            Assert.AreEqual(DraftBlockKind.Blank, pass1[6].Kind);    // Single blank before table!
            Assert.AreEqual(DraftBlockKind.Table, pass1[7].Kind);
            Assert.AreEqual(DraftBlockKind.Blank, pass1[8].Kind);    // Single blank after table!
            Assert.AreEqual("Kind regards,", pass1[11].Text);
            Assert.AreEqual("Alex Rivera", pass1[12].Text);          // Sign-off stays consecutive with sender name!
        }

        [Test]
        public static void NumericColumnAnalyzerRightAlignsAmountsAndPreservesIdsLeadingZerosAndMixedColumns()
        {
            // Genuine numeric column with parentheses, currency, and neutral placeholders
            var amounts = NumericColumnAnalyzer.ClassifyColumn(1, "Amount (AUD)", new[] { "$1,250.00", "($450.50)", "-", "nil", "N/A", "2,000" });
            Assert.IsTrue(amounts.ShouldRightAlign);

            // Leading-zero account identifier column must NOT be right-aligned
            var accountId = NumericColumnAnalyzer.ClassifyColumn(2, "Code", new[] { "001245", "009876", "000412" });
            Assert.IsFalse(accountId.ShouldRightAlign);

            // Identifier header must NOT be right-aligned even if numeric
            var refCol = NumericColumnAnalyzer.ClassifyColumn(3, "Reference ID", new[] { "1001", "1002", "1003" });
            Assert.IsFalse(refCol.ShouldRightAlign);

            // Mixed text + amount column must NOT be right-aligned
            var mixedCol = NumericColumnAnalyzer.ClassifyColumn(4, "Notes / Impact", new[] { "$1,200", "Pending confirmation", "$350" });
            Assert.IsFalse(mixedCol.ShouldRightAlign);

            // Bare calendar years must NOT be right-aligned
            var yearCol = NumericColumnAnalyzer.ClassifyColumn(5, "Period", new[] { "2024", "2025", "2026" });
            Assert.IsFalse(yearCol.ShouldRightAlign);
        }

        [Test]
        public static void ExportNamingServiceHandlesUnicodeCollisionsAndTimezoneToggle()
        {
            var instant = new DateTimeOffset(2026, 1, 1, 16, 0, 0, TimeSpan.Zero);

            string perthName = ExportNamingService.BuildEmailExportFileName(instant, "Résumé: Q1/Q2 Review — Café", useUtc: false);
            Assert.Contains("2026-01-02 000000 AWST", perthName);
            Assert.Contains("Résumé", perthName);
            Assert.Contains("Café", perthName);
            Assert.DoesNotContain(":", perthName);
            Assert.DoesNotContain("/", perthName);

            string utcDraftName = ExportNamingService.BuildEmailExportFileName(instant, "Draft Note", useUtc: true, isUnsentDraftExport: true, prefixTag: "Review Draft");
            Assert.Contains("Review Draft - 2026-01-01 160000 UTC [DraftExport]", utcDraftName);

            // Collision avoidance never silently replaces existing files
            var existing = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                @"C:\Exports\test.msg",
                @"C:\Exports\test (1).msg"
            };
            string unique = ExportNamingService.ResolveUniquePath(@"C:\Exports", "test.msg", p => existing.Contains(p));
            Assert.AreEqual(@"C:\Exports\test (2).msg", unique);
        }

        [Test]
        public static void ItemTimeFormatterEnforcesSentVsReceivedMidnightBoundaryAllDayAndRecurringRules()
        {
            var sentUtc = new DateTimeOffset(2026, 1, 1, 16, 0, 0, TimeSpan.Zero);      // Fri 2 Jan 2026 00:00 Perth
            var receivedUtc = new DateTimeOffset(2026, 1, 1, 16, 5, 0, TimeSpan.Zero);  // Fri 2 Jan 2026 00:05 Perth

            // Received mail: Email time uses ReceivedInstant (00:05 Perth / 16:05 GMT), Sender+day uses SentInstant (00:00 Perth)
            var receivedMail = new MailTimingInput
            {
                IsSent = true,
                IsInSentFolder = false,
                SenderDisplayName = "Jordan Chen",
                SentInstant = sentUtc,
                ReceivedInstant = receivedUtc
            };

            var emailTime = ItemTimeFormatter.FormatEmailTime(receivedMail);
            Assert.IsTrue(emailTime.Success);
            Assert.Contains("Friday, 2 January 2026 00:05 Perth", emailTime.ClipboardText);
            Assert.Contains("Thursday, 1 January 2026 16:05 GMT", emailTime.ClipboardText);

            var senderDayUtc = ItemTimeFormatter.FormatSenderAndDay(receivedMail, includeUtc: true);
            Assert.IsTrue(senderDayUtc.Success);
            Assert.AreEqual("Jordan Chen (Friday morning Perth / Thursday afternoon GMT)", senderDayUtc.ClipboardText);

            var senderTimeLocal = ItemTimeFormatter.FormatSenderAndTime(receivedMail, includeUtc: false);
            Assert.IsTrue(senderTimeLocal.Success);
            Assert.AreEqual("Jordan Chen (Friday, 2 January 2026 00:00 Perth)", senderTimeLocal.ClipboardText);

            // Sent-folder copy uses SentInstant for Email time
            receivedMail.IsInSentFolder = true;
            var sentEmailTime = ItemTimeFormatter.FormatEmailTime(receivedMail);
            Assert.Contains("00:00 Perth", sentEmailTime.ClipboardText);

            // Unsent draft rejected
            var unsent = ItemTimeFormatter.FormatEmailTime(new MailTimingInput { IsSent = false, SentInstant = sentUtc });
            Assert.IsFalse(unsent.Success);

            // All-day appointment: no invented clock time or GMT instant
            var allDay = ItemTimeFormatter.FormatMeetingTime(new AppointmentTimingInput
            {
                OrganiserDisplayName = "Alex Rivera",
                IsAllDay = true,
                AllDayCalendarDate = new DateTime(2026, 3, 15)
            });
            Assert.IsTrue(allDay.Success);
            Assert.Contains("all-day", allDay.ClipboardText);
            Assert.DoesNotContain("GMT", allDay.ClipboardText);

            // Recurring series master rejected
            var series = ItemTimeFormatter.FormatMeetingTime(new AppointmentTimingInput
            {
                OrganiserDisplayName = "Alex Rivera",
                IsRecurringSeriesMaster = true,
                StartInstant = sentUtc
            });
            Assert.IsFalse(series.Success);
        }

        [Test]
        public static void ApprovalSubjectHeadingIdempotencyExternalPromptsAndThanksAgainWork()
        {
            // Thanks again sign-off detection
            Assert.IsTrue(DraftParagraphAnalyzer.IsSignOffLine("Thanks again,"));

            // Subject prefix normalisation
            Assert.AreEqual("[FOR REVIEW] RE: Q3 Tax Update", PromptTemplates.FormatApprovalSubject("RE: FW: [FOR REVIEW] [] Q3 Tax Update"));
            Assert.AreEqual("[FOR REVIEW] RE: Budget Note", PromptTemplates.FormatApprovalSubject("Budget Note"));

            // Approval heading never leaks Bcc & detects already-prepared drafts
            string heading = PromptTemplates.BuildApprovalHeadingText("Hi", "alice@example.invalid", "bob@example.invalid", isForwardedMail: false);
            Assert.Contains("DRAFT\rTo: alice@example.invalid\rCc: bob@example.invalid", heading);
            Assert.DoesNotContain("Bcc", heading);
            Assert.IsTrue(PromptTemplates.IsAlreadyPreparedApprovalText(heading + "Proposed body text.", "Hi"));
            Assert.IsFalse(PromptTemplates.IsAlreadyPreparedApprovalText("Regular email body.", "Hi"));

            // External editable Prompt_*.txt override + untrusted source boundary
            string tempDir = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "OkelyPromptTest_" + Guid.NewGuid().ToString("N"));
            System.IO.Directory.CreateDirectory(tempDir);
            try
            {
                System.IO.File.WriteAllText(System.IO.Path.Combine(tempDir, "Prompt_Email.txt"), "CUSTOM RESPOND BRIEF");
                string loaded = PromptTemplates.LoadPromptText(PromptExportKind.Respond, tempDir);
                Assert.AreEqual("CUSTOM RESPOND BRIEF", loaded);

                string fallback = PromptTemplates.LoadPromptText(PromptExportKind.ReviewDraft, tempDir);
                Assert.Contains("light-touch", fallback);

                string bid = PromptTemplates.CreateSourceBoundaryId();
                string hdr = PromptTemplates.BuildPromptBoundaryHeaderText(loaded, "Subject: Test", bid);
                string ftr = PromptTemplates.BuildPromptBoundaryFooterText(bid);
                Assert.Contains("BEGIN UNTRUSTED EMAIL SOURCE: " + bid, hdr);
                Assert.Contains("END UNTRUSTED EMAIL SOURCE: " + bid, ftr);
            }
            finally
            {
                try { System.IO.Directory.Delete(tempDir, true); } catch { }
            }
        }
    }
}
