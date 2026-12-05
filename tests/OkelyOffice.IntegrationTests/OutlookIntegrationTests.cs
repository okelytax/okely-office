using System;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using Microsoft.Win32;

namespace OkelyOffice.IntegrationTests
{
    internal static class OutlookIntegrationTests
    {
        public static void Run(IntegrationContext ctx)
        {
            // 1. Verify COM Add-in assembly loads IN MEMORY (so installed DLLs are never locked for uninstall!)
            string dllPath = Path.Combine(ctx.DisposableInstallDir, "OkelyOffice.Outlook.dll");
            try
            {
                // OkelyOffice.Core and OkelyOffice.ComInterop are already loaded from IntegrationTests' own directory;
                // loading only OkelyOffice.Outlook.dll from bytes avoids locking installed DLLs and avoids duplicate assembly identities.
                Assembly asm = Assembly.Load(File.ReadAllBytes(dllPath));
                Type addInType = asm.GetType("OkelyOffice.Outlook.OutlookAddIn");
                object instance = Activator.CreateInstance(addInType);
                MethodInfo getUi = addInType.GetMethod("GetCustomUI");

                string expXml = Convert.ToString(getUi.Invoke(instance, new object[] { "Microsoft.Outlook.Explorer" }));
                string cmpXml = Convert.ToString(getUi.Invoke(instance, new object[] { "Microsoft.Outlook.Mail.Compose" }));
                string rdXml = Convert.ToString(getUi.Invoke(instance, new object[] { "Microsoft.Outlook.Mail.Read" }));
                string aptXml = Convert.ToString(getUi.Invoke(instance, new object[] { "Microsoft.Outlook.Appointment" }));
                IntegrationContext.ValidateRibbonXml(expXml);
                IntegrationContext.ValidateRibbonXml(cmpXml);
                IntegrationContext.ValidateRibbonXml(rdXml);
                IntegrationContext.ValidateRibbonXml(aptXml);

                bool hasBuiltInTabs =
                    expXml.Contains("idMso=\"TabMail\"") && expXml.Contains("idMso=\"TabCalendar\"") &&
                    cmpXml.Contains("idMso=\"TabNewMailMessage\"") &&
                    rdXml.Contains("idMso=\"TabReadMessage\"") &&
                    aptXml.Contains("idMso=\"TabAppointment\"") && aptXml.Contains("idMso=\"TabRecurringAppointment\"");
                ctx.Check("Outlook", "All 4 Classic Outlook Ribbon XML surfaces valid with built-in tabs and profile visibility",
                    hasBuiltInTabs && expXml.Contains("GetBrandProfileVisible") && cmpXml.Contains("GetBrandProfileVisible"),
                    "Missing expected built-in Outlook tab placements or profile visibility callbacks.",
                    "TabMail, TabCalendar, TabNewMailMessage, TabReadMessage, TabAppointment, TabRecurringAppointment");

                bool hasPrompts =
                    File.Exists(Path.Combine(ctx.DisposableInstallDir, "Prompt_Email.txt")) &&
                    File.Exists(Path.Combine(ctx.DisposableInstallDir, "Prompt_Review_Draft.txt")) &&
                    File.Exists(Path.Combine(ctx.DisposableInstallDir, "Prompt_Change_Draft.txt")) &&
                    !File.Exists(Path.Combine(ctx.DisposableInstallDir, "Prompt_Approval.txt"));
                ctx.Check("Outlook", "All 3 active editable Prompt_*.txt templates installed alongside Outlook add-in",
                    hasPrompts,
                    "One or more Prompt_*.txt files missing or unexpected in install directory.");

                // 1b. Exercise real OutlookDraftFormatter COM code against Desktop Word's WordEditor engine
                RunWordEditorDraftFormatterVerification(ctx, addInType, instance);
            }
            catch (Exception ex)
            {
                ctx.Fail("Outlook", "Outlook Ribbon XML verification", (ex.InnerException ?? ex).ToString());
            }

            // 2. Check if a disposable Outlook mail profile exists; NEVER launch first-run wizard or disturb a live profile!
            bool hasDisposableProfile = !string.IsNullOrWhiteSpace(ctx.OutlookProfileName);
            int existingProfiles = 0;
            using (RegistryKey pk = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office\16.0\Outlook\Profiles", false))
            {
                if (pk != null) existingProfiles = pk.GetSubKeyNames().Length;
            }

            if (!hasDisposableProfile)
            {
                ctx.Skip("Outlook", "Live Classic Outlook MAPI/Inspector session",
                    existingProfiles == 0
                        ? "No Classic Outlook MAPI profile is configured on this machine (0 profiles; launching Outlook would block on the first-run wizard). Pass --outlook-profile <disposable-profile-name> on a configured test profile."
                        : "Skipped live Outlook launch to preserve existing user mail profile(s). Pass --outlook-profile <disposable-profile-name> to run against a disposable profile.");
                return;
            }

            Type olType = Type.GetTypeFromProgID("Outlook.Application");
            if (olType == null)
            {
                ctx.Skip("Outlook", "Classic Outlook ProgID", "Outlook.Application not registered.");
                return;
            }

            dynamic app = null;
            dynamic mail = null;
            try
            {
                app = Activator.CreateInstance(olType);
                dynamic ns = app.GetNamespace("MAPI");
                ns.Logon(ctx.OutlookProfileName, Type.Missing, false, true);

                dynamic addInObj = null;
                foreach (dynamic ca in app.COMAddIns)
                {
                    if (string.Equals(Convert.ToString(ca.ProgId), "OkelyOffice.OutlookAddIn", StringComparison.OrdinalIgnoreCase))
                    {
                        ctx.Check("Outlook", "Classic Outlook COM Add-in loads on startup", Convert.ToBoolean(ca.Connect), "COMAddIn.Connect was false.");
                        addInObj = ca.Object;
                        break;
                    }
                }
                if (addInObj == null)
                {
                    ctx.Fail("Outlook", "COM Add-in bridge", "OkelyOffice.OutlookAddIn not found.");
                    return;
                }

                // Create synthetic HTML draft, display inspector, verify WordEditor formatting & Save Email
                mail = app.CreateItem(0);
                mail.BodyFormat = 2; // HTML
                mail.Subject = "Synthetic Okely Draft";
                mail.HTMLBody = "<html><body><p>First block.</p><p>Second block.</p><p>Kind regards,</p><p>Alex Rivera</p></body></html>";
                dynamic insp = mail.GetInspector;
                insp.Display(false);
                dynamic wordDoc = insp.WordEditor;
                wordDoc.Content.Select();
                addInObj.InvokeCommand("Draft", "FormatSelection", (object)insp);
                ctx.Pass("Outlook", "WordEditor Format Selection executed on disposable profile draft");

                // Save Email export test
                string exportDir = Path.Combine(ctx.WorkDir, "exports");
                Directory.CreateDirectory(exportDir);
                addInObj.InvokeCommand("SetSessionFolder", exportDir, (object)insp);
                addInObj.InvokeCommand("Export", "SaveEmail", (object)insp);
                ctx.Check("Outlook", "Save Email exported Unicode .msg file", Directory.GetFiles(exportDir, "*.msg").Length >= 1,
                    "No .msg file created in export directory.");
                insp.Close(1); // olDiscard
            }
            catch (Exception ex)
            {
                ctx.Fail("Outlook", "Unhandled exception during Outlook integration test", ex.Message);
            }
            finally
            {
                if (mail != null && Marshal.IsComObject(mail)) Marshal.ReleaseComObject(mail);
                if (app != null && Marshal.IsComObject(app)) Marshal.ReleaseComObject(app);
            }
        }

        private static void RunWordEditorDraftFormatterVerification(IntegrationContext ctx, Type addInType, object addInInstance)
        {
            Type wordType = Type.GetTypeFromProgID("Word.Application");
            if (wordType == null) return;

            dynamic app = null;
            dynamic doc = null;
            try
            {
                app = Activator.CreateInstance(wordType);
                app.Visible = false;
                app.DisplayAlerts = 0;
                doc = app.Documents.Add();

                // Build realistic email draft body cleanly using InsertAfter so paragraph references never shift unexpectedly
                doc.Content.Text =
                    "First body block with key detail.\r" +
                    "Second body block with link.\r" +
                    "First numbered item\r" +
                    "Second numbered item\r";

                dynamic p1 = doc.Paragraphs[1];
                p1.Format.SpaceAfter = 12f;

                dynamic p2 = doc.Paragraphs[2];
                p2.Format.SpaceAfter = 10f;
                int p2Start = Convert.ToInt32(p2.Range.Start);
                dynamic boldWord = doc.Range(p2Start, p2Start + 6);
                boldWord.Font.Bold = -1;
                doc.Hyperlinks.Add(doc.Range(p2Start + 23, p2Start + 27), "https://example.invalid/report");

                dynamic p3 = doc.Paragraphs[3];
                dynamic p4 = doc.Paragraphs[4];
                dynamic listRange = doc.Range(Convert.ToInt32(p3.Range.Start), Convert.ToInt32(p4.Range.End));
                listRange.ListFormat.ApplyNumberDefault();

                dynamic tPos = doc.Range(Convert.ToInt32(doc.Content.End) - 1, Convert.ToInt32(doc.Content.End) - 1);
                dynamic tbl = doc.Tables.Add(tPos, 3, 4);
                tbl.Cell(1, 1).Range.Text = "Account ID";
                tbl.Cell(1, 2).Range.Text = "Amount";
                tbl.Cell(1, 3).Range.Text = "Mixed Notes";
                tbl.Cell(1, 4).Range.Text = "Variance";
                tbl.Cell(2, 1).Range.Text = "001245";
                tbl.Cell(2, 2).Range.Text = "$1,250.00";
                tbl.Cell(2, 3).Range.Text = "$100 pending";
                tbl.Cell(2, 4).Range.Text = "($450.50)";
                tbl.Cell(3, 1).Range.Text = "009876";
                tbl.Cell(3, 2).Range.Text = "($320.00)";
                tbl.Cell(3, 3).Range.Text = "See memo";
                tbl.Cell(3, 4).Range.Text = "-";

                // Insert sign-off, sender name, and unselected signature AFTER the table cleanly
                dynamic afterTbl = doc.Range(Convert.ToInt32(doc.Content.End) - 1, Convert.ToInt32(doc.Content.End) - 1);
                afterTbl.InsertAfter("Kind regards,\rAlex Rivera\rUnselected Signature Line");

                int totalP = Convert.ToInt32(doc.Paragraphs.Count);
                dynamic pSig = doc.Paragraphs[totalP];
                pSig.Format.SpaceAfter = 24f;
                int sigStart = Convert.ToInt32(pSig.Range.Start);

                MethodInfo fmtMethod = addInType.GetMethod("FormatWordEditorDocumentForTest");

                // Run pass 1 on draft body (excluding signature)
                doc.Range(0, sigStart).Select();
                string res1 = Convert.ToString(fmtMethod.Invoke(addInInstance, new object[] { (object)doc }));
                int paraCountAfter1 = Convert.ToInt32(doc.Paragraphs.Count);

                // Run pass 2 on same draft body (excluding signature) to verify idempotency!
                dynamic pSigAfter1 = doc.Paragraphs[Convert.ToInt32(doc.Paragraphs.Count)];
                int sigStart2 = Convert.ToInt32(pSigAfter1.Range.Start);
                doc.Range(0, sigStart2).Select();
                string res2 = Convert.ToString(fmtMethod.Invoke(addInInstance, new object[] { (object)doc }));
                int paraCountAfter2 = Convert.ToInt32(doc.Paragraphs.Count);

                // Check table formatting: open outer edges (0), 0.5pt internal rules (1), right-aligned Amount(2) & Variance(4), preserved Account ID(1) & Mixed(3), leading zero intact!
                int outerTop = Convert.ToInt32(tbl.Borders[-1].LineStyle);
                int outerLeft = Convert.ToInt32(tbl.Borders[-2].LineStyle);
                int headerRule = Convert.ToInt32(tbl.Rows[1].Cells[1].Borders[-3].LineStyle);
                int innerRowRule = Convert.ToInt32(tbl.Rows[2].Cells[1].Borders[-3].LineStyle);
                int innerV = Convert.ToInt32(tbl.Borders[-6].LineStyle);
                int alignAcc = Convert.ToInt32(tbl.Cell(2, 1).Range.ParagraphFormat.Alignment);
                int alignAmt = Convert.ToInt32(tbl.Cell(2, 2).Range.ParagraphFormat.Alignment);
                int alignMix = Convert.ToInt32(tbl.Cell(2, 3).Range.ParagraphFormat.Alignment);
                int alignVar = Convert.ToInt32(tbl.Cell(2, 4).Range.ParagraphFormat.Alignment);
                int vAlignAmt = Convert.ToInt32(tbl.Cell(2, 2).VerticalAlignment);
                string accVal = Convert.ToString(tbl.Cell(2, 1).Range.Text).Replace("\r\a", "").Replace("\a", "");
                bool linkKept = Convert.ToInt32(doc.Hyperlinks.Count) == 1;
                float sigSpaceAfter = Convert.ToSingle(doc.Paragraphs[Convert.ToInt32(doc.Paragraphs.Count)].Format.SpaceAfter);

                ctx.Check("Outlook", "WordEditor draft formatter: spacing, hyperlinks, open-edge table, smart numeric alignment + top valign, signature untouched, idempotent",
                    res1 == "OK" && res2 == "OK" &&
                    paraCountAfter1 == paraCountAfter2 &&
                    outerTop == 0 && outerLeft == 0 && headerRule == 1 && innerRowRule == 1 && innerV == 1 &&
                    alignAmt == 2 && alignVar == 2 && alignAcc != 2 && alignMix != 2 && vAlignAmt == 0 &&
                    accVal == "001245" && linkKept && Math.Abs(sigSpaceAfter - 24f) < 0.1f,
                    $"res=({res1},{res2}), paras=({paraCountAfter1},{paraCountAfter2}), borders=(top:{outerTop},left:{outerLeft},hdr:{headerRule},row:{innerRowRule},v:{innerV}), aligns=(acc:{alignAcc},amt:{alignAmt},mix:{alignMix},var:{alignVar},vAmt:{vAlignAmt}), acc='{accVal}', links={doc.Hyperlinks.Count}, sigAfter={sigSpaceAfter}");
            }
            catch (Exception ex)
            {
                ctx.Fail("Outlook", "WordEditor draft formatter verification", ex.ToString());
            }
            finally
            {
                try { if (doc != null) doc.Close(0); } catch { }
                try { if (app != null) app.Quit(0); } catch { }
                try { if (doc != null && Marshal.IsComObject(doc)) Marshal.FinalReleaseComObject(doc); } catch { }
                try { if (app != null && Marshal.IsComObject(app)) Marshal.FinalReleaseComObject(app); } catch { }
                doc = null;
                app = null;
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                System.Threading.Thread.Sleep(800);
            }
        }
    }
}
