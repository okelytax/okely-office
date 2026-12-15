using System;
using System.Runtime.InteropServices;

namespace OKO.IntegrationTests
{
    internal static class WordIntegrationTests
    {
        public static void Run(IntegrationContext ctx)
        {
            RunCore(ctx);
            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();
            System.Threading.Thread.Sleep(500);
        }

        private static void RunCore(IntegrationContext ctx)
        {
            Type wordType = Type.GetTypeFromProgID("Word.Application");
            if (wordType == null)
            {
                ctx.Skip("Word", "Desktop Word host", "Word.Application ProgID not registered.");
                return;
            }

            dynamic app = null;
            dynamic doc = null;
            try
            {
                app = Activator.CreateInstance(wordType);
                app.Visible = false;
                app.DisplayAlerts = 0; // wdAlertsNone

                dynamic addInObj = null;
                if (ctx.DirectOffice) addInObj = ctx.CreateDirectAddIn("Word", (object)app);
                else
                foreach (dynamic ca in app.COMAddIns)
                {
                    if (string.Equals(Convert.ToString(ca.ProgId), "OKO.WordAddIn", StringComparison.OrdinalIgnoreCase))
                    {
                        ctx.Check("Word", "Application-level Word COM Add-in loads (no .dotm)", Convert.ToBoolean(ca.Connect), "COMAddIn.Connect was false.");
                        addInObj = ca.Object;
                        break;
                    }
                }
                if (addInObj == null)
                {
                    ctx.Fail("Word", "COM Add-in bridge", "OKO.WordAddIn not found or Object null.");
                    return;
                }

                IntegrationContext.ValidateRibbonXml(Convert.ToString(addInObj.GetRibbonXml()));
                ctx.Pass("Word", "Word Ribbon XML valid");

                doc = app.Documents.Add();

                // Build synthetic document: 2 paragraphs + two 2x2 tables
                doc.Content.Text = "First ordinary paragraph.\rSecond ordinary paragraph.";
                dynamic p1 = doc.Paragraphs[1];
                p1.Format.SpaceBefore = 12f;
                p1.Format.SpaceAfter = 12f;
                p1.Format.LeftIndent = 20f;

                dynamic p2 = doc.Paragraphs[2];

                // Paragraph Spacing 0 on p1 only -> preserves p2!
                p1.Range.Select();
                addInObj.InvokeCommand("Paragraph", "Spacing0");
                ctx.Check("Word", "Spacing 0 zeroes paragraph spacing while preserving indents",
                    Math.Abs(Convert.ToSingle(p1.Format.SpaceBefore)) < 0.01f &&
                    Math.Abs(Convert.ToSingle(p1.Format.SpaceAfter)) < 0.01f &&
                    Math.Abs(Convert.ToSingle(p1.Format.LeftIndent) - 20f) < 0.1f,
                    $"Before={p1.Format.SpaceBefore}, After={p1.Format.SpaceAfter}, LeftIndent={p1.Format.LeftIndent}");

                // Bullets: Reset 0/0.1, M>B +0.1, M>B -0.1 floor, B>T +0.1, Off retaining indent
                p2.Range.Select();
                addInObj.InvokeCommand("Bullet", "Reset");
                addInObj.InvokeCommand("Bullet", "MbInc");
                addInObj.InvokeCommand("Bullet", "BtInc");
                float leftBeforeOff = Convert.ToSingle(p2.Format.LeftIndent);
                string offRes = Convert.ToString(addInObj.InvokeCommand("Bullet", "Off"));
                ctx.Check("Word", "Bullet geometry + Off removes bullet while retaining indents",
                    Convert.ToInt32(p2.Range.ListFormat.ListType) == 0 && Math.Abs(Convert.ToSingle(p2.Format.LeftIndent) - leftBeforeOff) < 0.5f,
                    $"offRes={offRes}, ListType={p2.Range.ListFormat.ListType}, LeftIndent={p2.Format.LeftIndent} vs {leftBeforeOff}");

                // Add blank line before Table 1
                doc.Range(Convert.ToInt32(doc.Content.End) - 1, Convert.ToInt32(doc.Content.End) - 1).InsertAfter("\r");

                // Table 1 (2x2 with leading pasted spaces in cell (1,1) AND final cell (2,2)) + Table 2 (neighbouring!)
                dynamic endRange1 = doc.Range(doc.Content.End - 1, doc.Content.End - 1);
                dynamic t1 = doc.Tables.Add(endRange1, 2, 2);
                t1.Cell(1, 1).Range.Text = "   \u00A0Header A";
                t1.Cell(1, 2).Range.Text = "   Header B";
                t1.Cell(2, 1).Range.Text = "   Row 1";
                t1.Cell(2, 2).Range.Text = "   \tFinal Cell";
                t1.Cell(2, 2).Range.ParagraphFormat.SpaceAfter = 14f;

                dynamic endRange2 = doc.Range(doc.Content.End - 1, doc.Content.End - 1);
                endRange2.InsertAfter("\r");
                dynamic t2Pos = doc.Range(doc.Content.End - 1, doc.Content.End - 1);
                dynamic t2 = doc.Tables.Add(t2Pos, 2, 2);
                t2.Cell(1, 1).Range.Text = "   Untouched Neighbor";
                t2.Cell(1, 1).Range.ParagraphFormat.SpaceAfter = 18f;

                // Clean single cell (1,1) -> preserves (2,2)
                t1.Cell(1, 1).Select();
                addInObj.InvokeCommand("Tool", "CleanTable");
                string c11AfterSingle = StripCellMarker(Convert.ToString(t1.Cell(1, 1).Range.Text));
                string c22AfterSingle = StripCellMarker(Convert.ToString(t1.Cell(2, 2).Range.Text));
                ctx.Check("Word", "Clean Table on single cell preserves other cells",
                    c11AfterSingle == "Header A" && c22AfterSingle.StartsWith("   "),
                    $"c11='{c11AfterSingle}', c22='{c22AfterSingle}'");

                // Clean whole Table 1 -> cleans FINAL cell (2,2) and leaves Table 2 untouched!
                t1.Range.Select();
                addInObj.InvokeCommand("Tool", "CleanTable");
                string c22AfterWhole = StripCellMarker(Convert.ToString(t1.Cell(2, 2).Range.Text));
                string neighborText = StripCellMarker(Convert.ToString(t2.Cell(1, 1).Range.Text));
                ctx.Check("Word", "Clean Table on whole table reaches final cell and preserves neighbouring table",
                    c22AfterWhole == "Final Cell" &&
                    Math.Abs(Convert.ToSingle(t1.Cell(2, 2).Range.ParagraphFormat.SpaceAfter)) < 0.01f &&
                    neighborText.StartsWith("   ") &&
                    Math.Abs(Convert.ToSingle(t2.Cell(1, 1).Range.ParagraphFormat.SpaceAfter) - 18f) < 0.1f,
                    $"c22='{c22AfterWhole}', neighbor='{neighborText}'");

                // Alignment cycles (Q33): table cells cycle Top(0) -> Middle(1) -> Bottom(3) -> Top(0)
                t1.Cell(1, 1).VerticalAlignment = 3; // Start from Bottom so first click on TopLeft cycles to Top(0)
                t1.Cell(1, 1).Select();
                addInObj.InvokeCommand("Align", "TopLeft");
                int v1 = Convert.ToInt32(t1.Cell(1, 1).VerticalAlignment);
                addInObj.InvokeCommand("Align", "TopLeft");
                int v2 = Convert.ToInt32(t1.Cell(1, 1).VerticalAlignment);
                addInObj.InvokeCommand("Align", "TopLeft");
                int v3 = Convert.ToInt32(t1.Cell(1, 1).VerticalAlignment);
                addInObj.InvokeCommand("Align", "TopLeft");
                int v4 = Convert.ToInt32(t1.Cell(1, 1).VerticalAlignment);
                ctx.Check("Word", "Alignment cycles table-cell vertical alignment Top->Centre->Bottom->Top",
                    v1 == 0 && v2 == 1 && v3 == 3 && v4 == 0,
                    $"VerticalAlignments=({v1},{v2},{v3},{v4})");

                // Template-free Copy Table Format / Paste Table Format: custom header fill, custom bold First Col, custom bold Total Row (without native style flags)
                dynamic endRange3 = doc.Range(doc.Content.End - 1, doc.Content.End - 1);
                endRange3.InsertAfter("\r");
                dynamic srcTbl = doc.Tables.Add(doc.Range(doc.Content.End - 1, doc.Content.End - 1), 4, 3);
                srcTbl.TopPadding = 5.0f;
                srcTbl.BottomPadding = 5.0f;
                srcTbl.LeftPadding = 6.0f;
                srcTbl.RightPadding = 6.0f;
                srcTbl.ApplyStyleLastRow = false;
                srcTbl.ApplyStyleFirstColumn = false;
                string[,] srcData = {
                    { "Category", "FY26", "FY27" },
                    { "Revenue", "$100", "$120" },
                    { "Costs", "$40", "$45" },
                    { "Total", "$60", "$75" }
                };
                int navyOle = 0x5F3A1E; // #1E3A5F
                int totalOle = 0xF0E8E2; // #E2E8F0
                for (int r = 1; r <= 4; r++)
                {
                    for (int c = 1; c <= 3; c++)
                    {
                        srcTbl.Cell(r, c).Range.Text = srcData[r - 1, c - 1];
                        if (r == 1)
                        {
                            srcTbl.Cell(r, c).Shading.BackgroundPatternColor = navyOle;
                            srcTbl.Cell(r, c).Range.Font.Bold = -1;
                            srcTbl.Cell(r, c).Range.Font.Color = 0xFFFFFF;
                        }
                        else if (r == 4)
                        {
                            srcTbl.Cell(r, c).Shading.BackgroundPatternColor = totalOle;
                            srcTbl.Cell(r, c).Range.Font.Bold = -1;
                            srcTbl.Cell(r, c).Borders[-3].LineStyle = 7; // Double bottom border
                        }
                        else if (c == 1)
                        {
                            srcTbl.Cell(r, c).Range.Font.Bold = -1;
                        }
                    }
                }

                dynamic endRange4 = doc.Range(doc.Content.End - 1, doc.Content.End - 1);
                endRange4.InsertAfter("\r");
                dynamic dstTbl = doc.Tables.Add(doc.Range(doc.Content.End - 1, doc.Content.End - 1), 4, 3);
                string[,] dstData = {
                    { "Metric", "Q1", "Q2" },
                    { "Income", "$200", "$250" },
                    { "Expense", "$80", "$90" },
                    { "Total", "$120", "$160" }
                };
                for (int r = 1; r <= 4; r++)
                {
                    for (int c = 1; c <= 3; c++) dstTbl.Cell(r, c).Range.Text = dstData[r - 1, c - 1];
                }

                srcTbl.Cell(1, 1).Select();
                addInObj.InvokeCommand("TablePreset", "CopyTableFormat");
                dstTbl.Cell(1, 1).Select();
                addInObj.InvokeCommand("TablePreset", "PasteTableFormat");
                ctx.Check("Word", "Template-free Copy/Paste Table Format sniffs custom header, First Col, Total Row, and padding while preserving target text",
                    Math.Abs(Convert.ToSingle(dstTbl.TopPadding) - 5.0f) < 0.25f &&
                    Convert.ToInt32(dstTbl.Cell(1, 1).Shading.BackgroundPatternColor) == navyOle &&
                    Convert.ToInt32(dstTbl.Cell(2, 1).Range.Font.Bold) == -1 &&
                    Convert.ToInt32(dstTbl.Cell(2, 2).Range.Font.Bold) == 0 &&
                    Convert.ToInt32(dstTbl.Cell(4, 1).Range.Font.Bold) == -1 &&
                    Convert.ToInt32(dstTbl.Cell(4, 2).Shading.BackgroundPatternColor) == totalOle &&
                    StripCellMarker(Convert.ToString(dstTbl.Cell(2, 1).Range.Text)) == "Income",
                    $"pad={dstTbl.TopPadding}, hdrFill={dstTbl.Cell(1, 1).Shading.BackgroundPatternColor}, fcBold={dstTbl.Cell(2, 1).Range.Font.Bold}, totBold={dstTbl.Cell(4, 1).Range.Font.Bold}, totFill={dstTbl.Cell(4, 2).Shading.BackgroundPatternColor}");
            }
            catch (Exception ex)
            {
                ctx.Fail("Word", "Unhandled exception during Word integration test", ex.Message);
            }
            finally
            {
                try { if (doc != null) doc.Close(0); } catch { } // wdDoNotSaveChanges = 0
                try { if (app != null) app.Quit(0); } catch { }  // wdDoNotSaveChanges = 0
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

        private static string StripCellMarker(string raw)
        {
            return (raw ?? string.Empty).Replace("\r\a", string.Empty).Replace("\a", string.Empty);
        }
    }
}
