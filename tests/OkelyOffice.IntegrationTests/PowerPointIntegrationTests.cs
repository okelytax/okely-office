using System;
using System.Runtime.InteropServices;

namespace OkelyOffice.IntegrationTests
{
    internal static class PowerPointIntegrationTests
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
            Type pptType = Type.GetTypeFromProgID("PowerPoint.Application");
            if (pptType == null)
            {
                ctx.Skip("PowerPoint", "Desktop PowerPoint host", "PowerPoint.Application ProgID not registered.");
                return;
            }

            dynamic app = null;
            dynamic pres = null;
            try
            {
                app = Activator.CreateInstance(pptType);
                // PowerPoint requires a visible window for ActiveWindow.Selection manipulation
                app.Visible = -1; // msoTrue
                app.WindowState = 2; // ppWindowMinimized = 2 so it stays non-intrusive

                dynamic addInObj = null;
                if (ctx.DirectOffice) addInObj = ctx.CreateDirectAddIn("PowerPoint", (object)app);
                else
                foreach (dynamic ca in app.COMAddIns)
                {
                    if (string.Equals(Convert.ToString(ca.ProgId), "OkelyOffice.PowerPointAddIn", StringComparison.OrdinalIgnoreCase))
                    {
                        ctx.Check("PowerPoint", "COM Add-in loads on startup", Convert.ToBoolean(ca.Connect), "COMAddIn.Connect was false.");
                        addInObj = ca.Object;
                        break;
                    }
                }
                if (addInObj == null)
                {
                    ctx.Fail("PowerPoint", "COM Add-in bridge", "OkelyOffice.PowerPointAddIn not found or Object null.");
                    return;
                }

                IntegrationContext.ValidateRibbonXml(Convert.ToString(addInObj.GetRibbonXml()));
                ctx.Pass("PowerPoint", "PowerPoint Ribbon XML valid");

                pres = app.Presentations.Add(-1);
                dynamic slide = pres.Slides.Add(1, 12); // ppLayoutBlank = 12

                // Create 2x2 Table 1 with leading spaces in cell (1,1) AND final cell (2,2), plus bulleted cell (2,1)
                dynamic tblShape1 = slide.Shapes.AddTable(2, 2, 40, 40, 300, 120);
                dynamic t1 = tblShape1.Table;
                t1.Cell(1, 1).Shape.TextFrame2.TextRange.Text = "   First Cell";
                t1.Cell(1, 2).Shape.TextFrame2.TextRange.Text = "   Second Cell";
                t1.Cell(2, 1).Shape.TextFrame2.TextRange.Text = "   Bulleted Cell";
                t1.Cell(2, 1).Shape.TextFrame2.TextRange.ParagraphFormat.Bullet.Type = 1; // msoBulletUnnumbered
                t1.Cell(2, 2).Shape.TextFrame2.TextRange.Text = "   \u00A0Last Cell";
                t1.Cell(2, 2).Shape.TextFrame2.TextRange.ParagraphFormat.SpaceAfter = 14f;

                // Create neighbouring 2x2 Table 2 that MUST stay untouched!
                dynamic tblShape2 = slide.Shapes.AddTable(2, 2, 40, 200, 300, 120);
                dynamic t2 = tblShape2.Table;
                t2.Cell(1, 1).Shape.TextFrame2.TextRange.Text = "   Neighbor Kept";
                t2.Cell(1, 1).Shape.TextFrame2.TextRange.ParagraphFormat.SpaceAfter = 16f;

                // Select whole Table 1 as object -> Clean Table twice for idempotency!
                tblShape1.Select();
                addInObj.InvokeCommand("Tool", "CleanTable");
                string lastAfter1 = Convert.ToString(t1.Cell(2, 2).Shape.TextFrame2.TextRange.Text);
                addInObj.InvokeCommand("Tool", "CleanTable");
                string lastAfter2 = Convert.ToString(t1.Cell(2, 2).Shape.TextFrame2.TextRange.Text);

                ctx.Check("PowerPoint", "Whole-table Clean Table reaches final cell, preserves bullet, leaves neighbour untouched, and is idempotent",
                    Convert.ToString(t1.Cell(1, 1).Shape.TextFrame2.TextRange.Text) == "First Cell" &&
                    lastAfter1 == "Last Cell" &&
                    lastAfter1 == lastAfter2 &&
                    Math.Abs(Convert.ToSingle(t1.Cell(2, 2).Shape.TextFrame2.TextRange.ParagraphFormat.SpaceAfter)) < 0.01f &&
                    Convert.ToInt32(t1.Cell(2, 1).Shape.TextFrame2.TextRange.ParagraphFormat.Bullet.Type) == 1 &&
                    Convert.ToString(t2.Cell(1, 1).Shape.TextFrame2.TextRange.Text).StartsWith("   ") &&
                    Math.Abs(Convert.ToSingle(t2.Cell(1, 1).Shape.TextFrame2.TextRange.ParagraphFormat.SpaceAfter) - 16f) < 0.1f,
                    $"c11='{t1.Cell(1, 1).Shape.TextFrame2.TextRange.Text}', c22='{lastAfter1}', bullet={t1.Cell(2, 1).Shape.TextFrame2.TextRange.ParagraphFormat.Bullet.Type}, neighbor='{t2.Cell(1, 1).Shape.TextFrame2.TextRange.Text}'");

                // Single-cell selection on Table 2 -> only cell (1,1) cleaned, cell (1,2) untouched
                t2.Cell(1, 2).Shape.TextFrame2.TextRange.Text = "   Untouched Sibling";
                t2.Cell(1, 1).Shape.TextFrame2.TextRange.Select();
                addInObj.InvokeCommand("Tool", "CleanTable");
                ctx.Check("PowerPoint", "Single-cell Clean Table preserves sibling cells",
                    Convert.ToString(t2.Cell(1, 1).Shape.TextFrame2.TextRange.Text) == "Neighbor Kept" &&
                    Convert.ToString(t2.Cell(1, 2).Shape.TextFrame2.TextRange.Text).StartsWith("   "),
                    $"c11='{t2.Cell(1, 1).Shape.TextFrame2.TextRange.Text}', c12='{t2.Cell(1, 2).Shape.TextFrame2.TextRange.Text}'");

                // Margins, Bullets, Alignment 3-cycle, and Copy/Paste Table on two text boxes
                dynamic tb1 = slide.Shapes.AddTextbox(1, 380, 40, 220, 80);
                tb1.TextFrame2.TextRange.Text = "Source Text Box";
                dynamic tb2 = slide.Shapes.AddTextbox(1, 380, 150, 220, 80);
                tb2.TextFrame2.TextRange.Text = "Target Text Box";

                tb1.Select();
                addInObj.InvokeCommand("Margin", "All0");
                addInObj.InvokeCommand("Margin", "TopInc");
                addInObj.InvokeCommand("Margin", "LRInc");
                float mTop = Convert.ToSingle(tb1.TextFrame2.MarginTop);
                float mBot = Convert.ToSingle(tb1.TextFrame2.MarginBottom);
                float mLeft = Convert.ToSingle(tb1.TextFrame2.MarginLeft);
                ctx.Check("PowerPoint", "Margins All 0 + Top +0.01 + L/R +0.01 accurate",
                    mTop > 0.25f && mTop < 0.32f && Math.Abs(mBot) < 0.01f && mLeft > 0.25f && mLeft < 0.32f,
                    $"Top={mTop}, Bottom={mBot}, Left={mLeft}");

                // Alignment TopLeft vertical cycle: starting from Bottom-Right -> Top(1) -> Middle(3) -> Bottom(4)
                tb1.TextFrame2.VerticalAnchor = 4;
                tb1.TextFrame2.TextRange.ParagraphFormat.Alignment = 3;
                addInObj.InvokeCommand("Align", "TopLeft");
                int v1 = Convert.ToInt32(tb1.TextFrame2.VerticalAnchor);
                addInObj.InvokeCommand("Align", "TopLeft");
                int v2 = Convert.ToInt32(tb1.TextFrame2.VerticalAnchor);
                addInObj.InvokeCommand("Align", "TopLeft");
                int v3 = Convert.ToInt32(tb1.TextFrame2.VerticalAnchor);
                ctx.Check("PowerPoint", "Top Left cycles vertical Top->Middle->Bottom",
                    v1 == 1 && v2 == 3 && v3 == 4, $"VerticalAnchors=({v1},{v2},{v3})");

                // Copy Table / Paste Table between text boxes preserves target text!
                addInObj.InvokeCommand("SetColorModes", "true,true");
                addInObj.InvokeCommand("Swatch", "Primary");
                addInObj.InvokeCommand("Tool", "CopyTable");
                tb2.Select();
                addInObj.InvokeCommand("Tool", "PasteTable");
                ctx.Check("PowerPoint", "Copy/Paste Table transfers style while preserving target text",
                    Convert.ToString(tb2.TextFrame2.TextRange.Text) == "Target Text Box" &&
                    Math.Abs(Convert.ToSingle(tb2.TextFrame2.MarginTop) - mTop) < 0.05f,
                    $"tb2Text='{tb2.TextFrame2.TextRange.Text}', tb2Top={tb2.TextFrame2.MarginTop}");
            }
            catch (Exception ex)
            {
                ctx.Fail("PowerPoint", "Unhandled exception during PowerPoint integration test", ex.Message);
            }
            finally
            {
                try { if (pres != null) pres.Close(); } catch { }
                try { if (app != null) app.Quit(); } catch { }
                try { if (pres != null && Marshal.IsComObject(pres)) Marshal.FinalReleaseComObject(pres); } catch { }
                try { if (app != null && Marshal.IsComObject(app)) Marshal.FinalReleaseComObject(app); } catch { }
                pres = null;
                app = null;
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                System.Threading.Thread.Sleep(600);
            }
        }
    }
}
