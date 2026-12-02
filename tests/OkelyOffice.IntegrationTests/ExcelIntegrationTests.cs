using System;
using System.IO;
using System.Runtime.InteropServices;

namespace OkelyOffice.IntegrationTests
{
    internal static class ExcelIntegrationTests
    {
        public static void Run(IntegrationContext ctx)
        {
            Type excelType = Type.GetTypeFromProgID("Excel.Application");
            if (excelType == null)
            {
                ctx.Skip("Excel", "Desktop Excel host", "Excel.Application ProgID not registered on this machine.");
                return;
            }

            dynamic app = null;
            try
            {
                app = Activator.CreateInstance(excelType);
                app.Visible = false;
                app.DisplayAlerts = false;
                RunWorkbookTests(ctx, app);
            }
            catch (Exception ex)
            {
                ctx.Fail("Excel", "Unhandled exception during Excel integration test", ex.Message);
            }
            finally
            {
                // Release all child COM objects (Workbook/Worksheet/Range/COMAddIn) BEFORE calling app.Quit()!
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                try { if (app != null) app.Quit(); } catch { }
                try { if (app != null && Marshal.IsComObject(app)) Marshal.FinalReleaseComObject(app); } catch { }
                app = null;
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                System.Threading.Thread.Sleep(800);
            }
        }

        private static void RunWorkbookTests(IntegrationContext ctx, dynamic app)
        {
            dynamic wb = null;
            dynamic addInEntry = null;
            dynamic addInObj = null;
            try
            {
                // 1. Verify COM Add-in loaded natively and exposes Ribbon XML
                foreach (dynamic ca in app.COMAddIns)
                {
                    if (string.Equals(Convert.ToString(ca.ProgId), "OkelyOffice.ExcelAddIn", StringComparison.OrdinalIgnoreCase))
                    {
                        ctx.Check("Excel", "COM Add-in loads on startup", Convert.ToBoolean(ca.Connect), "COMAddIn.Connect was false.");
                        addInEntry = ca;
                        addInObj = ca.Object;
                        break;
                    }
                }
                if (addInObj == null)
                {
                    ctx.Fail("Excel", "COM Add-in bridge", "OkelyOffice.ExcelAddIn not found or Object null.");
                    return;
                }

                string xml = Convert.ToString(addInObj.GetRibbonXml());
                IntegrationContext.ValidateRibbonXml(xml);
                ctx.Pass("Excel", "Ribbon XML valid with contextMenus", $"{xml.Length} chars");

                wb = app.Workbooks.Add();
                dynamic ws = wb.Worksheets[1];
                ws.Name = "O'Brien Summary";

                // Add a pre-existing custom style to prove preservation!
                dynamic customStyle = wb.Styles.Add("PreExisting_Custom");
                customStyle.Font.Italic = true;

                // 2. Load 25 A_ Model Styles & verify preservation of value, formula, number format, alignment, and custom style
                ws.Range["B2"].Formula = "=1000000";
                ws.Range["B2"].NumberFormat = "$#,##0.00";
                ws.Range["B2"].HorizontalAlignment = -4152; // xlRight

                string r1 = Convert.ToString(addInObj.InvokeCommand("LoadModelStyles", ""));
                ctx.Check("Excel", "Load 25 A_ Model Styles", r1 == "OK" && HasStyle(wb, "A_H1") && HasStyle(wb, "A_Input") && HasStyle(wb, "A_WIP") && HasStyle(wb, "PreExisting_Custom"),
                    $"Result={r1}");

                ws.Range["B2"].Select();
                addInObj.InvokeCommand("ApplyModelRole", "Input");
                ctx.Check("Excel", "Apply A_Input preserves formula, number format, and alignment",
                    Convert.ToString(ws.Range["B2"].Formula) == "=1000000" &&
                    Convert.ToString(ws.Range["B2"].NumberFormat) == "$#,##0.00" &&
                    Convert.ToInt32(ws.Range["B2"].HorizontalAlignment) == -4152,
                    $"Formula={ws.Range["B2"].Formula}, NumFmt={ws.Range["B2"].NumberFormat}, HAlign={ws.Range["B2"].HorizontalAlignment}");

                // 3. Load 26 Z_ Finance Styles & verify Z_ style modifies number format ONLY
                string rFin = Convert.ToString(addInObj.InvokeCommand("LoadFinanceStyles", ""));
                ctx.Check("Excel", "Load 26 Z_ Finance Styles",
                    rFin == "OK" && HasStyle(wb, "Z_YYYY-MM-DD") && HasStyle(wb, "Z_0.0m") && HasStyle(wb, "Z_0.00 bps") && HasStyle(wb, "Z_DR 0.00 CR (0.00)"),
                    $"Result={rFin}");

                int fontColorBefore = Convert.ToInt32(ws.Range["B2"].Font.Color);
                ws.Range["B2"].Style = "Z_0.0m";
                ctx.Check("Excel", "Z_ finance style changes only number format (preserves model font color)",
                    Convert.ToString(ws.Range["B2"].NumberFormat).Contains("\"m\"") && Convert.ToInt32(ws.Range["B2"].Font.Color) == fontColorBefore,
                    $"NumFmt={ws.Range["B2"].NumberFormat}");

                // 4. Number-format scaling cycle: 1,000,000 -> 1m -> 1 (no suffix) -> 1,000,000
                ws.Range["C2"].Value2 = 1000000.0;
                ws.Range["C2"].NumberFormat = "#,##0;(#,##0);\"-\"_-;@";
                ws.Range["C2"].Select();
                addInObj.InvokeCommand("Format", "ScaleMillions");
                string fmtM1 = Convert.ToString(ws.Range["C2"].NumberFormat);
                addInObj.InvokeCommand("Format", "ScaleMillions");
                string fmtM2 = Convert.ToString(ws.Range["C2"].NumberFormat);
                addInObj.InvokeCommand("Format", "ScaleMillions");
                string fmtM3 = Convert.ToString(ws.Range["C2"].NumberFormat);
                ctx.Check("Excel", "Millions scale 3-step cycle (m -> no suffix -> unscaled)",
                    fmtM1.Contains(",,\"m\"") && fmtM2.Contains(",,") && !fmtM2.Contains("\"m\"") && !fmtM3.Contains(",,"),
                    $"Step1={fmtM1} | Step2={fmtM2} | Step3={fmtM3}");

                // 5. Decimals mixed starts at 2 and preserves custom multi-section tokens
                ws.Range["D2"].Value2 = 123.45;
                ws.Range["D2"].NumberFormat = "[Blue]$#,##0;[Red]($#,##0);\"nil\";\"Txt: \"@";
                ws.Range["D3"].Value2 = 67.89;
                ws.Range["D3"].NumberFormat = "#,##0.00";
                ws.Range["D2:D3"].Select();
                addInObj.InvokeCommand("Format", "Decimals");
                ctx.Check("Excel", "Mixed precision starts at 2 dp and preserves custom sections",
                    Convert.ToString(ws.Range["D2"].NumberFormat) == "[Blue]$#,##0.00;[Red]($#,##0.00);\"nil\";\"Txt: \"@",
                    $"Actual D2={ws.Range["D2"].NumberFormat}");

                // 6. Excel Table Column scope applies across filtered data body excluding header
                ws.Range["F1"].Value2 = "Category";
                ws.Range["G1"].Value2 = "Amount";
                ws.Range["F2"].Value2 = "Alpha"; ws.Range["G2"].Value2 = 1000.0;
                ws.Range["F3"].Value2 = "Beta";  ws.Range["G3"].Value2 = 2000.0;
                ws.Range["F4"].Value2 = "Alpha"; ws.Range["G4"].Value2 = 3000.0;
                dynamic lo = ws.ListObjects.Add(1, ws.Range["F1:G4"], Type.Missing, 1);
                lo.Range.AutoFilter(1, "Alpha"); // Filter hides Beta row (G3)!
                ws.Range["G2"].Select();
                addInObj.InvokeCommand("SetScope", "TableColumn");
                addInObj.InvokeCommand("Format", "Currency2Dp");
                addInObj.InvokeCommand("SetScope", "Selection");
                ctx.Check("Excel", "Table Column scope formats filtered data body and preserves header",
                    Convert.ToString(ws.Range["G3"].NumberFormat).Contains("$") && Convert.ToString(ws.Range["G1"].NumberFormat) == "General",
                    $"G3={ws.Range["G3"].NumberFormat}, Header G1={ws.Range["G1"].NumberFormat}, Note={addInObj.GetLastNotification()}");

                // 7. Install all 29 defined names + Tax Review and evaluate live Excel formulas!
                string rNames = Convert.ToString(addInObj.InvokeCommand("InstallAll29NamesDirect", ""));
                string noteAfterNames = Convert.ToString(addInObj.GetLastNotification());
                string rTax = Convert.ToString(addInObj.InvokeCommand("InstallTaxReviewDirect", ""));
                string noteAfterTax = Convert.ToString(addInObj.GetLastNotification());
                ctx.Check("Excel", "Install 29 workbook names + separate Tax Review", rNames == "OK" && rTax == "OK" && !noteAfterNames.Contains("[ERROR]") && !noteAfterTax.Contains("[ERROR]"),
                    $"Names={rNames} ({noteAfterNames}), Tax={rTax} ({noteAfterTax})");

                // Evaluate key live formulas in Excel's real calculation engine!
                ws.Range["A10"].Formula2 = "=_BasisPoint";
                ws.Range["A11"].Formula2 = "=Okely_Tax_Amount(110, 0.1)";
                ws.Range["A12"].Formula2 = "=Okely_SafeDivide(10, 0, \"DIV0\")";
                ws.Range["A13"].Formula2 = "=Okely_ETR(30, 100)";
                ws.Range["A14"].Formula2 = "=Okely_ETR(30, -50, \"Tax Loss\")";
                ws.Range["A15"].Formula2 = "=Okely_Format_Initials(\"  alex   rivera \")";
                ws.Range["A16"].Formula2 = "=Okely_TestThreshold(100, 0, 50, 0.1, \"DIFF\", \"ANY\")"; // Conclusive TRUE via amount test even though pct is from-zero!
                ws.Range["A17"].Formula2 = "=Okely_TestThreshold(100, 0, 500, 0.1, \"DIFF\", \"BOTH\")"; // Conclusive FALSE via amount test!
                ws.Range["A18"].Formula2 = "=Okely_SignificantMovement(100, 0, 50, 0.1, \"DIFF\", \"PERCENT\")"; // Indeterminate -> Review from zero!
                ws.Range["A19"].Formula2 = "=Okely_Tax_Analysis_SearchTerms(\"Contains sample keyword item\", , , 500, 100, 50, 0.1)";
                ws.Range["A20"].Value2 = "Widget * Special";
                ws.Range["B20"].Value2 = "MatchedLiteralWildcard";
                ws.Range["A21"].Formula2 = "=Okely_SearchContains(\"*\", A20:A20, B20:B20)"; // Wildcard treated literally!
                app.CalculateFullRebuild();

                ctx.Check("Excel", "Live Excel LAMBDA evaluation: _BasisPoint & Okely_Tax_Amount(110,10%)=10",
                    Math.Abs(Convert.ToDouble(ws.Range["A10"].Value2) - 10000.0) < 1e-6 &&
                    Math.Abs(Convert.ToDouble(ws.Range["A11"].Value2) - 10.0) < 1e-6,
                    $"A10={ws.Range["A10"].Value2}, A11={ws.Range["A11"].Value2}");

                ctx.Check("Excel", "Live Excel LAMBDA evaluation: SafeDivide, ETR, Initials, SearchContains literal wildcard",
                    Convert.ToString(ws.Range["A12"].Value2) == "DIV0" &&
                    Math.Abs(Convert.ToDouble(ws.Range["A13"].Value2) - 0.3) < 1e-6 &&
                    Convert.ToString(ws.Range["A14"].Value2) == "Tax Loss" &&
                    Convert.ToString(ws.Range["A15"].Value2) == "AR" &&
                    Convert.ToString(ws.Range["A21"].Value2) == "MatchedLiteralWildcard",
                    $"A12={ws.Range["A12"].Value2}, A13={ws.Range["A13"].Value2}, A14={ws.Range["A14"].Value2}, A15={ws.Range["A15"].Value2}, A21={ws.Range["A21"].Value2}");

                ctx.Check("Excel", "Live Excel LAMBDA evaluation: Materiality conclusive/indeterminate & Tax Review",
                    Convert.ToBoolean(ws.Range["A16"].Value2) == true &&
                    Convert.ToBoolean(ws.Range["A17"].Value2) == false &&
                    Convert.ToString(ws.Range["A18"].Value2) == "Review from zero" &&
                    Convert.ToString(ws.Range["A19"].Value2).Contains("Sample Category A"),
                    $"A16={ws.Range["A16"].Value2}, A17={ws.Range["A17"].Value2}, A18={ws.Range["A18"].Value2}, A19={ws.Range["A19"].Value2}");

                // 8. Copy quoted sheet reference with embedded apostrophe
                ws.Range["B2:C3"].Select();
                addInObj.InvokeCommand("Tool", "CopyFormulaRef");
                string clip = System.Windows.Forms.Clipboard.GetText(System.Windows.Forms.TextDataFormat.UnicodeText);
                ctx.Check("Excel", "Copy formula reference quotes apostrophe sheet name",
                    clip == "='O''Brien Summary'!B2:C3",
                    $"Clipboard was '{clip}'");

                // 9. Alignment + Gridlines toggle
                addInObj.InvokeCommand("Tool", "Gridlines");
                bool gridAfter1 = Convert.ToBoolean(app.ActiveWindow.DisplayGridlines);
                addInObj.InvokeCommand("Tool", "Gridlines");
                bool gridAfter2 = Convert.ToBoolean(app.ActiveWindow.DisplayGridlines);
                ctx.Check("Excel", "Gridlines toggle flips cleanly", gridAfter1 != gridAfter2, $"g1={gridAfter1}, g2={gridAfter2}");
            }
            catch (Exception ex)
            {
                ctx.Fail("Excel", "Unhandled exception during Excel integration test", ex.Message);
            }
            finally
            {
                try { if (addInObj != null && Marshal.IsComObject(addInObj)) Marshal.FinalReleaseComObject(addInObj); } catch { }
                try { if (addInEntry != null) { addInEntry.Connect = false; if (Marshal.IsComObject(addInEntry)) Marshal.FinalReleaseComObject(addInEntry); } } catch { }
                try { if (wb != null) wb.Close(false); } catch { }
                try { if (wb != null && Marshal.IsComObject(wb)) Marshal.FinalReleaseComObject(wb); } catch { }
                addInObj = null;
                addInEntry = null;
                wb = null;
            }
        }

        private static bool HasStyle(dynamic wb, string name)
        {
            try { dynamic _ = wb.Styles[name]; return true; } catch { return false; }
        }
    }
}
