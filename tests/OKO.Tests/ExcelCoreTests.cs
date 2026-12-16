using System;
using System.Collections.Generic;
using System.Linq;
using OKO.Core;
using OKO.Core.Excel;

namespace OKO.Tests
{
    public static class ExcelCoreTests
    {
        [Test]
        public static void ScalingCyclesThroughSuffixNoSuffixAndUnscaledAndTogglesCaseAndSpacing()
        {
            string start = "#,##0.00_);(#,##0.00);\"-\"_);@_)";

            // Step 1: unscaled -> Millions with visible "m"
            var next1 = NumberFormatEngine.DetermineNextScaleState(new[] { start }, ScaleUnit.Millions);
            Assert.AreEqual(ScaleUnit.Millions, next1.Item1);
            Assert.IsTrue(next1.Item2);
            var step1 = NumberFormatEngine.ApplyScale(start, next1.Item1, next1.Item2);
            Assert.AreEqual("#,##0.00,,\"m\"_);(#,##0.00,,\"m\");\"-\"_);@_)", step1.OutputFormat);

            // Q10: Suffix case ("m" -> "M") and suffix spacing ("M" -> " M")
            var upper = NumberFormatEngine.ToggleScaleSuffixCase(step1.OutputFormat);
            Assert.IsTrue(upper.Changed);
            Assert.AreEqual("#,##0.00,,\"M\"_);(#,##0.00,,\"M\");\"-\"_);@_)", upper.OutputFormat);

            var spaced = NumberFormatEngine.ToggleScaleSuffixSpacing(upper.OutputFormat);
            Assert.IsTrue(spaced.Changed);
            Assert.AreEqual("#,##0.00,,\" M\"_);(#,##0.00,,\" M\");\"-\"_);@_)", spaced.OutputFormat);

            // Step 2: Millions with suffix -> Millions with no suffix
            var next2 = NumberFormatEngine.DetermineNextScaleState(new[] { step1.OutputFormat }, ScaleUnit.Millions);
            Assert.AreEqual(ScaleUnit.Millions, next2.Item1);
            Assert.IsFalse(next2.Item2);
            var step2 = NumberFormatEngine.ApplyScale(step1.OutputFormat, next2.Item1, next2.Item2);
            Assert.AreEqual("#,##0.00,,_);(#,##0.00,,);\"-\"_);@_)", step2.OutputFormat);

            // Step 3: Millions no suffix -> Unscaled
            var next3 = NumberFormatEngine.DetermineNextScaleState(new[] { step2.OutputFormat }, ScaleUnit.Millions);
            Assert.AreEqual(ScaleUnit.None, next3.Item1);
            var step3 = NumberFormatEngine.ApplyScale(step2.OutputFormat, next3.Item1, next3.Item2);
            Assert.AreEqual(start, step3.OutputFormat);
        }

        [Test]
        public static void BillionsScalingCycleTogglesBThenBnThenNoSuffixThenUnscaledWithCaseAndSpacing()
        {
            const string start = "#,##0.00_);(#,##0.00);\"-\"_);@_)";

            // Step 1: unscaled -> Billions (b)
            Assert.AreEqual("Billions (b)", NumberFormatEngine.GetNextScaleLabel(new[] { start }, ScaleUnit.Billions));
            var t1 = NumberFormatEngine.DetermineNextScaleTransition(new[] { start }, ScaleUnit.Billions);
            Assert.AreEqual(ScaleUnit.Billions, t1.Unit);
            Assert.IsTrue(t1.IncludeSuffix && !t1.UseLongBillionsSuffix);
            var s1 = NumberFormatEngine.ApplyScale(start, t1.Unit, t1.IncludeSuffix, t1.UseLongBillionsSuffix);
            Assert.AreEqual("#,##0.00,,,\"b\"_);(#,##0.00,,,\"b\");\"-\"_);@_)", s1.OutputFormat);

            // Step 2: Billions (b) -> Billions (bn)
            Assert.AreEqual("Billions (bn)", NumberFormatEngine.GetNextScaleLabel(new[] { s1.OutputFormat }, ScaleUnit.Billions));
            var t2 = NumberFormatEngine.DetermineNextScaleTransition(new[] { s1.OutputFormat }, ScaleUnit.Billions);
            Assert.AreEqual(ScaleUnit.Billions, t2.Unit);
            Assert.IsTrue(t2.IncludeSuffix && t2.UseLongBillionsSuffix);
            var s2 = NumberFormatEngine.ApplyScale(s1.OutputFormat, t2.Unit, t2.IncludeSuffix, t2.UseLongBillionsSuffix);
            Assert.AreEqual("#,##0.00,,,\"bn\"_);(#,##0.00,,,\"bn\");\"-\"_);@_)", s2.OutputFormat);

            // Case & spacing toggles work cleanly on "bn" ("bn" -> "BN" -> " BN") and switching b -> bn preserves case & spacing
            var upperBn = NumberFormatEngine.ToggleScaleSuffixCase(s2.OutputFormat);
            Assert.IsTrue(upperBn.Changed);
            Assert.AreEqual("#,##0.00,,,\"BN\"_);(#,##0.00,,,\"BN\");\"-\"_);@_)", upperBn.OutputFormat);
            var spacedBn = NumberFormatEngine.ToggleScaleSuffixSpacing(upperBn.OutputFormat);
            Assert.IsTrue(spacedBn.Changed);
            Assert.AreEqual("#,##0.00,,,\" BN\"_);(#,##0.00,,,\" BN\");\"-\"_);@_)", spacedBn.OutputFormat);

            string spacedUpperB = "#,##0.00,,,\" B\"_);(#,##0.00,,,\" B\");\"-\"_);@_)";
            var bToBnPreserved = NumberFormatEngine.ApplyScale(spacedUpperB, ScaleUnit.Billions, includeSuffix: true, useLongBillionsSuffix: true);
            Assert.AreEqual("#,##0.00,,,\" BN\"_);(#,##0.00,,,\" BN\");\"-\"_);@_)", bToBnPreserved.OutputFormat);

            // Switching from "bn" to Millions cleanly strips "bn" (no leftover 'n')
            var bnToM = NumberFormatEngine.ApplyScale(s2.OutputFormat, ScaleUnit.Millions, includeSuffix: true);
            Assert.AreEqual("#,##0.00,,\"m\"_);(#,##0.00,,\"m\");\"-\"_);@_)", bnToM.OutputFormat);

            // Step 3: Billions (bn) -> Billions (no suffix)
            Assert.AreEqual("Billions (no suffix)", NumberFormatEngine.GetNextScaleLabel(new[] { s2.OutputFormat }, ScaleUnit.Billions));
            var t3 = NumberFormatEngine.DetermineNextScaleTransition(new[] { s2.OutputFormat }, ScaleUnit.Billions);
            Assert.AreEqual(ScaleUnit.Billions, t3.Unit);
            Assert.IsFalse(t3.IncludeSuffix);
            var s3 = NumberFormatEngine.ApplyScale(s2.OutputFormat, t3.Unit, t3.IncludeSuffix, t3.UseLongBillionsSuffix);
            Assert.AreEqual("#,##0.00,,,_);(#,##0.00,,,);\"-\"_);@_)", s3.OutputFormat);

            // Step 4: Billions (no suffix) -> Unscaled
            Assert.AreEqual("Billions (unscaled)", NumberFormatEngine.GetNextScaleLabel(new[] { s3.OutputFormat }, ScaleUnit.Billions));
            var t4 = NumberFormatEngine.DetermineNextScaleTransition(new[] { s3.OutputFormat }, ScaleUnit.Billions);
            Assert.AreEqual(ScaleUnit.None, t4.Unit);
            var s4 = NumberFormatEngine.ApplyScale(s3.OutputFormat, t4.Unit, t4.IncludeSuffix, t4.UseLongBillionsSuffix);
            Assert.AreEqual(start, s4.OutputFormat);
        }

        [Test]
        public static void DecimalsCycleAndPreserveCustomSectionsAndColors()
        {
            Assert.AreEqual(1, NumberFormatEngine.GetNextDecimalTarget(new[] { "#,##0" }));
            Assert.AreEqual(2, NumberFormatEngine.GetNextDecimalTarget(new[] { "#,##0.0" }));
            Assert.AreEqual(0, NumberFormatEngine.GetNextDecimalTarget(new[] { "#,##0.00" }));
            Assert.AreEqual(2, NumberFormatEngine.GetNextDecimalTarget(new[] { "General" }));
            Assert.AreEqual(2, NumberFormatEngine.GetNextDecimalTarget(new[] { "#,##0", "#,##0.00" }));

            // Surgical precision change preserving [Color10]/[Color11], currency, zero section, and text section
            string custom = "[Color10]\"$\"#,##0_);[Color11](\"$\"#,##0);\"nil\"_);\"Text: \"@_)";
            var updated = NumberFormatEngine.SetDecimalPlaces(custom, 2);
            Assert.IsTrue(updated.Changed);
            Assert.AreEqual("[Color10]\"$\"#,##0.00_);[Color11](\"$\"#,##0.00);\"nil\"_);\"Text: \"@_)", updated.OutputFormat);
        }

        [Test]
        public static void UnsupportedFormatsAreSafelySkippedByNumericMutators()
        {
            Assert.IsTrue(NumberFormatEngine.SetDecimalPlaces("yyyy-mm-dd", 2).Skipped);
            Assert.IsTrue(NumberFormatEngine.SetDecimalPlaces("[>100]#,##0;#,##0", 2).Skipped);
            Assert.IsTrue(NumberFormatEngine.SetDecimalPlaces("[$-409]#,##0.00", 2).Skipped);
            Assert.IsTrue(NumberFormatEngine.SetDecimalPlaces("[h]:mm:ss", 2).Skipped);
            Assert.IsTrue(NumberFormatEngine.SetDecimalPlaces("#,##0\\x", 2).Skipped);
        }

        [Test]
        public static void ExactQ8NumberFormatsAndBidirectionalBpsFormulasWorkCorrectly()
        {
            string baseFmt = NumberFormatEngine.DefaultFinanceFormat;
            Assert.AreEqual("#,##0.00_);(#,##0.00);\"-\"_);@_)", baseFmt);

            // Zeros exact strings
            Assert.AreEqual("#,##0.00_);(#,##0.00);#,##0.00_);@_)", NumberFormatEngine.SetZeroDisplayMode(baseFmt, ZeroDisplayMode.Zero).OutputFormat);
            Assert.AreEqual("#,##0.00_);(#,##0.00);\"-\"_);@_)", NumberFormatEngine.SetZeroDisplayMode(baseFmt, ZeroDisplayMode.Dash).OutputFormat);
            Assert.AreEqual("#,##0.00_);(#,##0.00);\"nil\"_);@_)", NumberFormatEngine.SetZeroDisplayMode(baseFmt, ZeroDisplayMode.Nil).OutputFormat);
            Assert.AreEqual("#,##0.00_);(#,##0.00);;@_)", NumberFormatEngine.SetZeroDisplayMode(baseFmt, ZeroDisplayMode.Blank).OutputFormat);

            // Currency exact strings
            var currAdj = NumberFormatEngine.ApplyCurrencyStyle(baseFmt, CurrencyStyle.Adjacent, "$");
            Assert.AreEqual("\"$\"#,##0.00_);(\"$\"#,##0.00);\"-\"_);@_)", currAdj.OutputFormat);
            var currLeft = NumberFormatEngine.ApplyCurrencyStyle(currAdj.OutputFormat, CurrencyStyle.LeftAligned, "$");
            Assert.AreEqual("\"$ \" * #,##0.00_);\"$ \" * (#,##0.00);\"-\"_);@_)", currLeft.OutputFormat);
            var currNone = NumberFormatEngine.ApplyCurrencyStyle(currLeft.OutputFormat, CurrencyStyle.None, "$");
            Assert.AreEqual(baseFmt, currNone.OutputFormat);

            // Negatives exact strings
            var adjMinus = NumberFormatEngine.ApplyNegativeStyle(baseFmt, NegativeStyle.AdjacentMinus);
            Assert.AreEqual("#,##0.00_);-#,##0.00;\"-\"_);@_)", adjMinus.OutputFormat);
            var leftMinus = NumberFormatEngine.ApplyNegativeStyle(adjMinus.OutputFormat, NegativeStyle.LeftAlignedMinus);
            Assert.AreEqual("#,##0.00_);\"- \" * #,##0.00;\"-\"_);@_)", leftMinus.OutputFormat);
            var paren = NumberFormatEngine.ApplyNegativeStyle(leftMinus.OutputFormat, NegativeStyle.Parentheses);
            Assert.AreEqual(baseFmt, paren.OutputFormat);

            // DR/CR, Arrows, and Basis Points exact strings
            Assert.AreEqual("\"DR \" #,##0.00_);\"CR \" (#,##0.00);\"-\"_);@_)", NumberFormatEngine.ApplyDebitCreditStyle(baseFmt, DebitCreditStyle.AdjacentDrCr).OutputFormat);
            Assert.AreEqual("\"↑ \" #,##0.00_);\"↓ \" (#,##0.00);\"-\"_);@_)", NumberFormatEngine.ApplyMovementArrowStyle(baseFmt, MovementArrowStyle.AdjacentUpDown).OutputFormat);
            Assert.AreEqual("#,##0.00\" bps\"_);(#,##0.00\" bps\");\"-\"_);@_)", NumberFormatEngine.ApplyBasisPointsDisplaySuffix(baseFmt).OutputFormat);

            // Bidirectional Basis points formula wrap & inverse unwrap
            string toBps = NumberFormatEngine.ConvertFormulaToBasisPoints("=A1/B1", true, out bool already1);
            Assert.IsFalse(already1);
            Assert.AreEqual("=(A1/B1)*_BasisPoint", toBps);

            string repeated = NumberFormatEngine.ConvertFormulaToBasisPoints(toBps, true, out bool already2);
            Assert.IsTrue(already2);
            Assert.AreEqual(toBps, repeated);

            string unwrapped = NumberFormatEngine.ConvertFormulaFromBasisPoints(toBps, true, out bool already3);
            Assert.IsFalse(already3);
            Assert.AreEqual("=A1/B1", unwrapped);

            string toRate = NumberFormatEngine.ConvertFormulaFromBasisPoints("=C1", true, out bool already4);
            Assert.IsFalse(already4);
            Assert.AreEqual("=(C1)/_BasisPoint", toRate);
        }

        [Test]
        public static void ModelQuickAndFinanceStyleCatalogsMatchQ17Q18Q19Spec()
        {
            Assert.AreEqual(27, ModelStyleCatalog.All.Count);
            Assert.IsTrue(ModelStyleCatalog.All.All(s => !s.IncludeNumber && !s.IncludeAlignment && !s.IncludeProtection));

            var title = ModelStyleCatalog.FindByRoleKey("Title");
            var h1 = ModelStyleCatalog.FindByRoleKey("H1");
            var h2 = ModelStyleCatalog.FindByRoleKey("H2");
            var input = ModelStyleCatalog.FindByRoleKey("Input");
            var calc = ModelStyleCatalog.FindByRoleKey("Calculation");
            var linkBook = ModelStyleCatalog.FindByRoleKey("LinkBook");
            var note = ModelStyleCatalog.FindByRoleKey("Note");
            var explanatory = ModelStyleCatalog.FindByRoleKey("Explanatory");
            var wip = ModelStyleCatalog.FindByRoleKey("WIP");
            Assert.AreNear(6.0, title.SizeOffsetPt);
            Assert.AreNear(4.0, h1.SizeOffsetPt);
            Assert.AreNear(2.0, h2.SizeOffsetPt);
            Assert.AreEqual(BorderEdgeStyle.Medium, input.LeftBorder);
            Assert.AreEqual(BorderEdgeStyle.Thin, calc.LeftBorder);
            Assert.AreEqual(BorderEdgeStyle.Thin, calc.RightBorder);
            Assert.AreEqual(BorderEdgeStyle.Double, linkBook.LeftBorder);
            Assert.AreEqual("_Note", note.CompactName);
            Assert.AreEqual("Note", note.UnprefixedName);
            Assert.AreEqual(BorderEdgeStyle.Thin, note.LeftBorder);
            Assert.AreEqual(BorderEdgeStyle.Thin, note.TopBorder);
            Assert.AreEqual(BorderEdgeStyle.Thin, note.BottomBorder);
            Assert.AreEqual(BorderEdgeStyle.Thin, note.RightBorder);
            Assert.AreEqual("_Explanatory", explanatory.CompactName);
            Assert.AreEqual("Explanatory Text", explanatory.UnprefixedName);
            Assert.IsTrue(explanatory.Italic);
            Assert.AreEqual(BorderEdgeStyle.DashedThin, wip.BottomBorder);

            // Prefix resolution & 15 built-in overlapping Excel styles + legacy A_* migration mapping
            Assert.AreEqual("_H1", ModelStyleCatalog.GetStyleNameForPrefix(h1, ModelStyleCatalog.DefaultPrefix));
            Assert.AreEqual("Heading 1", ModelStyleCatalog.GetStyleNameForPrefix(h1, ""));
            Assert.AreEqual("Custom_Heading 1", ModelStyleCatalog.GetStyleNameForPrefix(h1, "Custom_"));

            Assert.AreEqual(15, ModelStyleCatalog.BuiltInOverlappingStyles.Count);
            foreach (string builtInName in new[] { "Title", "Heading 1", "Heading 2", "Heading 3", "Heading 4", "Input", "Output", "Calculation", "Total", "Check Cell", "Note", "Explanatory Text", "Good", "Neutral", "Bad" })
            {
                Assert.IsTrue(ModelStyleCatalog.BuiltInOverlappingStyles.Any(d => d.UnprefixedName == builtInName), "Missing built-in overlap: " + builtInName);
            }
            Assert.IsTrue(ModelStyleCatalog.TryMapLegacyStyleToCompact("A_H1", out string mappedH1) && mappedH1 == "_H1");
            Assert.IsTrue(ModelStyleCatalog.TryMapLegacyStyleToCompact("a_link same", out string mappedLink) && mappedLink == "_Link Same");
            Assert.IsFalse(ModelStyleCatalog.TryMapLegacyStyleToCompact("_Input", out _));
            Assert.IsFalse(ModelStyleCatalog.TryMapLegacyStyleToCompact("Input", out _));

            // 19 Built-in Quick Styles (Q19)
            Assert.AreEqual(19, ModelStyleCatalog.BuiltInQuickStyles.Count);
            Assert.IsTrue(ModelStyleCatalog.BuiltInQuickStyles.Any(q => q.Name == "Normal"));
            Assert.IsTrue(ModelStyleCatalog.BuiltInQuickStyles.Any(q => q.Name == "Explanatory Text"));
            Assert.IsTrue(ModelStyleCatalog.BuiltInQuickStyles.Any(q => q.Name == "Warning Text"));

            // Finance family (__* only; legacy Z_/FF recognition dropped; model names must not be finance styles)
            var fin = FinanceStyleCatalog.DefaultAll;
            Assert.AreEqual(26, fin.Count);
            Assert.IsTrue(fin.All(s => s.Name.StartsWith("__", StringComparison.Ordinal)));
            Assert.IsTrue(ModelStyleCatalog.All.All(s => s.CompactName.StartsWith("_", StringComparison.Ordinal) && !s.CompactName.StartsWith("__", StringComparison.Ordinal)));
            Assert.AreEqual(53, fin.Select(s => s.Name).Concat(ModelStyleCatalog.All.Select(s => s.CompactName)).Distinct(StringComparer.OrdinalIgnoreCase).Count());
            Assert.IsTrue(fin.All(s => s.IncludeNumber && !s.IncludeFont && !s.IncludeAlignment && !s.IncludeBorder && !s.IncludePatterns && !s.IncludeProtection));
            Assert.IsTrue(FinanceStyleCatalog.IsRecognizedFinanceStyleName("__0.00"));
            Assert.IsFalse(FinanceStyleCatalog.IsRecognizedFinanceStyleName("Z_0.00"));
            Assert.IsFalse(FinanceStyleCatalog.IsRecognizedFinanceStyleName("FF 0.00"));
            Assert.IsFalse(FinanceStyleCatalog.IsRecognizedFinanceStyleName("_Input"));
            Assert.IsTrue(FinanceStyleCatalog.FindByName("Z_0.00") == null);
        }

        [Test]
        public static void WorkbookThemeColorsMappingAdoptedProfileXmlAndBackupRoundTrip()
        {
            var profile = ProfileConfig.CreateDefault();
            var fromProf = WorkbookThemeColors.FromProfile(profile);
            Assert.AreEqual(profile.Palette.Primary, ColorPalette.ToHex(fromProf.Accent1));
            Assert.AreEqual(profile.Palette.Accent, ColorPalette.ToHex(fromProf.Accent2));
            Assert.AreEqual(profile.Palette.Ink, ColorPalette.ToHex(fromProf.Dark1));
            Assert.AreEqual(profile.Palette.Paper, ColorPalette.ToHex(fromProf.Light1));
            Assert.AreEqual(profile.ReferenceLinkHex, ColorPalette.ToHex(fromProf.Hyperlink));

            // DrawingML <a:clrScheme> XML parses cleanly with all 12 RGB slots
            string xml = fromProf.BuildDrawingMlColorSchemeXml("OKO & <Test>");
            var doc = new System.Xml.XmlDocument { XmlResolver = null };
            using (var sr = new System.IO.StringReader(xml))
            using (var xr = System.Xml.XmlReader.Create(sr, new System.Xml.XmlReaderSettings { DtdProcessing = System.Xml.DtdProcessing.Prohibit, XmlResolver = null }))
            {
                doc.Load(xr);
            }
            Assert.AreEqual("clrScheme", doc.DocumentElement.LocalName);
            Assert.AreEqual("OKO & <Test>", doc.DocumentElement.GetAttribute("name"));
            Assert.AreEqual(12, doc.SelectNodes("//*[local-name()='srgbClr']").Count);

            // Adopt workbook theme colours: structural Headings/Table/Accents adopt workbook theme,
            // while semantic Good/Bad/Neutral/Input/Links remain readable & recognizable
            var wbTheme = new WorkbookThemeColors
            {
                Dark1 = System.Drawing.Color.FromArgb(0x10, 0x10, 0x20),
                Light1 = System.Drawing.Color.FromArgb(0xFF, 0xFF, 0xFF),
                Dark2 = System.Drawing.Color.FromArgb(0x3B, 0x07, 0x64),
                Light2 = System.Drawing.Color.FromArgb(0xF3, 0xE8, 0xFF),
                Accent1 = System.Drawing.Color.FromArgb(0x6B, 0x21, 0xA8), // purple workbook theme
                Accent2 = System.Drawing.Color.FromArgb(0x0F, 0x76, 0x6E),
                Accent3 = System.Drawing.Color.FromArgb(0xD9, 0x77, 0x06),
                Accent4 = System.Drawing.Color.FromArgb(0xEA, 0x58, 0x0C), // orange Accent4 must NOT make Good orange!
                Accent5 = System.Drawing.Color.FromArgb(0x02, 0x84, 0xC7), // blue Accent5 must NOT make Bad blue!
                Accent6 = System.Drawing.Color.FromArgb(0x64, 0x74, 0x8B),
                Hyperlink = System.Drawing.Color.FromArgb(0x1D, 0x4E, 0xD8),
                FollowedHyperlink = System.Drawing.Color.FromArgb(0x7E, 0x22, 0xCE)
            };
            ProfileConfig adopted = wbTheme.BuildAdoptedProfile(profile);
            Assert.AreEqual("#6B21A8", adopted.Palette.Primary);
            Assert.AreEqual("#0F766E", adopted.Palette.Accent);
            Assert.AreEqual("#101020", adopted.Palette.Ink);
            Assert.AreEqual(profile.Palette.Positive, adopted.Palette.Positive);
            Assert.AreEqual(profile.Palette.Negative, adopted.Palette.Negative);
            Assert.AreEqual(profile.ModelInputHex, adopted.ModelInputHex);
            Assert.AreEqual(profile.NegativeFillHex, adopted.NegativeFillHex);
            Assert.AreEqual(profile.PositiveFillHex, adopted.PositiveFillHex);

            // Backup attribute round-trips all 12 slots losslessly
            string serialized = wbTheme.SerializeToBackupAttribute();
            Assert.IsTrue(WorkbookThemeColors.TryParseBackupAttribute(serialized, out WorkbookThemeColors restored));
            Assert.AreEqual("#6B21A8", ColorPalette.ToHex(restored.Accent1));
            Assert.AreEqual("#7E22CE", ColorPalette.ToHex(restored.FollowedHyperlink));
        }

        [Test]
        public static void DefinedNameCatalogHas29PickerNamesAndQ25Q26Signatures()
        {
            Assert.AreEqual(29, DefinedNameCatalog.PickerNames.Count);
            Assert.IsFalse(DefinedNameCatalog.PickerNames.Any(n => n.Name == "OKO_Tax_Analysis_SearchTerms"));

            // Q26: 6-parameter ETS forecast functions + OKO_Check text check
            var departs = DefinedNameCatalog.FindByName("OKO_Forecast_DepartsFromETS");
            var within = DefinedNameCatalog.FindByName("OKO_Forecast_WithinETSCI");
            Assert.AreEqual(6, departs.Parameters.Length);
            Assert.AreEqual(6, within.Parameters.Length);
            Assert.Contains("FORECAST.ETS.CONFINT", departs.Formula);
            Assert.Contains("FORECAST.ETS.CONFINT", within.Formula);
            Assert.Contains("\"TEXT\"", DefinedNameCatalog.FindByName("OKO_Check").Formula);
            Assert.Contains("ROUND(ABS(second_amount-first_amount),-round_power)=0", DefinedNameCatalog.FindByName("OKO_Check").Formula);

            string pctFormula = DefinedNameCatalog.FindByName("OKO_Percent_Change").Formula;
            Assert.Contains("Positive from Zero", pctFormula);
            Assert.Contains("Zero from Positive", pctFormula);

            // Formula audit hygiene: all parameters are readable snake_case and never collide with A1/R1C1 addresses
            var a1CellRx = new System.Text.RegularExpressions.Regex("^[A-Za-z]{1,3}[0-9]+$");
            foreach (var spec in DefinedNameCatalog.PickerNames)
            {
                foreach (string param in spec.Parameters)
                {
                    Assert.IsFalse(a1CellRx.IsMatch(param), $"Parameter '{param}' on {spec.Name} looks like an A1 cell address.");
                    Assert.IsFalse(string.Equals(param, "r", StringComparison.OrdinalIgnoreCase) || string.Equals(param, "c", StringComparison.OrdinalIgnoreCase),
                        $"Parameter '{param}' on {spec.Name} collides with reserved R1C1 name.");
                    Assert.IsTrue(param == param.ToLowerInvariant(), $"Parameter '{param}' on {spec.Name} should use snake_case.");
                }
            }

            // Q25: OKO_Narrative_Analysis defaults to ALL/ANY and calls OKO_Percent_Change; OKO_Narrative_Movement accepts label
            var narrAnalysis = DefinedNameCatalog.FindByName("OKO_Narrative_Analysis");
            Assert.Contains("\"ALL\"", narrAnalysis.Formula);
            Assert.Contains("OKO_Percent_Change", narrAnalysis.Formula);
            Assert.Contains("Review: from zero", DefinedNameCatalog.FindByName("OKO_SignificantMovement").Formula);
            Assert.AreEqual(7, DefinedNameCatalog.FindByName("OKO_Narrative_Movement").Parameters.Length);

            // Dependency resolution puts OKO_TestThreshold and OKO_Percent_Change before OKO_Narrative_Analysis
            var order = DefinedNameCatalog.ResolveInstallOrder(new[] { "OKO_Narrative_Analysis" });
            int idxThresh = order.FindIndex(x => x.Name == "OKO_TestThreshold");
            int idxPct = order.FindIndex(x => x.Name == "OKO_Percent_Change");
            int idxNarr = order.FindIndex(x => x.Name == "OKO_Narrative_Analysis");
            Assert.IsTrue(idxThresh >= 0 && idxPct >= 0 && idxNarr > idxThresh && idxNarr > idxPct);

            // Cannot uncheck dependency while dependent is selected
            var deps = DefinedNameCatalog.FindSelectedDependents("OKO_TestThreshold", new[] { "OKO_TestThreshold", "OKO_SignificantMovement" });
            Assert.IsTrue(deps.Contains("OKO_SignificantMovement"));

            // _xlfn. / _xlpm. COM normalization
            string comFormula = DefinedNameCatalog.ToExcelComRefersTo(DefinedNameCatalog.FindByName("OKO_SafeDivide").Formula);
            Assert.Contains("_xlfn.LAMBDA(", comFormula);
            Assert.Contains("_xlpm.numerator", comFormula);
            Assert.Contains("_xlfn.ISOMITTED(", comFormula);
        }

        [Test]
        public static void FormulaTransformerHandlesPrefixRemovalCollisionsAndInliningGuards()
        {
            string formula = "=IF(A1=\"OKO_SafeDivide\", OKO_SafeDivide(B1, C1), 0)";
            Assert.IsTrue(FormulaTransformer.FormulaReferencesIdentifier(formula, "OKO_SafeDivide"));
            string renamed = FormulaTransformer.ReplaceIdentifierInFormula(formula, "OKO_SafeDivide", "SafeDivide");
            Assert.AreEqual("=IF(A1=\"OKO_SafeDivide\", SafeDivide(B1, C1), 0)", renamed);

            var proposals = FormulaTransformer.ProposeStripOkoPrefix(
                new[] { "OKO_SafeDivide", "OKO_ETR" },
                new[] { "OKO_SafeDivide", "OKO_ETR", "ETR" });
            Assert.IsFalse(proposals.First(p => p.OldName == "OKO_SafeDivide").HasCollision);
            Assert.IsTrue(proposals.First(p => p.OldName == "OKO_ETR").HasCollision);

            var installed = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "OKO_SafeDivide", DefinedNameCatalog.FindByName("OKO_SafeDivide").Formula }
            };
            var inlined = FormulaTransformer.TryInlineLibraryCalls("=OKO_SafeDivide(A1,B1,0)", installed);
            Assert.IsTrue(inlined.Success);
            Assert.DoesNotContain("OKO_SafeDivide", inlined.InlinedFormula);
            Assert.Contains("LAMBDA(numerator,denominator,[fallback]", inlined.InlinedFormula);

            // Q29: Structured reference involving library name is rejected
            var badStruct = FormulaTransformer.TryInlineLibraryCalls("=SUM(Table1[OKO_SafeDivide])", installed);
            Assert.IsFalse(badStruct.Success);
        }

        [Test]
        public static void ReferenceFormatterQuotesSheetsEscapesApostrophesAndRejectsMultiArea()
        {
            Assert.AreEqual("'O''Brien Summary'!A1:B10", ReferenceFormatter.FormatSingleAreaReference("O'Brien Summary", "$A$1:$B$10", asFormula: false));
            Assert.AreEqual("='Model Sheet'!C2", ReferenceFormatter.FormatSingleAreaReference("Model Sheet", "$C$2", asFormula: true));
            string localUrl = ReferenceFormatter.BuildWorkbookRangeUrl(@"C:\Models\FY26 Forecast.xlsx", "O'Brien Summary", "$A$1:$B$10");
            Assert.IsTrue(localUrl.StartsWith("file:///", StringComparison.Ordinal));
            Assert.AreEqual("C:/Models/FY26%20Forecast.xlsx#'O''Brien%20Summary'!A1:B10", localUrl.Substring("file:///".Length));
            Assert.AreEqual("https://contoso.sharepoint.com/sites/Finance/Shared%20Documents/Model.xlsx#'O''Brien%20Summary'!A1:B10",
                ReferenceFormatter.BuildWorkbookRangeUrl("https://contoso.sharepoint.com/sites/Finance/Shared Documents/Model.xlsx", "O'Brien Summary", "$A$1:$B$10"));

            bool threw = false;
            try
            {
                ReferenceFormatter.FormatSheetCellReference("Model Sheet", new[] { "$C$2", "$E$4:$F$8" }, asFormula: true);
            }
            catch (ArgumentException)
            {
                threw = true;
            }
            Assert.IsTrue(threw);
        }

        [Test]
        public static void ReferenceFormatterSupportsOptionalQuotesAndMultiAreaMultiSheet()
        {
            // Single quotes ON (default) vs OFF for plain text references
            Assert.AreEqual("'O''Brien Summary'!A1:B10", ReferenceFormatter.FormatSingleAreaReference("O'Brien Summary", "$A$1:$B$10", asFormula: false, quoteSheetName: true));
            Assert.AreEqual("O'Brien Summary!A1:B10", ReferenceFormatter.FormatSingleAreaReference("O'Brien Summary", "$A$1:$B$10", asFormula: false, quoteSheetName: false));
            Assert.AreEqual("Sheet1!B2:C5", ReferenceFormatter.FormatSingleAreaReference("Sheet1", "$B$2:$C$5", asFormula: false, quoteSheetName: false));

            // Formula references always keep Excel-valid single quoting even when quoteSheetName is false
            Assert.AreEqual("='Model Sheet'!C2", ReferenceFormatter.FormatSingleAreaReference("Model Sheet", "$C$2", asFormula: true, quoteSheetName: false));

            // Multi-area on one sheet repeats the sheet name on every area
            Assert.AreEqual("'Sheet1'!A1:B3, 'Sheet1'!D5", ReferenceFormatter.FormatMultiAreaReference("Sheet1", new[] { "$A$1:$B$3", "$D$5" }, quoteSheetName: true));
            Assert.AreEqual("Sheet1!A1:B3, Sheet1!D5", ReferenceFormatter.FormatMultiAreaReference("Sheet1", new[] { "$A$1:$B$3", "$D$5" }, quoteSheetName: false));
            Assert.AreEqual("Sheet1!A1:B3, Sheet1!D5", ReferenceFormatter.FormatMultiAreaReference("Sheet1", new[] { "$A$1:$B$3,$D$5" }, quoteSheetName: false));

            // Grouped multi-sheet + multi-area repeats each sheet name per area in order
            Assert.AreEqual("'Jan'!A1:B3, 'Jan'!D5, 'Feb'!A1:B3, 'Feb'!D5",
                ReferenceFormatter.FormatMultiAreaReference(new[] { "Jan", "Feb" }, new[] { "$A$1:$B$3", "$D$5" }, quoteSheetName: true));
            Assert.AreEqual("Jan!A1:B3, Jan!D5, Feb!A1:B3, Feb!D5",
                ReferenceFormatter.FormatMultiAreaReference(new[] { "Jan", "Feb" }, new[] { "$A$1:$B$3", "$D$5" }, quoteSheetName: false));

            // SettingsStore defaults ExcelQuoteSheetNameInReference to true and persists false cleanly
            string tempDir = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "okely-quote-ref-" + Guid.NewGuid().ToString("N"));
            try
            {
                var store = new SettingsStore(tempDir);
                var settings = store.Load();
                Assert.IsTrue(settings.ExcelQuoteSheetNameInReference);
                settings.ExcelQuoteSheetNameInReference = false;
                store.Save(settings);
                Assert.IsFalse(store.Load().ExcelQuoteSheetNameInReference);
            }
            finally
            {
                try { System.IO.Directory.Delete(tempDir, true); } catch { }
            }
        }

        [Test]
        public static void ConditionalFormatCycleAndReadableScaleFillsMatchFiveStepOrderAndContrast()
        {
            // Expected 5-step cycle:
            // 0: +Green / -Red
            // 1: +Green / -Green
            // 2: +Red   / -Red
            // 3: +Red   / -Green
            // 4: Clear (Off), then wrap back to 0
            int step1 = ConditionalFormatCycle.NextMode(-1);
            Assert.AreEqual(ConditionalFormatCycle.ModePosGreenNegRed, step1);
            ConditionalFormatCycle.GetPolarity(step1, out bool p0, out bool n0);
            Assert.IsTrue(p0 && !n0);
            Assert.AreEqual(step1, ConditionalFormatCycle.DetectMode(p0, n0));

            int step2 = ConditionalFormatCycle.NextMode(step1);
            Assert.AreEqual(ConditionalFormatCycle.ModeBothGreen, step2);
            ConditionalFormatCycle.GetPolarity(step2, out bool p1, out bool n1);
            Assert.IsTrue(p1 && n1);
            Assert.AreEqual(step2, ConditionalFormatCycle.DetectMode(p1, n1));

            int step3 = ConditionalFormatCycle.NextMode(step2);
            Assert.AreEqual(ConditionalFormatCycle.ModeBothRed, step3);
            ConditionalFormatCycle.GetPolarity(step3, out bool p2, out bool n2);
            Assert.IsTrue(!p2 && !n2);
            Assert.AreEqual(step3, ConditionalFormatCycle.DetectMode(p2, n2));

            int step4 = ConditionalFormatCycle.NextMode(step3);
            Assert.AreEqual(ConditionalFormatCycle.ModePosRedNegGreen, step4);
            ConditionalFormatCycle.GetPolarity(step4, out bool p3, out bool n3);
            Assert.IsTrue(!p3 && n3);
            Assert.AreEqual(step4, ConditionalFormatCycle.DetectMode(p3, n3));

            int step5 = ConditionalFormatCycle.NextMode(step4);
            Assert.AreEqual(ConditionalFormatCycle.ModeClear, step5);
            Assert.AreEqual(ConditionalFormatCycle.ModePosGreenNegRed, ConditionalFormatCycle.NextMode(-1));

            Assert.Contains("AGGREGATE(5,6,$E$2:$E$5)", ConditionalFormatCycle.BuildColorScaleMinFormula("$E$2:$E$5"));
            Assert.Contains("AGGREGATE(4,6,$E$2:$E$5)", ConditionalFormatCycle.BuildColorScaleMaxFormula("$E$2:$E$5"));

            // Readable scale fills maintain >= 7.0:1 WCAG contrast against dark text while preserving green/red hues
            var neutral = ColorPalette.CreateNeutralDefault();
            var neutralInk = neutral.GetColor(SwatchKind.Ink);
            var greenFill = ColorPalette.EnsureReadableScaleFill(neutral.GetColor(SwatchKind.Positive), neutralInk, 7.0);
            var redFill = ColorPalette.EnsureReadableScaleFill(neutral.GetColor(SwatchKind.Negative), neutralInk, 7.0);
            Assert.IsTrue(ColorPalette.ContrastRatio(greenFill, neutralInk) >= 6.95);
            Assert.IsTrue(ColorPalette.ContrastRatio(greenFill, System.Drawing.Color.Black) >= 6.95);
            Assert.IsTrue(ColorPalette.ContrastRatio(redFill, neutralInk) >= 6.95);
            Assert.IsTrue(ColorPalette.ContrastRatio(redFill, System.Drawing.Color.Black) >= 6.95);
            Assert.IsTrue(greenFill.G > greenFill.R && greenFill.G > greenFill.B);
            Assert.IsTrue(redFill.R > redFill.G && redFill.R > redFill.B);
        }

        [Test]
        public static void FinanceSilentDistinctFormatsAndSetupModeRoundTrip()
        {
            // Finance Styles catalog remains strictly 26 __* styles
            Assert.AreEqual(26, FinanceStyleCatalog.Build("$").Count);

            var distinct = FinanceStyleCatalog.BuildDistinctNumberFormats("$");
            Assert.AreEqual(49, distinct.Count);
            Assert.IsFalse(distinct.Any(f => string.Equals(f, "General", StringComparison.OrdinalIgnoreCase)));
            Assert.AreEqual(distinct.Count, distinct.Distinct(StringComparer.Ordinal).Count());
            Assert.IsTrue(distinct.Contains("yyyy-mm-dd"));
            Assert.IsTrue(distinct.Any(f => f.Contains("\"m\"") && f.Contains("\"$\"")));

            // Verify all 28 requested Ctrl+1 Silent formats (14 monochrome + 14 4-section coloured, including b and bn) are registered with OKO _) padding
            string[] expectedSilentFormats =
            {
                "#,##0.00%_);(#,##0.00%);\"-\"_);@_)",
                "#,##0%_);(#,##0%);\"-\"_);@_)",
                "#,##0.00_);(#,##0.00);\"-\"_);@_)",
                "#,##0_);(#,##0);\"-\"_);@_)",
                "#,##0.00,\"k\"_);(#,##0.00,\"k\");\"-\"_);@_)",
                "#,##0,\"k\"_);(#,##0,\"k\");\"-\"_);@_)",
                "#,##0.00,,\"m\"_);(#,##0.00,,\"m\");\"-\"_);@_)",
                "#,##0,,\"m\"_);(#,##0,,\"m\");\"-\"_);@_)",
                "#,##0.00,,,\"b\"_);(#,##0.00,,,\"b\");\"-\"_);@_)",
                "#,##0,,,\"b\"_);(#,##0,,,\"b\");\"-\"_);@_)",
                "#,##0.00,,,\"bn\"_);(#,##0.00,,,\"bn\");\"-\"_);@_)",
                "#,##0.0,,,\"bn\"_);(#,##0.0,,,\"bn\");\"-\"_);@_)",
                "#,##0,,,\"bn\"_);(#,##0,,,\"bn\");\"-\"_);@_)",
                "#,##0.0000_);(#,##0.0000);\"-\"_);@_)",
                "[Black]#,##0.00%_);[Red](#,##0.00%);[Black]\"-\"_);[Magenta]@_)",
                "[Black]#,##0%_);[Red](#,##0%);[Black]\"-\"_);[Magenta]@_)",
                "[Black]#,##0.00_);[Red](#,##0.00);[Black]\"-\"_);[Magenta]@_)",
                "[Black]#,##0_);[Red](#,##0);[Black]\"-\"_);[Magenta]@_)",
                "[Black]#,##0.00,\"k\"_);[Red](#,##0.00,\"k\");[Black]\"-\"_);[Magenta]@_)",
                "[Black]#,##0,\"k\"_);[Red](#,##0,\"k\");[Black]\"-\"_);[Magenta]@_)",
                "[Black]#,##0.00,,\"m\"_);[Red](#,##0.00,,\"m\");[Black]\"-\"_);[Magenta]@_)",
                "[Black]#,##0,,\"m\"_);[Red](#,##0,,\"m\");[Black]\"-\"_);[Magenta]@_)",
                "[Black]#,##0.00,,,\"b\"_);[Red](#,##0.00,,,\"b\");[Black]\"-\"_);[Magenta]@_)",
                "[Black]#,##0,,,\"b\"_);[Red](#,##0,,,\"b\");[Black]\"-\"_);[Magenta]@_)",
                "[Black]#,##0.00,,,\"bn\"_);[Red](#,##0.00,,,\"bn\");[Black]\"-\"_);[Magenta]@_)",
                "[Black]#,##0.0,,,\"bn\"_);[Red](#,##0.0,,,\"bn\");[Black]\"-\"_);[Magenta]@_)",
                "[Black]#,##0,,,\"bn\"_);[Red](#,##0,,,\"bn\");[Black]\"-\"_);[Magenta]@_)",
                "[Black]#,##0.0000_);[Red](#,##0.0000);[Black]\"-\"_);[Magenta]@_)"
            };
            foreach (string fmt in expectedSilentFormats)
            {
                Assert.IsTrue(distinct.Contains(fmt), "Missing expected Finance Silent format: " + fmt);
                Assert.AreEqual(4, NumberFormatEngine.SplitSections(fmt).Count);
                Assert.IsTrue(NumberFormatEngine.IsSafeNumericFormat(fmt, out _), "Format must remain ribbon-transformable: " + fmt);
            }

            // Toggling Zero display on a 4-section coloured format preserves [Black] on section 3 and [Magenta]@_) on section 4
            var zeroRes = NumberFormatEngine.SetZeroDisplayMode("[Black]#,##0.00_);[Red](#,##0.00);[Black]\"-\"_);[Magenta]@_)", ZeroDisplayMode.Nil);
            Assert.IsFalse(zeroRes.Skipped);
            Assert.AreEqual("[Black]#,##0.00_);[Red](#,##0.00);[Black]\"nil\"_);[Magenta]@_)", zeroRes.OutputFormat);

            var gbp = FinanceStyleCatalog.BuildDistinctNumberFormats("£");
            Assert.AreEqual(49, gbp.Count);
            Assert.IsTrue(gbp.Any(f => f.Contains("\"£\"")));

            Assert.AreEqual(FinanceFormatSetupMode.Ask, FinanceStyleCatalog.ParseSetupMode(null));
            Assert.AreEqual(FinanceFormatSetupMode.Ask, FinanceStyleCatalog.ParseSetupMode(""));
            Assert.AreEqual(FinanceFormatSetupMode.Ask, FinanceStyleCatalog.ParseSetupMode("unknown"));
            Assert.AreEqual(FinanceFormatSetupMode.SilentNumberFormats, FinanceStyleCatalog.ParseSetupMode("Silent"));
            Assert.AreEqual(FinanceFormatSetupMode.FinanceStyles, FinanceStyleCatalog.ParseSetupMode("Styles"));
            Assert.AreEqual(FinanceFormatSetupMode.FormatSelectionOnly, FinanceStyleCatalog.ParseSetupMode("FormatOnly"));

            foreach (FinanceFormatSetupMode mode in new[]
            {
                FinanceFormatSetupMode.Ask,
                FinanceFormatSetupMode.SilentNumberFormats,
                FinanceFormatSetupMode.FinanceStyles,
                FinanceFormatSetupMode.FormatSelectionOnly
            })
            {
                string token = FinanceStyleCatalog.ToPersistedModeToken(mode);
                Assert.AreEqual(mode, FinanceStyleCatalog.ParseSetupMode(token));
            }

            string tempDir = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "okely-fin-mode-" + Guid.NewGuid().ToString("N"));
            try
            {
                var store = new SettingsStore(tempDir);
                var settings = store.Load();
                Assert.AreEqual(string.Empty, settings.ExcelFinanceFormatMode);
                settings.ExcelFinanceFormatMode = FinanceStyleCatalog.ToPersistedModeToken(FinanceFormatSetupMode.SilentNumberFormats);
                store.Save(settings);
                var reloaded = store.Load();
                Assert.AreEqual(FinanceFormatSetupMode.SilentNumberFormats, FinanceStyleCatalog.ParseSetupMode(reloaded.ExcelFinanceFormatMode));
            }
            finally
            {
                try { System.IO.Directory.Delete(tempDir, true); } catch { }
            }

            // Verify OKO_ and legacy Okely_ prefix stripping and library alias recognition
            Assert.IsTrue(DefinedNameCatalog.IsLibraryNameOrLegacyAlias("OKO_ETR"));
            Assert.IsTrue(DefinedNameCatalog.IsLibraryNameOrLegacyAlias("Okely_ETR"));
            Assert.IsFalse(DefinedNameCatalog.IsLibraryNameOrLegacyAlias("Unrelated_Custom_Name"));
            var proposals = FormulaTransformer.ProposeStripOkoPrefix(
                new[] { "OKO_ETR", "Okely_Check" },
                new[] { "OKO_ETR", "Okely_Check" });
            Assert.AreEqual(2, proposals.Count);
            Assert.AreEqual("ETR", proposals[0].ProposedName);
            Assert.AreEqual("Check", proposals[1].ProposedName);
            Assert.IsFalse(proposals[0].HasCollision || proposals[1].HasCollision);
        }

        [Test]
        public static void PercentCyclePreservesColoursNegativesAndStripsCurrencyScale()
        {
            Assert.IsFalse(NumberFormatEngine.IsPercentFormat("General"));
            Assert.IsFalse(NumberFormatEngine.IsPercentFormat("#,##0.00_);(#,##0.00);\"-\"_);@_)"));
            Assert.IsFalse(NumberFormatEngine.IsPercentFormat("yyyy-mm-dd"));
            Assert.IsFalse(NumberFormatEngine.IsPercentFormat("@"));
            Assert.IsTrue(NumberFormatEngine.IsPercentFormat("0%"));
            Assert.IsTrue(NumberFormatEngine.IsPercentFormat("#,##0.00%_);(#,##0.00%);\"-\"_);@_)"));

            // Next target & label cycle: non-percent/General -> 2dp -> 0dp -> 1dp -> 2dp
            Assert.AreEqual(2, NumberFormatEngine.GetNextPercentDecimalTarget(new[] { "General" }));
            Assert.AreEqual("Percent (.00%)", NumberFormatEngine.GetNextPercentLabel(new[] { "General" }));
            Assert.AreEqual(2, NumberFormatEngine.GetNextPercentDecimalTarget(new[] { "#,##0.00" }));
            Assert.AreEqual(0, NumberFormatEngine.GetNextPercentDecimalTarget(new[] { "#,##0.00%_);(#,##0.00%);\"-\"_);@_)" }));
            Assert.AreEqual("Percent (0%)", NumberFormatEngine.GetNextPercentLabel(new[] { "#,##0.00%_);(#,##0.00%);\"-\"_);@_)" }));
            Assert.AreEqual(1, NumberFormatEngine.GetNextPercentDecimalTarget(new[] { "#,##0%_);(#,##0%);\"-\"_);@_)" }));
            Assert.AreEqual("Percent (.0%)", NumberFormatEngine.GetNextPercentLabel(new[] { "#,##0%_);(#,##0%);\"-\"_);@_)" }));
            Assert.AreEqual(2, NumberFormatEngine.GetNextPercentDecimalTarget(new[] { "#,##0.0%_);(#,##0.0%);\"-\"_);@_)" }));
            Assert.AreEqual("Percent (.00%)", NumberFormatEngine.GetNextPercentLabel(new[] { "#,##0.0%_);(#,##0.0%);\"-\"_);@_)" }));
            Assert.AreEqual(2, NumberFormatEngine.GetNextPercentDecimalTarget(new[] { "#,##0.00%", "General" }));

            // General -> 4-section accounting percent
            var fromGen = NumberFormatEngine.ApplyPercentStyle("General", 2);
            Assert.IsFalse(fromGen.Skipped);
            Assert.AreEqual("#,##0.00%_);(#,##0.00%);\"-\"_);@_)", fromGen.OutputFormat);
            Assert.AreEqual("#,##0%_);(#,##0%);\"-\"_);@_)", NumberFormatEngine.ApplyPercentStyle(fromGen.OutputFormat, 0).OutputFormat);
            Assert.AreEqual("#,##0.0%_);(#,##0.0%);\"-\"_);@_)", NumberFormatEngine.ApplyPercentStyle("#,##0%_);(#,##0%);\"-\"_);@_)", 1).OutputFormat);

            // Coloured 4-section format preserves colours and zero/text sections
            var fromColoured = NumberFormatEngine.ApplyPercentStyle("[Black]#,##0.00_);[Red](#,##0.00);[Black]\"-\"_);[Magenta]@_)", 2);
            Assert.AreEqual("[Black]#,##0.00%_);[Red](#,##0.00%);[Black]\"-\"_);[Magenta]@_)", fromColoured.OutputFormat);

            // Scaled currency strips $ and scaling commas/suffix cleanly
            var fromCurrScaled = NumberFormatEngine.ApplyPercentStyle("\"$\"#,##0.00,,\"m\"_);(\"$\"#,##0.00,,\"m\");\"-\"_);@_)", 2);
            Assert.AreEqual("#,##0.00%_);(#,##0.00%);\"-\"_);@_)", fromCurrScaled.OutputFormat);

            // Preserves adjacent-minus negative style and nil zero display
            var fromMinusNil = NumberFormatEngine.ApplyPercentStyle("#,##0.00_);-#,##0.00;\"nil\"_);@_)", 0);
            Assert.AreEqual("#,##0%_);-#,##0%;\"nil\"_);@_)", fromMinusNil.OutputFormat);

            // Single-section percent upgrades cleanly to 4-section accounting percent
            var fromBuiltInPct = NumberFormatEngine.ApplyPercentStyle("0.00%", 0);
            Assert.AreEqual("#,##0%_);(#,##0%);\"-\"_);@_)", fromBuiltInPct.OutputFormat);

            // Non-numeric formats are safely skipped
            Assert.IsTrue(NumberFormatEngine.ApplyPercentStyle("yyyy-mm-dd", 2).Skipped);
            Assert.IsTrue(NumberFormatEngine.ApplyPercentStyle("@", 2).Skipped);
        }
    }
}
