using System;
using System.Collections.Generic;
using System.Linq;
using OkelyOffice.Core.Excel;

namespace OkelyOffice.Tests
{
    public static class ExcelCoreTests
    {
        [Test]
        public static void ScalingCyclesThroughSuffixNoSuffixAndUnscaled()
        {
            string start = "#,##0;(#,##0);\"-\"_-;@";

            // Step 1: unscaled -> Millions with visible "m"
            var next1 = NumberFormatEngine.DetermineNextScaleState(new[] { start }, ScaleUnit.Millions);
            Assert.AreEqual(ScaleUnit.Millions, next1.Item1);
            Assert.IsTrue(next1.Item2);
            var step1 = NumberFormatEngine.ApplyScale(start, next1.Item1, next1.Item2);
            Assert.AreEqual("#,##0,,\"m\";(#,##0,,\"m\");\"-\"_-;@", step1.OutputFormat);

            // Step 2: Millions with suffix -> Millions with no suffix (headed column)
            var next2 = NumberFormatEngine.DetermineNextScaleState(new[] { step1.OutputFormat }, ScaleUnit.Millions);
            Assert.AreEqual(ScaleUnit.Millions, next2.Item1);
            Assert.IsFalse(next2.Item2);
            var step2 = NumberFormatEngine.ApplyScale(step1.OutputFormat, next2.Item1, next2.Item2);
            Assert.AreEqual("#,##0,,;(#,##0,,);\"-\"_-;@", step2.OutputFormat);

            // Step 3: Millions no suffix -> Unscaled
            var next3 = NumberFormatEngine.DetermineNextScaleState(new[] { step2.OutputFormat }, ScaleUnit.Millions);
            Assert.AreEqual(ScaleUnit.None, next3.Item1);
            var step3 = NumberFormatEngine.ApplyScale(step2.OutputFormat, next3.Item1, next3.Item2);
            Assert.AreEqual(start, step3.OutputFormat);
        }

        [Test]
        public static void DecimalsCycleAndPreserveCustomSectionsAndColors()
        {
            Assert.AreEqual(1, NumberFormatEngine.GetNextDecimalTarget(new[] { "#,##0" }));
            Assert.AreEqual(2, NumberFormatEngine.GetNextDecimalTarget(new[] { "#,##0.0" }));
            Assert.AreEqual(0, NumberFormatEngine.GetNextDecimalTarget(new[] { "#,##0.00" }));
            Assert.AreEqual(2, NumberFormatEngine.GetNextDecimalTarget(new[] { "General" }));
            Assert.AreEqual(2, NumberFormatEngine.GetNextDecimalTarget(new[] { "#,##0", "#,##0.00" }));

            // Surgical precision change preserving [Blue], [Red], currency, zero section, and text section
            string custom = "[Blue]$#,##0;[Red]($#,##0);\"nil\";\"Text: \"@";
            var updated = NumberFormatEngine.SetDecimalPlaces(custom, 2);
            Assert.IsTrue(updated.Changed);
            Assert.AreEqual("[Blue]$#,##0.00;[Red]($#,##0.00);\"nil\";\"Text: \"@", updated.OutputFormat);
        }

        [Test]
        public static void DateFormatIsSafelySkippedByNumericMutators()
        {
            var res = NumberFormatEngine.SetDecimalPlaces("yyyy-mm-dd", 2);
            Assert.IsTrue(res.Skipped);
            Assert.AreEqual("yyyy-mm-dd", res.OutputFormat);
        }

        [Test]
        public static void NegativesCurrencyZerosDrCrArrowsAndBpsWorkCorrectly()
        {
            // Negatives cycle
            string baseFmt = "#,##0.00;-#,##0.00;\"-\"_-;@";
            var paren = NumberFormatEngine.ApplyNegativeStyle(baseFmt, NegativeStyle.Parentheses);
            Assert.AreEqual(NegativeStyle.Parentheses, NumberFormatEngine.DetectNegativeStyle(paren.OutputFormat));
            var adj = NumberFormatEngine.ApplyNegativeStyle(paren.OutputFormat, NegativeStyle.AdjacentMinus);
            Assert.AreEqual(NegativeStyle.AdjacentMinus, NumberFormatEngine.DetectNegativeStyle(adj.OutputFormat));
            var left = NumberFormatEngine.ApplyNegativeStyle(adj.OutputFormat, NegativeStyle.LeftAlignedMinus);
            Assert.AreEqual(NegativeStyle.LeftAlignedMinus, NumberFormatEngine.DetectNegativeStyle(left.OutputFormat));

            // Currency cycle
            var currAdj = NumberFormatEngine.ApplyCurrencyStyle(baseFmt, CurrencyStyle.Adjacent, "$");
            Assert.AreEqual(CurrencyStyle.Adjacent, NumberFormatEngine.DetectCurrencyStyle(currAdj.OutputFormat));
            var currLeft = NumberFormatEngine.ApplyCurrencyStyle(currAdj.OutputFormat, CurrencyStyle.LeftAligned, "$");
            Assert.AreEqual(CurrencyStyle.LeftAligned, NumberFormatEngine.DetectCurrencyStyle(currLeft.OutputFormat));
            var currNone = NumberFormatEngine.ApplyCurrencyStyle(currLeft.OutputFormat, CurrencyStyle.None, "$");
            Assert.AreEqual(CurrencyStyle.None, NumberFormatEngine.DetectCurrencyStyle(currNone.OutputFormat));

            // Zeros modes & Mixed detection
            var zDash = NumberFormatEngine.SetZeroDisplayMode(baseFmt, ZeroDisplayMode.Dash);
            var zNil = NumberFormatEngine.SetZeroDisplayMode(baseFmt, ZeroDisplayMode.Nil);
            var zBlank = NumberFormatEngine.SetZeroDisplayMode(baseFmt, ZeroDisplayMode.Blank);
            var zZero = NumberFormatEngine.SetZeroDisplayMode(baseFmt, ZeroDisplayMode.Zero);
            Assert.AreEqual(ZeroDisplayMode.Dash, NumberFormatEngine.DetectZeroModeSingle(zDash.OutputFormat));
            Assert.AreEqual(ZeroDisplayMode.Nil, NumberFormatEngine.DetectZeroModeSingle(zNil.OutputFormat));
            Assert.AreEqual(ZeroDisplayMode.Blank, NumberFormatEngine.DetectZeroModeSingle(zBlank.OutputFormat));
            Assert.AreEqual(ZeroDisplayMode.Zero, NumberFormatEngine.DetectZeroModeSingle(zZero.OutputFormat));
            Assert.AreEqual(ZeroDisplayMode.Mixed, NumberFormatEngine.DetectZeroMode(new[] { zDash.OutputFormat, zNil.OutputFormat }));

            // DR/CR and Arrows
            var drcr = NumberFormatEngine.ApplyDebitCreditStyle(baseFmt, DebitCreditStyle.AdjacentDrCr);
            Assert.AreEqual(DebitCreditStyle.AdjacentDrCr, NumberFormatEngine.DetectDebitCreditStyle(drcr.OutputFormat));
            var arrow = NumberFormatEngine.ApplyMovementArrowStyle(baseFmt, MovementArrowStyle.LeftAlignedUpDown);
            Assert.AreEqual(MovementArrowStyle.LeftAlignedUpDown, NumberFormatEngine.DetectMovementArrowStyle(arrow.OutputFormat));

            // Basis points formula helper
            Assert.AreEqual("=(A1/B1)*_BasisPoint", NumberFormatEngine.ConvertFormulaToBasisPoints("=A1/B1", useBasisPointConstant: true));
            Assert.AreEqual("=(A1/B1)*10000", NumberFormatEngine.ConvertFormulaToBasisPoints("=A1/B1", useBasisPointConstant: false));
        }

        [Test]
        public static void ModelAndFinanceStyleCatalogCountsAndFlagsMatchSpec()
        {
            Assert.AreEqual(25, ModelStyleCatalog.All.Count);
            Assert.IsTrue(ModelStyleCatalog.All.All(s => !s.IncludeNumber && !s.IncludeAlignment && !s.IncludeProtection));
            Assert.NotNull(ModelStyleCatalog.All.FirstOrDefault(s => s.CompactName == "A_H1"));
            Assert.NotNull(ModelStyleCatalog.All.FirstOrDefault(s => s.CompactName == "A_Input"));
            Assert.NotNull(ModelStyleCatalog.All.FirstOrDefault(s => s.CompactName == "A_WIP"));

            var fin = FinanceStyleCatalog.DefaultAll;
            Assert.AreEqual(26, fin.Count);
            Assert.IsTrue(fin.All(s => s.Name.StartsWith("Z_", StringComparison.Ordinal)));
            Assert.IsTrue(fin.All(s => s.IncludeNumber && !s.IncludeFont && !s.IncludeAlignment && !s.IncludeBorder && !s.IncludePatterns && !s.IncludeProtection));
        }

        [Test]
        public static void DefinedNameCatalogHas29PickerNamesPlusSeparateTaxReviewAndDependencyGraph()
        {
            Assert.AreEqual(29, DefinedNameCatalog.PickerNames.Count);
            Assert.IsFalse(DefinedNameCatalog.PickerNames.Any(n => n.Name == "Okely_Tax_Analysis_SearchTerms"));
            Assert.AreEqual("Okely_Tax_Analysis_SearchTerms", DefinedNameCatalog.TaxReviewFunction.Name);

            // Dependency resolution puts Okely_TestThreshold before Okely_Narrative_Analysis
            var order = DefinedNameCatalog.ResolveInstallOrder(new[] { "Okely_Narrative_Analysis" });
            int idxThresh = order.FindIndex(x => x.Name == "Okely_TestThreshold");
            int idxPct = order.FindIndex(x => x.Name == "Okely_Percent_Change");
            int idxNarr = order.FindIndex(x => x.Name == "Okely_Narrative_Analysis");
            Assert.IsTrue(idxThresh >= 0 && idxPct >= 0 && idxNarr > idxThresh && idxNarr > idxPct);

            // Cannot uncheck dependency while dependent is selected
            var deps = DefinedNameCatalog.FindSelectedDependents("Okely_TestThreshold", new[] { "Okely_TestThreshold", "Okely_SignificantMovement" });
            Assert.IsTrue(deps.Contains("Okely_SignificantMovement"));

            // _xlfn. / _xlpm. COM normalization
            string comFormula = DefinedNameCatalog.ToExcelComRefersTo(DefinedNameCatalog.FindByName("Okely_SafeDivide").Formula);
            Assert.Contains("_xlfn.LAMBDA(", comFormula);
            Assert.Contains("_xlpm.num", comFormula);
            Assert.Contains("_xlfn.ISOMITTED(", comFormula);
        }

        [Test]
        public static void FormulaTransformerHandlesPrefixRemovalCollisionsAndInlining()
        {
            // String literals must never be rewritten
            string formula = "=IF(A1=\"Okely_SafeDivide\", Okely_SafeDivide(B1, C1), 0)";
            Assert.IsTrue(FormulaTransformer.FormulaReferencesIdentifier(formula, "Okely_SafeDivide"));
            string renamed = FormulaTransformer.ReplaceIdentifierInFormula(formula, "Okely_SafeDivide", "SafeDivide");
            Assert.AreEqual("=IF(A1=\"Okely_SafeDivide\", SafeDivide(B1, C1), 0)", renamed);

            // Collision check
            var proposals = FormulaTransformer.ProposeStripOkelyPrefix(
                new[] { "Okely_SafeDivide", "Okely_ETR" },
                new[] { "Okely_SafeDivide", "Okely_ETR", "ETR" });
            Assert.IsFalse(proposals.First(p => p.OldName == "Okely_SafeDivide").HasCollision);
            Assert.IsTrue(proposals.First(p => p.OldName == "Okely_ETR").HasCollision);

            // Inline standalone formula
            var installed = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "Okely_SafeDivide", DefinedNameCatalog.FindByName("Okely_SafeDivide").Formula }
            };
            var inlined = FormulaTransformer.TryInlineLibraryCalls("=Okely_SafeDivide(A1,B1,0)", installed);
            Assert.IsTrue(inlined.Success);
            Assert.DoesNotContain("Okely_SafeDivide", inlined.InlinedFormula);
            Assert.Contains("LAMBDA(num,den,[fallback]", inlined.InlinedFormula);
        }

        [Test]
        public static void ReferenceFormatterQuotesSheetsEscapesApostrophesAndFormatsFormulas()
        {
            Assert.AreEqual("'O''Brien Summary'!A1:B10", ReferenceFormatter.FormatSheetCellReference("O'Brien Summary", new[] { "$A$1:$B$10" }, asFormula: false));
            Assert.AreEqual("='Model Sheet'!C2,'Model Sheet'!E4:F8", ReferenceFormatter.FormatSheetCellReference("Model Sheet", new[] { "$C$2", "$E$4:$F$8" }, asFormula: true));
        }

        [Test]
        public static void TaxReviewCatalogContains63ValidRegexesCoveringKeyAustralianTaxTerms()
        {
            Assert.AreEqual(63, TaxReviewCatalog.DefaultRows.Count);
            foreach (var row in TaxReviewCatalog.DefaultRows)
            {
                Assert.IsTrue(!string.IsNullOrWhiteSpace(row.Category));
                Assert.IsTrue(!string.IsNullOrWhiteSpace(row.SearchRoot));
                Assert.IsTrue(!string.IsNullOrWhiteSpace(row.RegexPattern));
                Assert.IsTrue(!string.IsNullOrWhiteSpace(row.Reason));
                var rx = new System.Text.RegularExpressions.Regex(row.RegexPattern, System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                Assert.NotNull(rx);
            }

            string sample = "AASB 16 ROU lease depreciation, FBT meal entertainment, TOFA unrealised FX, and black-hole s40-880 costs";
            var matchedRoots = TaxReviewCatalog.DefaultRows
                .Where(r => System.Text.RegularExpressions.Regex.IsMatch(sample, r.RegexPattern, System.Text.RegularExpressions.RegexOptions.IgnoreCase))
                .Select(r => r.SearchRoot)
                .ToList();

            Assert.IsTrue(matchedRoots.Contains("AASB 16"));
            Assert.IsTrue(matchedRoots.Contains("Right of Use"));
            Assert.IsTrue(matchedRoots.Contains("Depreciation"));
            Assert.IsTrue(matchedRoots.Contains("Fringe Benefit"));
            Assert.IsTrue(matchedRoots.Contains("TOFA"));
            Assert.IsTrue(matchedRoots.Contains("Unrealised"));
            Assert.IsTrue(matchedRoots.Contains("FX"));
            Assert.IsTrue(matchedRoots.Contains("Blackhole expenditure / Business Related costs"));

            // Verify zero-base movement labels and structured table usage in DefinedNameCatalog
            string pctFormula = DefinedNameCatalog.FindByName("Okely_Percent_Change").Formula;
            Assert.Contains("Positive from Zero", pctFormula);
            Assert.Contains("Zero from Positive", pctFormula);
            string taxFormula = DefinedNameCatalog.TaxReviewFunction.Formula;
            Assert.Contains("Okely_Tax_Analysis_Rules[#Data]", taxFormula);
        }
    }
}
