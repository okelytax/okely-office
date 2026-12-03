using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using OkelyOffice.Core;
using OkelyOffice.Core.Excel;

namespace OkelyOffice.Tests
{
    public static class ApprovedFixTests
    {
        [Test]
        public static void FailedNameWriteIncludingPartialMutationIsRestoredInReverseOrder()
        {
            var values = new Dictionary<string, int> { { "first", 1 }, { "second", 2 } };
            var restored = new List<string>();
            bool failed = false;
            try
            {
                NameInstallationTransaction.Run(new[] { "first", "second" }, name =>
                {
                    values[name] = 99;
                    if (name == "second") throw new IOException("Simulated write failure");
                }, name => { restored.Add(name); values[name] = name == "first" ? 1 : 2; });
            }
            catch (InvalidOperationException ex) { failed = true; Assert.Contains("restored and verified", ex.Message); }
            Assert.IsTrue(failed);
            Assert.AreEqual(1, values["first"]); Assert.AreEqual(2, values["second"]);
            Assert.AreEqual("second,first", string.Join(",", restored));
        }

        [Test]
        public static void FailedRestorationIsReportedRatherThanClaimedSuccessful()
        {
            try
            {
                NameInstallationTransaction.Run(new[] { "test" }, name => { throw new IOException("write"); }, name => { throw new IOException("restore"); });
                throw new Exception("Expected failure");
            }
            catch (InvalidOperationException ex) { Assert.Contains("could not be verified", ex.Message); }
        }

        [Test]
        public static void AccountingMarkersAndBasisPointsPreserveColourAndZeroTextSections()
        {
            string original = "[Color10]#,##0.00_);[Color11](#,##0.00);\"nil\"_);\"note: \"@";
            string dr = NumberFormatEngine.ApplyDebitCreditStyle(original, DebitCreditStyle.AdjacentDrCr).OutputFormat;
            Assert.AreEqual("[Color10]\"DR \" #,##0.00_);[Color11]\"CR \" (#,##0.00);\"nil\"_);\"note: \"@", dr);
            string arrow = NumberFormatEngine.ApplyMovementArrowStyle(dr, MovementArrowStyle.LeftAlignedUpDown).OutputFormat;
            Assert.AreEqual("[Color10]\"↑ \" * #,##0.00_);[Color11]\"↓ \" * (#,##0.00);\"nil\"_);\"note: \"@", arrow);
            string bps = NumberFormatEngine.ApplyBasisPointsDisplaySuffix(original).OutputFormat;
            Assert.AreEqual("[Color10]#,##0.00\" bps\"_);[Color11](#,##0.00\" bps\");\"nil\"_);\"note: \"@", bps);
            string rate = NumberFormatEngine.RemoveBasisPointsDisplaySuffix(bps).OutputFormat;
            Assert.AreEqual("[Color10]0.00%_);[Color11](0.00%);\"nil\"_);\"note: \"@", rate);
        }

        [Test]
        public static void EmbeddingPreservesQuotedSheetNamesAndEscapedApostrophes()
        {
            var names = new Dictionary<string, string> { { "Okely_ETR", "=LAMBDA(tax_exp,pbt,tax_exp/pbt)" } };
            string formula = "='Okely_ETR'!A1+'Owner''s Okely_ETR'!B1+Okely_ETR(30,100)";
            var result = FormulaTransformer.TryInlineLibraryCalls(formula, names);
            Assert.IsTrue(result.Success);
            Assert.Contains("'Okely_ETR'!A1+'Owner''s Okely_ETR'!B1", result.InlinedFormula);
            Assert.Contains("(LAMBDA(tax_exp,pbt,tax_exp/pbt))(30,100)", result.InlinedFormula);
        }

        [Test]
        public static void ProfileBccOverrideWorksInBothFormatsAndEmptyValuesKeepGuard()
        {
            Assert.AreEqual("do-not-send-test", ProfileConfig.ParseIni("Schema=1\nApprovalBccPlaceholder=do-not-send-test").ApprovalBccPlaceholder);
            Assert.AreEqual("donotsend", ProfileConfig.ParseIni("Schema=1\nApprovalBccPlaceholder=").ApprovalBccPlaceholder);
            Assert.AreEqual("do-not-send-test", ProfileConfig.ParseJson("{\"approvalBccPlaceholder\":\"do-not-send-test\"}").ApprovalBccPlaceholder);
            Assert.AreEqual("donotsend", ProfileConfig.ParseJson("{\"approvalBccPlaceholder\":\"\"}").ApprovalBccPlaceholder);
        }

        [Test]
        public static void ExportLocationHandlesSingleBatchMovedFileAndMissingFolder()
        {
            var single = ExportLocationTarget.Resolve("folder", "file", p => true, p => true);
            Assert.IsTrue(single.SelectFile); Assert.AreEqual("file", single.Path);
            var moved = ExportLocationTarget.Resolve("folder", "file", p => true, p => false);
            Assert.IsFalse(moved.SelectFile); Assert.AreEqual("folder", moved.Path);
            Assert.IsFalse(ExportLocationTarget.Resolve("folder", null, p => true).SelectFile);
            try { ExportLocationTarget.Resolve("missing", null, p => false); throw new Exception("Expected failure"); }
            catch (DirectoryNotFoundException) { }
        }

        public const string StyleXml = "<root xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:styles>" +
            "<w:style w:type=\"table\" w:styleId=\"Base\"><w:name w:val=\"Base Table\"/><w:tblPr><w:tblInd w:w=\"0\" w:type=\"dxa\"/></w:tblPr></w:style>" +
            "<w:style w:type=\"table\" w:styleId=\"Test\"><w:name w:val=\"Test Table\"/><w:basedOn w:val=\"Base\"/><w:tblPr><w:tblBorders/></w:tblPr></w:style>" +
            "</w:styles><w:tbl><w:tblPr><w:tblStyle w:val=\"Test\"/></w:tblPr></w:tbl></root>";

        [Test]
        public static void TableStyleXmlIncludesDependenciesAndCanonicalisesAttributeOrder()
        {
            var first = WordStyleXml.ReadTableClosure(StyleXml, "Test Table");
            Assert.AreEqual(2, first.Count);
            var reordered = WordStyleXml.ReadTableClosure(StyleXml.Replace("w:type=\"table\" w:styleId=\"Base\"", "w:styleId=\"Base\" w:type=\"table\""), "Test Table");
            Assert.IsTrue(WordStyleXml.Equivalent(first, reordered));
            var changed = WordStyleXml.ReadTableClosure(StyleXml.Replace("w:w=\"0\"", "w:w=\"30\""), "Test Table");
            Assert.IsFalse(WordStyleXml.Equivalent(first, changed));
            try { WordStyleXml.ReadClosure(StyleXml.Replace("w:val=\"Base\"", "w:val=\"Missing\""), "Test Table"); throw new Exception("Expected failure"); }
            catch (InvalidOperationException) { }
        }

        [Test]
        public static void AllLibraryDefinitionsHaveBalancedParameterLists()
        {
            Assert.AreEqual(30, DefinedNameCatalog.AllIncludingTaxReview.Count);
            foreach (var entry in DefinedNameCatalog.AllIncludingTaxReview)
            {
                bool quoted = false; int depth = 0;
                foreach (char ch in entry.Formula)
                {
                    if (ch == '"') quoted = !quoted;
                    if (quoted) continue;
                    if (ch == '(') depth++;
                    if (ch == ')') depth--;
                    Assert.IsTrue(depth >= 0, entry.Name);
                }
                Assert.AreEqual(0, depth, entry.Name); Assert.IsFalse(quoted, entry.Name);
            }
        }
    }
}
