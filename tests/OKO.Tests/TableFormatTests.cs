using System;
using System.Collections.Generic;
using System.IO;
using OKO.Core;

namespace OKO.Tests
{
    public static class TableFormatTests
    {
        private const string StyledWordTableXml =
            "<pkg:package xmlns:pkg=\"http://schemas.microsoft.com/office/2006/xmlPackage\" " +
            "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" " +
            "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">" +
            "<a:clrScheme name=\"Office\">" +
            "  <a:dk1><a:srgbClr val=\"000000\"/></a:dk1>" +
            "  <a:lt1><a:srgbClr val=\"FFFFFF\"/></a:lt1>" +
            "  <a:accent1><a:srgbClr val=\"1E3A5F\"/></a:accent1>" +
            "</a:clrScheme>" +
            "<w:styles>" +
            "  <w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=\"Calibri\"/><w:sz w:val=\"22\"/></w:rPr></w:rPrDefault></w:docDefaults>" +
            "  <w:style w:type=\"table\" w:styleId=\"BaseTbl\">" +
            "    <w:name w:val=\"Base Table\"/>" +
            "    <w:tblPr><w:tblBorders>" +
            "      <w:top w:val=\"none\"/><w:bottom w:val=\"none\"/><w:left w:val=\"none\"/><w:right w:val=\"none\"/>" +
            "      <w:insideH w:val=\"single\" w:sz=\"4\" w:color=\"CBD5E1\"/>" +
            "      <w:insideV w:val=\"single\" w:sz=\"4\" w:color=\"CBD5E1\"/>" +
            "    </w:tblBorders>" +
            "    <w:tblCellMar><w:top w:w=\"57\" w:type=\"dxa\"/><w:bottom w:w=\"57\" w:type=\"dxa\"/><w:left w:w=\"113\" w:type=\"dxa\"/><w:right w:w=\"113\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr>" +
            "  </w:style>" +
            "  <w:style w:type=\"table\" w:styleId=\"BoardTbl\">" +
            "    <w:name w:val=\"Board Summary\"/>" +
            "    <w:basedOn w:val=\"BaseTbl\"/>" +
            "    <w:tblStylePr w:type=\"firstRow\">" +
            "      <w:tcPr><w:shd w:val=\"clear\" w:themeFill=\"accent1\"/><w:tcBorders><w:bottom w:val=\"single\" w:sz=\"8\" w:color=\"1E3A5F\"/></w:tcBorders></w:tcPr>" +
            "      <w:rPr><w:b/><w:color w:val=\"FFFFFF\"/></w:rPr>" +
            "    </w:tblStylePr>" +
            "    <w:tblStylePr w:type=\"band2Horz\">" +
            "      <w:tcPr><w:shd w:val=\"clear\" w:fill=\"F1F5F9\"/></w:tcPr>" +
            "    </w:tblStylePr>" +
            "  </w:style>" +
            "</w:styles>" +
            "<w:tbl>" +
            "  <w:tblPr>" +
            "    <w:tblStyle w:val=\"BoardTbl\"/>" +
            "    <w:tblLayout w:type=\"fixed\"/>" +
            "    <w:tblLook w:firstRow=\"1\" w:lastRow=\"0\" w:firstColumn=\"0\" w:noHBand=\"0\"/>" +
            "  </w:tblPr>" +
            "  <w:tr><w:trPr><w:tblHeader/></w:trPr>" +
            "    <w:tc><w:p><w:r><w:t>Item</w:t></w:r></w:p></w:tc>" +
            "    <w:tc><w:p><w:r><w:t>FY26</w:t></w:r></w:p></w:tc>" +
            "    <w:tc><w:p><w:r><w:t>FY27</w:t></w:r></w:p></w:tc>" +
            "  </w:tr>" +
            "  <w:tr>" +
            "    <w:tc><w:tcPr><w:shd w:val=\"clear\" w:fill=\"EEF2FF\"/><w:tcBorders><w:right w:val=\"single\" w:sz=\"8\" w:color=\"64748B\"/></w:tcBorders></w:tcPr><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Revenue</w:t></w:r></w:p></w:tc>" +
            "    <w:tc><w:p><w:r><w:t>$100</w:t></w:r></w:p></w:tc>" +
            "    <w:tc><w:p><w:r><w:t>$120</w:t></w:r></w:p></w:tc>" +
            "  </w:tr>" +
            "  <w:tr>" +
            "    <w:tc><w:tcPr><w:shd w:val=\"clear\" w:fill=\"EEF2FF\"/><w:tcBorders><w:right w:val=\"single\" w:sz=\"8\" w:color=\"64748B\"/></w:tcBorders></w:tcPr><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Costs</w:t></w:r></w:p></w:tc>" +
            "    <w:tc><w:p><w:r><w:t>$40</w:t></w:r></w:p></w:tc>" +
            "    <w:tc><w:p><w:r><w:t>$45</w:t></w:r></w:p></w:tc>" +
            "  </w:tr>" +
            "  <w:tr>" +
            "    <w:tc><w:tcPr><w:shd w:val=\"clear\" w:fill=\"E2E8F0\"/><w:tcBorders><w:top w:val=\"single\" w:sz=\"8\" w:color=\"1E3A5F\"/><w:bottom w:val=\"double\" w:sz=\"6\" w:color=\"1E3A5F\"/></w:tcBorders></w:tcPr><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Total</w:t></w:r></w:p></w:tc>" +
            "    <w:tc><w:tcPr><w:shd w:val=\"clear\" w:fill=\"E2E8F0\"/><w:tcBorders><w:top w:val=\"single\" w:sz=\"8\" w:color=\"1E3A5F\"/><w:bottom w:val=\"double\" w:sz=\"6\" w:color=\"1E3A5F\"/></w:tcBorders></w:tcPr><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>$60</w:t></w:r></w:p></w:tc>" +
            "    <w:tc><w:tcPr><w:shd w:val=\"clear\" w:fill=\"E2E8F0\"/><w:tcBorders><w:top w:val=\"single\" w:sz=\"8\" w:color=\"1E3A5F\"/><w:bottom w:val=\"double\" w:sz=\"6\" w:color=\"1E3A5F\"/></w:tcBorders></w:tcPr><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>$75</w:t></w:r></w:p></w:tc>" +
            "  </w:tr>" +
            "</w:tbl></pkg:package>";

        [Test]
        public static void WordOpenXmlSnifferResolvesThemeColorsStyleInheritanceAndCustomTotalFirstColWithoutFlags()
        {
            TableFormatPreset effective = WordOpenXmlTableSniffer.SniffFromWordOpenXml(
                StyledWordTableXml,
                TableHostKind.Word,
                TableCaptureMode.EffectiveApplied,
                "Board Summary");

            // Inherited BaseTbl borders & padding + BoardTbl theme accent1 header + alternating even row banding
            Assert.AreEqual(BorderLineKind.None, effective.Borders.Top.Kind);
            Assert.AreEqual(BorderLineKind.Single, effective.Borders.InsideH.Kind);
            Assert.AreEqual("#CBD5E1", effective.Borders.InsideH.ColorHex);
            Assert.IsTrue(effective.Padding != null && effective.Padding.LeftCm > 0.15 && effective.Padding.LeftCm < 0.25);
            Assert.AreEqual(false, effective.AllowAutoFit);
            Assert.AreEqual(true, effective.RepeatHeaderRow);

            Assert.AreEqual("#1E3A5F", effective.HeaderRow.FillHex);
            Assert.AreEqual("#FFFFFF", effective.HeaderRow.TextColorHex);
            Assert.AreEqual(true, effective.HeaderRow.Bold);
            Assert.IsTrue(effective.HeaderRow.BottomBorder != null && effective.HeaderRow.BottomBorder.WidthPt == 1.0f);

            // Alternating row banding from band2Horz on Row 3
            Assert.IsTrue(effective.HasAlternatingRows);
            Assert.AreEqual("#F1F5F9", effective.BodyEvenRow.FillHex);

            // Distinct First Column detected from custom direct formatting EVEN THOUGH w:firstColumn="0"!
            Assert.IsTrue(effective.HasDistinctFirstColumn);
            Assert.AreEqual(true, effective.FirstColumn.Bold);
            Assert.AreEqual("#EEF2FF", effective.FirstColumn.FillHex);
            Assert.IsTrue(effective.FirstColumn.RightBorder != null && effective.FirstColumn.RightBorder.ColorHex == "#64748B");

            // Distinct Total Row detected from custom direct formatting EVEN THOUGH w:lastRow="0"!
            Assert.IsTrue(effective.HasDistinctTotalRow);
            Assert.AreEqual(true, effective.TotalRow.Bold);
            Assert.AreEqual("#E2E8F0", effective.TotalRow.FillHex);
            Assert.IsTrue(effective.TotalRow.TopBorder != null && effective.TotalRow.TopBorder.WidthPt == 1.0f);
            Assert.IsTrue(effective.TotalRow.BottomBorder != null && effective.TotalRow.BottomBorder.Kind == BorderLineKind.Double);
            Assert.AreEqual(TotalRowApplyMode.AutoDetect, effective.Options.TotalRowMode);

            // Unchanged docDefaults font/size are NOT forced by default
            Assert.IsFalse(effective.Options.ApplyFontFamily);
            Assert.IsFalse(effective.Options.ApplyFontSize);

            // DirectOverridesOnly mode ignores BoardTbl/BaseTbl style definitions while still catching direct Total Row & First Column overrides!
            TableFormatPreset directOnly = WordOpenXmlTableSniffer.SniffFromWordOpenXml(
                StyledWordTableXml,
                TableHostKind.Word,
                TableCaptureMode.DirectOverridesOnly,
                "Direct Only");
            Assert.AreEqual(string.Empty, directOnly.HeaderRow.FillHex);
            Assert.IsFalse(directOnly.HasAlternatingRows);
            Assert.IsTrue(directOnly.HasDistinctTotalRow);
            Assert.IsTrue(directOnly.HasDistinctFirstColumn);
        }

        [Test]
        public static void LooksLikeTargetTotalRowMatchesFinancialLabelsAndBoldOrBorderedRows()
        {
            Assert.IsTrue(TableZoneAnalyzer.LooksLikeTargetTotalRow(new[] { "Total", "$1,200" }, false));
            Assert.IsTrue(TableZoneAnalyzer.LooksLikeTargetTotalRow(new[] { "Grand Total", "$5,000" }, false));
            Assert.IsTrue(TableZoneAnalyzer.LooksLikeTargetTotalRow(new[] { "Sub-total", "$300" }, false));
            Assert.IsTrue(TableZoneAnalyzer.LooksLikeTargetTotalRow(new[] { "Net Income", "$450" }, false));
            Assert.IsTrue(TableZoneAnalyzer.LooksLikeTargetTotalRow(new[] { "Summary", "OK" }, false));
            Assert.IsTrue(TableZoneAnalyzer.LooksLikeTargetTotalRow(new[] { "Custom Label", "$99" }, lastRowAlreadyBoldOrBordered: true));
            Assert.IsFalse(TableZoneAnalyzer.LooksLikeTargetTotalRow(new[] { "Alex Rivera", "Partner" }, false));
            Assert.IsFalse(TableZoneAnalyzer.LooksLikeTargetTotalRow(new[] { "Operating Expenses", "$400" }, false));
        }

        [Test]
        public static void TablePresetStorePersistsPresetsPerHostDefaultsCrossAppClipboardAndExportImport()
        {
            string tempDir = Path.Combine(Path.GetTempPath(), "OKO_PresetStore_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);
            try
            {
                var store = new TablePresetStore(tempDir);
                Assert.IsTrue(store.GetDefaultPreset(TableHostKind.Outlook) == null);
                Assert.AreEqual("Built-in OKO Default", store.GetDefaultPresetName(TableHostKind.Word));

                TableFormatPreset p1 = WordOpenXmlTableSniffer.SniffFromWordOpenXml(StyledWordTableXml, TableHostKind.Word, TableCaptureMode.EffectiveApplied, "Board Summary");
                TableFormatPreset saved1 = store.UpsertPreset(p1);
                Assert.IsFalse(string.IsNullOrWhiteSpace(saved1.Id));

                // Cross-app clipboard save/load
                store.SaveClipboardPreset(saved1);
                TableFormatPreset clipped = store.LoadClipboardPreset();
                Assert.IsTrue(clipped != null);
                Assert.AreEqual("#1E3A5F", clipped.HeaderRow.FillHex);
                Assert.IsTrue(clipped.HasDistinctTotalRow && clipped.HasDistinctFirstColumn);

                // Per-host default: Outlook ONLY first
                store.SetDefaultPreset(saved1.Id, setOutlook: true, setWord: false, setPowerPoint: false);
                Assert.AreEqual("Board Summary", store.GetDefaultPresetName(TableHostKind.Outlook));
                Assert.AreEqual("Built-in OKO Default", store.GetDefaultPresetName(TableHostKind.Word));
                Assert.AreEqual("Built-in OKO Default", store.GetDefaultPresetName(TableHostKind.PowerPoint));

                // Set All programs
                store.SetDefaultPreset(saved1.Id, setOutlook: true, setWord: true, setPowerPoint: true);
                Assert.AreEqual("Board Summary", store.GetDefaultPresetName(TableHostKind.Word));
                Assert.AreEqual("Board Summary", store.GetDefaultPresetName(TableHostKind.PowerPoint));

                // Export & import round-trip
                string exportPath = Path.Combine(tempDir, "exported.json");
                store.ExportPresetToFile(saved1, exportPath);
                Assert.IsTrue(File.Exists(exportPath));

                // Delete preset clears all dangling host defaults back to Built-in OKO Default
                Assert.IsTrue(store.DeletePreset(saved1.Id));
                Assert.IsTrue(store.GetDefaultPreset(TableHostKind.Outlook) == null);
                Assert.IsTrue(store.GetDefaultPreset(TableHostKind.Word) == null);
                Assert.IsTrue(store.GetDefaultPreset(TableHostKind.PowerPoint) == null);

                // Re-import exported JSON cleanly
                Assert.IsTrue(store.ImportPresetFromFile(exportPath, out TableFormatPreset reimported, out string err), err);
                Assert.IsTrue(reimported != null);
                Assert.AreEqual("Board Summary", reimported.Name);
                Assert.IsTrue(reimported.HasDistinctTotalRow && reimported.HasDistinctFirstColumn);
            }
            finally
            {
                try { Directory.Delete(tempDir, true); } catch { }
            }
        }
    }
}
