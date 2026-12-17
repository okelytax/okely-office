using System;
using System.Drawing;
using OKO.Core;

namespace OKO.Tests
{
    public static class CellColorPainterTests
    {
        [Test]
        public static void PainterState_ArmSameCellIgnoreApplyAndAutoDisarm()
        {
            var painter = new CellColorPainterState();
            Assert.IsFalse(painter.IsArmed);
            Assert.IsFalse(painter.IsPressed(CellColorPaintMode.FillOnly));

            int navyOle = ColorPalette.ToOleColor(Color.FromArgb(0x1E, 0x3A, 0x5F));
            painter.Arm(new SniffedCellColors
            {
                Mode = CellColorPaintMode.FillOnly,
                HasFill = true,
                FillOleColor = navyOle,
                SourceCellKey = "Book1.xlsx!Sheet1!$A$1"
            }, autoPasteHooked: true);

            Assert.IsTrue(painter.IsArmed);
            Assert.IsTrue(painter.IsPressed(CellColorPaintMode.FillOnly));
            Assert.IsFalse(painter.IsPressed(CellColorPaintMode.FillAndText));
            Assert.Contains("#1E3A5F", painter.GetSupertip(CellColorPaintMode.FillOnly, tableOnlyHost: false));
            Assert.Contains("automatically", painter.GetSupertip(CellColorPaintMode.FillOnly, tableOnlyHost: false));

            // Redundant selection notification on the same source cell must keep painter armed
            CellColorSelectionDecision same = painter.EvaluateSelectionChange(true, "Book1.xlsx!Sheet1!$A$1", out SniffedCellColors sameColors);
            Assert.AreEqual(CellColorSelectionDecision.IgnoreSameCell, same);
            Assert.IsTrue(sameColors == null);
            Assert.IsTrue(painter.IsArmed);

            // Moving to another cell returns colours and auto-disarms BEFORE caller mutates
            CellColorSelectionDecision apply = painter.EvaluateSelectionChange(true, "Book1.xlsx!Sheet1!$B$2", out SniffedCellColors applyColors);
            Assert.AreEqual(CellColorSelectionDecision.ApplyAndDisarm, apply);
            Assert.NotNull(applyColors);
            Assert.IsTrue(applyColors.HasFill);
            Assert.AreEqual(navyOle, applyColors.FillOleColor);
            Assert.IsFalse(applyColors.ApplyText);
            Assert.IsFalse(painter.IsArmed);
            Assert.IsFalse(painter.IsPressed(CellColorPaintMode.FillOnly));

            // Further clicks are inactive
            CellColorSelectionDecision after = painter.EvaluateSelectionChange(true, "Book1.xlsx!Sheet1!$C$3", out SniffedCellColors afterColors);
            Assert.AreEqual(CellColorSelectionDecision.Inactive, after);
            Assert.IsTrue(afterColors == null);
        }

        [Test]
        public static void PainterState_NonTargetClickCancelsAndDisarmsWithoutPasting()
        {
            var painter = new CellColorPainterState();
            int whiteOle = ColorPalette.ToOleColor(Color.White);
            painter.Arm(new SniffedCellColors
            {
                Mode = CellColorPaintMode.FillAndText,
                HasFill = false,
                HasTextColor = true,
                TextOleColor = whiteOle,
                SourceCellKey = "tbl:10:1:R1C1-R1C1"
            }, autoPasteHooked: true);

            Assert.IsTrue(painter.IsPressed(CellColorPaintMode.FillAndText));
            Assert.Contains("No Fill", painter.GetSupertip(CellColorPaintMode.FillAndText, tableOnlyHost: true));
            Assert.Contains("#FFFFFF", painter.GetSupertip(CellColorPaintMode.FillAndText, tableOnlyHost: true));

            CellColorSelectionDecision cancel = painter.EvaluateSelectionChange(false, string.Empty, out SniffedCellColors colors);
            Assert.AreEqual(CellColorSelectionDecision.CancelAndDisarm, cancel);
            Assert.IsTrue(colors == null);
            Assert.IsFalse(painter.IsArmed);
        }

        [Test]
        public static void PainterState_ManualDisarmAndTwoClickFallbackSupertip()
        {
            var painter = new CellColorPainterState();
            painter.Arm(new SniffedCellColors
            {
                Mode = CellColorPaintMode.FillOnly,
                HasFill = true,
                FillOleColor = ColorPalette.ToOleColor(Color.FromArgb(0x2B, 0x6C, 0xB0)),
                SourceCellKey = "tbl:0:1:R2C1-R2C1"
            }, autoPasteHooked: false);

            Assert.IsFalse(painter.IsAutoPasteHooked);
            Assert.Contains("click here again to apply", painter.GetSupertip(CellColorPaintMode.FillOnly, tableOnlyHost: true));

            Assert.IsTrue(painter.Disarm());
            Assert.IsFalse(painter.IsArmed);
            Assert.IsFalse(painter.Disarm());
            Assert.Contains("next table cell you click", painter.GetSupertip(CellColorPaintMode.FillOnly, tableOnlyHost: true));
        }

        [Test]
        public static void WordOpenXmlSniffer_SniffSingleCellColors_ResolvesStyleDirectNoFillAndMerges()
        {
            const string xml = @"<?xml version=""1.0"" encoding=""UTF-8""?>
<pkg:package xmlns:pkg=""http://schemas.microsoft.com/office/2006/xmlPackage"">
  <pkg:part pkg:name=""/word/theme/theme1.xml"" pkg:contentType=""application/xml"">
    <pkg:xmlData>
      <a:theme xmlns:a=""http://schemas.openxmlformats.org/drawingml/2006/main"">
        <a:themeElements>
          <a:clrScheme name=""Test"">
            <a:dk1><a:srgbClr val=""111827""/></a:dk1>
            <a:lt1><a:srgbClr val=""FFFFFF""/></a:lt1>
            <a:accent1><a:srgbClr val=""1E3A5F""/></a:accent1>
          </a:clrScheme>
        </a:themeElements>
      </a:theme>
    </pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name=""/word/styles.xml"" pkg:contentType=""application/xml"">
    <pkg:xmlData>
      <w:styles xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"">
        <w:style w:type=""table"" w:styleId=""GridAccent1"">
          <w:tblStylePr w:type=""firstRow"">
            <w:tcPr><w:shd w:val=""clear"" w:themeFill=""accent1""/></w:tcPr>
            <w:rPr><w:color w:themeColor=""lt1""/></w:rPr>
          </w:tblStylePr>
          <w:tblStylePr w:type=""band1Horz"">
            <w:tcPr><w:shd w:val=""clear"" w:themeFill=""accent1"" w:themeFillTint=""33""/></w:tcPr>
          </w:tblStylePr>
        </w:style>
      </w:styles>
    </pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name=""/word/document.xml"" pkg:contentType=""application/xml"">
    <pkg:xmlData>
      <w:document xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"">
        <w:body>
          <w:tbl>
            <w:tblPr>
              <w:tblStyle w:val=""GridAccent1""/>
              <w:tblLook w:firstRow=""1"" w:noHBand=""0""/>
            </w:tblPr>
            <w:tr>
              <w:tc><w:p><w:r><w:t>Header 1</w:t></w:r></w:p></w:tc>
              <w:tc><w:p><w:r><w:t>Header 2</w:t></w:r></w:p></w:tc>
              <w:tc><w:p><w:r><w:t>Header 3</w:t></w:r></w:p></w:tc>
            </w:tr>
            <w:tr>
              <w:tc><w:p><w:r><w:t>Banded</w:t></w:r></w:p></w:tc>
              <w:tc><w:tcPr><w:shd w:val=""clear"" w:fill=""FEF3C7""/></w:tcPr><w:p><w:r><w:rPr><w:color w:val=""991B1B""/></w:rPr><w:t>Override</w:t></w:r></w:p></w:tc>
              <w:tc><w:tcPr><w:shd w:val=""clear"" w:fill=""auto""/></w:tcPr><w:p><w:r><w:t>NoFill</w:t></w:r></w:p></w:tc>
            </w:tr>
            <w:tr>
              <w:tc><w:tcPr><w:gridSpan w:val=""2""/><w:vMerge w:val=""restart""/><w:shd w:val=""clear"" w:fill=""166534""/></w:tcPr><w:p><w:r><w:rPr><w:color w:val=""FFFFFF""/></w:rPr><w:t>Merged</w:t></w:r></w:p></w:tc>
              <w:tc><w:p><w:r><w:t>Right</w:t></w:r></w:p></w:tc>
            </w:tr>
            <w:tr>
              <w:tc><w:tcPr><w:gridSpan w:val=""2""/><w:vMerge/></w:tcPr><w:p/></w:tc>
              <w:tc><w:p><w:r><w:t>BottomRight</w:t></w:r></w:p></w:tc>
            </w:tr>
          </w:tbl>
        </w:body>
      </w:document>
    </pkg:xmlData>
  </pkg:part>
</pkg:package>";

            // Row 1 Col 1: style-inherited theme accent1 fill + white header text
            SniffedXmlCellColors r1c1 = WordOpenXmlTableSniffer.SniffSingleCellColors(xml, 1, 1);
            Assert.IsTrue(r1c1.Found);
            Assert.AreEqual("#1E3A5F", r1c1.FillHex);
            Assert.AreEqual("#FFFFFF", r1c1.TextColorHex);

            // Row 2 Col 1: band1Horz tinted fill from table style
            SniffedXmlCellColors r2c1 = WordOpenXmlTableSniffer.SniffSingleCellColors(xml, 2, 1);
            Assert.IsTrue(r2c1.Found);
            Assert.IsFalse(string.IsNullOrWhiteSpace(r2c1.FillHex));
            Assert.IsFalse(r2c1.HasExplicitNoFill);

            // Row 2 Col 2: direct fill + direct text colour override beats band1Horz
            SniffedXmlCellColors r2c2 = WordOpenXmlTableSniffer.SniffSingleCellColors(xml, 2, 2);
            Assert.IsTrue(r2c2.Found);
            Assert.AreEqual("#FEF3C7", r2c2.FillHex);
            Assert.AreEqual("#991B1B", r2c2.TextColorHex);

            // Row 2 Col 3: explicit No Fill beats band1Horz
            SniffedXmlCellColors r2c3 = WordOpenXmlTableSniffer.SniffSingleCellColors(xml, 2, 3);
            Assert.IsTrue(r2c3.Found);
            Assert.AreEqual(string.Empty, r2c3.FillHex);
            Assert.IsTrue(r2c3.HasExplicitNoFill);

            // Row 3 Col 2: logical col 2 maps into gridSpan=2 merged cell
            SniffedXmlCellColors r3c2 = WordOpenXmlTableSniffer.SniffSingleCellColors(xml, 3, 2);
            Assert.IsTrue(r3c2.Found);
            Assert.AreEqual("#166534", r3c2.FillHex);
            Assert.AreEqual("#FFFFFF", r3c2.TextColorHex);

            // Row 4 Col 1: vMerge continuation inherits visible top cell's fill & text
            SniffedXmlCellColors r4c1 = WordOpenXmlTableSniffer.SniffSingleCellColors(xml, 4, 1);
            Assert.IsTrue(r4c1.Found);
            Assert.AreEqual("#166534", r4c1.FillHex);
            Assert.AreEqual("#FFFFFF", r4c1.TextColorHex);

            // Out of bounds
            Assert.IsFalse(WordOpenXmlTableSniffer.SniffSingleCellColors(xml, 99, 1).Found);
        }
    }
}
