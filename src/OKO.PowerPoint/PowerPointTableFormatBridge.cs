using System;
using System.Collections.Generic;
using System.Drawing;
using OKO.Core;
using OKO.Core.Outlook;

namespace OKO.PowerPoint
{
    /// <summary>
    /// PowerPoint-native COM table sniffer and preset applier backed by the shared <see cref="TableZoneAnalyzer"/>.
    /// Sniffs applied cell fills, borders, margins, typography, alignment, alternating row banding,
    /// distinct Total (last) row, and distinct First column (even when LastRow / FirstCol flags are unchecked).
    /// </summary>
    internal static class PowerPointTableFormatBridge
    {
        // PowerPoint PpBorderType constants
        private const int PpBorderTop = 1;
        private const int PpBorderLeft = 2;
        private const int PpBorderBottom = 3;
        private const int PpBorderRight = 4;

        public static TableFormatPreset SniffTable(
            dynamic tableShape,
            TableCaptureMode captureMode = TableCaptureMode.EffectiveApplied,
            string presetName = null)
        {
            if (tableShape == null) throw new ArgumentNullException(nameof(tableShape));
            dynamic tbl = tableShape.Table;
            int rows = Convert.ToInt32(tbl.Rows.Count);
            int cols = Convert.ToInt32(tbl.Columns.Count);

            var cells = new List<SampledCellStyle>();
            var topEdges = new List<BorderRuleSpec>();
            var bottomEdges = new List<BorderRuleSpec>();
            var leftEdges = new List<BorderRuleSpec>();
            var rightEdges = new List<BorderRuleSpec>();
            var insideHEdges = new List<BorderRuleSpec>();
            var insideVEdges = new List<BorderRuleSpec>();
            TablePaddingSpec samplePadding = null;

            for (int r = 1; r <= rows; r++)
            {
                for (int c = 1; c <= cols; c++)
                {
                    dynamic cell;
                    try { cell = tbl.Cell(r, c); }
                    catch { continue; }

                    SampledCellStyle s = SampleCell(cell, r, c, ref samplePadding);
                    cells.Add(s);

                    if (r == 1 && s.TopBorder != null) topEdges.Add(s.TopBorder);
                    if (r == rows && s.BottomBorder != null) bottomEdges.Add(s.BottomBorder);
                    if (c == 1 && s.LeftBorder != null) leftEdges.Add(s.LeftBorder);
                    if (c == cols && s.RightBorder != null) rightEdges.Add(s.RightBorder);
                    if (r > 1 && r < rows && s.BottomBorder != null) insideHEdges.Add(s.BottomBorder);
                    if (c > 1 && c < cols && s.RightBorder != null) insideVEdges.Add(s.RightBorder);
                }
            }

            if (insideHEdges.Count == 0 && rows >= 2)
            {
                foreach (var sc in cells)
                {
                    if (sc.Row == 2 && sc.TopBorder != null) insideHEdges.Add(sc.TopBorder);
                }
            }
            if (insideVEdges.Count == 0 && cols >= 2)
            {
                foreach (var sc in cells)
                {
                    if (sc.Col == 1 && sc.RightBorder != null) insideVEdges.Add(sc.RightBorder);
                }
            }

            bool styleLastRow = false;
            bool styleFirstCol = false;
            try { styleLastRow = Convert.ToBoolean(tbl.LastRow); } catch { }
            try { styleFirstCol = Convert.ToBoolean(tbl.FirstCol); } catch { }

            var grid = new SampledTableGrid
            {
                RowCount = rows,
                ColCount = cols,
                SourceHost = TableHostKind.PowerPoint,
                CaptureMode = captureMode,
                TableBorders = new TableBordersSpec
                {
                    Top = DominantBorder(topEdges),
                    Bottom = DominantBorder(bottomEdges),
                    Left = DominantBorder(leftEdges),
                    Right = DominantBorder(rightEdges),
                    InsideH = DominantBorder(insideHEdges),
                    InsideV = DominantBorder(insideVEdges)
                },
                Padding = samplePadding,
                StyleFlagLastRow = styleLastRow,
                StyleFlagFirstColumn = styleFirstCol,
                Cells = cells
            };

            return TableZoneAnalyzer.BuildPreset(grid, presetName);
        }

        private static SampledCellStyle SampleCell(dynamic cell, int row, int col, ref TablePaddingSpec samplePadding)
        {
            var s = new SampledCellStyle { Row = row, Col = col };
            dynamic shp = cell.Shape;
            dynamic tf2 = shp.TextFrame2;
            dynamic tr = tf2.TextRange;

            try { s.Text = Convert.ToString(tr.Text) ?? string.Empty; } catch { }

            if (samplePadding == null)
            {
                try
                {
                    samplePadding = new TablePaddingSpec
                    {
                        TopCm = Math.Round(GeometryHelpers.PointsToCm(Convert.ToDouble(tf2.MarginTop)), 3),
                        BottomCm = Math.Round(GeometryHelpers.PointsToCm(Convert.ToDouble(tf2.MarginBottom)), 3),
                        LeftCm = Math.Round(GeometryHelpers.PointsToCm(Convert.ToDouble(tf2.MarginLeft)), 3),
                        RightCm = Math.Round(GeometryHelpers.PointsToCm(Convert.ToDouble(tf2.MarginRight)), 3)
                    };
                }
                catch { }
            }

            try
            {
                if (Convert.ToInt32(shp.Fill.Visible) == -1)
                {
                    int rgb = Convert.ToInt32(shp.Fill.ForeColor.RGB);
                    if (rgb >= 0 && rgb <= 0xFFFFFF) s.FillHex = OleColorToHex(rgb);
                }
                else
                {
                    s.HasExplicitNoFill = true;
                }
            }
            catch { }

            try
            {
                dynamic font = tr.Font;
                string fn = Convert.ToString(font.Name);
                if (!string.IsNullOrWhiteSpace(fn)) s.FontName = fn;
                float fs = Convert.ToSingle(font.Size);
                if (fs > 1f && fs < 200f) s.FontSizePt = fs;
                int bold = Convert.ToInt32(font.Bold);
                if (bold == -1 || bold == 1) s.Bold = true;
                else if (bold == 0) s.Bold = false;
                int italic = Convert.ToInt32(font.Italic);
                if (italic == -1 || italic == 1) s.Italic = true;
                else if (italic == 0) s.Italic = false;

                if (Convert.ToInt32(font.Fill.Visible) == -1)
                {
                    int fc = Convert.ToInt32(font.Fill.ForeColor.RGB);
                    if (fc >= 0 && fc <= 0xFFFFFF) s.TextColorHex = OleColorToHex(fc);
                }
            }
            catch { }

            try
            {
                int va = Convert.ToInt32(tf2.VerticalAnchor);
                if (va == 1) s.VerticalAlign = VerticalAlign.Top;
                else if (va == 3) s.VerticalAlign = VerticalAlign.Middle;
                else if (va == 4) s.VerticalAlign = VerticalAlign.Bottom;
            }
            catch { }

            try
            {
                dynamic pf = tr.ParagraphFormat;
                int ha = Convert.ToInt32(pf.Alignment);
                if (ha == 1) s.HorizontalAlign = HorizontalAlign.Left;
                else if (ha == 2) s.HorizontalAlign = HorizontalAlign.Center;
                else if (ha == 3) s.HorizontalAlign = HorizontalAlign.Right;

                float sb = Convert.ToSingle(pf.SpaceBefore);
                float sa = Convert.ToSingle(pf.SpaceAfter);
                if (sb >= 0f && sb < 200f) s.SpaceBeforePt = sb;
                if (sa >= 0f && sa < 200f) s.SpaceAfterPt = sa;
            }
            catch { }

            s.TopBorder = ReadPptBorder(cell, PpBorderTop);
            s.LeftBorder = ReadPptBorder(cell, PpBorderLeft);
            s.BottomBorder = ReadPptBorder(cell, PpBorderBottom);
            s.RightBorder = ReadPptBorder(cell, PpBorderRight);
            return s;
        }

        private static BorderRuleSpec ReadPptBorder(dynamic cell, int borderIdx)
        {
            try
            {
                dynamic edge = cell.Borders[borderIdx];
                if (edge == null) return new BorderRuleSpec();
                if (Convert.ToInt32(edge.Visible) == 0)
                {
                    return new BorderRuleSpec { Kind = BorderLineKind.None, WidthPt = 0f, IsExplicit = true };
                }

                float weight = 0.5f;
                try
                {
                    float w = Convert.ToSingle(edge.Weight);
                    if (w > 0f && w < 30f) weight = w;
                }
                catch { }

                BorderLineKind kind = BorderLineKind.Single;
                try
                {
                    int dash = Convert.ToInt32(edge.DashStyle);
                    if (dash > 1) kind = BorderLineKind.Dashed;
                }
                catch { }

                string colorHex = string.Empty;
                try
                {
                    int rgb = Convert.ToInt32(edge.ForeColor.RGB);
                    if (rgb >= 0 && rgb <= 0xFFFFFF) colorHex = OleColorToHex(rgb);
                }
                catch { }

                return new BorderRuleSpec { Kind = kind, WidthPt = weight, ColorHex = colorHex, IsExplicit = true };
            }
            catch
            {
                return new BorderRuleSpec();
            }
        }

        public static void ApplyPreset(dynamic tableShape, TableFormatPreset preset)
        {
            if (tableShape == null || preset == null) return;
            dynamic tbl = tableShape.Table;
            int rows = Convert.ToInt32(tbl.Rows.Count);
            int cols = Convert.ToInt32(tbl.Columns.Count);
            if (rows == 0 || cols == 0) return;

            TableApplyOptions opts = preset.Options ?? new TableApplyOptions();

            // Determine whether Total Row applies to Row N
            bool applyTotalRow = false;
            if (rows >= 3 && preset.HasDistinctTotalRow && preset.TotalRow != null && opts.TotalRowMode != TotalRowApplyMode.Never)
            {
                applyTotalRow = opts.TotalRowMode == TotalRowApplyMode.Always || DetectTargetTotalRow(tbl, rows, cols);
            }

            // Smart numeric column classification
            var rightAlignCols = new HashSet<int>();
            if (opts.SmartNumericAlignment && rows >= 2)
            {
                int dataEndRow = applyTotalRow && rows >= 3 ? rows - 1 : rows;
                for (int c = 1; c <= cols; c++)
                {
                    string header = string.Empty;
                    try { header = Convert.ToString(tbl.Cell(1, c).Shape.TextFrame2.TextRange.Text) ?? string.Empty; } catch { }
                    var vals = new List<string>();
                    for (int r = 2; r <= dataEndRow; r++)
                    {
                        try { vals.Add(Convert.ToString(tbl.Cell(r, c).Shape.TextFrame2.TextRange.Text) ?? string.Empty); } catch { }
                    }
                    if (NumericColumnAnalyzer.ClassifyColumn(c, header, vals).ShouldRightAlign)
                    {
                        rightAlignCols.Add(c);
                    }
                }
            }

            float? padTopPt = null, padBotPt = null, padLeftPt = null, padRightPt = null;
            if (opts.ApplyPaddingAndSpacing && preset.Padding != null)
            {
                padTopPt = (float)GeometryHelpers.CmToPoints(Math.Max(0.0, preset.Padding.TopCm));
                padBotPt = (float)GeometryHelpers.CmToPoints(Math.Max(0.0, preset.Padding.BottomCm));
                padLeftPt = (float)GeometryHelpers.CmToPoints(Math.Max(0.0, preset.Padding.LeftCm));
                padRightPt = (float)GeometryHelpers.CmToPoints(Math.Max(0.0, preset.Padding.RightCm));
            }

            string defaultPresetFont = !string.IsNullOrWhiteSpace(preset.BodyOddRow?.FontName)
                ? preset.BodyOddRow.FontName
                : preset.HeaderRow?.FontName;
            float defaultPresetSize = preset.BodyOddRow?.FontSizePt ?? preset.HeaderRow?.FontSizePt ?? 0f;

            // Pass 1: Apply base table borders, padding, and cell styling (deduplicating merged cells so each physical cell runs once)
            var seenCells = new List<object>();
            var deferredZoneBorders = new List<Tuple<object, TableZoneSpec>>();
            for (int r = 1; r <= rows; r++)
            {
                bool isHeader = r == 1;
                bool isTotal = !isHeader && applyTotalRow && r == rows;
                TableZoneSpec rowZone = isHeader
                    ? preset.HeaderRow
                    : isTotal
                        ? preset.TotalRow
                        : (preset.HasAlternatingRows && preset.BodyEvenRow != null && (r % 2 == 1))
                            ? preset.BodyEvenRow
                            : preset.BodyOddRow;

                for (int c = 1; c <= cols; c++)
                {
                    dynamic cell;
                    try { cell = tbl.Cell(r, c); }
                    catch { continue; }

                    // Deduplicate PowerPoint merged cells (tbl.Cell(r, c) returns the same cell for every slot in the merge span)
                    bool duplicate = false;
                    for (int s = 0; s < seenCells.Count; s++)
                    {
                        if (OKO.ComInterop.ComHelper.SameComIdentity(seenCells[s], (object)cell)) { duplicate = true; break; }
                    }
                    if (duplicate) continue;
                    seenCells.Add((object)cell);

                    bool applyFirstCol = !isHeader && !isTotal && cols >= 2 && c == 1 &&
                        opts.ApplyFirstColumn && preset.HasDistinctFirstColumn && preset.FirstColumn != null;

                    // 1. Table-level edges for this cell position (zone-specific border overrides run in Pass 2 after all base borders!)
                    if (opts.ApplyBorders && preset.Borders != null)
                    {
                        ApplyPptBorder(cell, PpBorderTop, r == 1 ? preset.Borders.Top : preset.Borders.InsideH);
                        ApplyPptBorder(cell, PpBorderBottom, r == rows ? preset.Borders.Bottom : preset.Borders.InsideH);
                        ApplyPptBorder(cell, PpBorderLeft, c == 1 ? preset.Borders.Left : preset.Borders.InsideV);
                        ApplyPptBorder(cell, PpBorderRight, c == cols ? preset.Borders.Right : preset.Borders.InsideV);
                    }

                    // 2. Padding
                    if (padTopPt.HasValue)
                    {
                        try
                        {
                            dynamic tf2 = cell.Shape.TextFrame2;
                            tf2.MarginTop = padTopPt.Value;
                            tf2.MarginBottom = padBotPt.Value;
                            tf2.MarginLeft = padLeftPt.Value;
                            tf2.MarginRight = padRightPt.Value;
                        }
                        catch { }
                    }

                    // 3. Row zone + optional First Column overlay (borders deferred to Pass 2 so Row 2 / Col 2 cannot overwrite Header/FirstCol rules)
                    ApplyZoneToCell(cell, rowZone, opts, defaultPresetFont, defaultPresetSize, isOverlay: false, applyZoneBorders: false);
                    if (opts.ApplyBorders && rowZone != null) deferredZoneBorders.Add(Tuple.Create((object)cell, rowZone));
                    if (applyFirstCol)
                    {
                        ApplyZoneToCell(cell, preset.FirstColumn, opts, defaultPresetFont, defaultPresetSize, isOverlay: true, applyZoneBorders: false);
                        if (opts.ApplyBorders) deferredZoneBorders.Add(Tuple.Create((object)cell, preset.FirstColumn));
                    }

                    // 4. Smart numeric right-alignment (respecting explicit preset HorizontalAlign)
                    if (opts.SmartNumericAlignment && rightAlignCols.Contains(c) && !(rowZone?.HorizontalAlign.HasValue ?? false))
                    {
                        try
                        {
                            dynamic tr = cell.Shape.TextFrame2.TextRange;
                            int pCount = Convert.ToInt32(tr.Paragraphs.Count);
                            for (int p = 1; p <= pCount; p++)
                            {
                                tr.Paragraphs[p].ParagraphFormat.Alignment = 3; // msoAlignRight
                            }
                        }
                        catch { }
                    }
                }
            }

            // Pass 2: Apply zone-specific border overrides AFTER all base table borders so shared borders (HeaderRow.Bottom / TotalRow.Top / FirstCol.Right) are preserved!
            foreach (var zb in deferredZoneBorders)
            {
                dynamic cell = zb.Item1;
                TableZoneSpec zone = zb.Item2;
                if (zone.TopBorder != null && zone.TopBorder.IsExplicit) ApplyPptBorder(cell, PpBorderTop, zone.TopBorder);
                if (zone.BottomBorder != null && zone.BottomBorder.IsExplicit) ApplyPptBorder(cell, PpBorderBottom, zone.BottomBorder);
                if (zone.LeftBorder != null && zone.LeftBorder.IsExplicit) ApplyPptBorder(cell, PpBorderLeft, zone.LeftBorder);
                if (zone.RightBorder != null && zone.RightBorder.IsExplicit) ApplyPptBorder(cell, PpBorderRight, zone.RightBorder);
            }
        }

        private static void ApplyZoneToCell(
            dynamic cell,
            TableZoneSpec zone,
            TableApplyOptions opts,
            string defaultPresetFont,
            float defaultPresetSize,
            bool isOverlay,
            bool applyZoneBorders = true)
        {
            dynamic shp = cell.Shape;
            dynamic tf2 = shp.TextFrame2;
            dynamic tr = tf2.TextRange;

            if (opts.ApplyShading && zone != null)
            {
                try
                {
                    if (!string.IsNullOrWhiteSpace(zone.FillHex) && ColorPalette.TryParseHex(zone.FillHex, out Color fillColor))
                    {
                        shp.Fill.Visible = -1;
                        shp.Fill.Solid();
                        shp.Fill.ForeColor.RGB = ColorPalette.ToOleColor(fillColor);
                    }
                    else if (zone.ClearFill || (!isOverlay && string.IsNullOrWhiteSpace(zone.FillHex)))
                    {
                        shp.Fill.Visible = 0;
                    }
                }
                catch { }
            }

            if (applyZoneBorders && opts.ApplyBorders && zone != null)
            {
                if (zone.TopBorder != null && zone.TopBorder.IsExplicit) ApplyPptBorder(cell, PpBorderTop, zone.TopBorder);
                if (zone.BottomBorder != null && zone.BottomBorder.IsExplicit) ApplyPptBorder(cell, PpBorderBottom, zone.BottomBorder);
                if (zone.LeftBorder != null && zone.LeftBorder.IsExplicit) ApplyPptBorder(cell, PpBorderLeft, zone.LeftBorder);
                if (zone.RightBorder != null && zone.RightBorder.IsExplicit) ApplyPptBorder(cell, PpBorderRight, zone.RightBorder);
            }

            if (opts.ApplyPaddingAndSpacing && !isOverlay && (zone?.SpaceBeforePt.HasValue == true || zone?.SpaceAfterPt.HasValue == true))
            {
                float spBefore = zone?.SpaceBeforePt ?? 0f;
                float spAfter = zone?.SpaceAfterPt ?? 0f;
                try
                {
                    int pCount = Convert.ToInt32(tr.Paragraphs.Count);
                    for (int i = 1; i <= pCount; i++)
                    {
                        dynamic pf = tr.Paragraphs[i].ParagraphFormat;
                        try { pf.LineRuleBefore = 0; } catch { } // msoFalse = points
                        try { pf.LineRuleAfter = 0; } catch { }  // msoFalse = points
                        try { pf.LineRuleWithin = -1; } catch { } // msoTrue = lines (never crush exact spacing to 1pt!)
                        pf.SpaceBefore = spBefore;
                        pf.SpaceAfter = spAfter;
                    }
                }
                catch { }
            }

            if (opts.ApplyFontFamily)
            {
                string font = !string.IsNullOrWhiteSpace(zone?.FontName) ? zone.FontName : defaultPresetFont;
                if (!string.IsNullOrWhiteSpace(font))
                {
                    try { tr.Font.Name = font; } catch { }
                }
            }

            if (opts.ApplyFontSize)
            {
                float size = zone?.FontSizePt ?? defaultPresetSize;
                if (size > 0f)
                {
                    try { tr.Font.Size = size; } catch { }
                }
            }

            if (opts.ApplyTextStyle && zone != null)
            {
                if (zone.Bold.HasValue)
                {
                    try { tr.Font.Bold = zone.Bold.Value ? -1 : 0; } catch { }
                }
                if (zone.Italic.HasValue)
                {
                    try { tr.Font.Italic = zone.Italic.Value ? -1 : 0; } catch { }
                }
                if (!string.IsNullOrWhiteSpace(zone.TextColorHex) && ColorPalette.TryParseHex(zone.TextColorHex, out Color textColor))
                {
                    try
                    {
                        tr.Font.Fill.Visible = -1;
                        tr.Font.Fill.Solid();
                        tr.Font.Fill.ForeColor.RGB = ColorPalette.ToOleColor(textColor);
                    }
                    catch { }
                }
            }

            if (zone != null)
            {
                if (zone.HorizontalAlign.HasValue)
                {
                    int pptH = zone.HorizontalAlign.Value == HorizontalAlign.Left ? 1
                             : zone.HorizontalAlign.Value == HorizontalAlign.Center ? 2 : 3;
                    try
                    {
                        int pCount = Convert.ToInt32(tr.Paragraphs.Count);
                        for (int i = 1; i <= pCount; i++)
                        {
                            tr.Paragraphs[i].ParagraphFormat.Alignment = pptH;
                        }
                    }
                    catch { }
                }
                if (zone.VerticalAlign.HasValue)
                {
                    int pptV = zone.VerticalAlign.Value == VerticalAlign.Top ? 1
                             : zone.VerticalAlign.Value == VerticalAlign.Middle ? 3 : 4;
                    try { tf2.VerticalAnchor = pptV; } catch { }
                }
            }
        }

        private static bool DetectTargetTotalRow(dynamic tbl, int rows, int cols)
        {
            var texts = new List<string>();
            int boldCells = 0;
            int textCells = 0;
            for (int c = 1; c <= cols; c++)
            {
                try
                {
                    dynamic cell = tbl.Cell(rows, c);
                    string txt = Convert.ToString(cell.Shape.TextFrame2.TextRange.Text) ?? string.Empty;
                    texts.Add(txt);
                    if (txt.Trim().Length > 0)
                    {
                        textCells++;
                        if (Convert.ToInt32(cell.Shape.TextFrame2.TextRange.Font.Bold) == -1) boldCells++;
                    }
                }
                catch { }
            }
            bool alreadyBold = textCells > 0 && boldCells * 2 >= textCells;
            return TableZoneAnalyzer.LooksLikeTargetTotalRow(texts, alreadyBold);
        }

        private static void ApplyPptBorder(dynamic cell, int borderIdx, BorderRuleSpec rule)
        {
            if (rule == null || !rule.IsExplicit) return;
            try
            {
                dynamic edge = cell.Borders[borderIdx];
                if (edge == null) return;
                if (rule.Kind == BorderLineKind.None)
                {
                    edge.Visible = 0;
                    return;
                }
                edge.Visible = -1;
                // PowerPoint cell borders lack a double-line COM enum; map Double to crisp 1.5pt+ solid rule
                float weight = rule.Kind == BorderLineKind.Double
                    ? Math.Max(1.5f, rule.WidthPt * 2f)
                    : Math.Max(0.25f, rule.WidthPt);
                edge.Weight = weight;
                try { edge.DashStyle = rule.Kind == BorderLineKind.Dashed ? 4 : 1; } catch { }

                if (!string.IsNullOrWhiteSpace(rule.ColorHex) && ColorPalette.TryParseHex(rule.ColorHex, out Color col))
                {
                    edge.ForeColor.RGB = ColorPalette.ToOleColor(col);
                }
            }
            catch { }
        }

        private static BorderRuleSpec DominantBorder(List<BorderRuleSpec> edges)
        {
            var valid = new List<BorderRuleSpec>();
            foreach (var b in edges)
            {
                if (b != null && b.IsExplicit) valid.Add(b);
            }
            if (valid.Count == 0) return new BorderRuleSpec();
            BorderRuleSpec best = valid[0];
            int bestCount = 0;
            for (int i = 0; i < valid.Count; i++)
            {
                int count = 0;
                for (int j = 0; j < valid.Count; j++)
                {
                    if (BorderRuleSpec.VisuallyEqual(valid[i], valid[j])) count++;
                }
                if (count > bestCount)
                {
                    bestCount = count;
                    best = valid[i];
                }
            }
            return best.Clone();
        }

        private static string OleColorToHex(int oleColor)
        {
            int r = oleColor & 0xFF;
            int g = (oleColor >> 8) & 0xFF;
            int b = (oleColor >> 16) & 0xFF;
            return $"#{r:X2}{g:X2}{b:X2}";
        }
    }
}
