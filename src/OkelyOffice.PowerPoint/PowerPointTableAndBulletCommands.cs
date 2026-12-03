using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using OkelyOffice.ComInterop.Dialogs;
using OkelyOffice.Core;

namespace OkelyOffice.PowerPoint
{
    internal sealed class PptFormatSnapshot
    {
        public string FontName { get; set; }
        public float FontSize { get; set; }
        public int Bold { get; set; }
        public int Italic { get; set; }
        public int? FontColorRgb { get; set; }
        public bool FillVisible { get; set; }
        public int? FillColorRgb { get; set; }
        public bool LineVisible { get; set; }
        public int? LineColorRgb { get; set; }
        public float MarginTop { get; set; }
        public float MarginBottom { get; set; }
        public float MarginLeft { get; set; }
        public float MarginRight { get; set; }
        public int HorizontalAlignment { get; set; }
        public int VerticalAnchor { get; set; }
        public float SpaceBefore { get; set; }
        public float SpaceAfter { get; set; }
        public float SpaceWithin { get; set; }
        public bool HasCellBorders { get; set; }
        public float? BorderWeight { get; set; }
        public int? BorderColorRgb { get; set; }
    }

    internal sealed class PowerPointTableAndBulletCommands
    {
        private readonly PowerPointController _ctrl;
        private PptFormatSnapshot _snapshot;

        public PowerPointTableAndBulletCommands(PowerPointController ctrl)
        {
            _ctrl = ctrl;
        }

        // ---- Margins (text insets / cell padding — never moves or resizes shapes) ----

        public void ExecuteMarginAction(string tag)
        {
            if (!_ctrl.TryResolveTargets(allowSlideBulk: true, out var units, out _, out string err))
            {
                if (!string.IsNullOrEmpty(err)) UiPrompts.ShowWarning("Okely Office - Margins", err);
                return;
            }

            double? uniformCm = null;
            if (tag == "All0") uniformCm = 0.0;
            else if (tag == "All001") uniformCm = 0.01;
            else if (tag == "Set")
            {
                string raw = UiPrompts.PromptTextInput("Okely Office - Set Margins", "Enter non-negative margin value in cm (applies to all 4 edges):", "0.05");
                if (raw == null) return;
                if (!GeometryHelpers.TryParseNonNegativeCm(raw, out double parsed, out string parseErr))
                {
                    UiPrompts.ShowWarning("Okely Office - Invalid Margin", parseErr);
                    return;
                }
                uniformCm = parsed;
            }

            float deltaPt = (float)GeometryHelpers.CmToPoints(0.01);
            _ctrl.StartUndo();

            foreach (var u in units)
            {
                dynamic tf2 = u.Shape.TextFrame2;
                if (uniformCm.HasValue)
                {
                    float pt = (float)GeometryHelpers.CmToPoints(uniformCm.Value);
                    tf2.MarginTop = pt;
                    tf2.MarginBottom = pt;
                    tf2.MarginLeft = pt;
                    tf2.MarginRight = pt;
                }
                else if (tag == "TopInc") tf2.MarginTop = Convert.ToSingle(tf2.MarginTop) + deltaPt;
                else if (tag == "BottomInc") tf2.MarginBottom = Convert.ToSingle(tf2.MarginBottom) + deltaPt;
                else if (tag == "LRInc")
                {
                    tf2.MarginLeft = Convert.ToSingle(tf2.MarginLeft) + deltaPt;
                    tf2.MarginRight = Convert.ToSingle(tf2.MarginRight) + deltaPt;
                }
            }
        }

        // ---- Bullets ----

        public void ExecuteBulletAction(string tag)
        {
            if (!_ctrl.TryResolveTargets(allowSlideBulk: true, out var units, out _, out string err))
            {
                if (!string.IsNullOrEmpty(err)) UiPrompts.ShowWarning("Okely Office - Bullets", err);
                return;
            }

            _ctrl.StartUndo();

            foreach (var u in units)
            {
                dynamic tr = u.SelectedTextRange2 ?? u.Shape.TextFrame2.TextRange;
                int pCount = Convert.ToInt32(tr.Paragraphs.Count);
                for (int i = 1; i <= pCount; i++)
                {
                    dynamic pf = tr.Paragraphs[i].ParagraphFormat;

                    if (tag == "Off")
                    {
                        float savedLeft = Convert.ToSingle(pf.LeftIndent);
                        float savedFirst = Convert.ToSingle(pf.FirstLineIndent);
                        pf.Bullet.Type = 0; // msoBulletNone
                        SetLegacyBullet(u.Shape, tr.Paragraphs[i], 0);
                        pf.LeftIndent = savedLeft;
                        pf.FirstLineIndent = savedFirst;
                        continue;
                    }

                    if (tag == "Reset")
                    {
                        var g = BulletGeometry.DefaultReset;
                        pf.Bullet.Type = 1; // msoBulletUnnumbered
                        pf.Bullet.Character = 8226;
                        SetLegacyBullet(u.Shape, tr.Paragraphs[i], -1);
                        pf.LeftIndent = (float)g.TextPositionPt;
                        pf.FirstLineIndent = (float)g.HangingIndentPt;
                        SyncShapeRulerLevel(u.Shape, pf, g);
                        continue;
                    }

                    BulletGeometry current = BulletGeometry.FromWordIndents(
                        Convert.ToSingle(pf.LeftIndent),
                        Convert.ToSingle(pf.FirstLineIndent));

                    if (tag == "BulletInc") current = current.AdjustMargin(0.10);
                    else if (tag == "BulletDec") current = current.AdjustMargin(-0.10);
                    else if (tag == "GapInc") current = current.AdjustGap(0.10, minGapCm: 0.0);
                    else if (tag == "GapDec") current = current.AdjustGap(-0.10, minGapCm: 0.0);

                    pf.LeftIndent = (float)current.TextPositionPt;
                    pf.FirstLineIndent = (float)current.HangingIndentPt;
                    SyncShapeRulerLevel(u.Shape, pf, current);
                }
            }
        }

        private static void SyncShapeRulerLevel(dynamic shape, dynamic pf, BulletGeometry geom)
        {
            try
            {
                int lvl = 1;
                try { lvl = Math.Max(1, Math.Min(5, Convert.ToInt32(pf.IndentLevel))); } catch { }
                dynamic rulerLvl = shape.TextFrame.Ruler.Levels[lvl];
                rulerLvl.FirstMargin = (float)geom.MarkerPositionPt;
                rulerLvl.LeftMargin = (float)geom.TextPositionPt;
            }
            catch { }
        }

        private static void SetLegacyBullet(dynamic shape, dynamic paragraph2, int visible)
        {
            // TextRange2.Start is relative to the shape, even when the selection begins mid-shape.
            int start = Convert.ToInt32(paragraph2.Start);
            int length = Math.Max(1, Convert.ToInt32(paragraph2.Length));
            dynamic legacy = shape.TextFrame.TextRange.Characters(start, length);
            legacy.ParagraphFormat.Bullet.Visible = visible;
        }

        // ---- Clean Table (reaches EVERY cell including last cell; idempotent; preserves bullets/data/neighbouring tables) ----

        public void CleanTable()
        {
            if (!_ctrl.TryResolveTargets(allowSlideBulk: true, out var units, out _, out string err))
            {
                if (!string.IsNullOrEmpty(err)) UiPrompts.ShowWarning("Okely Office - Clean Table", err);
                return;
            }

            _ctrl.StartUndo();

            foreach (var u in units)
            {
                dynamic tr = u.Shape.TextFrame2.TextRange;
                int pCount = Convert.ToInt32(tr.Paragraphs.Count);
                for (int i = 1; i <= pCount; i++)
                {
                    dynamic para = tr.Paragraphs[i];
                    string text = Convert.ToString(para.Text) ?? string.Empty;

                    // Surgically remove ONLY leading pasted whitespace characters at start of paragraph
                    int trimCount = TableCleanupLogic.CountLeadingPastedWhitespace(text);
                    if (trimCount > 0)
                    {
                        para.Characters[1, trimCount].Delete();
                    }

                    dynamic pf = para.ParagraphFormat;
                    pf.SpaceBefore = 0f;
                    pf.SpaceAfter = 0f;
                    pf.LineRuleWithin = -1; // msoTrue
                    pf.SpaceWithin = 1.0f;

                    // Clear plain-text indents ONLY; preserve bullets & numbering!
                    int bulletType = 0;
                    try { bulletType = Convert.ToInt32(pf.Bullet.Type); } catch { }
                    if (bulletType == 0) // msoBulletNone
                    {
                        pf.LeftIndent = 0f;
                        pf.FirstLineIndent = 0f;
                    }
                }
            }
        }

        // ---- Copy Table / Paste Table ----

        public void CopyTable()
        {
            if (!_ctrl.TryResolveTargets(allowSlideBulk: false, out var units, out _, out string err))
            {
                if (!string.IsNullOrEmpty(err)) UiPrompts.ShowWarning("Okely Office - Copy Table", err);
                return;
            }

            PptTargetUnit src = units[0];
            dynamic shp = src.Shape;
            dynamic tf2 = shp.TextFrame2;
            dynamic tr = tf2.TextRange;
            dynamic font = tr.Font;
            dynamic pf = tr.ParagraphFormat;

            var snap = new PptFormatSnapshot
            {
                FontName = Convert.ToString(font.Name),
                FontSize = Convert.ToSingle(font.Size),
                Bold = Convert.ToInt32(font.Bold),
                Italic = Convert.ToInt32(font.Italic),
                MarginTop = Convert.ToSingle(tf2.MarginTop),
                MarginBottom = Convert.ToSingle(tf2.MarginBottom),
                MarginLeft = Convert.ToSingle(tf2.MarginLeft),
                MarginRight = Convert.ToSingle(tf2.MarginRight),
                HorizontalAlignment = Convert.ToInt32(pf.Alignment),
                VerticalAnchor = Convert.ToInt32(tf2.VerticalAnchor),
                SpaceBefore = Convert.ToSingle(pf.SpaceBefore),
                SpaceAfter = Convert.ToSingle(pf.SpaceAfter),
                SpaceWithin = Convert.ToSingle(pf.SpaceWithin)
            };

            try
            {
                if (Convert.ToInt32(font.Fill.Visible) == -1)
                {
                    snap.FontColorRgb = Convert.ToInt32(font.Fill.ForeColor.RGB);
                }
            }
            catch { }

            try
            {
                snap.FillVisible = Convert.ToInt32(shp.Fill.Visible) == -1;
                if (snap.FillVisible)
                {
                    snap.FillColorRgb = Convert.ToInt32(shp.Fill.ForeColor.RGB);
                }
            }
            catch { }

            try
            {
                snap.LineVisible = Convert.ToInt32(shp.Line.Visible) == -1;
                if (snap.LineVisible)
                {
                    snap.LineColorRgb = Convert.ToInt32(shp.Line.ForeColor.RGB);
                }
            }
            catch { }

            if (src.IsTableCell)
            {
                try
                {
                    dynamic border = src.Cell.Borders[3]; // ppBorderBottom = 3
                    if (Convert.ToInt32(border.Visible) == -1)
                    {
                        snap.HasCellBorders = true;
                        snap.BorderWeight = Convert.ToSingle(border.Weight);
                        snap.BorderColorRgb = Convert.ToInt32(border.ForeColor.RGB);
                    }
                }
                catch { }
            }

            _snapshot = snap;
        }

        public void PasteTable()
        {
            if (_snapshot == null)
            {
                UiPrompts.ShowWarning("Okely Office - Paste Table", "No formatting snapshot has been copied yet. Use Copy Table first.");
                return;
            }
            if (!_ctrl.TryResolveTargets(allowSlideBulk: false, out var units, out _, out string err))
            {
                if (!string.IsNullOrEmpty(err)) UiPrompts.ShowWarning("Okely Office - Paste Table", err);
                return;
            }

            var unsupportedNotes = new HashSet<string>();
            _ctrl.StartUndo();

            foreach (var u in units)
            {
                dynamic shp = u.Shape;
                dynamic tf2 = shp.TextFrame2;
                dynamic tr = tf2.TextRange;

                // Preserve content, position, and dimensions strictly!
                tf2.MarginTop = _snapshot.MarginTop;
                tf2.MarginBottom = _snapshot.MarginBottom;
                tf2.MarginLeft = _snapshot.MarginLeft;
                tf2.MarginRight = _snapshot.MarginRight;
                tf2.VerticalAnchor = _snapshot.VerticalAnchor;

                if (_snapshot.FillVisible && _snapshot.FillColorRgb.HasValue)
                {
                    shp.Fill.Visible = -1;
                    shp.Fill.Solid();
                    shp.Fill.ForeColor.RGB = _snapshot.FillColorRgb.Value;
                }
                else
                {
                    try { shp.Fill.Visible = 0; } catch { }
                }

                try
                {
                    if (_snapshot.LineVisible && _snapshot.LineColorRgb.HasValue)
                    {
                        shp.Line.Visible = -1;
                        shp.Line.ForeColor.RGB = _snapshot.LineColorRgb.Value;
                    }
                    else
                    {
                        shp.Line.Visible = 0;
                    }
                }
                catch { }

                if (!string.IsNullOrEmpty(_snapshot.FontName)) tr.Font.Name = _snapshot.FontName;
                if (_snapshot.FontSize > 0) tr.Font.Size = _snapshot.FontSize;
                if (_snapshot.Bold == 0 || _snapshot.Bold == -1) tr.Font.Bold = _snapshot.Bold;
                if (_snapshot.Italic == 0 || _snapshot.Italic == -1) tr.Font.Italic = _snapshot.Italic;
                if (_snapshot.FontColorRgb.HasValue)
                {
                    tr.Font.Fill.Visible = -1;
                    tr.Font.Fill.Solid();
                    tr.Font.Fill.ForeColor.RGB = _snapshot.FontColorRgb.Value;
                }

                int pCount = Convert.ToInt32(tr.Paragraphs.Count);
                for (int i = 1; i <= pCount; i++)
                {
                    dynamic pf = tr.Paragraphs[i].ParagraphFormat;
                    if (_snapshot.HorizontalAlignment > 0) pf.Alignment = _snapshot.HorizontalAlignment;
                    if (_snapshot.SpaceBefore >= 0) pf.SpaceBefore = _snapshot.SpaceBefore;
                    if (_snapshot.SpaceAfter >= 0) pf.SpaceAfter = _snapshot.SpaceAfter;
                    if (_snapshot.SpaceWithin > 0) pf.SpaceWithin = _snapshot.SpaceWithin;
                }

                if (_snapshot.HasCellBorders)
                {
                    if (u.IsTableCell)
                    {
                        for (int b = 1; b <= 4; b++)
                        {
                            try
                            {
                                dynamic edge = u.Cell.Borders[b];
                                edge.Visible = -1;
                                if (_snapshot.BorderWeight.HasValue) edge.Weight = _snapshot.BorderWeight.Value;
                                if (_snapshot.BorderColorRgb.HasValue) edge.ForeColor.RGB = _snapshot.BorderColorRgb.Value;
                            }
                            catch { }
                        }
                    }
                    else
                    {
                        unsupportedNotes.Add("Table cell borders cannot be applied to non-table text shapes.");
                    }
                }
            }

            if (unsupportedNotes.Count > 0)
            {
                UiPrompts.ShowInfo("Okely Office - Paste Table Notes", string.Join(Environment.NewLine, unsupportedNotes));
            }
        }

        // ---- Inspect (non-destructive) ----

        public void InspectSelection()
        {
            if (!_ctrl.TryResolveTargets(allowSlideBulk: false, out var units, out _, out string err))
            {
                if (!string.IsNullOrEmpty(err)) UiPrompts.ShowWarning("Okely Office - Inspect", err);
                return;
            }

            var sb = new StringBuilder();
            sb.AppendLine($"Target units: {units.Count} (Table cells: {units.FindAll(x => x.IsTableCell).Count})");

            string mTop = Summarize(units, u => GeometryHelpers.PointsToCm(Convert.ToDouble(u.Shape.TextFrame2.MarginTop)).ToString("F3", CultureInfo.InvariantCulture));
            string mBot = Summarize(units, u => GeometryHelpers.PointsToCm(Convert.ToDouble(u.Shape.TextFrame2.MarginBottom)).ToString("F3", CultureInfo.InvariantCulture));
            string mLeft = Summarize(units, u => GeometryHelpers.PointsToCm(Convert.ToDouble(u.Shape.TextFrame2.MarginLeft)).ToString("F3", CultureInfo.InvariantCulture));
            string mRight = Summarize(units, u => GeometryHelpers.PointsToCm(Convert.ToDouble(u.Shape.TextFrame2.MarginRight)).ToString("F3", CultureInfo.InvariantCulture));
            sb.AppendLine($"Margins (cm): Top={mTop}, Bottom={mBot}, Left={mLeft}, Right={mRight}");

            sb.AppendLine($"VerticalAnchor: {Summarize(units, u => Convert.ToString(u.Shape.TextFrame2.VerticalAnchor))}");
            sb.AppendLine($"AutoFit (AutoSize): {Summarize(units, u => Convert.ToString(u.Shape.TextFrame2.AutoSize))}");
            sb.AppendLine($"WordWrap: {Summarize(units, u => Convert.ToString(u.Shape.TextFrame2.WordWrap))}");
            sb.AppendLine($"Alignment: {Summarize(units, u => Convert.ToString(u.Shape.TextFrame2.TextRange.ParagraphFormat.Alignment))}");
            sb.AppendLine($"SpaceBefore/After: {Summarize(units, u => Convert.ToString(u.Shape.TextFrame2.TextRange.ParagraphFormat.SpaceBefore))} / {Summarize(units, u => Convert.ToString(u.Shape.TextFrame2.TextRange.ParagraphFormat.SpaceAfter))}");
            sb.AppendLine($"Bullet Type: {Summarize(units, u => Convert.ToString(u.Shape.TextFrame2.TextRange.ParagraphFormat.Bullet.Type))}");

            UiPrompts.ShowInspectReport("Okely Office - PowerPoint Inspect", sb.ToString());
        }

        private static string Summarize(List<PptTargetUnit> units, Func<PptTargetUnit, string> selector)
        {
            var distinct = new HashSet<string>();
            foreach (var u in units)
            {
                try { distinct.Add(selector(u)); } catch { distinct.Add("(n/a)"); }
            }
            if (distinct.Count == 0) return "(none)";
            if (distinct.Count == 1)
            {
                foreach (var v in distinct) return v;
            }
            return "(Mixed)";
        }
    }
}
