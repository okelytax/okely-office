using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using OkelyOffice.ComInterop.Dialogs;
using OkelyOffice.Core;

namespace OkelyOffice.Outlook
{
    internal sealed class OutlookTableSnapshot
    {
        public string StyleName { get; set; }
        public float TopPaddingPt { get; set; }
        public float BottomPaddingPt { get; set; }
        public float LeftPaddingPt { get; set; }
        public float RightPaddingPt { get; set; }
    }

    /// <summary>
    /// Implements Outlook WordEditor editing controls: Spacing 0, Indent 0, Margins &amp; Table Layout
    /// (All 0, All 0.01, Set, Top/Bottom/LR +0.01, Fixed layout, Cell indents 0), Bullets &amp; Fixed Positioning,
    /// Profile Colours, Clean Table, Copy Table, Paste Table, and Inspect.
    /// </summary>
    internal sealed class OutlookWordEditorCommands
    {
        private readonly OutlookController _ctrl;
        private readonly AlignmentCycleEngine _fixedAlignment = new AlignmentCycleEngine(OfficeHostKind.Outlook);
        private OutlookTableSnapshot _tableSnapshot;

        public OutlookWordEditorCommands(OutlookController ctrl)
        {
            _ctrl = ctrl;
        }

        public void ExecuteEditorAction(string tag, object context)
        {
            if (!_ctrl.TryResolveEditableDraft(context, out EditableDraftContext ctx, out string reason))
            {
                UiPrompts.ShowWarning("Okely Office - Outlook", reason);
                return;
            }

            dynamic doc = ctx.WordDocument;
            dynamic sel = doc.Application.Selection;

            switch (tag)
            {
                case "Spacing0":
                    if (!EnsureStillEditable(ctx, "Okely Office - Outlook")) return;
                    RunWithUndo((object)doc, "Okely Spacing 0", () => ApplySpacingOrIndent(sel, clearIndents: false));
                    break;
                case "Indent0":
                    if (!EnsureStillEditable(ctx, "Okely Office - Outlook")) return;
                    RunWithUndo((object)doc, "Okely Indent 0", () => ApplySpacingOrIndent(sel, clearIndents: true));
                    break;
                case "CleanTable":
                    RunCleanTable(ctx, doc, sel);
                    break;
                case "CopyTable":
                    RunCopyTable(sel);
                    break;
                case "PasteTable":
                    RunPasteTable(ctx, doc, sel);
                    break;
                case "Inspect":
                    RunInspect(doc, sel);
                    break;
            }
        }

        private bool EnsureStillEditable(EditableDraftContext ctx, string title)
        {
            if (!_ctrl.TryRevalidateEditableDraftForMutation(ctx, out string reason))
            {
                UiPrompts.ShowWarning(title, reason);
                return false;
            }
            return true;
        }

        public void ExecuteMarginAction(string tag, object context)
        {
            if (!_ctrl.TryResolveEditableDraft(context, out EditableDraftContext ctx, out string reason))
            {
                UiPrompts.ShowWarning("Okely Office - Margins", reason);
                return;
            }

            dynamic doc = ctx.WordDocument;
            dynamic sel = doc.Application.Selection;

            if (tag == "FixedLayout")
            {
                if (!TryResolveContainingTables(sel, out List<dynamic> tables))
                {
                    UiPrompts.ShowWarning("Okely Office - Fixed Layout", "Place the caret in or select cells of a table first.");
                    return;
                }
                if (!EnsureStillEditable(ctx, "Okely Office - Fixed Layout")) return;
                RunWithUndo((object)doc, "Okely Fixed Layout", () =>
                {
                    foreach (dynamic tbl in tables)
                    {
                        tbl.AllowAutoFit = false;
                    }
                });
                return;
            }

            if (tag == "CellIndents0")
            {
                if (!TryResolveTargetCells(sel, out List<dynamic> targetCells))
                {
                    UiPrompts.ShowWarning("Okely Office - Cell Indents 0", "Select table cells or place the caret inside a table cell.");
                    return;
                }
                if (!EnsureStillEditable(ctx, "Okely Office - Cell Indents 0")) return;
                RunWithUndo((object)doc, "Okely Cell Indents 0", () =>
                {
                    foreach (dynamic cell in targetCells)
                    {
                        foreach (dynamic para in cell.Range.Paragraphs)
                        {
                            int listType = 0;
                            try { listType = Convert.ToInt32(para.Range.ListFormat.ListType); } catch { }
                            if (listType == 0) // Plain text only; preserve list indents!
                            {
                                para.Format.LeftIndent = 0f;
                                para.Format.RightIndent = 0f;
                                para.Format.FirstLineIndent = 0f;
                            }
                        }
                    }
                });
                return;
            }

            List<dynamic> cells = null;
            bool hasShapes = TryGetSelectedShapes(sel, out List<dynamic> shapes);
            bool hasCells = !hasShapes && TryResolveTargetCells(sel, out cells);
            if (!hasShapes && !hasCells)
            {
                UiPrompts.ShowWarning("Okely Office - Margins", "Select table cells, a whole table, or a text box first.");
                return;
            }

            double? uniformCm = null;
            if (tag == "All0") uniformCm = 0.0;
            else if (tag == "All001") uniformCm = 0.01;
            else if (tag == "Set")
            {
                string raw = UiPrompts.PromptTextInput("Okely Office - Set Margins", "Enter non-negative padding value in cm (all 4 edges):", "0.05");
                if (raw == null) return;
                if (!GeometryHelpers.TryParseNonNegativeCm(raw, out double parsed, out string err))
                {
                    UiPrompts.ShowWarning("Okely Office - Invalid Margin", err);
                    return;
                }
                uniformCm = parsed;
            }

            if (!EnsureStillEditable(ctx, "Okely Office - Margins")) return;

            float deltaPt = (float)GeometryHelpers.CmToPoints(0.01);
            RunWithUndo((object)doc, "Okely Margins", () =>
            {
                if (hasShapes)
                {
                    foreach (dynamic shp in shapes)
                    {
                        dynamic tf = shp.TextFrame;
                        if (uniformCm.HasValue)
                        {
                            float pt = (float)GeometryHelpers.CmToPoints(uniformCm.Value);
                            tf.MarginTop = pt; tf.MarginBottom = pt; tf.MarginLeft = pt; tf.MarginRight = pt;
                        }
                        else if (tag == "TopInc") tf.MarginTop = Convert.ToSingle(tf.MarginTop) + deltaPt;
                        else if (tag == "BottomInc") tf.MarginBottom = Convert.ToSingle(tf.MarginBottom) + deltaPt;
                        else if (tag == "LRInc")
                        {
                            tf.MarginLeft = Convert.ToSingle(tf.MarginLeft) + deltaPt;
                            tf.MarginRight = Convert.ToSingle(tf.MarginRight) + deltaPt;
                        }
                    }
                    return;
                }

                // Preserve AutoFit and paragraph indents strictly!
                foreach (dynamic cell in cells)
                {
                    if (uniformCm.HasValue)
                    {
                        float pt = (float)GeometryHelpers.CmToPoints(uniformCm.Value);
                        cell.TopPadding = pt; cell.BottomPadding = pt; cell.LeftPadding = pt; cell.RightPadding = pt;
                    }
                    else if (tag == "TopInc") cell.TopPadding = Convert.ToSingle(cell.TopPadding) + deltaPt;
                    else if (tag == "BottomInc") cell.BottomPadding = Convert.ToSingle(cell.BottomPadding) + deltaPt;
                    else if (tag == "LRInc")
                    {
                        cell.LeftPadding = Convert.ToSingle(cell.LeftPadding) + deltaPt;
                        cell.RightPadding = Convert.ToSingle(cell.RightPadding) + deltaPt;
                    }
                }
            });
        }

        public void ExecuteBulletAction(string tag, object context)
        {
            if (!_ctrl.TryResolveEditableDraft(context, out EditableDraftContext ctx, out string reason))
            {
                UiPrompts.ShowWarning("Okely Office - Bullets", reason);
                return;
            }

            if (tag == "ProfileDefault" && !_ctrl.HasValidBulletPreset)
            {
                UiPrompts.ShowInfo("Okely Office - Bullets", "No valid external profile bullet preset is configured.");
                return;
            }

            dynamic doc = ctx.WordDocument;
            dynamic sel = doc.Application.Selection;

            if (!EnsureStillEditable(ctx, "Okely Office - Bullets")) return;

            RunWithUndo((object)doc, "Okely Bullets", () =>
            {
                dynamic targetRange = sel.Range;

                if (tag == "Off")
                {
                    var saved = new List<Tuple<object, float, float>>();
                    foreach (dynamic p in targetRange.Paragraphs)
                    {
                        saved.Add(new Tuple<object, float, float>((object)p, Convert.ToSingle(p.Format.LeftIndent), Convert.ToSingle(p.Format.FirstLineIndent)));
                    }
                    foreach (var s in saved)
                    {
                        dynamic para = s.Item1;
                        try
                        {
                            object lf = para.Range.ListFormat;
                            lf.GetType().InvokeMember("RemoveNumbers", System.Reflection.BindingFlags.InvokeMethod, null, lf, null);
                        }
                        catch { }
                        para.Format.LeftIndent = s.Item2;
                        para.Format.FirstLineIndent = s.Item3;
                    }
                    return;
                }

                if (tag == "Reset")
                {
                    ApplyBulletGeometry(doc.Application, targetRange, BulletGeometry.DefaultReset, ensureBulletApplied: true, bulletFont: _ctrl.Profile.BulletFont);
                    return;
                }

                if (tag == "ProfileDefault")
                {
                    BulletProfilePreset bp = _ctrl.Profile.GetEffectiveBulletPreset(clampOutlookRange: true);
                    ApplyBulletGeometry(doc.Application, targetRange, new BulletGeometry(bp.MarginToBulletCm, bp.BulletToTextCm), ensureBulletApplied: true, bulletFont: bp.BulletFont);
                    return;
                }

                foreach (dynamic p in targetRange.Paragraphs)
                {
                    BulletGeometry geom = BulletGeometry.FromWordIndents(
                        Convert.ToSingle(p.Format.LeftIndent),
                        Convert.ToSingle(p.Format.FirstLineIndent));

                    if (tag == "MbInc") geom = geom.AdjustMargin(0.10);
                    else if (tag == "MbDec") geom = geom.AdjustMargin(-0.10);
                    else if (tag == "BtInc") geom = geom.AdjustGap(0.10, minGapCm: 0.10);
                    else if (tag == "BtDec") geom = geom.AdjustGap(-0.10, minGapCm: 0.10);

                    ApplyBulletGeometry(doc.Application, p.Range, geom, ensureBulletApplied: false, bulletFont: _ctrl.Profile.BulletFont);
                }
            });
        }

        public void ExecuteAlignmentAction(string tag, object context)
        {
            if (!_ctrl.TryResolveEditableDraft(context, out EditableDraftContext ctx, out string reason))
            {
                UiPrompts.ShowWarning("Okely Office - Positioning", reason);
                return;
            }

            // Fixed non-cycling positioning in Classic Outlook!
            AlignmentButtonKind btn = tag == "TopLeft"
                ? AlignmentButtonKind.TopLeft
                : tag == "Centre"
                    ? AlignmentButtonKind.Centre
                    : AlignmentButtonKind.TopRight;
            AlignmentDecision dec = _fixedAlignment.Next(btn, "fixed");

            int wdAlignH = dec.Horizontal == HorizontalAlign.Left ? 0
                         : dec.Horizontal == HorizontalAlign.Center ? 1
                         : 2;
            int wdCellV = dec.Vertical == VerticalAlign.Middle ? 1 : 0; // Middle or Top
            int msoAnchor = dec.Vertical == VerticalAlign.Middle ? 3 : 1;

            dynamic doc = ctx.WordDocument;
            dynamic sel = doc.Application.Selection;

            if (!EnsureStillEditable(ctx, "Okely Office - Positioning")) return;

            RunWithUndo((object)doc, "Okely Position", () =>
            {
                if (TryGetSelectedShapes(sel, out List<dynamic> shapes))
                {
                    foreach (dynamic shp in shapes)
                    {
                        shp.TextFrame.TextRange.ParagraphFormat.Alignment = wdAlignH;
                        try { shp.TextFrame.VerticalAnchor = msoAnchor; } catch { }
                    }
                    return;
                }
                if (TryResolveTargetCells(sel, out List<dynamic> cells))
                {
                    foreach (dynamic cell in cells)
                    {
                        cell.Range.ParagraphFormat.Alignment = wdAlignH;
                        cell.VerticalAlignment = wdCellV;
                    }
                    return;
                }
                sel.ParagraphFormat.Alignment = wdAlignH;
            });
        }

        public void ApplySwatch(string swatchTag, object context)
        {
            if (!Enum.TryParse(swatchTag, true, out SwatchKind kind)) return;
            ColorApplicationResult res = _ctrl.Profile.Palette.ResolveApplication(
                kind,
                _ctrl.ColorTextMode,
                _ctrl.ColorFillMode,
                lightFallback: System.Drawing.SystemColors.Window,
                darkFallback: System.Drawing.SystemColors.ControlText);
            if (!res.Applied)
            {
                UiPrompts.ShowInfo("Okely Office - Profile Colours", res.Message);
                return;
            }
            if (!_ctrl.TryResolveEditableDraft(context, out EditableDraftContext ctx, out string reason))
            {
                UiPrompts.ShowWarning("Okely Office - Profile Colours", reason);
                return;
            }

            dynamic doc = ctx.WordDocument;
            dynamic sel = doc.Application.Selection;

            if (!EnsureStillEditable(ctx, "Okely Office - Profile Colours")) return;

            RunWithUndo((object)doc, "Okely Profile Colour", () =>
            {
                if (TryGetSelectedShapes(sel, out List<dynamic> shapes))
                {
                    foreach (dynamic shp in shapes)
                    {
                        if (res.FillOleColor.HasValue)
                        {
                            shp.Fill.Visible = -1;
                            shp.Fill.Solid();
                            shp.Fill.ForeColor.RGB = res.FillOleColor.Value;
                        }
                        if (res.TextOleColor.HasValue)
                        {
                            shp.TextFrame.TextRange.Font.Color = res.TextOleColor.Value;
                        }
                    }
                    return;
                }
                if (TryResolveTargetCells(sel, out List<dynamic> cells))
                {
                    foreach (dynamic cell in cells)
                    {
                        if (res.FillOleColor.HasValue)
                        {
                            cell.Shading.Texture = 0;
                            cell.Shading.BackgroundPatternColor = res.FillOleColor.Value;
                        }
                        if (res.TextOleColor.HasValue)
                        {
                            cell.Range.Font.Color = res.TextOleColor.Value;
                        }
                    }
                    return;
                }
                if (res.FillOleColor.HasValue)
                {
                    sel.Range.Shading.Texture = 0;
                    sel.Range.Shading.BackgroundPatternColor = res.FillOleColor.Value;
                }
                if (res.TextOleColor.HasValue)
                {
                    sel.Range.Font.Color = res.TextOleColor.Value;
                }
            });
        }

        private void RunCleanTable(EditableDraftContext ctx, dynamic doc, dynamic sel)
        {
            if (!TryResolveTargetCells(sel, out List<dynamic> cells))
            {
                UiPrompts.ShowWarning("Okely Office - Clean Table", "Select table cells or a whole table first.");
                return;
            }

            if (!EnsureStillEditable(ctx, "Okely Office - Clean Table")) return;

            RunWithUndo((object)doc, "Okely Clean Table", () =>
            {
                foreach (dynamic cell in cells)
                {
                    dynamic cellRange = cell.Range;
                    int pCount = Convert.ToInt32(cellRange.Paragraphs.Count);
                    for (int i = 1; i <= pCount; i++)
                    {
                        dynamic para = cellRange.Paragraphs[i];
                        dynamic pRange = para.Range;
                        string raw = Convert.ToString(pRange.Text) ?? string.Empty;
                        int trimCount = TableCleanupLogic.CountLeadingPastedWhitespace(raw);
                        if (trimCount > 0)
                        {
                            int sPos = Convert.ToInt32(pRange.Start);
                            doc.Range(sPos, sPos + trimCount).Delete();
                        }

                        dynamic pf = para.Format;
                        pf.SpaceBefore = 0f;
                        pf.SpaceAfter = 0f;
                        pf.SpaceBeforeAuto = 0;
                        pf.SpaceAfterAuto = 0;
                        pf.LineSpacingRule = 0;

                        int listType = 0;
                        try { listType = Convert.ToInt32(pRange.ListFormat.ListType); } catch { }
                        if (listType == 0)
                        {
                            pf.LeftIndent = 0f;
                            pf.RightIndent = 0f;
                            pf.FirstLineIndent = 0f;
                        }
                    }
                }
            });
        }

        private void RunCopyTable(dynamic sel)
        {
            if (!TryResolveSingleTable(sel, out dynamic tbl))
            {
                UiPrompts.ShowWarning("Okely Office - Copy Table", "Place the caret in or select a single unambiguous table.");
                return;
            }

            string styleName = null;
            try { styleName = Convert.ToString(tbl.Style.NameLocal); } catch { }
            _tableSnapshot = new OutlookTableSnapshot
            {
                StyleName = styleName,
                TopPaddingPt = Convert.ToSingle(tbl.TopPadding),
                BottomPaddingPt = Convert.ToSingle(tbl.BottomPadding),
                LeftPaddingPt = Convert.ToSingle(tbl.LeftPadding),
                RightPaddingPt = Convert.ToSingle(tbl.RightPadding)
            };
        }

        private void RunPasteTable(EditableDraftContext ctx, dynamic doc, dynamic sel)
        {
            if (_tableSnapshot == null)
            {
                UiPrompts.ShowWarning("Okely Office - Paste Table", "No table snapshot has been copied yet. Use Copy Table first.");
                return;
            }
            if (!TryResolveSingleTable(sel, out dynamic tbl))
            {
                UiPrompts.ShowWarning("Okely Office - Paste Table", "Place the caret in or select a target table first.");
                return;
            }

            if (!EnsureStillEditable(ctx, "Okely Office - Paste Table")) return;

            RunWithUndo((object)doc, "Okely Paste Table", () =>
            {
                if (!string.IsNullOrEmpty(_tableSnapshot.StyleName))
                {
                    try { tbl.Style = _tableSnapshot.StyleName; } catch { }
                }
                tbl.TopPadding = _tableSnapshot.TopPaddingPt;
                tbl.BottomPadding = _tableSnapshot.BottomPaddingPt;
                tbl.LeftPadding = _tableSnapshot.LeftPaddingPt;
                tbl.RightPadding = _tableSnapshot.RightPaddingPt;
            });
        }

        private void RunInspect(dynamic doc, dynamic sel)
        {
            var sb = new StringBuilder();
            sb.AppendLine($"Selection: Start={sel.Start}, End={sel.End}, InTable={sel.Information[12]}");
            try
            {
                dynamic pf = sel.ParagraphFormat;
                sb.AppendLine($"SpaceBefore={FormatFloat(pf.SpaceBefore)} pt, SpaceAfter={FormatFloat(pf.SpaceAfter)} pt, LineSpacingRule={pf.LineSpacingRule}");
                sb.AppendLine($"LeftIndent={FormatFloat(pf.LeftIndent)} pt, RightIndent={FormatFloat(pf.RightIndent)} pt, FirstLineIndent={FormatFloat(pf.FirstLineIndent)} pt");
            }
            catch { }

            if (TryResolveTargetCells(sel, out List<dynamic> cells))
            {
                dynamic first = cells[0];
                sb.AppendLine($"Target table cells: {cells.Count}");
                sb.AppendLine($"First cell padding (cm): Top={GeometryHelpers.PointsToCm(Convert.ToDouble(first.TopPadding)):F3}, Bottom={GeometryHelpers.PointsToCm(Convert.ToDouble(first.BottomPadding)):F3}, Left={GeometryHelpers.PointsToCm(Convert.ToDouble(first.LeftPadding)):F3}, Right={GeometryHelpers.PointsToCm(Convert.ToDouble(first.RightPadding)):F3}");
            }
            UiPrompts.ShowInspectReport("Okely Office - Outlook Inspect", sb.ToString());
        }

        private static void ApplySpacingOrIndent(dynamic sel, bool clearIndents)
        {
            foreach (dynamic p in sel.Paragraphs)
            {
                dynamic pf = p.Format;
                pf.SpaceBefore = 0f;
                pf.SpaceAfter = 0f;
                pf.SpaceBeforeAuto = 0;
                pf.SpaceAfterAuto = 0;
                pf.LineSpacingRule = 0;
                if (clearIndents)
                {
                    pf.LeftIndent = 0f;
                    pf.RightIndent = 0f;
                    pf.FirstLineIndent = 0f;
                }
            }
        }

        private static void ApplyBulletGeometry(dynamic wordApp, dynamic range, BulletGeometry geom, bool ensureBulletApplied, string bulletFont = null)
        {
            int trailingChar = geom.UsesTrailingSpace ? 1 : 0; // wdTrailingSpace=1 (<0.15 cm), wdTrailingTab=0 (>=0.15 cm)
            if (ensureBulletApplied)
            {
                dynamic gallery = wordApp.ListGalleries[1];
                dynamic template = gallery.ListTemplates[1];
                dynamic level = template.ListLevels[1];
                level.NumberPosition = (float)geom.MarkerPositionPt;
                level.TextPosition = (float)geom.TextPositionPt;
                level.TabPosition = (float)geom.TextPositionPt;
                level.TrailingCharacter = trailingChar;
                if (!string.IsNullOrWhiteSpace(bulletFont))
                {
                    try { level.Font.Name = bulletFont; } catch { }
                }
                range.ListFormat.ApplyListTemplateWithLevel(template, ContinuePreviousList: false, ApplyTo: 0, DefaultListBehavior: 2);
            }
            try
            {
                if (range.ListFormat.ListTemplate != null)
                {
                    int lvlNum = 1;
                    try { lvlNum = Math.Max(1, Convert.ToInt32(range.ListFormat.ListLevelNumber)); } catch { }
                    dynamic lvl = range.ListFormat.ListTemplate.ListLevels[lvlNum];
                    lvl.NumberPosition = (float)geom.MarkerPositionPt;
                    lvl.TextPosition = (float)geom.TextPositionPt;
                    lvl.TabPosition = (float)geom.TextPositionPt;
                    lvl.TrailingCharacter = trailingChar;
                    if (!string.IsNullOrWhiteSpace(bulletFont))
                    {
                        try { lvl.Font.Name = bulletFont; } catch { }
                    }
                }
            }
            catch { }
            foreach (dynamic p in range.Paragraphs)
            {
                p.Format.LeftIndent = (float)geom.TextPositionPt;
                p.Format.FirstLineIndent = (float)geom.HangingIndentPt;
            }
        }

        private static bool TryResolveTargetCells(object selObj, out List<dynamic> cells)
        {
            dynamic sel = selObj;
            cells = new List<dynamic>();
            try
            {
                if (!Convert.ToBoolean(sel.Information[12])) return false;
                if (Convert.ToInt32(sel.Tables.Count) == 1)
                {
                    dynamic tbl = sel.Tables[1];
                    if (Convert.ToInt32(sel.Range.Start) <= Convert.ToInt32(tbl.Range.Start) &&
                        Convert.ToInt32(sel.Range.End) >= Convert.ToInt32(tbl.Range.End) - 1)
                    {
                        foreach (dynamic cell in tbl.Range.Cells) cells.Add(cell);
                        return cells.Count > 0;
                    }
                }
                if (sel.Cells != null && Convert.ToInt32(sel.Cells.Count) > 0)
                {
                    foreach (dynamic cell in sel.Cells) cells.Add(cell);
                    return cells.Count > 0;
                }
            }
            catch { }
            return false;
        }

        private static bool TryResolveContainingTables(object selObj, out List<dynamic> tables)
        {
            dynamic sel = selObj;
            tables = new List<dynamic>();
            try
            {
                if (!Convert.ToBoolean(sel.Information[12])) return false;
                foreach (dynamic tbl in sel.Tables) tables.Add(tbl);
                return tables.Count > 0;
            }
            catch { return false; }
        }

        private static bool TryResolveSingleTable(object selObj, out dynamic table)
        {
            dynamic sel = selObj;
            table = null;
            try
            {
                if (!Convert.ToBoolean(sel.Information[12])) return false;
                if (Convert.ToInt32(sel.Tables.Count) != 1) return false;
                table = sel.Tables[1];
                return table != null;
            }
            catch { return false; }
        }

        private static bool TryGetSelectedShapes(object selObj, out List<dynamic> shapes)
        {
            dynamic sel = selObj;
            shapes = new List<dynamic>();
            try
            {
                if (Convert.ToInt32(sel.Type) == 8 && sel.ShapeRange != null)
                {
                    foreach (dynamic shp in sel.ShapeRange) shapes.Add(shp);
                    return shapes.Count > 0;
                }
            }
            catch { }
            return false;
        }

        private static string FormatFloat(object val)
        {
            float f = Convert.ToSingle(val);
            if (Math.Abs(f - 9999999f) < 1f) return "(Mixed)";
            return f.ToString("F2", CultureInfo.InvariantCulture);
        }

        private static void RunWithUndo(object docObj, string name, Action action)
        {
            dynamic doc = docObj;
            dynamic undo = null;
            bool started = false;
            try
            {
                undo = doc.Application.UndoRecord;
                if (undo != null) { undo.StartCustomRecord(name); started = true; }
            }
            catch { }
            try { action(); }
            finally
            {
                if (started && undo != null) { try { undo.EndCustomRecord(); } catch { } }
            }
        }
    }
}
