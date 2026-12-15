using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using OKO.ComInterop;
using OKO.ComInterop.Dialogs;
using OKO.Core;

namespace OKO.Word
{
    /// <summary>
    /// Handles Word table cell padding / text-box insets (including whole-table + per-cell padding and grouped shapes),
    /// bullet geometry (M&gt;B, B&gt;T with 0.1 cm floor, trailing space &lt;0.15 cm vs tab &gt;=0.15 cm, BulletFont, Off, Profile default),
    /// Clean Table (500-char leading whitespace cap, merged-cell safety, selection restore),
    /// template-free Copy/Paste Table Format &amp; saved Toolbar Presets, and Inspect reporting.
    /// </summary>
    internal sealed class WordTableAndBulletCommands
    {
        private const int MaxLeadingWhitespaceDeletes = 500;
        private readonly WordController _ctrl;

        public WordTableAndBulletCommands(WordController ctrl)
        {
            _ctrl = ctrl;
        }

        public void ClearSnapshot() { }

        public void OnDocumentClosing(object doc) { }

        // ---- Target resolution ----

        public bool TryResolveTargetCells(object selObj, out List<dynamic> cells)
        {
            return TryResolveTargetCells(selObj, out cells, out _);
        }

        public bool TryResolveTargetCells(object selObj, out List<dynamic> cells, out dynamic wholeTable)
        {
            dynamic sel = selObj;
            cells = new List<dynamic>();
            wholeTable = null;
            try
            {
                // wdWithInTable = 12
                bool inTable = Convert.ToBoolean(sel.Information[12]);
                if (!inTable) return false;

                int tblCount = Convert.ToInt32(sel.Tables.Count);
                if (tblCount == 1)
                {
                    dynamic tbl = sel.Tables[1];
                    int tblStart = Convert.ToInt32(tbl.Range.Start);
                    int tblEnd = Convert.ToInt32(tbl.Range.End);
                    int selStart = Convert.ToInt32(sel.Range.Start);
                    int selEnd = Convert.ToInt32(sel.Range.End);

                    if (selStart <= tblStart && selEnd >= tblEnd - 1)
                    {
                        wholeTable = tbl;
                        foreach (dynamic cell in tbl.Range.Cells)
                        {
                            try { cells.Add(cell); } catch { }
                        }
                        return cells.Count > 0;
                    }
                }

                if (sel.Cells != null && Convert.ToInt32(sel.Cells.Count) > 0)
                {
                    foreach (dynamic cell in sel.Cells)
                    {
                        try { cells.Add(cell); } catch { }
                    }
                    return cells.Count > 0;
                }
            }
            catch { }
            return false;
        }

        private bool TryResolveSingleContainingTable(dynamic sel, out dynamic table)
        {
            table = null;
            try
            {
                if (!Convert.ToBoolean(sel.Information[12])) return false;
                if (Convert.ToInt32(sel.Tables.Count) != 1) return false;
                table = sel.Tables[1];
                return table != null;
            }
            catch
            {
                return false;
            }
        }

        // ---- Margins (cell padding & text-box insets) ----

        public void ExecuteMarginAction(string tag)
        {
            if (!_ctrl.TryGetSelection(out dynamic sel, out _))
            {
                UiPrompts.ShowWarning("OKO - Margins", "Open a document and select table cells or a text box first.");
                return;
            }

            List<dynamic> cells = null;
            dynamic wholeTable = null;
            bool hasShapes = _ctrl.TryGetSelectedTextShapes((object)sel, out List<dynamic> shapes);
            bool hasCells = !hasShapes && TryResolveTargetCells((object)sel, out cells, out wholeTable);
            if (!hasShapes && !hasCells)
            {
                UiPrompts.ShowWarning("OKO - Margins", "Select table cells, a whole table, or a text box to adjust padding/insets.");
                return;
            }

            double? uniformCm = null;
            if (tag == "All0") uniformCm = 0.0;
            else if (tag == "All001") uniformCm = 0.01;
            else if (tag == "Set")
            {
                string raw = UiPrompts.PromptTextInput("OKO - Set Margins", "Enter non-negative margin/padding value in cm (applies to all 4 edges):", "0.05");
                if (raw == null) return;
                if (!GeometryHelpers.TryParseNonNegativeCm(raw, out double parsed, out string err))
                {
                    UiPrompts.ShowWarning("OKO - Invalid Margin", err);
                    return;
                }
                uniformCm = parsed;
            }

            float deltaPt = (float)GeometryHelpers.CmToPoints(0.01);
            int savedStart = -1, savedEnd = -1;
            try { savedStart = Convert.ToInt32(sel.Start); savedEnd = Convert.ToInt32(sel.End); } catch { }

            try
            {
                _ctrl.RunWithUndo("OKO Margins", () =>
                {
                    if (hasShapes)
                    {
                        foreach (dynamic shp in shapes)
                        {
                            try
                            {
                                dynamic tf = shp.TextFrame;
                                if (uniformCm.HasValue)
                                {
                                    float pt = (float)GeometryHelpers.CmToPoints(uniformCm.Value);
                                    tf.MarginTop = pt;
                                    tf.MarginBottom = pt;
                                    tf.MarginLeft = pt;
                                    tf.MarginRight = pt;
                                }
                                else if (tag == "TopInc") tf.MarginTop = Convert.ToSingle(tf.MarginTop) + deltaPt;
                                else if (tag == "BottomInc") tf.MarginBottom = Convert.ToSingle(tf.MarginBottom) + deltaPt;
                                else if (tag == "LRInc")
                                {
                                    tf.MarginLeft = Convert.ToSingle(tf.MarginLeft) + deltaPt;
                                    tf.MarginRight = Convert.ToSingle(tf.MarginRight) + deltaPt;
                                }
                            }
                            catch { }
                        }
                        return;
                    }

                    // On whole-table selection, update table-level padding AND each cell's padding
                    if (wholeTable != null)
                    {
                        try
                        {
                            if (uniformCm.HasValue)
                            {
                                float pt = (float)GeometryHelpers.CmToPoints(uniformCm.Value);
                                wholeTable.TopPadding = pt;
                                wholeTable.BottomPadding = pt;
                                wholeTable.LeftPadding = pt;
                                wholeTable.RightPadding = pt;
                            }
                            else if (tag == "TopInc") wholeTable.TopPadding = Convert.ToSingle(wholeTable.TopPadding) + deltaPt;
                            else if (tag == "BottomInc") wholeTable.BottomPadding = Convert.ToSingle(wholeTable.BottomPadding) + deltaPt;
                            else if (tag == "LRInc")
                            {
                                wholeTable.LeftPadding = Convert.ToSingle(wholeTable.LeftPadding) + deltaPt;
                                wholeTable.RightPadding = Convert.ToSingle(wholeTable.RightPadding) + deltaPt;
                            }
                        }
                        catch { }
                    }

                    foreach (dynamic cell in cells)
                    {
                        try
                        {
                            if (uniformCm.HasValue)
                            {
                                float pt = (float)GeometryHelpers.CmToPoints(uniformCm.Value);
                                cell.TopPadding = pt;
                                cell.BottomPadding = pt;
                                cell.LeftPadding = pt;
                                cell.RightPadding = pt;
                            }
                            else if (tag == "TopInc") cell.TopPadding = Convert.ToSingle(cell.TopPadding) + deltaPt;
                            else if (tag == "BottomInc") cell.BottomPadding = Convert.ToSingle(cell.BottomPadding) + deltaPt;
                            else if (tag == "LRInc")
                            {
                                cell.LeftPadding = Convert.ToSingle(cell.LeftPadding) + deltaPt;
                                cell.RightPadding = Convert.ToSingle(cell.RightPadding) + deltaPt;
                            }
                        }
                        catch { }
                    }
                });
            }
            finally
            {
                if (!hasShapes && savedStart >= 0 && savedEnd >= savedStart)
                {
                    try { sel.SetRange(savedStart, savedEnd); } catch { }
                }
            }
        }

        // ---- Bullets ----

        public void ExecuteBulletAction(string tag)
        {
            if (!_ctrl.TryGetSelection(out dynamic sel, out _))
            {
                UiPrompts.ShowWarning("OKO - Bullets", "Select one or more paragraphs first.");
                return;
            }

            if (tag == "ProfileDefault" && !_ctrl.HasValidBulletPreset)
            {
                UiPrompts.ShowInfo("OKO - Bullets", "No valid external profile bullet preset is loaded.");
                return;
            }

            _ctrl.RunWithUndo("OKO Bullets", () =>
            {
                var targetRanges = new List<dynamic>();
                if (_ctrl.TryGetSelectedTextShapes((object)sel, out List<dynamic> shapes) && shapes.Count > 0)
                {
                    foreach (dynamic shp in shapes)
                    {
                        try { targetRanges.Add(shp.TextFrame.TextRange); } catch { }
                    }
                }
                else
                {
                    targetRanges.Add(sel.Range);
                }

                foreach (dynamic targetRange in targetRanges)
                {
                    if (tag == "Off")
                    {
                        var savedIndents = new List<Tuple<object, float, float>>();
                        foreach (dynamic p in targetRange.Paragraphs)
                        {
                            savedIndents.Add(new Tuple<object, float, float>(
                                (object)p,
                                Convert.ToSingle(p.Format.LeftIndent),
                                Convert.ToSingle(p.Format.FirstLineIndent)));
                        }
                        foreach (var item in savedIndents)
                        {
                            dynamic para = item.Item1;
                            try
                            {
                                object lf = para.Range.ListFormat;
                                lf.GetType().InvokeMember("RemoveNumbers", System.Reflection.BindingFlags.InvokeMethod, null, lf, null);
                            }
                            catch { }
                            para.Format.LeftIndent = item.Item2;
                            para.Format.FirstLineIndent = item.Item3;
                        }
                        continue;
                    }

                    if (tag == "Reset")
                    {
                        ApplyBulletGeometry(targetRange, BulletGeometry.DefaultReset, ensureBulletApplied: true);
                        continue;
                    }

                    if (tag == "ProfileDefault")
                    {
                        BulletProfilePreset bp = _ctrl.Profile.GetEffectiveBulletPreset(clampOutlookRange: false);
                        ApplyBulletGeometry(targetRange, new BulletGeometry(bp.MarginToBulletCm, bp.BulletToTextCm), ensureBulletApplied: true, bulletFontOverride: bp.BulletFont);
                        continue;
                    }

                    // Incremental adjustments per paragraph: M>B floors at 0 cm; B>T decreases stop at 0.1 cm!
                    foreach (dynamic p in targetRange.Paragraphs)
                    {
                        float leftPt = Convert.ToSingle(p.Format.LeftIndent);
                        float firstPt = Convert.ToSingle(p.Format.FirstLineIndent);
                        BulletGeometry geom = BulletGeometry.FromWordIndents(leftPt, firstPt);

                        if (tag == "MbInc") geom = geom.AdjustMargin(0.10);
                        else if (tag == "MbDec") geom = geom.AdjustMargin(-0.10);
                        else if (tag == "BtInc") geom = geom.AdjustGap(0.10, minGapCm: 0.10);
                        else if (tag == "BtDec") geom = geom.AdjustGap(-0.10, minGapCm: 0.10);

                        ApplyBulletGeometry(p.Range, geom, ensureBulletApplied: false);
                    }
                }
            });
        }

        private void ApplyBulletGeometry(dynamic range, BulletGeometry geom, bool ensureBulletApplied, string bulletFontOverride = null)
        {
            // Word trailing character rule: < 0.15 cm uses trailing space (wdTrailingSpace=1); >= 0.15 cm uses trailing tab (wdTrailingTab=0)
            int trailingChar = geom.UsesTrailingSpace ? 1 : 0;
            string bulletFont = !string.IsNullOrWhiteSpace(bulletFontOverride) ? bulletFontOverride : _ctrl.Profile.BulletFont;

            if (ensureBulletApplied)
            {
                dynamic gallery = _ctrl.App.ListGalleries[1]; // wdBulletGallery = 1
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

        // ---- Clean Table / Copy Table / Paste Table / Inspect ----

        public void CleanTable()
        {
            if (!_ctrl.TryGetSelection(out dynamic sel, out _))
            {
                UiPrompts.ShowWarning("OKO - Clean Table", "Select a table or table cells first.");
                return;
            }
            if (!TryResolveTargetCells((object)sel, out List<dynamic> cells))
            {
                UiPrompts.ShowWarning("OKO - Clean Table", "Place the cursor in a table cell or select table cells/whole table.");
                return;
            }

            int savedStart = -1, savedEnd = -1;
            try { savedStart = Convert.ToInt32(sel.Start); savedEnd = Convert.ToInt32(sel.End); } catch { }

            try
            {
                _ctrl.RunWithUndo("OKO Clean Table", () =>
                {
                    foreach (dynamic cell in cells)
                    {
                        try
                        {
                            CleanSingleCell(cell);
                        }
                        catch
                        {
                            // Merged or inaccessible cells are safely skipped
                        }
                    }
                });
            }
            finally
            {
                if (savedStart >= 0 && savedEnd >= savedStart)
                {
                    try { sel.SetRange(savedStart, savedEnd); } catch { }
                }
            }
        }

        private static void CleanSingleCell(dynamic cell)
        {
            dynamic cellRange = cell.Range;
            int paraCount = Convert.ToInt32(cellRange.Paragraphs.Count);
            for (int i = 1; i <= paraCount; i++)
            {
                dynamic para = cellRange.Paragraphs[i];
                dynamic pRange = para.Range;
                string raw = Convert.ToString(pRange.Text) ?? string.Empty;

                // Delete leading spaces, tabs, and NBSP up to 500 chars without disturbing trailing fields/hyperlinks
                int trimCount = Math.Min(MaxLeadingWhitespaceDeletes, TableCleanupLogic.CountLeadingPastedWhitespace(raw));
                if (trimCount > 0)
                {
                    int startPos = Convert.ToInt32(pRange.Start);
                    dynamic trimRange = pRange.Duplicate;
                    trimRange.SetRange(startPos, startPos + trimCount);
                    trimRange.Delete();
                }

                dynamic pf = para.Format;
                pf.SpaceBefore = 0f;
                pf.SpaceAfter = 0f;
                pf.SpaceBeforeAuto = 0;
                pf.SpaceAfterAuto = 0;
                pf.LineSpacingRule = 0; // wdLineSpaceSingle

                int listType = 0;
                try { listType = Convert.ToInt32(pRange.ListFormat.ListType); } catch { }
                if (listType == 0) // wdListNoNumbering: clear plain-text indents only
                {
                    pf.LeftIndent = 0f;
                    pf.RightIndent = 0f;
                    pf.FirstLineIndent = 0f;
                }
            }
        }

        public void ExecuteTablePresetAction(string tag)
        {
            if (string.IsNullOrWhiteSpace(tag)) return;
            if (tag == "CopyTableFormat" || tag == "CopyTable")
            {
                CopyTableFormat();
            }
            else if (tag == "PasteTableFormat" || tag == "PasteTable")
            {
                PasteTableFormat();
            }
            else if (tag == "ApplyDefaultTable")
            {
                ApplyDefaultTable();
            }
            else if (tag == "SaveTablePreset")
            {
                SaveTablePreset();
            }
            else if (tag == "SetDefaultTable")
            {
                SetDefaultTable();
            }
            else if (tag == "ManageTablePresets")
            {
                TablePresetDialogs.ShowManageTablePresetsDialog(_ctrl.TablePresets, TableHostKind.Word);
                _ctrl.InvalidateRibbon();
            }
            else if (tag.StartsWith("ApplyTablePreset:", StringComparison.Ordinal))
            {
                ApplySavedPreset(tag.Substring("ApplyTablePreset:".Length));
            }
        }

        public void CopyTableFormat()
        {
            if (!_ctrl.TryGetSelection(out dynamic sel, out _)) return;
            if (!TryResolveSingleContainingTable(sel, out dynamic tbl))
            {
                UiPrompts.ShowWarning("OKO - Copy Table Format", "Place the caret in or select one table.");
                return;
            }
            try
            {
                TableFormatPreset preset = WordTableFormatBridge.SniffTable(tbl, TableHostKind.Word, TableCaptureMode.EffectiveApplied, "Copied Table Format");
                _ctrl.TablePresets.SaveClipboardPreset(preset);
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("OKO - Copy Table Format", "Could not capture table format: " + ex.Message);
            }
        }

        public void PasteTableFormat()
        {
            TableFormatPreset preset = _ctrl.TablePresets.LoadClipboardPreset();
            if (preset == null)
            {
                UiPrompts.ShowWarning("OKO - Paste Table Format", "No table format has been copied yet. Use Copy Table Format in Word, Outlook, or PowerPoint first.");
                return;
            }
            ApplyPresetToSelectedTable(preset, "OKO Paste Table Format", "OKO - Paste Table Format");
        }

        public void ApplyDefaultTable()
        {
            TableFormatPreset preset = _ctrl.TablePresets.GetDefaultPreset(TableHostKind.Word)
                ?? TableFormatPreset.CreateBuiltInDefault(_ctrl.Profile);
            ApplyPresetToSelectedTable(preset, "OKO Apply Default Table", "OKO - Apply Default Table");
        }

        public void ApplySavedPreset(string presetId)
        {
            TableFormatPreset preset = _ctrl.TablePresets.LoadLibrary().FindById(presetId);
            if (preset == null)
            {
                UiPrompts.ShowWarning("OKO - Table Presets", "The selected table preset could not be found.");
                _ctrl.InvalidateRibbon();
                return;
            }
            ApplyPresetToSelectedTable(preset, "OKO Apply Table Preset", "OKO - Table Presets");
        }

        public void SaveTablePreset()
        {
            if (!_ctrl.TryGetSelection(out dynamic sel, out _)) return;
            if (!TryResolveSingleContainingTable(sel, out dynamic tbl))
            {
                UiPrompts.ShowWarning("OKO - Save Table Format", "Place the caret in or select one table to capture.");
                return;
            }
            try
            {
                TableFormatPreset sniffed = WordTableFormatBridge.SniffTable(tbl, TableHostKind.Word, TableCaptureMode.EffectiveApplied);
                var existingNames = _ctrl.TablePresets.LoadLibrary().Presets.Select(p => p.Name).ToList();
                SaveTablePresetResult res = TablePresetDialogs.PromptSaveTablePreset(
                    sniffed,
                    existingNames,
                    TableHostKind.Word,
                    reSniffCallback: mode => WordTableFormatBridge.SniffTable(tbl, TableHostKind.Word, mode));
                if (res == null || !res.Confirmed || res.Preset == null) return;

                TableFormatPreset saved = _ctrl.TablePresets.UpsertPreset(res.Preset);
                _ctrl.InvalidateRibbon();
                if (res.OpenSetDefaultAfterSave)
                {
                    SetDefaultTable(saved.Id);
                }
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("OKO - Save Table Format", "Could not capture table format: " + ex.Message);
            }
        }

        public void SetDefaultTable(string preselectPresetId = null)
        {
            SetDefaultTableResult res = TablePresetDialogs.PromptSetDefaultTable(
                _ctrl.TablePresets.LoadLibrary(),
                TableHostKind.Word,
                preselectPresetId);
            if (res == null || !res.Confirmed) return;
            _ctrl.TablePresets.SetDefaultPreset(res.SelectedPresetId, res.ApplyToOutlook, res.ApplyToWord, res.ApplyToPowerPoint);
            _ctrl.InvalidateRibbon();
        }

        private void ApplyPresetToSelectedTable(TableFormatPreset preset, string undoName, string dialogTitle)
        {
            if (!_ctrl.TryGetSelection(out dynamic sel, out _)) return;
            if (!TryResolveSingleContainingTable(sel, out dynamic tbl))
            {
                UiPrompts.ShowWarning(dialogTitle, "Place the caret in or select a target table first.");
                return;
            }
            _ctrl.RunWithUndo(undoName, () =>
            {
                WordTableFormatBridge.ApplyPreset(tbl, preset, fallbackFontFamily: null, fallbackFontSizePt: 0f);
            });
        }

        public void InspectSelection()
        {
            if (!_ctrl.TryGetSelection(out dynamic sel, out dynamic doc))
            {
                UiPrompts.ShowWarning("OKO - Inspect", "No active Word document.");
                return;
            }

            var sb = new StringBuilder();
            sb.AppendLine($"Document: {doc.Name}");
            sb.AppendLine($"Selection Type: {sel.Type} | Start={sel.Start}, End={sel.End}");
            sb.AppendLine($"In Table: {sel.Information[12]}");

            try
            {
                dynamic pf = sel.ParagraphFormat;
                sb.AppendLine($"SpaceBefore: {FormatWordFloat(pf.SpaceBefore)} pt | SpaceAfter: {FormatWordFloat(pf.SpaceAfter)} pt");
                sb.AppendLine($"LineSpacingRule: {pf.LineSpacingRule}");
                sb.AppendLine($"LeftIndent: {FormatWordFloat(pf.LeftIndent)} pt | RightIndent: {FormatWordFloat(pf.RightIndent)} pt | FirstLineIndent: {FormatWordFloat(pf.FirstLineIndent)} pt");
            }
            catch { }

            if (TryResolveTargetCells((object)sel, out List<dynamic> cells))
            {
                sb.AppendLine($"Selected Table Cells: {cells.Count}");
                dynamic first = cells[0];
                sb.AppendLine($"First Cell Padding (cm): Top={GeometryHelpers.PointsToCm(Convert.ToDouble(first.TopPadding)):F3}, Bottom={GeometryHelpers.PointsToCm(Convert.ToDouble(first.BottomPadding)):F3}, Left={GeometryHelpers.PointsToCm(Convert.ToDouble(first.LeftPadding)):F3}, Right={GeometryHelpers.PointsToCm(Convert.ToDouble(first.RightPadding)):F3}");
            }
            else if (_ctrl.TryGetSelectedTextShapes((object)sel, out List<dynamic> shapes))
            {
                dynamic tf = shapes[0].TextFrame;
                sb.AppendLine($"Selected Text Box Margins (cm): Top={GeometryHelpers.PointsToCm(Convert.ToDouble(tf.MarginTop)):F3}, Bottom={GeometryHelpers.PointsToCm(Convert.ToDouble(tf.MarginBottom)):F3}, Left={GeometryHelpers.PointsToCm(Convert.ToDouble(tf.MarginLeft)):F3}, Right={GeometryHelpers.PointsToCm(Convert.ToDouble(tf.MarginRight)):F3}");
            }

            UiPrompts.ShowInspectReport("OKO - Word Inspect", sb.ToString());
        }

        private static string FormatWordFloat(object val)
        {
            float f = Convert.ToSingle(val);
            if (Math.Abs(f - 9999999f) < 1f) return "(Mixed)";
            return f.ToString("F2", CultureInfo.InvariantCulture);
        }
    }
}
