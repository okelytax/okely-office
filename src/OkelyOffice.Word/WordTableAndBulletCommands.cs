using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using OkelyOffice.ComInterop;
using OkelyOffice.ComInterop.Dialogs;
using OkelyOffice.Core;

namespace OkelyOffice.Word
{
    internal sealed class WordTableStyleSnapshot
    {
        public string StyleName { get; set; }
        public object SourceDocument { get; set; }
        public object SourceTable { get; set; }
        public string TableOpenXml { get; set; }
        public Dictionary<string, string> Definitions { get; set; }
        public float TopPaddingPt { get; set; }
        public float BottomPaddingPt { get; set; }
        public float LeftPaddingPt { get; set; }
        public float RightPaddingPt { get; set; }
    }

    /// <summary>
    /// Handles Word table cell padding / text-box insets (including whole-table + per-cell padding and grouped shapes),
    /// bullet geometry (M&gt;B, B&gt;T with 0.1 cm floor, trailing space &lt;0.15 cm vs tab &gt;=0.15 cm, BulletFont, Off, Profile default),
    /// Clean Table (500-char leading whitespace cap, merged-cell safety, selection restore),
    /// Copy/Paste Table formatting snapshots with style XML conflict prompt &amp; rollback, and Inspect reporting.
    /// </summary>
    internal sealed class WordTableAndBulletCommands
    {
        private const int MaxLeadingWhitespaceDeletes = 500;
        private readonly WordController _ctrl;
        private WordTableStyleSnapshot _tableSnapshot;

        public WordTableAndBulletCommands(WordController ctrl)
        {
            _ctrl = ctrl;
        }

        public void ClearSnapshot()
        {
            _tableSnapshot = null;
        }

        public void OnDocumentClosing(object doc)
        {
            if (_tableSnapshot != null && doc != null && ComHelper.SameComIdentity(doc, _tableSnapshot.SourceDocument))
            {
                _tableSnapshot = null;
            }
        }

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
                UiPrompts.ShowWarning("Okely Office - Margins", "Open a document and select table cells or a text box first.");
                return;
            }

            List<dynamic> cells = null;
            dynamic wholeTable = null;
            bool hasShapes = _ctrl.TryGetSelectedTextShapes((object)sel, out List<dynamic> shapes);
            bool hasCells = !hasShapes && TryResolveTargetCells((object)sel, out cells, out wholeTable);
            if (!hasShapes && !hasCells)
            {
                UiPrompts.ShowWarning("Okely Office - Margins", "Select table cells, a whole table, or a text box to adjust padding/insets.");
                return;
            }

            double? uniformCm = null;
            if (tag == "All0") uniformCm = 0.0;
            else if (tag == "All001") uniformCm = 0.01;
            else if (tag == "Set")
            {
                string raw = UiPrompts.PromptTextInput("Okely Office - Set Margins", "Enter non-negative margin/padding value in cm (applies to all 4 edges):", "0.05");
                if (raw == null) return;
                if (!GeometryHelpers.TryParseNonNegativeCm(raw, out double parsed, out string err))
                {
                    UiPrompts.ShowWarning("Okely Office - Invalid Margin", err);
                    return;
                }
                uniformCm = parsed;
            }

            float deltaPt = (float)GeometryHelpers.CmToPoints(0.01);
            int savedStart = -1, savedEnd = -1;
            try { savedStart = Convert.ToInt32(sel.Start); savedEnd = Convert.ToInt32(sel.End); } catch { }

            try
            {
                _ctrl.RunWithUndo("Okely Margins", () =>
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
                UiPrompts.ShowWarning("Okely Office - Bullets", "Select one or more paragraphs first.");
                return;
            }

            if (tag == "ProfileDefault" && !_ctrl.HasValidBulletPreset)
            {
                UiPrompts.ShowInfo("Okely Office - Bullets", "No valid external profile bullet preset is loaded.");
                return;
            }

            _ctrl.RunWithUndo("Okely Bullets", () =>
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
                UiPrompts.ShowWarning("Okely Office - Clean Table", "Select a table or table cells first.");
                return;
            }
            if (!TryResolveTargetCells((object)sel, out List<dynamic> cells))
            {
                UiPrompts.ShowWarning("Okely Office - Clean Table", "Place the cursor in a table cell or select table cells/whole table.");
                return;
            }

            int savedStart = -1, savedEnd = -1;
            try { savedStart = Convert.ToInt32(sel.Start); savedEnd = Convert.ToInt32(sel.End); } catch { }

            try
            {
                _ctrl.RunWithUndo("Okely Clean Table", () =>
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

        public void CopyTable()
        {
            if (!_ctrl.TryGetSelection(out dynamic sel, out _)) return;
            if (!TryResolveSingleContainingTable(sel, out dynamic tbl))
            {
                UiPrompts.ShowWarning("Okely Office - Copy Table", "Place the caret in or select one table.");
                return;
            }
            try
            {
                string name = Convert.ToString(tbl.Style.NameLocal);
                string xml = Convert.ToString(tbl.Range.WordOpenXML);
                _tableSnapshot = new WordTableStyleSnapshot
                {
                    StyleName = name, TableOpenXml = xml, Definitions = WordStyleXml.ReadTableClosure(xml, name),
                    SourceDocument = tbl.Range.Document, SourceTable = tbl,
                    TopPaddingPt = Convert.ToSingle(tbl.TopPadding), BottomPaddingPt = Convert.ToSingle(tbl.BottomPadding),
                    LeftPaddingPt = Convert.ToSingle(tbl.LeftPadding), RightPaddingPt = Convert.ToSingle(tbl.RightPadding)
                };
            }
            catch (Exception ex)
            {
                _tableSnapshot = null;
                UiPrompts.ShowError("Okely Office - Copy Table", "No snapshot was retained: " + ex.Message);
            }
        }

        public void PasteTable()
        {
            if (_tableSnapshot == null) { UiPrompts.ShowWarning("Okely Office - Paste Table", "Use Copy Table first."); return; }
            if (!_ctrl.TryGetSelection(out dynamic sel, out dynamic targetDoc)) return;
            if (!TryResolveSingleContainingTable(sel, out dynamic tbl)) return;

            string oldStyle = Convert.ToString(tbl.Style.NameLocal);
            float[] oldPadding = { Convert.ToSingle(tbl.TopPadding), Convert.ToSingle(tbl.BottomPadding), Convert.ToSingle(tbl.LeftPadding), Convert.ToSingle(tbl.RightPadding) };
            string backup = null, targetPath = null;
            bool transferAttempted = false;
            Dictionary<string, string> originalDefinitions = null;
            try
            {
                dynamic sourceTable = _tableSnapshot.SourceTable;
                if (!WordStyleXml.Equivalent(_tableSnapshot.Definitions,
                    WordStyleXml.ReadTableClosure(Convert.ToString(sourceTable.Range.WordOpenXML), _tableSnapshot.StyleName)))
                    throw new InvalidOperationException("The source style changed after Copy Table. Copy it again.");

                bool sameDocument = ReferenceEquals((object)targetDoc, _tableSnapshot.SourceDocument);
                if (!sameDocument)
                {
                    string targetXml = Convert.ToString(targetDoc.Content.WordOpenXML);
                    originalDefinitions = WordStyleXml.ReadAll(targetXml);
                    bool needsTransfer = _tableSnapshot.Definitions.Any(pair =>
                        !originalDefinitions.TryGetValue(pair.Key, out string existing) || existing != pair.Value);
                    if (needsTransfer)
                    {
                        targetPath = Convert.ToString(targetDoc.FullName);
                        if (Convert.ToBoolean(targetDoc.ReadOnly) || !Convert.ToBoolean(targetDoc.Saved) || !File.Exists(targetPath))
                            throw new InvalidOperationException("Save the writable target document before transferring styles. No padding was changed.");
                        string[] conflicts = _tableSnapshot.Definitions.Keys.Where(originalDefinitions.ContainsKey)
                            .Where(n => originalDefinitions[n] != _tableSnapshot.Definitions[n]).ToArray();
                        if (conflicts.Length > 0 && !UiPrompts.ShowConfirm("Okely Office - Replace Conflicting Table Styles",
                            "Replace these style definitions throughout the target document? " + string.Join(", ", conflicts) +
                            "\nA verified local document backup will be retained before transfer.")) return;

                        string folder = Path.Combine(SettingsStore.GetDefaultDataDirectory(), "Recovery", "Word", Guid.NewGuid().ToString("N"));
                        Directory.CreateDirectory(folder);
                        backup = Path.Combine(folder, "target-before" + Path.GetExtension(targetPath));
                        File.Copy(targetPath, backup, false);
                        if (!File.ReadAllBytes(targetPath).SequenceEqual(File.ReadAllBytes(backup)))
                            throw new IOException("The target recovery copy could not be verified.");

                        // Stage the captured live range; never read a stale saved source document for transfer.
                        string stagedSource = Path.Combine(folder, "copied-table.docx");
                        dynamic staging = null;
                        dynamic stagingContent = null;
                        try
                        {
                            staging = _ctrl.App.Documents.Add(Visible: false);
                            stagingContent = staging.Content;
                            stagingContent.InsertXML(_tableSnapshot.TableOpenXml);
                            if (!WordStyleXml.Equivalent(_tableSnapshot.Definitions,
                                WordStyleXml.ReadTableClosure(Convert.ToString(stagingContent.WordOpenXML), _tableSnapshot.StyleName)))
                                throw new InvalidOperationException("The staged style/dependency definitions do not match the copy snapshot.");
                            staging.SaveAs2(stagedSource, 12); // wdFormatXMLDocument
                        }
                        finally
                        {
                            ComHelper.SafeRelease((object)stagingContent);
                            if (staging != null)
                            {
                                try { staging.Close(0); } catch { }
                                ComHelper.SafeRelease((object)staging);
                            }
                        }

                        transferAttempted = true; // OrganizerCopy can fail after a partial style mutation.
                        foreach (string name in _tableSnapshot.Definitions.Keys)
                            _ctrl.App.OrganizerCopy(stagedSource, targetPath, name, 3);
                        var transferred = WordStyleXml.ReadAll(Convert.ToString(targetDoc.Content.WordOpenXML));
                        if (_tableSnapshot.Definitions.Any(pair => !transferred.TryGetValue(pair.Key, out string value) || value != pair.Value))
                            throw new InvalidOperationException("Transferred style/dependency XML could not be verified.");
                    }
                }

                _ctrl.RunWithUndo("Okely Paste Table", () =>
                {
                    tbl.Style = _tableSnapshot.StyleName;
                    SetTablePadding(tbl, new[] { _tableSnapshot.TopPaddingPt, _tableSnapshot.BottomPaddingPt, _tableSnapshot.LeftPaddingPt, _tableSnapshot.RightPaddingPt });
                });
                VerifyTablePadding(tbl, new[] { _tableSnapshot.TopPaddingPt, _tableSnapshot.BottomPaddingPt, _tableSnapshot.LeftPaddingPt, _tableSnapshot.RightPaddingPt });
            }
            catch (Exception failure)
            {
                string restoration = "Previous table properties were restored and verified.";
                try
                {
                    tbl.Style = oldStyle;
                    SetTablePadding(tbl, oldPadding);
                    if (transferAttempted)
                    {
                        foreach (string name in _tableSnapshot.Definitions.Keys.Where(originalDefinitions.ContainsKey))
                            _ctrl.App.OrganizerCopy(backup, targetPath, name, 3);
                        foreach (string name in _tableSnapshot.Definitions.Keys.Where(n => !originalDefinitions.ContainsKey(n)).Reverse())
                        {
                            dynamic style = null;
                            try { style = targetDoc.Styles[name]; } catch { }
                            if (style != null) style.Delete();
                        }
                        var restored = WordStyleXml.ReadAll(Convert.ToString(targetDoc.Content.WordOpenXML));
                        foreach (string name in _tableSnapshot.Definitions.Keys)
                        {
                            if (originalDefinitions.TryGetValue(name, out string before))
                            {
                                if (!restored.TryGetValue(name, out string after) || before != after)
                                    throw new InvalidOperationException("Style XML restoration differs: " + name);
                            }
                            else if (restored.ContainsKey(name)) throw new InvalidOperationException("A newly transferred style remains: " + name);
                        }
                    }
                    VerifyTablePadding(tbl, oldPadding);
                    if (Convert.ToString(tbl.Style.NameLocal) != oldStyle) throw new InvalidOperationException("The original table style was not restored.");
                }
                catch (Exception ex) { restoration = "Restoration could not be verified: " + ex.Message; }
                UiPrompts.ShowError("Okely Office - Paste Table", failure.Message + "\n" + restoration +
                    (backup == null ? "" : "\nRecovery document retained: " + backup));
            }
        }

        private static void SetTablePadding(dynamic table, float[] values)
        {
            table.TopPadding = values[0]; table.BottomPadding = values[1];
            table.LeftPadding = values[2]; table.RightPadding = values[3];
        }

        private static void VerifyTablePadding(dynamic table, float[] expected)
        {
            float[] actual = { Convert.ToSingle(table.TopPadding), Convert.ToSingle(table.BottomPadding), Convert.ToSingle(table.LeftPadding), Convert.ToSingle(table.RightPadding) };
            if (actual.Where((value, index) => Math.Abs(value - expected[index]) > 0.05f).Any())
                throw new InvalidOperationException("Table padding verification failed.");
        }

        public void InspectSelection()
        {
            if (!_ctrl.TryGetSelection(out dynamic sel, out dynamic doc))
            {
                UiPrompts.ShowWarning("Okely Office - Inspect", "No active Word document.");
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

            UiPrompts.ShowInspectReport("Okely Office - Word Inspect", sb.ToString());
        }

        private static string FormatWordFloat(object val)
        {
            float f = Convert.ToSingle(val);
            if (Math.Abs(f - 9999999f) < 1f) return "(Mixed)";
            return f.ToString("F2", CultureInfo.InvariantCulture);
        }
    }
}
