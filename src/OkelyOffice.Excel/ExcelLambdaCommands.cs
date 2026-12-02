using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using OkelyOffice.ComInterop.Dialogs;
using OkelyOffice.Core;
using OkelyOffice.Core.Excel;

namespace OkelyOffice.Excel
{
    /// <summary>
    /// Implements Excel Lambda Library commands: Add Names (29-name picker with dependency enforcement and rollback),
    /// Tax Review (separate sheet + Okely_Tax_Analysis_SearchTerms), Show Names, Remove Names, Remove "Okely", and Embed Names.
    /// </summary>
    internal sealed class ExcelLambdaCommands
    {
        private readonly ExcelController _ctrl;

        public ExcelLambdaCommands(ExcelController ctrl)
        {
            _ctrl = ctrl;
        }

        public void Execute(string tag)
        {
            switch (tag)
            {
                case "AddNames": RunAddNames(); break;
                case "TaxReview": RunTaxReview(); break;
                case "ShowNames": RunShowNames(); break;
                case "RemoveNames": RunRemoveNames(); break;
                case "RemoveOkely": RunRemoveOkely(); break;
                case "EmbedNames": RunEmbedNames(); break;
            }
        }

        public void RunAddNames()
        {
            dynamic wb = GetActiveWorkbookOrWarn();
            if (wb == null) return;

            var pickerSpecs = DefinedNameCatalog.PickerNames;
            var existingMap = SnapshotExistingWorkbookNames(wb);
            var existingSet = new HashSet<string>(existingMap.Keys, StringComparer.OrdinalIgnoreCase);
            List<string> chosen = UiPrompts.PromptNamePicker(pickerSpecs, existingSet);
            if (chosen == null || chosen.Count == 0) return;

            var ordered = DefinedNameCatalog.ResolveInstallOrder(chosen);
            var collisions = ordered.Where(s => existingMap.ContainsKey(s.Name)).Select(s => s.Name).ToList();

            if (collisions.Count > 0)
            {
                string detail = string.Join(Environment.NewLine, collisions.Select(c => $"  Update: {c}"));
                if (!UiPrompts.ShowPreviewConfirm(
                    "Okely Office - Confirm Name Updates",
                    $"Installing {ordered.Count} name(s); {collisions.Count} already exist in the active workbook and will be updated:",
                    detail))
                {
                    return;
                }
            }

            InstallWithRollback(wb, ordered, existingMap);
        }

        public void InstallSelectedNamesDirect(IList<string> names)
        {
            dynamic wb = _ctrl.App.ActiveWorkbook;
            var ordered = DefinedNameCatalog.ResolveInstallOrder(names);
            var existingMap = SnapshotExistingWorkbookNames(wb);
            InstallWithRollback(wb, ordered, existingMap);
        }

        private static void InstallWithRollback(
            dynamic wb,
            List<DefinedNameSpec> ordered,
            Dictionary<string, Tuple<string, string, bool>> previousSnapshots)
        {
            var appliedNames = new List<string>();
                string failedName = null;
                try
                {
                    foreach (DefinedNameSpec spec in ordered)
                    {
                        failedName = spec.Name;
                        if (previousSnapshots.ContainsKey(spec.Name))
                        {
                            try { wb.Names.Item(spec.Name).Delete(); } catch { }
                        }
                        dynamic added = wb.Names.Add(spec.Name, spec.Formula);
                        try { added.Comment = spec.Description; } catch { }
                        appliedNames.Add(spec.Name);
                    }
                }
                catch (Exception ex)
                {
                    // Roll back all names touched in this batch
                    foreach (string nm in appliedNames)
                    {
                        try { wb.Names.Item(nm).Delete(); } catch { }
                        if (previousSnapshots.TryGetValue(nm, out var prev))
                        {
                            try
                            {
                                dynamic restored = wb.Names.Add(nm, prev.Item1);
                                restored.Comment = prev.Item2;
                                restored.Visible = prev.Item3;
                            }
                            catch { }
                        }
                    }
                    UiPrompts.ShowError("Okely Office - Add Names Failed (Rolled Back)",
                        $"Installation failed on '{failedName}' and all changes were rolled back: {ex.Message}");
                }
        }

        public void RunTaxReview()
        {
            dynamic wb = GetActiveWorkbookOrWarn();
            if (wb == null) return;
            InstallTaxReviewCore(wb, interactive: true);
        }

        public void InstallTaxReviewDirect()
        {
            InstallTaxReviewCore(_ctrl.App.ActiveWorkbook, interactive: false);
        }

        private static void InstallTaxReviewCore(dynamic wb, bool interactive)
        {
            const string sheetName = "Okely_Tax_Analysis";
            string[] expectedHeaders = { "Category", "Search Root / Phrase", "Regex Pattern", "Reason for Flagging" };

            dynamic targetSheet = null;
            foreach (dynamic ws in wb.Worksheets)
            {
                if (string.Equals(Convert.ToString(ws.Name), sheetName, StringComparison.OrdinalIgnoreCase))
                {
                    targetSheet = ws;
                    break;
                }
            }

            dynamic previousActiveSheet = null;
            try { previousActiveSheet = wb.ActiveSheet; } catch { }
            if (targetSheet != null)
            {
                // Verify schema compatibility; stop cleanly on collision to preserve user sheet!
                bool schemaMatches = true;
                for (int c = 1; c <= expectedHeaders.Length; c++)
                {
                    string actual = (Convert.ToString(targetSheet.Cells[1, c].Value2) ?? string.Empty).Trim();
                    if (!string.Equals(actual, expectedHeaders[c - 1], StringComparison.OrdinalIgnoreCase))
                    {
                        schemaMatches = false;
                        break;
                    }
                }
                if (!schemaMatches)
                {
                    if (interactive)
                    {
                        UiPrompts.ShowError("Okely Office - Tax Review Schema Collision",
                            $"Sheet '{sheetName}' already exists with unexpected column headers. Expected: {string.Join(", ", expectedHeaders)}. Installation stopped to preserve existing content.");
                    }
                    return;
                }

                // Append any missing default catalogue terms while preserving user edits and custom rows
                try
                {
                    dynamic existingTable = null;
                    foreach (dynamic lo in targetSheet.ListObjects)
                    {
                        if (string.Equals(Convert.ToString(lo.Name), "Okely_Tax_Analysis_Rules", StringComparison.OrdinalIgnoreCase))
                        {
                            existingTable = lo;
                            break;
                        }
                    }
                    if (existingTable != null)
                    {
                        var presentRoots = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                        if (existingTable.DataBodyRange != null)
                        {
                            foreach (dynamic cell in existingTable.ListColumns[2].DataBodyRange.Cells)
                            {
                                string v = (Convert.ToString(cell.Value2) ?? string.Empty).Trim();
                                if (v.Length > 0) presentRoots.Add(v);
                            }
                        }
                        foreach (TaxReviewRuleRow rule in TaxReviewCatalog.DefaultRows)
                        {
                            if (presentRoots.Contains(rule.SearchRoot)) continue;
                            dynamic newRow = existingTable.ListRows.Add();
                            newRow.Range.Cells[1, 1].Value2 = rule.Category;
                            newRow.Range.Cells[1, 2].Value2 = rule.SearchRoot;
                            newRow.Range.Cells[1, 3].Value2 = rule.RegexPattern;
                            newRow.Range.Cells[1, 4].Value2 = rule.Reason;
                            presentRoots.Add(rule.SearchRoot);
                        }
                    }
                }
                catch { }
            }
            else
            {
                targetSheet = wb.Worksheets.Add(Type.Missing, wb.Worksheets[wb.Worksheets.Count]);
                targetSheet.Name = sheetName;
                for (int c = 1; c <= expectedHeaders.Length; c++)
                {
                    targetSheet.Cells[1, c].Value2 = expectedHeaders[c - 1];
                    targetSheet.Cells[1, c].Font.Bold = true;
                }

                var rows = TaxReviewCatalog.DefaultRows;
                object[,] grid = new object[rows.Count, 4];
                for (int i = 0; i < rows.Count; i++)
                {
                    grid[i, 0] = rows[i].Category;
                    grid[i, 1] = rows[i].SearchRoot;
                    grid[i, 2] = rows[i].RegexPattern;
                    grid[i, 3] = rows[i].Reason;
                }
                int lastRow = rows.Count + 1;
                targetSheet.Range[$"A2:D{lastRow}"].Value2 = grid;

                try
                {
                    dynamic tblRange = targetSheet.Range[$"A1:D{lastRow}"];
                    dynamic lo = targetSheet.ListObjects.Add(1, tblRange, Type.Missing, 1); // xlSrcRange=1, xlYes=1
                    lo.Name = "Okely_Tax_Analysis_Rules";
                    targetSheet.Columns["A:D"].AutoFit();
                }
                catch { }
            }

            // Install Okely_TestThreshold (dependency) + Okely_Tax_Analysis_SearchTerms
            var specs = DefinedNameCatalog.ResolveInstallOrder(new[] { DefinedNameCatalog.TaxReviewFunction.Name });
            var existingMap = SnapshotExistingWorkbookNames((object)wb);
            InstallWithRollback(wb, specs, existingMap);

            try { previousActiveSheet?.Activate(); } catch { }

            if (interactive)
            {
                UiPrompts.ShowInfo("Okely Office - Tax Review",
                    $"Tax Review sheet '{sheetName}' and function '{DefinedNameCatalog.TaxReviewFunction.Name}' are ready. Outputs serve as review flags for user judgement.");
            }
        }

        public void RunShowNames()
        {
            dynamic wb = GetActiveWorkbookOrWarn();
            if (wb == null) return;

            const string reportSheetName = "Okely_Defined_Names";
            dynamic reportWs = null;
            foreach (dynamic ws in wb.Worksheets)
            {
                if (string.Equals(Convert.ToString(ws.Name), reportSheetName, StringComparison.OrdinalIgnoreCase))
                {
                    reportWs = ws;
                    reportWs.Cells.Clear();
                    break;
                }
            }
            if (reportWs == null)
            {
                reportWs = wb.Worksheets.Add(Type.Missing, wb.Worksheets[wb.Worksheets.Count]);
                reportWs.Name = reportSheetName;
            }

            reportWs.Cells[1, 1].Value2 = "Name";
            reportWs.Cells[1, 2].Value2 = "Scope";
            reportWs.Cells[1, 3].Value2 = "Visible";
            reportWs.Cells[1, 4].Value2 = "Status";
            reportWs.Cells[1, 5].Value2 = "Definition";
            reportWs.Cells[1, 6].Value2 = "Comment";
            reportWs.Range["A1:F1"].Font.Bold = true;

            int row = 2;
            foreach (dynamic nm in wb.Names)
            {
                string name = Convert.ToString(nm.Name) ?? "(unnamed)";
                string scope = "Workbook";
                try
                {
                    dynamic parent = nm.Parent;
                    if (!string.Equals(Convert.ToString(parent.Name), Convert.ToString(wb.Name), StringComparison.OrdinalIgnoreCase))
                    {
                        scope = "Sheet: " + Convert.ToString(parent.Name);
                    }
                }
                catch { }

                bool visible = true;
                try { visible = Convert.ToBoolean(nm.Visible); } catch { }

                string refers = string.Empty;
                try { refers = Convert.ToString(nm.RefersTo) ?? string.Empty; } catch { refers = "(unreadable)"; }

                string comment = string.Empty;
                try { comment = Convert.ToString(nm.Comment) ?? string.Empty; } catch { }

                string status = "Valid";
                if (refers.IndexOf("#REF!", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    refers.IndexOf("#NAME?", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    status = "Invalid / Broken reference";
                }
                else if (!visible)
                {
                    status = "Hidden";
                }

                reportWs.Cells[row, 1].NumberFormat = "@";
                reportWs.Cells[row, 1].Value2 = name;
                reportWs.Cells[row, 2].Value2 = scope;
                reportWs.Cells[row, 3].Value2 = visible ? "Visible" : "Hidden";
                reportWs.Cells[row, 4].Value2 = status;
                reportWs.Cells[row, 5].NumberFormat = "@";
                reportWs.Cells[row, 5].Value2 = FormulaTransformer.StripXlfnPrefixesForDisplay(refers);
                reportWs.Cells[row, 6].NumberFormat = "@";
                reportWs.Cells[row, 6].Value2 = comment;
                row++;
            }

            try { reportWs.Columns["A:F"].AutoFit(); } catch { }
            reportWs.Activate();
        }

        public void RunRemoveNames()
        {
            dynamic wb = GetActiveWorkbookOrWarn();
            if (wb == null) return;

            var catalogSet = new HashSet<string>(
                DefinedNameCatalog.AllIncludingTaxReview.Select(s => s.Name),
                StringComparer.OrdinalIgnoreCase);

            Dictionary<string, Tuple<string, string, bool>> existingMap = SnapshotExistingWorkbookNames((object)wb);
            var installedLibNames = new List<string>();
            foreach (string nm in existingMap.Keys)
            {
                if (catalogSet.Contains(nm)) installedLibNames.Add(nm);
            }

            if (installedLibNames.Count == 0)
            {
                UiPrompts.ShowInfo("Okely Office - Remove Names", "No Okely library names are installed in the active workbook.");
                return;
            }

            List<string> allFormulas = CollectAllWorkbookFormulas((object)wb);
            var inUse = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (string libName in installedLibNames)
            {
                bool usedInSheet = allFormulas.Any(f => FormulaTransformer.FormulaReferencesIdentifier(f, libName));
                bool usedInOtherName = existingMap.Any(kv =>
                    !string.Equals(kv.Key, libName, StringComparison.OrdinalIgnoreCase) &&
                    FormulaTransformer.FormulaReferencesIdentifier(kv.Value.Item1, libName));
                if (usedInSheet || usedInOtherName)
                {
                    inUse.Add(libName);
                }
            }

            var removable = installedLibNames.Where(n => !inUse.Contains(n)).OrderBy(n => n).ToList();
            if (removable.Count == 0)
            {
                UiPrompts.ShowInfo("Okely Office - Remove Names",
                    $"All {installedLibNames.Count} installed Okely library name(s) are currently in use and were kept.");
                return;
            }

            string desc = $"Select unused Okely library names to remove ({inUse.Count} in-use name(s) kept automatically):";
            var selectedToRemove = UiPrompts.PromptSimpleMultiSelect("Okely Office - Remove Unused Library Names", desc, removable, preselectAll: true);
            if (selectedToRemove == null || selectedToRemove.Count == 0) return;

            int removed = 0;
            foreach (string nm in selectedToRemove)
            {
                try
                {
                    wb.Names.Item(nm).Delete();
                    removed++;
                }
                catch { }
            }
            UiPrompts.ShowInfo("Okely Office - Remove Names", $"Removed {removed} unused library name(s). Kept {inUse.Count} in-use name(s).");
        }

        public void RunRemoveOkely()
        {
            dynamic wb = GetActiveWorkbookOrWarn();
            if (wb == null) return;

            Dictionary<string, Tuple<string, string, bool>> existingMap = SnapshotExistingWorkbookNames((object)wb);
            var catalogSet = new HashSet<string>(
                DefinedNameCatalog.AllIncludingTaxReview.Select(s => s.Name),
                StringComparer.OrdinalIgnoreCase);

            var okelyNames = existingMap.Keys
                .Where(n => catalogSet.Contains(n) && n.StartsWith("Okely_", StringComparison.OrdinalIgnoreCase))
                .OrderBy(n => n)
                .ToList();

            if (okelyNames.Count == 0)
            {
                UiPrompts.ShowInfo("Okely Office - Remove \"Okely\"", "No installed Okely_ prefixed library names were found.");
                return;
            }

            List<string> chosen = UiPrompts.PromptSimpleMultiSelect(
                "Okely Office - Remove \"Okely\" Prefix",
                "Select installed library names whose leading 'Okely_' prefix should be removed:",
                okelyNames,
                preselectAll: true);
            if (chosen == null || chosen.Count == 0) return;

            List<RenameProposal> proposals = FormulaTransformer.ProposeStripOkelyPrefix(chosen, existingMap.Keys);
            var blocked = proposals.Where(p => p.HasCollision).ToList();
            if (blocked.Count > 0)
            {
                string reasons = string.Join(Environment.NewLine, blocked.Select(b => $"  {b.OldName} -> {b.ProposedName}: {b.CollisionReason}"));
                UiPrompts.ShowError("Okely Office - Rename Collision Blocked",
                    "Prefix removal was blocked due to naming collisions:" + Environment.NewLine + reasons);
                return;
            }

            string preview = string.Join(Environment.NewLine, proposals.Select(p => $"  {p.OldName}  -->  {p.ProposedName}"));
            if (!UiPrompts.ShowPreviewConfirm("Okely Office - Confirm Prefix Removal",
                $"Rename {proposals.Count} workbook name(s) and update workbook formulas?", preview))
            {
                return;
            }

            // Execute atomically with rollback if any rename fails
            var renamedSoFar = new List<RenameProposal>();
            var formulaBackups = new List<Tuple<object, string>>();
            try
            {
                // 1. Add new names with updated internal references
                foreach (var p in proposals)
                {
                    var prev = existingMap[p.OldName];
                    string updatedRefers = prev.Item1;
                    foreach (var allP in proposals)
                    {
                        updatedRefers = FormulaTransformer.ReplaceIdentifierInFormula(updatedRefers, allP.OldName, allP.ProposedName);
                    }
                    dynamic added = wb.Names.Add(p.ProposedName, updatedRefers);
                    try { added.Comment = prev.Item2; } catch { }
                    renamedSoFar.Add(p);
                }

                // 2. Rewrite sheet formulas referencing the old names
                foreach (dynamic ws in wb.Worksheets)
                {
                    dynamic formulaCells = null;
                    try { formulaCells = ws.UsedRange.SpecialCells(-4123); } catch { } // xlCellTypeFormulas = -4123
                    if (formulaCells == null) continue;
                    foreach (dynamic cell in formulaCells.Cells)
                    {
                        string f = Convert.ToString(cell.Formula) ?? string.Empty;
                        string updated = f;
                        foreach (var p in proposals)
                        {
                            updated = FormulaTransformer.ReplaceIdentifierInFormula(updated, p.OldName, p.ProposedName);
                        }
                        if (!string.Equals(updated, f, StringComparison.Ordinal))
                        {
                            formulaBackups.Add(new Tuple<object, string>((object)cell, f));
                            cell.Formula = updated;
                        }
                    }
                }

                // 3. Delete old names once all references are migrated
                foreach (var p in proposals)
                {
                    wb.Names.Item(p.OldName).Delete();
                }
            }
            catch (Exception ex)
            {
                // Roll back formulas and newly added names
                foreach (var fb in formulaBackups)
                {
                    try { ((dynamic)fb.Item1).Formula = fb.Item2; } catch { }
                }
                foreach (var p in renamedSoFar)
                {
                    try { wb.Names.Item(p.ProposedName).Delete(); } catch { }
                }
                UiPrompts.ShowError("Okely Office - Prefix Removal Rolled Back", "Operation failed and was rolled back: " + ex.Message);
            }
        }

        public void RunEmbedNames()
        {
            if (!_ctrl.TryGetSelectedRange(out dynamic rng))
            {
                UiPrompts.ShowWarning("Okely Office - Embed Names", "Select formula cells to embed.");
                return;
            }

            dynamic wb = rng.Worksheet.Parent;
            var existingMap = SnapshotExistingWorkbookNames(wb);
            var catalogSet = new HashSet<string>(
                DefinedNameCatalog.AllIncludingTaxReview.Select(s => s.Name),
                StringComparer.OrdinalIgnoreCase);

            var installedLibFormulas = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (var kv in existingMap)
            {
                if (catalogSet.Contains(kv.Key))
                {
                    installedLibFormulas[kv.Key] = kv.Value.Item1;
                }
            }

            var conversions = new List<Tuple<object, string, InlineFormulaResult>>();
            var skippedReasons = new List<string>();
            var preview = new StringBuilder();

            foreach (dynamic area in rng.Areas)
            {
                foreach (dynamic cell in area.Cells)
                {
                    string addr = Convert.ToString(cell.Address[false, false]);
                    if (!(bool)cell.HasFormula) continue;
                    string origFormula = Convert.ToString(cell.Formula) ?? string.Empty;
                    var res = FormulaTransformer.TryInlineLibraryCalls(origFormula, installedLibFormulas);
                    if (res.Success)
                    {
                        conversions.Add(new Tuple<object, string, InlineFormulaResult>((object)cell, addr, res));
                        preview.AppendLine($"{addr}: {origFormula}");
                        preview.AppendLine($"   --> {res.InlinedFormula}");
                    }
                    else
                    {
                        skippedReasons.Add($"{addr}: {res.Reason}");
                    }
                }
            }

            if (conversions.Count == 0)
            {
                UiPrompts.ShowInfo("Okely Office - Embed Names",
                    "No eligible library formula calls were found in the selection." +
                    (skippedReasons.Count > 0 ? "\n" + string.Join("\n", skippedReasons.Take(10)) : ""));
                return;
            }

            string summary = $"Embed standalone formulas in {conversions.Count} cell(s) ({skippedReasons.Count} skipped).\n" +
                             "Original formulas and addresses will be recorded in a visible sheet 'Okely_Embedded_Backup'.";
            if (!UiPrompts.ShowPreviewConfirm("Okely Office - Preview Embed Names", summary, preview.ToString()))
            {
                return;
            }

            dynamic backupWs = GetOrCreateEmbedBackupSheet(wb);
            int nextRow = Convert.ToInt32(backupWs.Cells[backupWs.Rows.Count, 1].End(-4162).Row) + 1;
            string stamp = TimeService.FormatPerthTimestamp(TimeService.NowUtc);
            string sheetName = Convert.ToString(rng.Worksheet.Name);

            foreach (var conv in conversions)
            {
                backupWs.Cells[nextRow, 1].Value2 = stamp;
                backupWs.Cells[nextRow, 2].Value2 = sheetName;
                backupWs.Cells[nextRow, 3].Value2 = conv.Item2;
                backupWs.Cells[nextRow, 4].NumberFormat = "@";
                backupWs.Cells[nextRow, 4].Value2 = conv.Item3.OriginalFormula;
                nextRow++;

                dynamic targetCell = conv.Item1;
                try
                {
                    targetCell.Formula2 = conv.Item3.InlinedFormula;
                }
                catch
                {
                    targetCell.Formula = conv.Item3.InlinedFormula;
                }
            }
        }

        private static dynamic GetOrCreateEmbedBackupSheet(dynamic wb)
        {
            const string name = "Okely_Embedded_Backup";
            foreach (dynamic ws in wb.Worksheets)
            {
                if (string.Equals(Convert.ToString(ws.Name), name, StringComparison.OrdinalIgnoreCase))
                {
                    return ws;
                }
            }
            dynamic created = wb.Worksheets.Add(Type.Missing, wb.Worksheets[wb.Worksheets.Count]);
            created.Name = name;
            created.Cells[1, 1].Value2 = "Timestamp";
            created.Cells[1, 2].Value2 = "Sheet";
            created.Cells[1, 3].Value2 = "Address";
            created.Cells[1, 4].Value2 = "OriginalFormula";
            created.Range["A1:D1"].Font.Bold = true;
            return created;
        }

        private static Dictionary<string, Tuple<string, string, bool>> SnapshotExistingWorkbookNames(object wbObj)
        {
            dynamic wb = wbObj;
            var dict = new Dictionary<string, Tuple<string, string, bool>>(StringComparer.OrdinalIgnoreCase);
            foreach (dynamic nm in wb.Names)
            {
                try
                {
                    string name = Convert.ToString(nm.Name);
                    string refers = Convert.ToString(nm.RefersTo) ?? string.Empty;
                    string comment = string.Empty;
                    bool visible = true;
                    try { comment = Convert.ToString(nm.Comment) ?? string.Empty; } catch { }
                    try { visible = Convert.ToBoolean(nm.Visible); } catch { }
                    dict[name] = Tuple.Create(refers, comment, visible);
                }
                catch { }
            }
            return dict;
        }

        private static List<string> CollectAllWorkbookFormulas(object wbObj)
        {
            dynamic wb = wbObj;
            var formulas = new List<string>();
            foreach (dynamic ws in wb.Worksheets)
            {
                dynamic formulaCells = null;
                try { formulaCells = ws.UsedRange.SpecialCells(-4123); } catch { }
                if (formulaCells == null) continue;
                foreach (dynamic cell in formulaCells.Cells)
                {
                    try
                    {
                        string f = Convert.ToString(cell.Formula);
                        if (!string.IsNullOrEmpty(f)) formulas.Add(f);
                    }
                    catch { }
                }
            }
            return formulas;
        }

        private dynamic GetActiveWorkbookOrWarn()
        {
            try
            {
                dynamic wb = _ctrl.App.ActiveWorkbook;
                if (wb != null) return wb;
            }
            catch { }
            UiPrompts.ShowWarning("Okely Office", "No active workbook.");
            return null;
        }
    }
}
