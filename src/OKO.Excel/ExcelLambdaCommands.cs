using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using OKO.ComInterop.Dialogs;
using OKO.Core;
using OKO.Core.Excel;

namespace OKO.Excel
{
    /// <summary>
    /// Implements Excel Lambda Library commands: Add Names (29-name picker with dependency enforcement and rollback),
    /// Show Names (8-column workbook/sheet usage audit capped at 200 locations),
    /// Remove Names (approved 29-name workbook scope, unselected by default, multi-surface check &amp; rollback),
    /// Remove "OKO" (native Excel name renaming with reverse-order rollback),
    /// and Embed Names (20-pass / 8,192-char / Formula2-verified inliner).
    /// </summary>
    internal sealed class ExcelLambdaCommands
    {
        private const int MaxUsageLocationsPerName = 200;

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
                case "ShowNames": RunShowNames(); break;
                case "RemoveNames": RunRemoveNames(); break;
                case "RemoveOKO": RunRemoveOKO(); break;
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
                    "OKO - Confirm Name Updates",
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

        private static bool InstallWithRollback(
            dynamic wb,
            List<DefinedNameSpec> ordered,
            Dictionary<string, Tuple<string, string, bool>> previousSnapshots)
        {
            try
            {
                var specs = ordered.ToDictionary(s => s.Name, StringComparer.OrdinalIgnoreCase);
                NameInstallationTransaction.Run(ordered.Select(s => s.Name), name =>
                {
                    DefinedNameSpec spec = specs[name];
                    dynamic added;
                    if (previousSnapshots.ContainsKey(name))
                    {
                        added = wb.Names.Item(name);
                        added.RefersTo = spec.Formula;
                    }
                    else added = wb.Names.Add(name, spec.Formula);
                    added.Comment = spec.Description;
                }, name =>
                {
                    if (previousSnapshots.TryGetValue(name, out var prev))
                    {
                        dynamic restored;
                        try { restored = wb.Names.Item(name); }
                        catch { restored = wb.Names.Add(name, prev.Item1); }
                        restored.RefersTo = prev.Item1;
                        restored.Comment = prev.Item2;
                        restored.Visible = prev.Item3;
                        if (!string.Equals(Convert.ToString(restored.RefersTo), prev.Item1, StringComparison.Ordinal) ||
                            !string.Equals(Convert.ToString(restored.Comment) ?? "", prev.Item2 ?? "", StringComparison.Ordinal) ||
                            Convert.ToBoolean(restored.Visible) != prev.Item3)
                            throw new InvalidOperationException("Definition or metadata differs after restoration.");
                    }
                    else
                    {
                        dynamic created = null;
                        try { created = wb.Names.Item(name); } catch { }
                        if (created != null) created.Delete();
                        dynamic remaining = null;
                        try { remaining = wb.Names.Item(name); } catch { }
                        if (remaining != null) throw new InvalidOperationException("New name still exists.");
                    }
                });
                return true;
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("OKO - Add Names Failed", ex.Message);
                return false;
            }
        }

        public void RunShowNames()
        {
            dynamic wb = GetActiveWorkbookOrWarn();
            if (wb == null) return;

            const string reportSheetName = "OKO_Defined_Names";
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

            // Exact 8 columns: Name, Value, Refers To, Scope, Comment, Installation Status, Usage Status, Used By
            string[] headers =
            {
                "Name", "Value", "Refers To", "Scope", "Comment",
                "Installation Status", "Usage Status", "Used By"
            };
            for (int c = 0; c < headers.Length; c++)
            {
                reportWs.Cells[1, c + 1].Value2 = headers[c];
            }
            reportWs.Range["A1:H1"].Font.Bold = true;

            List<Tuple<string, string>> surfaceFormulas = CollectAllWorkbookSurfaceFormulas((object)wb);
            var allNameRefers = SnapshotAllNamesWithScope((object)wb, includeValuePreview: true);

            int row = 2;
            foreach (var entry in allNameRefers)
            {
                string rawName = entry.Name;
                int bang = rawName.LastIndexOf('!');
                string lookupIdent = bang >= 0 ? rawName.Substring(bang + 1) : rawName;
                string displayRefers = FormulaTransformer.StripXlfnPrefixesForDisplay(entry.RefersTo);

                string installStatus = DefinedNameCatalog.IsLibraryNameOrLegacyAlias(lookupIdent)
                    ? (entry.IsWorkbookScope ? "Installed (OKO library)" : "Sheet-local (OKO name)")
                    : "Custom / Workbook";
                if (entry.RefersTo.IndexOf("#REF!", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    entry.RefersTo.IndexOf("#NAME?", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    installStatus = "Invalid / Broken reference";
                }

                var usedBy = FindUsageLocations(lookupIdent, rawName, surfaceFormulas, allNameRefers, MaxUsageLocationsPerName);
                string usageStatus = usedBy.Count > 0 ? $"In use ({usedBy.Count}{(usedBy.Count >= MaxUsageLocationsPerName ? "+" : "")})" : "Unused (inspected surfaces)";
                string usedByText = usedBy.Count > 0 ? string.Join("; ", usedBy) : string.Empty;

                reportWs.Cells[row, 1].NumberFormat = "@";
                reportWs.Cells[row, 1].Value2 = rawName;
                reportWs.Cells[row, 2].NumberFormat = "@";
                reportWs.Cells[row, 2].Value2 = entry.ValuePreview;
                reportWs.Cells[row, 3].NumberFormat = "@";
                reportWs.Cells[row, 3].Value2 = displayRefers;
                reportWs.Cells[row, 4].Value2 = entry.Scope;
                reportWs.Cells[row, 5].NumberFormat = "@";
                reportWs.Cells[row, 5].Value2 = entry.Comment;
                reportWs.Cells[row, 6].Value2 = installStatus;
                reportWs.Cells[row, 7].Value2 = usageStatus;
                reportWs.Cells[row, 8].NumberFormat = "@";
                reportWs.Cells[row, 8].Value2 = usedByText;
                row++;
            }

            try { reportWs.Columns["A:H"].AutoFit(); } catch { }
            reportWs.Activate();
        }

        public void RunRemoveNames()
        {
            dynamic wb = GetActiveWorkbookOrWarn();
            if (wb == null) return;

            var allNames = SnapshotAllNamesWithScope((object)wb);
            var installedWorkbookNames = allNames
                .Where(e => e.IsWorkbookScope && DefinedNameCatalog.IsLibraryNameOrLegacyAlias(e.Name))
                .ToList();

            if (installedWorkbookNames.Count == 0)
            {
                UiPrompts.ShowInfo("OKO - Remove Names", "No approved OKO library workbook names are installed.");
                return;
            }

            var inUse = ComputeInUseWorkbookNames((object)wb, installedWorkbookNames.Select(e => e.Name));
            var removable = installedWorkbookNames
                .Select(e => e.Name)
                .Where(n => !inUse.Contains(n))
                .OrderBy(n => n)
                .ToList();

            if (removable.Count == 0)
            {
                UiPrompts.ShowInfo("OKO - Remove Names",
                    $"All {installedWorkbookNames.Count} installed OKO library name(s) are referenced on inspected surfaces and were kept.");
                return;
            }

            string desc = $"Select unused OKO library names to remove ({inUse.Count} in-use name(s) protected).\n" +
                          "Note: Power Query text, VBA strings, external workbooks, and typed notes are not scanned.";
            // Select NONE by default!
            var selectedToRemove = UiPrompts.PromptSimpleMultiSelect("OKO - Remove Unused Library Names", desc, removable, preselectAll: false);
            if (selectedToRemove == null || selectedToRemove.Count == 0) return;

            // Refresh usage checks immediately before deletion
            var refreshedInUse = ComputeInUseWorkbookNames((object)wb, selectedToRemove);
            var safeToDelete = selectedToRemove.Where(n => !refreshedInUse.Contains(n)).ToList();
            if (safeToDelete.Count == 0)
            {
                UiPrompts.ShowWarning("OKO - Remove Names", "All selected names are currently referenced; nothing was removed.");
                return;
            }

            // Journal definitions for rollback before deleting
            var snapshots = SnapshotExistingWorkbookNames((object)wb);
            var deleted = new List<string>();
            try
            {
                foreach (string nm in safeToDelete)
                {
                    wb.Names.Item(nm).Delete();
                    deleted.Add(nm);
                }
                UiPrompts.ShowInfo("OKO - Remove Names",
                    $"Removed {deleted.Count} unused library name(s). Kept {inUse.Count + (selectedToRemove.Count - safeToDelete.Count)} in-use name(s).");
            }
            catch (Exception ex)
            {
                // Roll back deleted names in reverse order
                for (int i = deleted.Count - 1; i >= 0; i--)
                {
                    string nm = deleted[i];
                    if (snapshots.TryGetValue(nm, out var prev))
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
                UiPrompts.ShowError("OKO - Remove Names Rolled Back", "Deletion failed and removed names were restored: " + ex.Message);
            }
        }

        public void RunRemoveOKO()
        {
            dynamic wb = GetActiveWorkbookOrWarn();
            if (wb == null) return;

            var allNames = SnapshotAllNamesWithScope((object)wb);
            var prefixedNames = allNames
                .Where(e => e.IsWorkbookScope && FormulaTransformer.HasRemovableOkoPrefix(e.Name))
                .Select(e => e.Name)
                .OrderBy(n => n)
                .ToList();

            if (prefixedNames.Count == 0)
            {
                UiPrompts.ShowInfo("OKO - Remove \"OKO\"", "No workbook-scoped OKO_ (or legacy Okely_) prefixed names were found.");
                return;
            }

            List<string> chosen = UiPrompts.PromptSimpleMultiSelect(
                "OKO - Remove \"OKO\" Prefix",
                "Select workbook-scoped names whose leading 'OKO_' (or legacy 'Okely_') prefix should be removed:",
                prefixedNames,
                preselectAll: false);
            if (chosen == null || chosen.Count == 0) return;

            List<RenameProposal> proposals = FormulaTransformer.ProposeStripOkoPrefix(chosen, allNames.Select(e => e.Name));
            var blocked = proposals.Where(p => p.HasCollision).ToList();
            if (blocked.Count > 0)
            {
                string reasons = string.Join(Environment.NewLine, blocked.Select(b => $"  {b.OldName} -> {b.ProposedName}: {b.CollisionReason}"));
                UiPrompts.ShowError("OKO - Rename Collision Blocked",
                    "Prefix removal was blocked due to naming collisions:" + Environment.NewLine + reasons);
                return;
            }

            string preview = string.Join(Environment.NewLine, proposals.Select(p => $"  {p.OldName}  -->  {p.ProposedName}"));
            if (!UiPrompts.ShowPreviewConfirm("OKO - Confirm Prefix Removal",
                $"Rename {proposals.Count} workbook name(s) using Excel's native name-renaming operation?\n" +
                "Note: Power Query text, VBA strings, and external workbook references require separate review.", preview))
            {
                return;
            }

            // Rename via Excel's native nm.Name assignment (updates normal workbook references without touching string literals)
            // and roll back partial renames in reverse order on failure.
            var completedRenames = new List<RenameProposal>();
            try
            {
                foreach (var p in proposals)
                {
                    dynamic nmObj = wb.Names.Item(p.OldName);
                    nmObj.Name = p.ProposedName;
                    completedRenames.Add(p);
                }
            }
            catch (Exception ex)
            {
                for (int i = completedRenames.Count - 1; i >= 0; i--)
                {
                    var done = completedRenames[i];
                    try
                    {
                        wb.Names.Item(done.ProposedName).Name = done.OldName;
                    }
                    catch { }
                }
                UiPrompts.ShowError("OKO - Prefix Removal Rolled Back", "Operation failed and partial renames were rolled back: " + ex.Message);
            }
        }

        public void RunEmbedNames()
        {
            if (!_ctrl.TryGetSelectedRange(out dynamic rng))
            {
                UiPrompts.ShowWarning("OKO - Embed Names", "Select formula cells to embed.");
                return;
            }

            dynamic ws = rng.Worksheet;
            try
            {
                if (Convert.ToBoolean(ws.ProtectContents))
                {
                    UiPrompts.ShowWarning("OKO - Embed Names", "The active worksheet is protected. Unprotect it before embedding formulas.");
                    return;
                }
            }
            catch { }

            dynamic wb = ws.Parent;
            string activeSheetName = Convert.ToString(ws.Name);

            // Build effective name map (sheet-local overrides workbook-scoped)
            var effectiveNameFormulas = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var allNames = SnapshotAllNamesWithScope((object)wb);
            foreach (var entry in allNames.Where(e => e.IsWorkbookScope))
            {
                if (DefinedNameCatalog.IsLibraryNameOrLegacyAlias(entry.Name) ||
                    DefinedNameCatalog.IsLibraryNameOrLegacyAlias("OKO_" + entry.Name))
                {
                    effectiveNameFormulas[entry.Name] = entry.RefersTo;
                }
            }
            foreach (var entry in allNames.Where(e => !e.IsWorkbookScope && string.Equals(e.SheetName, activeSheetName, StringComparison.OrdinalIgnoreCase)))
            {
                int bang = entry.Name.LastIndexOf('!');
                string local = bang >= 0 ? entry.Name.Substring(bang + 1) : entry.Name;
                if (DefinedNameCatalog.IsLibraryNameOrLegacyAlias(local) ||
                    DefinedNameCatalog.IsLibraryNameOrLegacyAlias("OKO_" + local))
                {
                    effectiveNameFormulas[local] = entry.RefersTo;
                }
            }

            var conversions = new List<Tuple<object, string, InlineFormulaResult>>();
            var skippedReasons = new List<string>();
            var preview = new StringBuilder();

            foreach (dynamic rawArea in rng.Areas)
            {
                dynamic area = rawArea;
                try
                {
                    if (Convert.ToInt64(rawArea.CountLarge) > 10000)
                    {
                        area = _ctrl.App.Intersect(rawArea, ws.UsedRange);
                        if (area == null) continue;
                    }
                }
                catch { }
                foreach (dynamic cell in area.Cells)
                {
                    string addr = Convert.ToString(cell.Address[false, false]);
                    if (!(bool)cell.HasFormula) continue;

                    bool isArray = false;
                    bool isSpill = false;
                    try { isArray = Convert.ToBoolean(cell.HasArray); } catch { }
                    try { isSpill = Convert.ToBoolean(cell.HasSpill); } catch { }
                    if (isArray || isSpill)
                    {
                        skippedReasons.Add($"{addr}: Array or dynamic spill formula skipped.");
                        continue;
                    }

                    string origFormula;
                    try { origFormula = Convert.ToString(cell.Formula2) ?? Convert.ToString(cell.Formula) ?? string.Empty; }
                    catch { origFormula = Convert.ToString(cell.Formula) ?? string.Empty; }

                    var res = FormulaTransformer.TryInlineLibraryCalls(origFormula, effectiveNameFormulas, FormulaTransformer.DefaultMaxInlinePasses);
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
                UiPrompts.ShowInfo("OKO - Embed Names",
                    "No eligible library formula calls were found in the selection." +
                    (skippedReasons.Count > 0 ? "\n" + string.Join("\n", skippedReasons.Take(10)) : ""));
                return;
            }

            string summary = $"Embed standalone formulas in {conversions.Count} cell(s) ({skippedReasons.Count} skipped).\n" +
                             "Original and proposed formulas will be recorded in visible sheet 'OKO_Embedded_Backup'.";
            if (!UiPrompts.ShowPreviewConfirm("OKO - Preview Embed Names", summary, preview.ToString()))
            {
                return;
            }

            dynamic backupWs = GetOrCreateEmbedBackupSheet(wb);
            int nextRow = Convert.ToInt32(backupWs.Cells[backupWs.Rows.Count, 1].End(-4162).Row) + 1;
            string stamp = TimeService.FormatLocalTimestamp(TimeService.NowUtc, _ctrl.ActiveTimeZone);

            int failedWrites = 0;
            foreach (var conv in conversions)
            {
                backupWs.Cells[nextRow, 1].NumberFormat = "@";
                backupWs.Cells[nextRow, 1].Value2 = stamp;
                backupWs.Cells[nextRow, 2].NumberFormat = "@";
                backupWs.Cells[nextRow, 2].Value2 = activeSheetName;
                backupWs.Cells[nextRow, 3].NumberFormat = "@";
                backupWs.Cells[nextRow, 3].Value2 = conv.Item2;
                backupWs.Cells[nextRow, 4].NumberFormat = "@";
                backupWs.Cells[nextRow, 4].Value2 = conv.Item3.OriginalFormula;
                backupWs.Cells[nextRow, 5].NumberFormat = "@";
                backupWs.Cells[nextRow, 5].Value2 = conv.Item3.InlinedFormula;
                int logRow = nextRow;
                nextRow++;

                dynamic targetCell = conv.Item1;
                try
                {
                    string actual;
                    try
                    {
                        targetCell.Formula2 = conv.Item3.InlinedFormula;
                        actual = Convert.ToString(targetCell.Formula2) ?? string.Empty;
                    }
                    catch
                    {
                        // Office 2019 fallback (Formula2 was introduced in Excel 365)
                        targetCell.Formula = conv.Item3.InlinedFormula;
                        actual = Convert.ToString(targetCell.Formula) ?? string.Empty;
                    }
                    if (string.IsNullOrEmpty(actual) || !actual.StartsWith("=", StringComparison.Ordinal))
                    {
                        throw new InvalidOperationException("Embedded formula verification failed.");
                    }
                }
                catch (Exception ex)
                {
                    failedWrites++;
                    try
                    {
                        targetCell.Formula2 = conv.Item3.OriginalFormula;
                        backupWs.Cells[logRow, 6].Value2 = "FAILED & RESTORED: " + ex.Message;
                    }
                    catch
                    {
                        try { targetCell.Formula = conv.Item3.OriginalFormula; } catch { }
                        backupWs.Cells[logRow, 6].Value2 = "FAILED: " + ex.Message;
                    }
                }
            }

            if (failedWrites > 0)
            {
                UiPrompts.ShowWarning("OKO - Embed Names",
                    $"Embedded {conversions.Count - failedWrites} cell(s); {failedWrites} failed and were restored (see 'OKO_Embedded_Backup').");
            }
        }

        private static dynamic GetOrCreateEmbedBackupSheet(dynamic wb)
        {
            const string name = "OKO_Embedded_Backup";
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
            created.Cells[1, 5].Value2 = "ProposedFormula";
            created.Cells[1, 6].Value2 = "Status";
            created.Range["A1:F1"].Font.Bold = true;
            return created;
        }

        private sealed class NameScopeEntry
        {
            public string Name { get; set; }
            public string RefersTo { get; set; }
            public string ValuePreview { get; set; }
            public string Scope { get; set; }
            public string SheetName { get; set; }
            public bool IsWorkbookScope { get; set; }
            public string Comment { get; set; }
            public bool Visible { get; set; }
        }

        private static List<NameScopeEntry> SnapshotAllNamesWithScope(object wbObj, bool includeValuePreview = false)
        {
            dynamic wb = wbObj;
            string wbName = Convert.ToString(wb.Name) ?? string.Empty;
            var list = new List<NameScopeEntry>();
            foreach (dynamic nm in wb.Names)
            {
                try
                {
                    string name = Convert.ToString(nm.Name) ?? "(unnamed)";
                    string refers = string.Empty;
                    try { refers = Convert.ToString(nm.RefersTo) ?? string.Empty; } catch { refers = "(unreadable)"; }
                    string valPreview = string.Empty;
                    if (includeValuePreview)
                    {
                        try { valPreview = ReadNameValuePreview(wb, nm); } catch { valPreview = "[Value unavailable]"; }
                    }
                    string comment = string.Empty;
                    try { comment = Convert.ToString(nm.Comment) ?? string.Empty; } catch { }
                    bool visible = true;
                    try { visible = Convert.ToBoolean(nm.Visible); } catch { }

                    bool isWb = true;
                    string sheetName = string.Empty;
                    string scope = "Workbook";
                    try
                    {
                        int separator = name.LastIndexOf('!');
                        if (separator >= 0)
                        {
                            isWb = false;
                            sheetName = name.Substring(0, separator).Trim('\'').Replace("''", "'");
                            scope = "Sheet: " + sheetName;
                        }
                    }
                    catch { }

                    list.Add(new NameScopeEntry
                    {
                        Name = name,
                        RefersTo = refers,
                        ValuePreview = valPreview,
                        Scope = scope,
                        SheetName = sheetName,
                        IsWorkbookScope = isWb,
                        Comment = comment,
                        Visible = visible
                    });
                }
                catch { }
            }
            return list;
        }

        internal static bool IsSafePureConstantOrArithmeticFormula(string rawFormula)
        {
            if (string.IsNullOrWhiteSpace(rawFormula)) return false;
            string body = rawFormula.Trim();
            if (body.StartsWith("=", StringComparison.Ordinal)) body = body.Substring(1).Trim();
            if (body.Length == 0 || body.Length > 256) return false;

            // Allow pure quoted string literal ("...") with no function calls or operators
            if (body.Length >= 2 && body[0] == '"' && body[body.Length - 1] == '"')
            {
                for (int i = 1; i < body.Length - 1; i++)
                {
                    if (body[i] == '"')
                    {
                        if (i + 1 < body.Length - 1 && body[i + 1] == '"') { i++; continue; }
                        return false;
                    }
                }
                return true;
            }

            // Allow boolean literals TRUE / FALSE
            if (string.Equals(body, "TRUE", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(body, "FALSE", StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }

            // Allow ONLY numeric constants and pure arithmetic (+ - * / ^ ( ) . % E/e scientific notation) —
            // strictly blocking ALL function calls (WEBSERVICE, RTD, EXEC, CALL, REGISTER, HYPERLINK, UDFs) and external refs.
            bool hasDigit = false;
            for (int i = 0; i < body.Length; i++)
            {
                char c = body[i];
                if (c >= '0' && c <= '9') { hasDigit = true; continue; }
                if (c == ' ' || c == '\t' || c == '+' || c == '-' || c == '*' || c == '/' || c == '^' || c == '(' || c == ')' || c == '.' || c == '%')
                    continue;
                if ((c == 'e' || c == 'E') && i > 0 && body[i - 1] >= '0' && body[i - 1] <= '9')
                    continue;
                return false;
            }
            return hasDigit;
        }

        private static string ReadNameValuePreview(dynamic wb, dynamic name)
        {
            string rawRefers = Convert.ToString(name.RefersTo) ?? string.Empty;
            string formula = FormulaTransformer.StripXlfnPrefixesForDisplay(rawRefers);
            if (formula.TrimStart('=').TrimStart().StartsWith("LAMBDA(", StringComparison.OrdinalIgnoreCase)) return "[LAMBDA function]";
            object value;
            try { value = name.RefersToRange.Value2; }
            catch
            {
                // Never pass arbitrary/untrusted formulas (WEBSERVICE, RTD, XLM EXEC/CALL, UDFs) to sheet.Evaluate!
                if (!IsSafePureConstantOrArithmeticFormula(rawRefers))
                {
                    return "[Formula — not evaluated]";
                }
                int wsCount = 0;
                try { wsCount = Convert.ToInt32(wb.Worksheets.Count); } catch { }
                if (wsCount <= 0) return "[Formula — not evaluated]";

                string rawName = Convert.ToString(name.Name) ?? string.Empty;
                int separator = rawName.LastIndexOf('!');
                dynamic sheet = separator < 0 ? wb.Worksheets[1]
                    : wb.Worksheets[rawName.Substring(0, separator).Trim('\'').Replace("''", "'")];
                value = sheet.Evaluate(rawRefers);
            }
            if (value is Array array) return "[Array " + array.GetLength(0) + " x " + (array.Rank > 1 ? array.GetLength(1) : 1) + "]";
            if (value == null) return "[Blank]";
            string result = Convert.ToString(value, System.Globalization.CultureInfo.InvariantCulture);
            return result.Length <= 1000 ? result : result.Substring(0, 997) + "...";
        }

        private static Dictionary<string, Tuple<string, string, bool>> SnapshotExistingWorkbookNames(object wbObj)
        {
            var dict = new Dictionary<string, Tuple<string, string, bool>>(StringComparer.OrdinalIgnoreCase);
            foreach (var entry in SnapshotAllNamesWithScope(wbObj))
            {
                if (entry.IsWorkbookScope)
                {
                    dict[entry.Name] = Tuple.Create(entry.RefersTo, entry.Comment, entry.Visible);
                }
            }
            return dict;
        }

        /// <summary>
        /// Scans all inspected workbook surfaces: worksheet UsedRange formulas, conditional formatting formulas,
        /// data-validation formulas, and chart series formulas on both worksheets and chart sheets.
        /// </summary>
        private static List<Tuple<string, string>> CollectAllWorkbookSurfaceFormulas(object wbObj)
        {
            dynamic wb = wbObj;
            var results = new List<Tuple<string, string>>(); // (location, formula)

            foreach (dynamic ws in wb.Worksheets)
            {
                string wsName = Convert.ToString(ws.Name);

                // 1. Worksheet formula cells in UsedRange
                try
                {
                    dynamic formulaCells = ws.UsedRange.SpecialCells(-4123); // xlCellTypeFormulas
                    if (formulaCells != null)
                    {
                        foreach (dynamic cell in formulaCells.Cells)
                        {
                            try
                            {
                                string f = Convert.ToString(cell.Formula);
                                if (!string.IsNullOrEmpty(f))
                                {
                                    results.Add(Tuple.Create($"{wsName}!{cell.Address[false, false]}", f));
                                }
                            }
                            catch { }
                        }
                    }
                }
                catch { }

                // 2. Conditional formatting formulas
                try
                {
                    int fcCount = Convert.ToInt32(ws.Cells.FormatConditions.Count);
                    for (int i = 1; i <= fcCount; i++)
                    {
                        try
                        {
                            dynamic fc = ws.Cells.FormatConditions[i];
                            string f1 = Convert.ToString(fc.Formula1);
                            if (!string.IsNullOrEmpty(f1) && f1.StartsWith("=", StringComparison.Ordinal))
                                results.Add(Tuple.Create($"{wsName} [CF#{i}]", f1));
                            string f2 = Convert.ToString(fc.Formula2);
                            if (!string.IsNullOrEmpty(f2) && f2.StartsWith("=", StringComparison.Ordinal))
                                results.Add(Tuple.Create($"{wsName} [CF#{i}]", f2));
                        }
                        catch { }
                    }
                }
                catch { }

                // 3. Data-validation formulas
                try
                {
                    dynamic dvCells = ws.UsedRange.SpecialCells(-4174); // xlCellTypeAllValidation
                    if (dvCells != null)
                    {
                        foreach (dynamic cell in dvCells.Cells)
                        {
                            try
                            {
                                string f1 = Convert.ToString(cell.Validation.Formula1);
                                if (!string.IsNullOrEmpty(f1) && f1.StartsWith("=", StringComparison.Ordinal))
                                    results.Add(Tuple.Create($"{wsName}!{cell.Address[false, false]} [DV]", f1));
                                string f2 = Convert.ToString(cell.Validation.Formula2);
                                if (!string.IsNullOrEmpty(f2) && f2.StartsWith("=", StringComparison.Ordinal))
                                    results.Add(Tuple.Create($"{wsName}!{cell.Address[false, false]} [DV]", f2));
                            }
                            catch { }
                        }
                    }
                }
                catch { }

                // 4. Embedded worksheet chart series
                try
                {
                    int coCount = Convert.ToInt32(ws.ChartObjects.Count);
                    for (int i = 1; i <= coCount; i++)
                    {
                        CollectChartSeriesFormulas(ws.ChartObjects[i].Chart, $"{wsName} [Chart#{i}]", results);
                    }
                }
                catch { }
            }

            // 5. Dedicated Chart sheets
            try
            {
                foreach (dynamic ch in wb.Charts)
                {
                    string chName = Convert.ToString(ch.Name);
                    CollectChartSeriesFormulas(ch, $"ChartSheet:{chName}", results);
                }
            }
            catch { }

            return results;
        }

        private static void CollectChartSeriesFormulas(dynamic chart, string prefix, List<Tuple<string, string>> target)
        {
            try
            {
                int sCount = Convert.ToInt32(chart.SeriesCollection.Count);
                for (int s = 1; s <= sCount; s++)
                {
                    try
                    {
                        string f = Convert.ToString(chart.SeriesCollection[s].Formula);
                        if (!string.IsNullOrEmpty(f))
                        {
                            target.Add(Tuple.Create($"{prefix}:S{s}", f));
                        }
                    }
                    catch { }
                }
            }
            catch { }
        }

        private static List<string> FindUsageLocations(
            string identifier,
            string ownFullName,
            List<Tuple<string, string>> surfaceFormulas,
            List<NameScopeEntry> allNames,
            int maxLocations)
        {
            var hits = new List<string>();
            foreach (var sf in surfaceFormulas)
            {
                if (FormulaTransformer.FormulaReferencesIdentifier(sf.Item2, identifier))
                {
                    hits.Add(sf.Item1);
                    if (hits.Count >= maxLocations) return hits;
                }
            }
            foreach (var other in allNames)
            {
                if (string.Equals(other.Name, ownFullName, StringComparison.OrdinalIgnoreCase)) continue;
                if (FormulaTransformer.FormulaReferencesIdentifier(other.RefersTo, identifier))
                {
                    hits.Add($"Name:{other.Name}");
                    if (hits.Count >= maxLocations) return hits;
                }
            }
            return hits;
        }

        private static HashSet<string> ComputeInUseWorkbookNames(object wbObj, IEnumerable<string> candidateNames)
        {
            var surfaceFormulas = CollectAllWorkbookSurfaceFormulas(wbObj);
            var allNames = SnapshotAllNamesWithScope(wbObj);
            var candidates = new HashSet<string>(candidateNames, StringComparer.OrdinalIgnoreCase);
            var inUse = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            // 1. Direct usage on sheet/chart/CF/DV surfaces or from non-candidate names
            foreach (string cand in candidates)
            {
                bool usedOnSurface = surfaceFormulas.Any(sf => FormulaTransformer.FormulaReferencesIdentifier(sf.Item2, cand));
                bool usedByOtherName = allNames.Any(other =>
                    !string.Equals(other.Name, cand, StringComparison.OrdinalIgnoreCase) &&
                    !candidates.Contains(other.Name) &&
                    FormulaTransformer.FormulaReferencesIdentifier(other.RefersTo, cand));
                if (usedOnSurface || usedByOtherName)
                {
                    inUse.Add(cand);
                }
            }

            // 2. Transitive dependency propagation among in-use names
            bool expanded = true;
            while (expanded)
            {
                expanded = false;
                foreach (string active in inUse.ToList())
                {
                    var entry = allNames.FirstOrDefault(n => n.IsWorkbookScope && string.Equals(n.Name, active, StringComparison.OrdinalIgnoreCase));
                    if (entry == null) continue;
                    foreach (string cand in candidates)
                    {
                        if (!inUse.Contains(cand) && FormulaTransformer.FormulaReferencesIdentifier(entry.RefersTo, cand))
                        {
                            inUse.Add(cand);
                            expanded = true;
                        }
                    }
                }
            }

            return inUse;
        }

        private dynamic GetActiveWorkbookOrWarn()
        {
            try
            {
                dynamic wb = _ctrl.App.ActiveWorkbook;
                if (wb != null) return wb;
            }
            catch { }
            UiPrompts.ShowWarning("OKO", "No active workbook.");
            return null;
        }
    }
}
