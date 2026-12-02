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
    /// Implements all scope-aware number formatting, Replace matching formats, Basis points,
    /// and Convert amounts to text commands for Excel.
    /// </summary>
    internal sealed class ExcelFormatCommands
    {
        private readonly ExcelController _ctrl;
        private string _lastNegSelectionKey;
        private int _negCycleIndex;
        private string _lastDrCrSelectionKey;
        private DebitCreditStyle _lastDrCrStyle = DebitCreditStyle.Off;
        private string _lastArrowSelectionKey;
        private MovementArrowStyle _lastArrowStyle = MovementArrowStyle.Off;

        public ExcelFormatCommands(ExcelController ctrl)
        {
            _ctrl = ctrl;
        }

        // ---- Scope resolution ----

        public bool TryResolveTableColumnDataBody(out dynamic dataBodyRange, out string reason)
        {
            dataBodyRange = null;
            reason = null;
            if (!_ctrl.TryGetSelectedRange(out dynamic rng))
            {
                reason = "No range is selected.";
                return false;
            }
            try
            {
                dynamic lo = rng.ListObject;
                if (lo == null)
                {
                    reason = "Selection is not inside an Excel Table.";
                    return false;
                }
                if (Convert.ToInt32(rng.Areas.Count) != 1 || Convert.ToInt32(rng.Columns.Count) != 1)
                {
                    reason = "Select cells within a single table column.";
                    return false;
                }
                int tableFirstCol = Convert.ToInt32(lo.Range.Column);
                int selCol = Convert.ToInt32(rng.Column);
                int colIndex = selCol - tableFirstCol + 1;
                if (colIndex < 1 || colIndex > Convert.ToInt32(lo.ListColumns.Count))
                {
                    reason = "Selection is outside table column bounds.";
                    return false;
                }
                dynamic col = lo.ListColumns[colIndex];
                dynamic body = col.DataBodyRange;
                if (body == null)
                {
                    reason = "Selected table column has no data body rows.";
                    return false;
                }
                dataBodyRange = body;
                return true;
            }
            catch
            {
                reason = "Selection does not unambiguously identify a single Excel Table column.";
                return false;
            }
        }

        public bool TryResolvePivotDataField(out dynamic pivotField, out string reason)
        {
            pivotField = null;
            reason = null;
            if (!_ctrl.TryGetSelectedRange(out dynamic rng))
            {
                reason = "No range is selected.";
                return false;
            }
            try
            {
                if (Convert.ToInt32(rng.Areas.Count) != 1)
                {
                    reason = "Select cells within a single PivotTable value field.";
                    return false;
                }
                dynamic pcell = rng.Cells[1, 1].PivotCell;
                if (pcell == null)
                {
                    reason = "Selection is not inside a PivotTable.";
                    return false;
                }
                // Verify all selected cells map to the same DataField and are value cells (PivotCellType 0 = xlPivotCellValue, 1 = xlPivotCellPivotField, etc.)
                int cellType = Convert.ToInt32(pcell.PivotCellType);
                if (cellType != 0 && cellType != 2 && cellType != 3) // Value / Subtotal / GrandTotal
                {
                    reason = "Select a PivotTable value cell rather than a heading or label.";
                    return false;
                }
                dynamic df = pcell.DataField;
                if (df == null)
                {
                    reason = "No PivotTable value field found for the selection.";
                    return false;
                }
                string expectedName = Convert.ToString(df.Name);
                // Ensure unambiguous single field if multiple cells selected
                int sampleCount = Math.Min(Convert.ToInt32(rng.Cells.Count), 50);
                for (int i = 1; i <= sampleCount; i++)
                {
                    dynamic c = rng.Cells[i];
                    dynamic pc = c.PivotCell;
                    if (pc == null || pc.DataField == null || !string.Equals(Convert.ToString(pc.DataField.Name), expectedName, StringComparison.Ordinal))
                    {
                        reason = "Selection spans multiple PivotTable fields or non-value cells.";
                        return false;
                    }
                }
                pivotField = df;
                return true;
            }
            catch
            {
                reason = "Selection is not inside an eligible PivotTable value field.";
                return false;
            }
        }

        private List<string> SampleActiveFormats()
        {
            var list = new List<string>();
            try
            {
                if (_ctrl.Scope == ExcelFormatScope.PivotValueField)
                {
                    if (TryResolvePivotDataField(out dynamic pf, out _))
                    {
                        list.Add(Convert.ToString(pf.NumberFormat) ?? "General");
                    }
                    return list;
                }

                dynamic target = null;
                if (_ctrl.Scope == ExcelFormatScope.TableColumn)
                {
                    if (!TryResolveTableColumnDataBody(out target, out _)) return list;
                }
                else
                {
                    if (!_ctrl.TryGetSelectedRange(out target)) return list;
                }

                object uniform = target.NumberFormat;
                if (uniform != null && !(uniform is DBNull))
                {
                    list.Add(Convert.ToString(uniform) ?? "General");
                    return list;
                }

                // Mixed range: sample up to 64 cells across areas
                int seen = 0;
                foreach (dynamic area in target.Areas)
                {
                    foreach (dynamic cell in area.Cells)
                    {
                        list.Add(Convert.ToString(cell.NumberFormat) ?? "General");
                        if (++seen >= 64) return list;
                    }
                }
            }
            catch { }
            return list;
        }

        public string GetScaleButtonLabel(ScaleUnit unit)
        {
            var formats = SampleActiveFormats();
            if (formats.Count == 0) return unit.ToString();
            return NumberFormatEngine.GetNextScaleLabel(formats, unit);
        }

        public string GetDecimalsButtonLabel()
        {
            var formats = SampleActiveFormats();
            if (formats.Count == 0) return "Decimals";
            return NumberFormatEngine.GetNextDecimalLabel(formats);
        }

        public string GetZerosMenuLabel()
        {
            var formats = SampleActiveFormats();
            if (formats.Count == 0) return "Zeros";
            ZeroDisplayMode mode = NumberFormatEngine.DetectZeroMode(formats);
            switch (mode)
            {
                case ZeroDisplayMode.Zero: return "Zeros: 0";
                case ZeroDisplayMode.Dash: return "Zeros: Dash";
                case ZeroDisplayMode.Nil: return "Zeros: Nil";
                case ZeroDisplayMode.Blank: return "Zeros: Blank";
                default: return "Zeros: Mixed";
            }
        }

        public string GetZeroMixedLabel()
        {
            var formats = SampleActiveFormats();
            if (formats.Count == 0) return "Mixed (read-only)";
            ZeroDisplayMode mode = NumberFormatEngine.DetectZeroMode(formats);
            return mode == ZeroDisplayMode.Mixed ? "Mixed (active - read-only)" : "Mixed (read-only)";
        }

        // ---- Command Execution ----

        public void Execute(string tag)
        {
            if (tag == "BasisPoints")
            {
                ExecuteBasisPoints();
                return;
            }
            if (tag == "ConvertAmountsToText")
            {
                ExecuteConvertAmountsToText();
                return;
            }

            string currSymbol = _ctrl.Profile.DefaultCurrencySymbol;
            var sampleFormats = SampleActiveFormats();

            switch (tag)
            {
                case "ScaleThousands":
                    RunScaleCycle(ScaleUnit.Thousands, sampleFormats);
                    break;
                case "ScaleMillions":
                    RunScaleCycle(ScaleUnit.Millions, sampleFormats);
                    break;
                case "ScaleBillions":
                    RunScaleCycle(ScaleUnit.Billions, sampleFormats);
                    break;
                case "ScaleTrillions":
                    RunScaleCycle(ScaleUnit.Trillions, sampleFormats);
                    break;
                case "Unscaled":
                    ApplyTransformToScope(f => NumberFormatEngine.ApplyScale(f, ScaleUnit.None, false));
                    break;
                case "Decimals":
                    int nextDp = NumberFormatEngine.GetNextDecimalTarget(sampleFormats);
                    ApplyTransformToScope(f => NumberFormatEngine.SetDecimalPlaces(f, nextDp));
                    break;
                case "DateFormat":
                    ApplyExplicitToScope(ExplicitNumberFormatKind.DateIso);
                    break;
                case "Negatives":
                    RunNegativeCycle();
                    break;
                case "Currency":
                    CurrencyStyle nextCurr = NumberFormatEngine.GetNextCurrencyStyle(sampleFormats);
                    ApplyTransformToScope(f => NumberFormatEngine.ApplyCurrencyStyle(f, nextCurr, currSymbol));
                    break;
                case "DrCr":
                    RunDrCrCycle(sampleFormats);
                    break;
                case "Arrows":
                    RunArrowsCycle(sampleFormats);
                    break;
                case "FinanceDefault":
                    ApplyExplicitToScope(ExplicitNumberFormatKind.FinanceDefault);
                    break;
                case "General":
                    ApplyExplicitToScope(ExplicitNumberFormatKind.General);
                    break;
                case "Number0Dp":
                    ApplyExplicitToScope(ExplicitNumberFormatKind.Number0Dp);
                    break;
                case "Number2Dp":
                    ApplyExplicitToScope(ExplicitNumberFormatKind.Number2Dp);
                    break;
                case "Currency0Dp":
                    ApplyExplicitToScope(ExplicitNumberFormatKind.Currency0Dp);
                    break;
                case "Currency2Dp":
                    ApplyExplicitToScope(ExplicitNumberFormatKind.Currency2Dp);
                    break;
                case "Percent0Dp":
                    ApplyExplicitToScope(ExplicitNumberFormatKind.Percent0Dp);
                    break;
                case "Percent2Dp":
                    ApplyExplicitToScope(ExplicitNumberFormatKind.Percent2Dp);
                    break;
            }
        }

        public void ExecuteZero(string tag)
        {
            if (!Enum.TryParse(tag, true, out ZeroDisplayMode mode) || mode == ZeroDisplayMode.Mixed)
            {
                return;
            }
            ApplyTransformToScope(f => NumberFormatEngine.SetZeroDisplayMode(f, mode));
        }

        private void RunScaleCycle(ScaleUnit unit, List<string> sampleFormats)
        {
            var next = NumberFormatEngine.DetermineNextScaleState(sampleFormats, unit);
            ApplyTransformToScope(f => NumberFormatEngine.ApplyScale(f, next.Item1, next.Item2));
        }

        private void RunNegativeCycle()
        {
            string key = _ctrl.GetSelectionKey() + "|" + _ctrl.Scope;
            var styles = new[] { NegativeStyle.Parentheses, NegativeStyle.AdjacentMinus, NegativeStyle.LeftAlignedMinus };
            if (!string.Equals(key, _lastNegSelectionKey, StringComparison.Ordinal))
            {
                _lastNegSelectionKey = key;
                _negCycleIndex = 0; // Fresh or changed selection ALWAYS starts with parentheses
            }
            else
            {
                _negCycleIndex = (_negCycleIndex + 1) % styles.Length;
            }
            NegativeStyle chosen = styles[_negCycleIndex];
            ApplyTransformToScope(f => NumberFormatEngine.ApplyNegativeStyle(f, chosen));
        }

        private void RunDrCrCycle(List<string> sampleFormats)
        {
            string key = _ctrl.GetSelectionKey() + "|" + _ctrl.Scope;
            DebitCreditStyle current = string.Equals(key, _lastDrCrSelectionKey, StringComparison.Ordinal)
                ? _lastDrCrStyle
                : (sampleFormats.Count > 0 ? NumberFormatEngine.DetectDebitCreditStyle(sampleFormats[0]) : DebitCreditStyle.Off);
            DebitCreditStyle next = NumberFormatEngine.NextDebitCreditStyle(current);
            _lastDrCrSelectionKey = key;
            _lastDrCrStyle = next;
            ApplyTransformToScope(f => NumberFormatEngine.ApplyDebitCreditStyle(f, next));
        }

        private void RunArrowsCycle(List<string> sampleFormats)
        {
            string key = _ctrl.GetSelectionKey() + "|" + _ctrl.Scope;
            MovementArrowStyle current = string.Equals(key, _lastArrowSelectionKey, StringComparison.Ordinal)
                ? _lastArrowStyle
                : (sampleFormats.Count > 0 ? NumberFormatEngine.DetectMovementArrowStyle(sampleFormats[0]) : MovementArrowStyle.Off);
            MovementArrowStyle next = NumberFormatEngine.NextMovementArrowStyle(current);
            _lastArrowSelectionKey = key;
            _lastArrowStyle = next;
            ApplyTransformToScope(f => NumberFormatEngine.ApplyMovementArrowStyle(f, next));
        }

        private void ApplyExplicitToScope(ExplicitNumberFormatKind kind)
        {
            string explicitFmt = NumberFormatEngine.GetExplicitFormat(kind, _ctrl.Profile.DefaultCurrencySymbol);
            ApplyTransformToScope(f => new FormatTransformResult
            {
                Changed = !string.Equals(f, explicitFmt, StringComparison.Ordinal),
                OutputFormat = explicitFmt
            });
        }

        private void ApplyTransformToScope(Func<string, FormatTransformResult> transformer)
        {
            // Pivot Value Field scope
            if (_ctrl.Scope == ExcelFormatScope.PivotValueField)
            {
                if (!TryResolvePivotDataField(out dynamic pf, out string reason))
                {
                    UiPrompts.ShowWarning("Okely Office - Pivot Value Field", reason);
                    return;
                }
                string current = Convert.ToString(pf.NumberFormat) ?? "General";
                var res = transformer(current);
                if (res.Skipped)
                {
                    UiPrompts.ShowWarning("Okely Office - Number Format", res.Reason);
                    return;
                }
                pf.NumberFormat = res.OutputFormat;
                return;
            }

            // Table Column or Selection scope
            dynamic targetRange;
            if (_ctrl.Scope == ExcelFormatScope.TableColumn)
            {
                if (!TryResolveTableColumnDataBody(out targetRange, out string reason))
                {
                    UiPrompts.ShowWarning("Okely Office - Table Column", reason);
                    return;
                }
            }
            else
            {
                if (!_ctrl.TryGetSelectedRange(out targetRange))
                {
                    UiPrompts.ShowWarning("Okely Office - Number Format", "Select cells to format.");
                    return;
                }
            }

            // Optional Replace matching formats mode
            if (_ctrl.ReplaceMatchingFormats)
            {
                ExecuteReplaceMatchingFormats(targetRange, transformer);
                return;
            }

            // Direct application to targetRange (preserving hidden & filtered cells in areas)
            int changed = 0;
            int skipped = 0;
            var skipReasons = new HashSet<string>();

            bool origUpdating = (bool)_ctrl.App.ScreenUpdating;
            _ctrl.App.ScreenUpdating = false;
            try
            {
                // Note: In Excel COM, setting Range.NumberFormat directly on a range with filtered-out rows
                // silently skips AutoFiltered hidden rows! Always apply cell-by-cell when filtering may be active
                // (or on TableColumn scope) so hidden and filtered-out rows are guaranteed to be formatted.
                bool hasFilter = _ctrl.Scope == ExcelFormatScope.TableColumn;
                if (!hasFilter)
                {
                    try { hasFilter = Convert.ToBoolean(targetRange.Worksheet.FilterMode); } catch { }
                }

                // Fast path when entire targetRange has uniform NumberFormat:
                // Apply bulk first, then batch contiguous hidden-row blocks so filtered tables format quickly AND completely!
                object uniformObj = targetRange.NumberFormat;
                if (uniformObj != null && !(uniformObj is DBNull))
                {
                    string uFmt = Convert.ToString(uniformObj) ?? "General";
                    var uRes = transformer(uFmt);
                    if (uRes.Skipped)
                    {
                        UiPrompts.ShowWarning("Okely Office - Number Format", uRes.Reason);
                        return;
                    }
                    AssignNumberFormatIncludingHiddenRows(targetRange, uRes.OutputFormat, hasFilter);
                    return;
                }

                foreach (dynamic area in targetRange.Areas)
                {
                    int rowCount = Convert.ToInt32(area.Rows.Count);
                    int colCount = Convert.ToInt32(area.Columns.Count);
                    for (int r = 1; r <= rowCount; r++)
                    {
                        for (int c = 1; c <= colCount; c++)
                        {
                            dynamic cell = area.Cells[r, c];
                            string fmt = Convert.ToString(cell.NumberFormat) ?? "General";
                            var res = transformer(fmt);
                            if (res.Skipped)
                            {
                                skipped++;
                                if (!string.IsNullOrEmpty(res.Reason)) skipReasons.Add(res.Reason);
                            }
                            else
                            {
                                cell.NumberFormat = res.OutputFormat;
                                changed++;
                            }
                        }
                    }
                }
            }
            finally
            {
                _ctrl.App.ScreenUpdating = origUpdating;
            }

            if (skipped > 0)
            {
                UiPrompts.ShowInfo("Okely Office - Partial Format Update",
                    $"Updated {changed} cell(s); skipped {skipped} cell(s).\nReasons: {string.Join("; ", skipReasons)}");
            }
        }

        private static void AssignNumberFormatIncludingHiddenRows(dynamic targetRange, string numberFormat, bool checkHiddenRows)
        {
            targetRange.NumberFormat = numberFormat;
            if (!checkHiddenRows) return;

            foreach (dynamic area in targetRange.Areas)
            {
                try
                {
                    long totalCells = Convert.ToInt64(area.CountLarge);
                    if (totalCells <= 1) continue;
                    dynamic visible = null;
                    try { visible = area.SpecialCells(12); } catch { } // xlCellTypeVisible = 12
                    if (visible != null && Convert.ToInt64(visible.CountLarge) >= totalCells) continue;

                    int rowCount = Convert.ToInt32(area.Rows.Count);
                    int colCount = Convert.ToInt32(area.Columns.Count);
                    dynamic ws = area.Worksheet;
                    int runStart = 0;
                    for (int r = 1; r <= rowCount; r++)
                    {
                        bool hidden = Convert.ToBoolean(area.Rows[r].EntireRow.Hidden);
                        if (hidden)
                        {
                            if (runStart == 0) runStart = r;
                        }
                        else if (runStart > 0)
                        {
                            ws.Range[area.Cells[runStart, 1], area.Cells[r - 1, colCount]].NumberFormat = numberFormat;
                            runStart = 0;
                        }
                    }
                    if (runStart > 0)
                    {
                        ws.Range[area.Cells[runStart, 1], area.Cells[rowCount, colCount]].NumberFormat = numberFormat;
                    }
                }
                catch { }
            }
        }

        private void ExecuteReplaceMatchingFormats(dynamic seedRange, Func<string, FormatTransformResult> transformer)
        {
            // Capture distinct source formats BEFORE modifying any cell
            var mapping = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (dynamic area in seedRange.Areas)
            {
                foreach (dynamic cell in area.Cells)
                {
                    string src = Convert.ToString(cell.NumberFormat) ?? "General";
                    if (!mapping.ContainsKey(src))
                    {
                        var res = transformer(src);
                        if (!res.Skipped)
                        {
                            mapping[src] = res.OutputFormat;
                        }
                    }
                }
            }

            if (mapping.Count == 0)
            {
                UiPrompts.ShowWarning("Okely Office - Replace Matching Formats", "No eligible source number formats were found in the selection.");
                return;
            }

            var targetSheets = new List<dynamic>();
            if (_ctrl.ReplaceAllSheets)
            {
                foreach (dynamic ws in _ctrl.App.ActiveWorkbook.Worksheets)
                {
                    targetSheets.Add(ws);
                }
            }
            else
            {
                targetSheets.Add(seedRange.Worksheet);
            }

            // Pre-scan match counts for broad-scope confirmation
            var matchedCells = new List<Tuple<object, string>>();
            foreach (dynamic ws in targetSheets)
            {
                dynamic used = ws.UsedRange;
                if (used == null) continue;
                foreach (dynamic cell in used.Cells)
                {
                    string fmt = Convert.ToString(cell.NumberFormat) ?? "General";
                    if (mapping.TryGetValue(fmt, out string destFmt))
                    {
                        matchedCells.Add(new Tuple<object, string>((object)cell, destFmt));
                    }
                }
            }

            if (_ctrl.ReplaceAllSheets || matchedCells.Count > 100)
            {
                var summary = new StringBuilder();
                summary.AppendLine($"Scope: {(_ctrl.ReplaceAllSheets ? $"All worksheets ({targetSheets.Count} sheets)" : $"Active sheet ({seedRange.Worksheet.Name})")}");
                summary.AppendLine($"Cells matching exact source formats: {matchedCells.Count}");
                var detail = new StringBuilder();
                foreach (var kv in mapping)
                {
                    detail.AppendLine($"  {kv.Key}  -->  {kv.Value}");
                }
                if (!UiPrompts.ShowPreviewConfirm("Okely Office - Replace Matching Formats", summary.ToString(), detail.ToString()))
                {
                    return;
                }
            }

            bool origUpdating = (bool)_ctrl.App.ScreenUpdating;
            _ctrl.App.ScreenUpdating = false;
            try
            {
                foreach (var item in matchedCells)
                {
                    dynamic cell = item.Item1;
                    cell.NumberFormat = item.Item2;
                }
            }
            finally
            {
                _ctrl.App.ScreenUpdating = origUpdating;
            }
        }

        // ---- Basis points… ----

        private void ExecuteBasisPoints()
        {
            if (!_ctrl.TryGetSelectedRange(out dynamic rng))
            {
                UiPrompts.ShowWarning("Okely Office - Basis Points", "Select cells first.");
                return;
            }

            BasisPointsChoice choice = UiPrompts.PromptBasisPoints();
            if (choice == BasisPointsChoice.Cancel) return;

            if (choice == BasisPointsChoice.DisplaySuffixOnly)
            {
                ApplyTransformToScope(NumberFormatEngine.ApplyBasisPointsDisplaySuffix);
                return;
            }

            // Convert rate: verify workbook's _BasisPoint constant compatibility
            bool hasCompatibleBpConst = false;
            try
            {
                dynamic wb = _ctrl.App.ActiveWorkbook;
                foreach (dynamic nm in wb.Names)
                {
                    if (string.Equals(Convert.ToString(nm.Name), "_BasisPoint", StringComparison.OrdinalIgnoreCase))
                    {
                        string refers = (Convert.ToString(nm.RefersTo) ?? string.Empty).Trim();
                        if (refers == "=10000")
                        {
                            hasCompatibleBpConst = true;
                        }
                        else
                        {
                            UiPrompts.ShowError("Okely Office - Incompatible Constant",
                                $"The workbook already defines '_BasisPoint' as '{refers}' instead of '=10000'. Rate conversion was blocked to protect existing formulas.");
                            return;
                        }
                    }
                }
            }
            catch { }

            // Collect eligible numeric values / numeric formulas (skip errors, strings, blanks, dates)
            var eligible = new List<Tuple<object, bool, object>>();
            int skipped = 0;
            foreach (dynamic area in rng.Areas)
            {
                foreach (dynamic cell in area.Cells)
                {
                    object val = cell.Value2;
                    string fmt = Convert.ToString(cell.NumberFormat) ?? "General";
                    bool isError = false;
                    try { isError = (bool)_ctrl.App.WorksheetFunction.IsError(cell); } catch { }
                    if (isError || val == null || !(val is double || val is decimal || val is int) || !NumberFormatEngine.IsSafeNumericFormat(fmt, out _))
                    {
                        skipped++;
                        continue;
                    }
                    bool hasFormula = (bool)cell.HasFormula;
                    eligible.Add(new Tuple<object, bool, object>((object)cell, hasFormula, hasFormula ? (object)Convert.ToString(cell.Formula) : val));
                }
            }

            if (eligible.Count == 0)
            {
                UiPrompts.ShowInfo("Okely Office - Basis Points", $"No eligible numeric rates found to convert ({skipped} skipped).");
                return;
            }

            string msg = $"Convert {eligible.Count} eligible cell(s) by a factor of 10,000" +
                         (hasCompatibleBpConst ? " (using workbook constant _BasisPoint)" : "") +
                         $" and format as bps? ({skipped} cell(s) skipped.)\n\nThis modifies cell values/formulas and clears Excel Undo.";
            if (!UiPrompts.ShowConfirm("Okely Office - Confirm Basis Points Conversion", msg))
            {
                return;
            }

            bool origUpdating = (bool)_ctrl.App.ScreenUpdating;
            _ctrl.App.ScreenUpdating = false;
            try
            {
                foreach (var item in eligible)
                {
                    dynamic cell = item.Item1;
                    bool isFormula = item.Item2;
                    if (isFormula)
                    {
                        cell.Formula = NumberFormatEngine.ConvertFormulaToBasisPoints((string)item.Item3, hasCompatibleBpConst);
                    }
                    else
                    {
                        cell.Value2 = Convert.ToDouble(item.Item3) * 10000.0;
                    }
                    cell.NumberFormat = "#,##0\" bps\";(#,##0\" bps\");\"-\"_-;@";
                }
            }
            finally
            {
                _ctrl.App.ScreenUpdating = origUpdating;
            }
        }

        // ---- Convert amounts to text… ----

        private void ExecuteConvertAmountsToText()
        {
            if (!_ctrl.TryGetSelectedRange(out dynamic rng))
            {
                UiPrompts.ShowWarning("Okely Office - Convert Amounts", "Select cells to convert.");
                return;
            }

            ConvertAmountsOptions opts = UiPrompts.PromptConvertAmounts(showPlainGeneralOptIn: true);
            if (!opts.Confirmed) return;

            var planned = new List<Tuple<object, string, string, string>>(); // cell, addr, oldDisplay, newText
            int skippedCount = 0;
            var previewLines = new StringBuilder();

            foreach (dynamic area in rng.Areas)
            {
                foreach (dynamic cell in area.Cells)
                {
                    string addr = Convert.ToString(cell.Address[false, false]);
                    bool hasFormula = false;
                    try { hasFormula = (bool)cell.HasFormula; } catch { }
                    if (hasFormula)
                    {
                        skippedCount++;
                        continue;
                    }

                    bool isErr = false;
                    try { isErr = (bool)_ctrl.App.WorksheetFunction.IsError(cell); } catch { }
                    if (isErr)
                    {
                        skippedCount++;
                        continue;
                    }

                    object val = cell.Value2;
                    if (val == null)
                    {
                        continue;
                    }

                    string fmt = Convert.ToString(cell.NumberFormat) ?? "General";
                    if (val is string strVal)
                    {
                        var textPrev = CurrencyAmountConverter.PreviewTextConversion(strVal, opts.ScaleUnit, opts.Decimals, addr);
                        if (textPrev.ConvertedCount > 0)
                        {
                            planned.Add(new Tuple<object, string, string, string>((object)cell, addr, strVal, textPrev.ResultText));
                            if (planned.Count <= 25)
                            {
                                previewLines.AppendLine($"{addr}: \"{strVal}\"  -->  \"{textPrev.ResultText}\"");
                            }
                        }
                        skippedCount += textPrev.SkippedCount;
                    }
                    else if (val is double dblVal)
                    {
                        if (!NumberFormatEngine.IsSafeNumericFormat(fmt, out _) || fmt.Contains("%"))
                        {
                            skippedCount++;
                            continue;
                        }

                        bool isGeneral = string.Equals(fmt.Trim(), "General", StringComparison.OrdinalIgnoreCase);
                        bool hasCurrency = NumberFormatEngine.DetectCurrencyStyle(fmt) != CurrencyStyle.None;
                        bool hasGrouping = fmt.Contains("#,##");

                        if (isGeneral && !opts.IncludePlainGeneralNumbers)
                        {
                            skippedCount++;
                            continue;
                        }
                        if (!isGeneral && !hasCurrency && !hasGrouping)
                        {
                            skippedCount++;
                            continue;
                        }

                        string currPrefix = hasCurrency ? _ctrl.Profile.DefaultCurrencySymbol : string.Empty;
                        bool useParens = NumberFormatEngine.DetectNegativeStyle(fmt) == NegativeStyle.Parentheses;
                        string formatted = CurrencyAmountConverter.FormatScaledNumericValue(
                            Convert.ToDecimal(dblVal), opts.ScaleUnit, opts.Decimals, currPrefix, useParens);

                        planned.Add(new Tuple<object, string, string, string>((object)cell, addr, Convert.ToString(cell.Text), formatted));
                        if (planned.Count <= 25)
                        {
                            previewLines.AppendLine($"{addr}: {cell.Text}  -->  {formatted}");
                        }
                    }
                    else
                    {
                        skippedCount++;
                    }
                }
            }

            if (planned.Count == 0)
            {
                UiPrompts.ShowInfo("Okely Office - Convert Amounts",
                    $"No eligible currency or grouped amounts found ({skippedCount} item(s) skipped).");
                return;
            }

            string summary = $"Converted items: {planned.Count} | Skipped items: {skippedCount}\n" +
                             "Warning: Replacing values with scaled text clears Excel Undo. A recoverable backup sheet 'Okely_Convert_Backup' will record original values.";
            if (!UiPrompts.ShowPreviewConfirm("Okely Office - Preview Convert Amounts to Text", summary, previewLines.ToString()))
            {
                return;
            }

            // Record recoverable backup before overwriting
            dynamic wb = rng.Worksheet.Parent;
            dynamic backupWs = GetOrCreateBackupSheet(wb, "Okely_Convert_Backup");
            int nextRow = Convert.ToInt32(backupWs.Cells[backupWs.Rows.Count, 1].End(-4162).Row) + 1; // xlUp = -4162
            string stamp = TimeService.FormatPerthTimestamp(TimeService.NowUtc);
            string srcSheetName = Convert.ToString(rng.Worksheet.Name);

            bool origUpdating = (bool)_ctrl.App.ScreenUpdating;
            _ctrl.App.ScreenUpdating = false;
            try
            {
                foreach (var p in planned)
                {
                    dynamic cell = p.Item1;
                    backupWs.Cells[nextRow, 1].Value2 = stamp;
                    backupWs.Cells[nextRow, 2].Value2 = srcSheetName;
                    backupWs.Cells[nextRow, 3].Value2 = p.Item2;
                    backupWs.Cells[nextRow, 4].NumberFormat = "@";
                    backupWs.Cells[nextRow, 4].Value2 = Convert.ToString(cell.Value2);
                    backupWs.Cells[nextRow, 5].NumberFormat = "@";
                    backupWs.Cells[nextRow, 5].Value2 = Convert.ToString(cell.NumberFormat);
                    nextRow++;

                    cell.NumberFormat = "@";
                    cell.Value2 = p.Item4;
                }
            }
            finally
            {
                _ctrl.App.ScreenUpdating = origUpdating;
            }
        }

        private static dynamic GetOrCreateBackupSheet(dynamic wb, string sheetName)
        {
            foreach (dynamic ws in wb.Worksheets)
            {
                if (string.Equals(Convert.ToString(ws.Name), sheetName, StringComparison.OrdinalIgnoreCase))
                {
                    return ws;
                }
            }
            dynamic created = wb.Worksheets.Add(Type.Missing, wb.Worksheets[wb.Worksheets.Count]);
            created.Name = sheetName;
            created.Cells[1, 1].Value2 = "Timestamp";
            created.Cells[1, 2].Value2 = "Sheet";
            created.Cells[1, 3].Value2 = "Address";
            created.Cells[1, 4].Value2 = "OriginalValue";
            created.Cells[1, 5].Value2 = "OriginalNumberFormat";
            return created;
        }
    }
}
