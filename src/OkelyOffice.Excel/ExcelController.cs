using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using OkelyOffice.ComInterop;
using OkelyOffice.ComInterop.Dialogs;
using OkelyOffice.Core;
using OkelyOffice.Core.Excel;

namespace OkelyOffice.Excel
{
    public enum ExcelFormatScope
    {
        Selection,
        TableColumn,
        PivotValueField
    }

    /// <summary>
    /// Coordinates all Excel Ribbon commands, persistent settings, selection-aware dynamic labels,
    /// context menus, and workbook state without polluting user templates or unrelated workbooks.
    /// </summary>
    internal sealed class ExcelController
    {
        private readonly dynamic _app;
        private readonly SettingsStore _settingsStore;
        private readonly OkelySettings _settings;
        private readonly ProfileConfig _profile;
        private readonly AlignmentCycleEngine _alignmentCycle = new AlignmentCycleEngine(OfficeHostKind.Excel);
        private readonly ExcelFormatCommands _formatCommands;
        private readonly ExcelStyleCommands _styleCommands;
        private readonly ExcelLambdaCommands _lambdaCommands;
        private readonly ExcelContextMenuManager _contextMenus;

        private IRibbonUI _ribbon;
        private ExcelFormatScope _scope = ExcelFormatScope.Selection;
        private bool _colorText = true;
        private bool _colorFill = false;
        private bool _replaceMatchingFormats = false;
        private bool _replaceAllSheets = false;

        // Track conditional format cycles per range key
        private string _lastCfKey;
        private int _cfFlagStep;
        private int _cfScaleStep;

        public ExcelController(object application)
        {
            _app = application;
            _settingsStore = new SettingsStore();
            _settings = _settingsStore.Load();
            _profile = _settingsStore.LoadActiveProfile(_settings);

            _formatCommands = new ExcelFormatCommands(this);
            _styleCommands = new ExcelStyleCommands(this);
            _lambdaCommands = new ExcelLambdaCommands(this);
            _contextMenus = new ExcelContextMenuManager(this);
        }

        public dynamic App => _app;
        public ProfileConfig Profile => _profile;
        public ExcelFormatScope Scope => _scope;
        public bool WrapText => _settings.ExcelWrapText;
        public bool ZuluUtc => _settings.ExcelZuluUtc;
        public bool ShowSeparateStyleShortcuts => _settings.ExcelShowSeparateStyleShortcuts;
        public bool FullRightClickMenus => _settings.ExcelFullRightClickMenus;
        public bool ColorTextMode => _colorText;
        public bool ColorFillMode => _colorFill;
        public bool ReplaceMatchingFormats => _replaceMatchingFormats;
        public bool ReplaceAllSheets => _replaceAllSheets;
        public bool ProfileQuickStylesActive => _styleCommands.IsProfileQuickStylesActive();
        public bool HasValidProfileQuickStyles => _profile.HasValidExcelQuickStyles;

        public void OnRibbonLoad(IRibbonUI ribbon)
        {
            _ribbon = ribbon;
        }

        public void InvalidateRibbon()
        {
            try { _ribbon?.Invalidate(); } catch { }
        }

        public void InitializeHostHooks()
        {
            try
            {
                _contextMenus.InstallCustomMenuItems();
                if (!_settings.ExcelFullRightClickMenus)
                {
                    _contextMenus.ApplyCompactMenuMode(true);
                }
            }
            catch { }
        }

        public void CleanupHostHooks()
        {
            try
            {
                _contextMenus.RestoreAllAndRemoveCustomItems();
            }
            catch { }
        }

        // ---- Scope helpers ----

        public string GetScopeSelectedId()
        {
            switch (_scope)
            {
                case ExcelFormatScope.TableColumn: return "scopeTableColumn";
                case ExcelFormatScope.PivotValueField: return "scopePivotValueField";
                default: return "scopeSelection";
            }
        }

        public void SetScopeById(string id)
        {
            if (id == "scopeTableColumn") _scope = ExcelFormatScope.TableColumn;
            else if (id == "scopePivotValueField") _scope = ExcelFormatScope.PivotValueField;
            else _scope = ExcelFormatScope.Selection;
            InvalidateRibbon();
        }

        public void SetScopeByTag(string tag)
        {
            if (string.Equals(tag, "TableColumn", StringComparison.OrdinalIgnoreCase)) _scope = ExcelFormatScope.TableColumn;
            else if (string.Equals(tag, "PivotValueField", StringComparison.OrdinalIgnoreCase)) _scope = ExcelFormatScope.PivotValueField;
            else _scope = ExcelFormatScope.Selection;
            InvalidateRibbon();
        }

        public bool IsTableColumnScopeAvailable() => _formatCommands.TryResolveTableColumnDataBody(out _, out _);
        public bool IsPivotScopeAvailable() => _formatCommands.TryResolvePivotDataField(out _, out _);

        public bool IsActiveScopeTargetValid()
        {
            if (_scope == ExcelFormatScope.TableColumn) return IsTableColumnScopeAvailable();
            if (_scope == ExcelFormatScope.PivotValueField) return IsPivotScopeAvailable();
            return TryGetSelectedRange(out _);
        }

        public bool TryGetSelectedRange(out dynamic range)
        {
            range = null;
            try
            {
                if (_app == null || _app.ActiveWorkbook == null || _app.ActiveWindow == null) return false;
                object sel = _app.Selection;
                if (sel == null) return false;
                dynamic d = sel;
                // Verify it's a Range by reading CountLarge
                var _ = d.Areas.Count;
                range = d;
                return true;
            }
            catch
            {
                return false;
            }
        }

        public string GetSelectionKey()
        {
            try
            {
                if (!TryGetSelectedRange(out dynamic rng)) return string.Empty;
                return $"{rng.Worksheet.Parent.Name}!{rng.Worksheet.Name}!{rng.Address}";
            }
            catch
            {
                return string.Empty;
            }
        }

        // ---- Dynamic Ribbon Labels ----

        public string GetScaleButtonLabel(int scaleOrdinal) =>
            _formatCommands.GetScaleButtonLabel((ScaleUnit)scaleOrdinal);

        public string GetDecimalsButtonLabel() => _formatCommands.GetDecimalsButtonLabel();
        public string GetZerosMenuLabel() => _formatCommands.GetZerosMenuLabel();
        public string GetZeroMixedLabel() => _formatCommands.GetZeroMixedLabel();
        public string GetBuildIndicatorLabel() => BuildMetadata.FormatIndicatorLabel("Build");

        // ---- Persistent Toggles ----

        public void SetWrapText(bool pressed)
        {
            _settings.ExcelWrapText = pressed;
            _settingsStore.Save(_settings);
            InvalidateRibbon();
        }

        public void SetZuluUtc(bool pressed)
        {
            _settings.ExcelZuluUtc = pressed;
            _settingsStore.Save(_settings);
            InvalidateRibbon();
        }

        public void SetShowSeparateStyleShortcuts(bool pressed)
        {
            _settings.ExcelShowSeparateStyleShortcuts = pressed;
            _settingsStore.Save(_settings);
            InvalidateRibbon();
        }

        public void SetFullRightClickMenus(bool pressed)
        {
            _settings.ExcelFullRightClickMenus = pressed;
            _settingsStore.Save(_settings);
            _contextMenus.ApplyCompactMenuMode(!pressed);
            InvalidateRibbon();
        }

        public void SetColorTextMode(bool pressed)
        {
            _colorText = pressed;
            InvalidateRibbon();
        }

        public void SetColorFillMode(bool pressed)
        {
            _colorFill = pressed;
            InvalidateRibbon();
        }

        public void SetReplaceMatchingFormats(bool pressed)
        {
            _replaceMatchingFormats = pressed;
            if (!pressed) _replaceAllSheets = false;
            InvalidateRibbon();
        }

        public void SetReplaceAllSheets(bool pressed)
        {
            _replaceAllSheets = pressed && _replaceMatchingFormats;
            InvalidateRibbon();
        }

        // ---- Command Dispatch ----

        public void ExecuteFormatAction(string tag)
        {
            _formatCommands.Execute(tag);
            InvalidateRibbon();
        }

        public void ExecuteZeroAction(string tag)
        {
            _formatCommands.ExecuteZero(tag);
            InvalidateRibbon();
        }

        public void ExecuteStyleAction(string tag)
        {
            _styleCommands.Execute(tag);
            InvalidateRibbon();
        }

        public void ApplyModelRole(string roleKey)
        {
            _styleCommands.ApplyModelRole(roleKey);
            InvalidateRibbon();
        }

        public void ToggleProfileQuickStyles(bool pressed)
        {
            _styleCommands.ToggleProfileQuickStyles(pressed);
            InvalidateRibbon();
        }

        public void ExecuteLambdaAction(string tag)
        {
            _lambdaCommands.Execute(tag);
            InvalidateRibbon();
        }

        // ---- Alignment (always actual selection, never Scope) ----

        public void ExecuteAlignmentAction(string tag)
        {
            if (!TryGetSelectedRange(out dynamic rng))
            {
                UiPrompts.ShowWarning("Okely Office", "Select a worksheet cell range first.");
                return;
            }

            try
            {
                string key = GetSelectionKey();
                bool wrap = WrapText;

                if (tag == "CentreAcross")
                {
                    const int xlHAlignCenterAcrossSelection = 7;
                    const int xlHAlignGeneral = 1;
                    bool already = false;
                    try { already = Convert.ToInt32(rng.HorizontalAlignment) == xlHAlignCenterAcrossSelection; } catch { }
                    foreach (dynamic area in rng.Areas)
                    {
                        area.HorizontalAlignment = already ? xlHAlignGeneral : xlHAlignCenterAcrossSelection;
                        area.WrapText = wrap;
                    }
                    return;
                }

                if (tag == "FirstLRestR" || tag == "FirstLRestRLastL")
                {
                    const int xlHAlignLeft = -4131;
                    const int xlHAlignRight = -4152;
                    const int xlVAlignTop = -4160;
                    foreach (dynamic area in rng.Areas)
                    {
                        int colCount = Convert.ToInt32(area.Columns.Count);
                        for (int c = 1; c <= colCount; c++)
                        {
                            dynamic colRange = area.Columns[c];
                            bool isLeft = (c == 1) || (tag == "FirstLRestRLastL" && c == colCount);
                            colRange.HorizontalAlignment = isLeft ? xlHAlignLeft : xlHAlignRight;
                            colRange.VerticalAlignment = xlVAlignTop;
                            colRange.WrapText = wrap;
                        }
                    }
                    return;
                }

                AlignmentButtonKind btn = tag == "TopLeft"
                    ? AlignmentButtonKind.TopLeft
                    : tag == "Centre"
                        ? AlignmentButtonKind.Centre
                        : AlignmentButtonKind.TopRight;

                AlignmentDecision dec = _alignmentCycle.Next(btn, key);
                int xlH = dec.Horizontal == HorizontalAlign.Left ? -4131
                        : dec.Horizontal == HorizontalAlign.Center ? -4108
                        : -4152;
                int xlV = dec.Vertical == VerticalAlign.Top ? -4160
                        : dec.Vertical == VerticalAlign.Middle ? -4108
                        : -4107;

                foreach (dynamic area in rng.Areas)
                {
                    area.HorizontalAlignment = xlH;
                    area.VerticalAlignment = xlV;
                    area.WrapText = wrap;
                }
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("Okely Office - Alignment", "Could not apply alignment: " + ex.Message);
            }
        }

        // ---- Profile Colours (11 controls) ----

        public void ApplySwatch(string swatchTag)
        {
            if (!Enum.TryParse(swatchTag, true, out SwatchKind kind)) return;
            ColorApplicationResult res = _profile.Palette.ResolveApplication(kind, _colorText, _colorFill);
            if (!res.Applied)
            {
                UiPrompts.ShowInfo("Okely Office - Profile Colours", res.Message);
                return;
            }

            try
            {
                if (TryGetSelectedRange(out dynamic rng))
                {
                    foreach (dynamic area in rng.Areas)
                    {
                        if (res.FillOleColor.HasValue)
                        {
                            area.Interior.Pattern = 1; // xlPatternSolid
                            area.Interior.Color = res.FillOleColor.Value;
                        }
                        if (res.TextOleColor.HasValue)
                        {
                            area.Font.Color = res.TextOleColor.Value;
                        }
                    }
                    return;
                }

                // Fallback: supported selected Shape(s)
                dynamic sel = _app.Selection;
                if (sel != null)
                {
                    try
                    {
                        dynamic shapeRange = sel.ShapeRange;
                        if (shapeRange != null)
                        {
                            if (res.FillOleColor.HasValue)
                            {
                                shapeRange.Fill.Visible = -1; // msoTrue
                                shapeRange.Fill.Solid();
                                shapeRange.Fill.ForeColor.RGB = res.FillOleColor.Value;
                            }
                            if (res.TextOleColor.HasValue)
                            {
                                shapeRange.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = res.TextOleColor.Value;
                            }
                            return;
                        }
                    }
                    catch { }
                }

                UiPrompts.ShowWarning("Okely Office - Profile Colours", "Select cells or a supported shape first.");
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("Okely Office - Profile Colours", "Could not apply colour: " + ex.Message);
            }
        }

        // ---- Conditional Formats ----

        public void ExecuteConditionalFormat(string tag)
        {
            if (!TryGetSelectedRange(out dynamic rng))
            {
                UiPrompts.ShowWarning("Okely Office - Conditional Formats", "Select a cell range first.");
                return;
            }

            try
            {
                string key = GetSelectionKey();
                if (!string.Equals(key, _lastCfKey, StringComparison.Ordinal))
                {
                    _lastCfKey = key;
                    _cfFlagStep = 0;
                    _cfScaleStep = 0;
                }

                if (tag == "ClearAll")
                {
                    if (!UiPrompts.ShowConfirm("Okely Office - Clear Conditional Formats",
                        "Remove conditional-formatting rules affecting the selected cells?\nRules extending outside the selection will be preserved on unselected cells where possible."))
                    {
                        return;
                    }
                    ClearConditionalFormatsSafely(rng);
                    return;
                }

                if (tag == "Flags")
                {
                    // Cycle: 0=PosGreen/NegRed, 1=Reversed, 2=BothGreen, 3=BothRed, 4=Clear
                    RemoveOkelyTaggedRules(rng, "OKELY_CF_FLAG");
                    int step = _cfFlagStep % 5;
                    _cfFlagStep = (_cfFlagStep + 1) % 5;
                    if (step == 4) return;

                    int green = ColorPalette.ToOleColor(System.Drawing.Color.FromArgb(22, 101, 52));
                    int red = ColorPalette.ToOleColor(System.Drawing.Color.FromArgb(153, 27, 27));
                    int posColor = (step == 0 || step == 2) ? green : red;
                    int negColor = (step == 1 || step == 2) ? green : red;

                    AddTaggedNumericSignRule(rng, ">0", posColor, "OKELY_CF_FLAG_POS", "\"▲ \"#,##0.00;\"▲ \"#,##0.00;0;@");
                    AddTaggedNumericSignRule(rng, "<0", negColor, "OKELY_CF_FLAG_NEG", "\"▼ \"#,##0.00;\"▼ \"#,##0.00;0;@");
                    return;
                }

                if (tag == "ColorScale")
                {
                    // Cycle: 0=PosGreen/NegRed, 1=Reversed, 2=BothGreen, 3=BothRed, 4=Clear
                    RemoveOkelyTaggedRules(rng, "OKELY_CF_SCALE");
                    int step = _cfScaleStep % 5;
                    _cfScaleStep = (_cfScaleStep + 1) % 5;
                    if (step == 4) return;

                    int greenFill = ColorPalette.ToOleColor(System.Drawing.Color.FromArgb(220, 252, 231));
                    int redFill = ColorPalette.ToOleColor(System.Drawing.Color.FromArgb(254, 226, 226));
                    int posFill = (step == 0 || step == 2) ? greenFill : redFill;
                    int negFill = (step == 1 || step == 2) ? greenFill : redFill;

                    AddTaggedNumericFillRule(rng, ">0", posFill, "OKELY_CF_SCALE_POS");
                    AddTaggedNumericFillRule(rng, "<0", negFill, "OKELY_CF_SCALE_NEG");
                }
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("Okely Office - Conditional Formats", "Could not update conditional formats: " + ex.Message);
            }
        }

        private void AddTaggedNumericSignRule(dynamic rng, string op, int fontOleColor, string marker, string ignoredFmt)
        {
            // Formula rule that applies strictly to numeric non-blank values: =AND(ISNUMBER(A1), A1>0, N("OKELY_CF_FLAG_POS")=0)
            string topLeftAddr = ((string)rng.Cells[1, 1].Address[false, false]);
            string formula = $"=AND(ISNUMBER({topLeftAddr}),{topLeftAddr}{op},N(\"{marker}\")=0)";
            dynamic fc = rng.FormatConditions.Add(2, Type.Missing, formula); // xlExpression = 2
            fc.Font.Color = fontOleColor;
            fc.Font.Bold = true;
            fc.StopIfTrue = false;
        }

        private void AddTaggedNumericFillRule(dynamic rng, string op, int fillOleColor, string marker)
        {
            string topLeftAddr = ((string)rng.Cells[1, 1].Address[false, false]);
            string formula = $"=AND(ISNUMBER({topLeftAddr}),{topLeftAddr}{op},N(\"{marker}\")=0)";
            dynamic fc = rng.FormatConditions.Add(2, Type.Missing, formula); // xlExpression = 2
            fc.Interior.Color = fillOleColor;
            fc.StopIfTrue = false;
        }

        private void RemoveOkelyTaggedRules(dynamic rng, string markerPrefix)
        {
            dynamic sheet = rng.Worksheet;
            int count = Convert.ToInt32(sheet.Cells.FormatConditions.Count);
            for (int i = count; i >= 1; i--)
            {
                try
                {
                    dynamic fc = sheet.Cells.FormatConditions[i];
                    string f1 = Convert.ToString(fc.Formula1) ?? string.Empty;
                    if (f1.IndexOf(markerPrefix, StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        dynamic appliesTo = fc.AppliesTo;
                        dynamic inter = _app.Intersect(appliesTo, rng);
                        if (inter != null)
                        {
                            fc.Delete();
                        }
                    }
                }
                catch { }
            }
        }

        private void ClearConditionalFormatsSafely(dynamic selectedRange)
        {
            dynamic sheet = selectedRange.Worksheet;
            int count = Convert.ToInt32(sheet.Cells.FormatConditions.Count);
            for (int i = count; i >= 1; i--)
            {
                try
                {
                    dynamic fc = sheet.Cells.FormatConditions[i];
                    dynamic appliesTo = fc.AppliesTo;
                    dynamic inter = _app.Intersect(appliesTo, selectedRange);
                    if (inter == null) continue;

                    // Compute complement cells in appliesTo outside selectedRange
                    var remainingAddrs = new List<string>();
                    int totalCells = Convert.ToInt32(appliesTo.Cells.Count);
                    if (totalCells <= 5000)
                    {
                        foreach (dynamic cell in appliesTo.Cells)
                        {
                            if (_app.Intersect(cell, selectedRange) == null)
                            {
                                remainingAddrs.Add((string)cell.Address);
                            }
                        }
                        if (remainingAddrs.Count == 0)
                        {
                            fc.Delete();
                        }
                        else
                        {
                            dynamic unionRange = null;
                            foreach (string addr in remainingAddrs)
                            {
                                dynamic c = sheet.Range[addr];
                                unionRange = unionRange == null ? c : _app.Union(unionRange, c);
                            }
                            if (unionRange != null)
                            {
                                fc.ModifyAppliesToRange(unionRange);
                            }
                        }
                    }
                    else
                    {
                        fc.Delete();
                    }
                }
                catch { }
            }
        }

        // ---- Tools & Advanced ----

        public bool IsCopyLinkToRangeEnabled()
        {
            try
            {
                if (!TryGetSelectedRange(out dynamic rng)) return false;
                if (Convert.ToInt32(rng.Areas.Count) != 1) return false;
                dynamic wb = _app.ActiveWorkbook;
                string fullName = Convert.ToString(wb.FullName) ?? string.Empty;
                if (string.IsNullOrEmpty(Convert.ToString(wb.Path))) return false;
                bool isCloud = fullName.StartsWith("https://", StringComparison.OrdinalIgnoreCase) ||
                               fullName.StartsWith("http://", StringComparison.OrdinalIgnoreCase);
                return isCloud && ComHelper.TryGetEnabledMso(_app.CommandBars, "CopyLinkToRange");
            }
            catch
            {
                return false;
            }
        }

        public void ExecuteToolAction(string tag)
        {
            switch (tag)
            {
                case "Inspect":
                    RunInspect();
                    break;
                case "PrepareAndSave":
                    RunPrepareAndSave();
                    break;
                case "Gridlines":
                    ToggleGridlines();
                    break;
                case "Breaks":
                    TogglePageBreaks();
                    break;
                case "CopyDate":
                    CopyTextWithFeedback(TimeService.FormatPerthDate(TimeService.NowUtc), "Perth date");
                    break;
                case "CopyTime":
                    CopyTextWithFeedback(TimeService.FormatClockTimestamp(TimeService.NowUtc, ZuluUtc), ZuluUtc ? "UTC timestamp" : "Perth timestamp");
                    break;
                case "CopyLinkToRange":
                    if (!IsCopyLinkToRangeEnabled() || !ComHelper.TryExecuteMso(_app.CommandBars, "CopyLinkToRange"))
                    {
                        UiPrompts.ShowWarning("Okely Office - Copy Link to Range",
                            "Copy link to range requires a single contiguous range in a saved cloud workbook.");
                    }
                    break;
                case "CopySheetRef":
                    CopyReference(asFormula: false);
                    break;
                case "CopyFormulaRef":
                    CopyReference(asFormula: true);
                    break;
                case "BuildInfo":
                    UiPrompts.ShowInfo("Okely Office - Build Info",
                        BuildMetadata.FormatBuildInfoText("Microsoft Excel (Desktop Windows)", "Microsoft 365, Office 2024, Office 2021, Office 2019"));
                    break;
            }
        }

        private void RunInspect()
        {
            if (!TryGetSelectedRange(out dynamic rng))
            {
                UiPrompts.ShowWarning("Okely Office - Inspect", "Select cells to inspect.");
                return;
            }
            try
            {
                var sb = new StringBuilder();
                sb.AppendLine($"Workbook: {rng.Worksheet.Parent.Name}");
                sb.AppendLine($"Worksheet: {rng.Worksheet.Name}");
                sb.AppendLine($"Address: {rng.Address}");
                sb.AppendLine($"Active Scope: {_scope}");
                sb.AppendLine($"NumberFormat: {DescribeMixed(rng.NumberFormat)}");
                sb.AppendLine($"Style: {DescribeStyle(rng)}");
                sb.AppendLine($"HorizontalAlignment: {DescribeMixed(rng.HorizontalAlignment)}");
                sb.AppendLine($"VerticalAlignment: {DescribeMixed(rng.VerticalAlignment)}");
                sb.AppendLine($"WrapText: {DescribeMixed(rng.WrapText)}");
                sb.AppendLine($"Font: {DescribeMixed(rng.Font.Name)} {DescribeMixed(rng.Font.Size)} pt, Bold={DescribeMixed(rng.Font.Bold)}");
                sb.AppendLine($"Active Profile: {_profile.Label} (External={_profile.IsExternalProfileLoaded})");
                UiPrompts.ShowInspectReport("Okely Office - Selection Inspect", sb.ToString());
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("Okely Office - Inspect", ex.Message);
            }
        }

        private static string DescribeMixed(object value)
        {
            if (value == null || value is DBNull) return "(Mixed)";
            return value.ToString();
        }

        private static string DescribeStyle(dynamic rng)
        {
            try { return Convert.ToString(rng.Style.Name); } catch { return "(Mixed)"; }
        }

        private void RunPrepareAndSave()
        {
            try
            {
                dynamic wb = _app.ActiveWorkbook;
                if (wb == null)
                {
                    UiPrompts.ShowWarning("Okely Office - Prepare and Save", "No active workbook.");
                    return;
                }
                if ((bool)wb.ReadOnly)
                {
                    UiPrompts.ShowWarning("Okely Office - Prepare and Save", "This workbook is read-only. Use Save As to save a writable copy.");
                    return;
                }

                dynamic originalSheet = _app.ActiveSheet;
                bool origUpdating = (bool)_app.ScreenUpdating;
                _app.ScreenUpdating = false;
                try
                {
                    foreach (dynamic ws in wb.Worksheets)
                    {
                        if (Convert.ToInt32(ws.Visible) == -1) // xlSheetVisible
                        {
                            ws.Activate();
                            dynamic win = _app.ActiveWindow;
                            win.ScrollRow = 1;
                            win.ScrollColumn = 1;
                            ws.Range["A1"].Select();
                        }
                    }
                    originalSheet.Activate();
                    dynamic origWin = _app.ActiveWindow;
                    origWin.ScrollRow = 1;
                    origWin.ScrollColumn = 1;
                    originalSheet.Range["A1"].Select();
                }
                finally
                {
                    _app.ScreenUpdating = origUpdating;
                }

                if (string.IsNullOrEmpty(Convert.ToString(wb.Path)))
                {
                    // New unsaved workbook: invoke Excel's normal Save As dialog
                    _app.Dialogs[5].Show(); // xlDialogSaveAs = 5
                }
                else
                {
                    wb.Save();
                }
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("Okely Office - Prepare and Save", "Could not prepare and save workbook: " + ex.Message);
            }
        }

        private void ToggleGridlines()
        {
            try
            {
                dynamic win = _app.ActiveWindow;
                if (win == null) return;
                bool allHidden = true;
                foreach (dynamic view in win.SheetViews)
                {
                    try
                    {
                        if ((bool)view.DisplayGridlines)
                        {
                            allHidden = false;
                            break;
                        }
                    }
                    catch { }
                }
                bool target = allHidden;
                foreach (dynamic view in win.SheetViews)
                {
                    try { view.DisplayGridlines = target; } catch { }
                }
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("Okely Office - Gridlines", ex.Message);
            }
        }

        private void TogglePageBreaks()
        {
            try
            {
                dynamic wb = _app.ActiveWorkbook;
                if (wb == null) return;
                bool allHidden = true;
                foreach (dynamic ws in wb.Worksheets)
                {
                    try
                    {
                        if ((bool)ws.DisplayPageBreaks)
                        {
                            allHidden = false;
                            break;
                        }
                    }
                    catch { }
                }
                bool target = allHidden;
                foreach (dynamic ws in wb.Worksheets)
                {
                    try { ws.DisplayPageBreaks = target; } catch { }
                }
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("Okely Office - Page Breaks", ex.Message);
            }
        }

        public void CopyReference(bool asFormula)
        {
            if (!TryGetSelectedRange(out dynamic rng))
            {
                UiPrompts.ShowWarning("Okely Office", "Select a cell range first.");
                return;
            }
            try
            {
                string sheetName = Convert.ToString(rng.Worksheet.Name);
                var areas = new List<string>();
                foreach (dynamic area in rng.Areas)
                {
                    areas.Add(Convert.ToString(area.Address[false, false]));
                }
                string formatted = ReferenceFormatter.FormatSheetCellReference(sheetName, areas, asFormula);
                CopyTextWithFeedback(formatted, asFormula ? "formula reference" : "sheet and cell reference");
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("Okely Office - Copy Reference", ex.Message);
            }
        }

        private static void CopyTextWithFeedback(string text, string label)
        {
            if (!ClipboardHelper.TrySetUnicodeText(text, out string err))
            {
                UiPrompts.ShowError("Okely Office - Clipboard", err);
            }
        }

        // ---- Automation bridge for desktop integration tests ----

        public string InvokeCommandForAutomation(string commandId, string arg)
        {
            try
            {
                switch (commandId)
                {
                    case "LoadModelStyles": _styleCommands.Execute("LoadModelStyles"); return "OK";
                    case "LoadFinanceStyles": _styleCommands.Execute("LoadFinanceStyles"); return "OK";
                    case "LoadUnprefixedStyles": _styleCommands.Execute("LoadUnprefixedStyles"); return "OK";
                    case "ApplyModelRole": _styleCommands.ApplyModelRole(arg); return "OK";
                    case "NormalAppearance": _styleCommands.Execute("NormalAppearance"); return "OK";
                    case "ExcelDefaultAppearance": _styleCommands.Execute("ExcelDefaultAppearance"); return "OK";
                    case "Format": _formatCommands.Execute(arg); return "OK";
                    case "Zero": _formatCommands.ExecuteZero(arg); return "OK";
                    case "SetScope": SetScopeByTag(arg); return "OK";
                    case "SetReplaceMatching": SetReplaceMatchingFormats(bool.Parse(arg)); return "OK";
                    case "SetReplaceAllSheets": SetReplaceAllSheets(bool.Parse(arg)); return "OK";
                    case "Align": ExecuteAlignmentAction(arg); return "OK";
                    case "SetWrapText": SetWrapText(bool.Parse(arg)); return "OK";
                    case "SetColorModes":
                        var parts = arg.Split(',');
                        _colorText = bool.Parse(parts[0]);
                        _colorFill = bool.Parse(parts[1]);
                        return "OK";
                    case "Swatch": ApplySwatch(arg); return "OK";
                    case "Conditional": ExecuteConditionalFormat(arg); return "OK";
                    case "Lambda": _lambdaCommands.Execute(arg); return "OK";
                    case "InstallAll29NamesDirect": _lambdaCommands.InstallSelectedNamesDirect(DefinedNameCatalog.PickerNames.Select(n => n.Name).ToList()); return "OK";
                    case "InstallTaxReviewDirect": _lambdaCommands.InstallTaxReviewDirect(); return "OK";
                    case "Tool": ExecuteToolAction(arg); return "OK";
                    default: return "UNKNOWN:" + commandId;
                }
            }
            catch (Exception ex)
            {
                return "ERROR:" + ex.Message;
            }
        }

        public string GetDiagnosticsJson()
        {
            return $"{{\"host\":\"Excel\",\"version\":\"{BuildMetadata.Version}\",\"scope\":\"{_scope}\",\"zulu\":{ZuluUtc.ToString().ToLowerInvariant()}}}";
        }
    }
}
