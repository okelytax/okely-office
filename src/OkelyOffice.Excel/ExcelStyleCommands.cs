using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using OkelyOffice.ComInterop.Dialogs;
using OkelyOffice.Core;
using OkelyOffice.Core.Excel;

namespace OkelyOffice.Excel
{
    internal sealed class StyleBackupSnapshot
    {
        public string Name { get; set; }
        public bool ExistedBefore { get; set; }
        public string FontName { get; set; }
        public double FontSize { get; set; }
        public bool Bold { get; set; }
        public bool Italic { get; set; }
        public int FontColor { get; set; }
        public int InteriorPattern { get; set; }
        public int InteriorColor { get; set; }
    }

    /// <summary>
    /// Implements Load Model Styles (25 A_ styles), Load Finance Styles (26 Z_ number-only styles),
    /// unprefixed opt-in style loading, Profile Quick Styles backup/restore, Normal/Excel Default appearance,
    /// and all 25 Headings / Model role shortcut buttons.
    /// </summary>
    internal sealed class ExcelStyleCommands
    {
        private readonly ExcelController _ctrl;
        private readonly Dictionary<string, bool> _workbookUsesUnprefixed = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, List<StyleBackupSnapshot>> _profileQuickStyleBackups = new Dictionary<string, List<StyleBackupSnapshot>>(StringComparer.OrdinalIgnoreCase);

        public ExcelStyleCommands(ExcelController ctrl)
        {
            _ctrl = ctrl;
        }

        public bool IsProfileQuickStylesActive()
        {
            string wbKey = GetActiveWorkbookKey();
            return !string.IsNullOrEmpty(wbKey) && _profileQuickStyleBackups.ContainsKey(wbKey);
        }

        public void Execute(string tag)
        {
            switch (tag)
            {
                case "LoadModelStyles":
                    LoadModelStyles(useUnprefixed: false);
                    break;
                case "LoadUnprefixedStyles":
                    LoadModelStyles(useUnprefixed: true);
                    break;
                case "LoadFinanceStyles":
                    LoadFinanceStyles();
                    break;
                case "NormalAppearance":
                    ApplyAppearancePreset(useFreshExcelDefault: false);
                    break;
                case "ExcelDefaultAppearance":
                    ApplyAppearancePreset(useFreshExcelDefault: true);
                    break;
            }
        }

        public void LoadModelStyles(bool useUnprefixed)
        {
            dynamic wb = GetActiveWorkbookOrWarn();
            if (wb == null) return;

            var defs = ModelStyleCatalog.All;
            var existingNames = GetWorkbookStyleNames(wb);
            var collisions = defs
                .Select(d => ModelStyleCatalog.GetStyleName(d, useUnprefixed))
                .Where(n => existingNames.Contains(n))
                .ToList();

            if (collisions.Count > 0)
            {
                string preview = string.Join(", ", collisions.Take(10)) + (collisions.Count > 10 ? $" (+{collisions.Count - 10} more)" : "");
                if (!UiPrompts.ShowConfirm("Okely Office - Update Existing Model Styles",
                    $"The active workbook already contains {collisions.Count} matching style(s): {preview}.\n\n" +
                    "Updating existing style definitions may change the appearance of cells currently using them. Unrelated styles will be preserved.\n\nProceed?"))
                {
                    return;
                }
            }

            foreach (ModelStyleDefinition def in defs)
            {
                string styleName = ModelStyleCatalog.GetStyleName(def, useUnprefixed);
                dynamic style = GetOrAddStyle(wb, styleName);

                // Strictly preserve number format, alignment, wrapping, and protection!
                style.IncludeNumber = false;
                style.IncludeAlignment = false;
                style.IncludeProtection = false;
                style.IncludeFont = true;
                style.IncludePatterns = true;
                style.IncludeBorder = true;

                style.Font.Name = def.FontName;
                style.Font.Size = def.FontSizePt;
                style.Font.Bold = def.Bold;
                style.Font.Italic = def.Italic;
                if (ColorPalette.TryParseHex(def.FontColorHex, out Color fc))
                {
                    style.Font.Color = ColorPalette.ToOleColor(fc);
                }

                if (!string.IsNullOrEmpty(def.FillColorHex) && ColorPalette.TryParseHex(def.FillColorHex, out Color fill))
                {
                    style.Interior.Pattern = 1; // xlPatternSolid
                    style.Interior.Color = ColorPalette.ToOleColor(fill);
                }
                else
                {
                    style.Interior.Pattern = -4142; // xlPatternNone
                }

                ApplyStyleBorders(style, def);
            }

            _workbookUsesUnprefixed[GetActiveWorkbookKey()] = useUnprefixed;
            SaveWorkbookPrefixProperty(wb, useUnprefixed ? string.Empty : "A_");
        }

        public void InstallWorkbookPaletteColors(bool notify = true)
        {
            dynamic wb = GetActiveWorkbookOrWarn();
            if (wb == null) return;
            ApplyPaletteSlots(wb);
            if (notify)
            {
                UiPrompts.ShowInfo("Okely Office - Workbook Palette",
                    "Updated workbook palette slots 10 (Positive) and 11 (Negative) in the active workbook.");
            }
        }

        private void ApplyPaletteSlots(dynamic wb)
        {
            try
            {
                wb.Colors[10] = ColorPalette.ToOleColor(_ctrl.Profile.Palette.GetColor(SwatchKind.Positive));
                wb.Colors[11] = ColorPalette.ToOleColor(_ctrl.Profile.Palette.GetColor(SwatchKind.Negative));
            }
            catch { }
        }

        public void LoadFinanceStyles()
        {
            dynamic wb = GetActiveWorkbookOrWarn();
            if (wb == null) return;

            var defs = FinanceStyleCatalog.Build(_ctrl.Profile.DefaultCurrencySymbol);
            var existingNames = GetWorkbookStyleNames(wb);
            var collisions = defs.Select(d => d.Name).Where(n => existingNames.Contains(n)).ToList();

            if (collisions.Count > 0)
            {
                if (!UiPrompts.ShowConfirm("Okely Office - Update Finance Styles",
                    $"The active workbook already contains {collisions.Count} matching Z_ finance style(s).\n\n" +
                    "Updating them refreshes their number formats only while preserving all unrelated styles and cell formatting. Proceed?"))
                {
                    return;
                }
            }

            ApplyPaletteSlots(wb);

            foreach (FinanceStyleDefinition def in defs)
            {
                dynamic style = GetOrAddStyle(wb, def.Name);
                // Z_ finance styles strictly include NUMBER FORMAT ONLY!
                style.IncludeNumber = true;
                style.IncludeFont = false;
                style.IncludeAlignment = false;
                style.IncludeBorder = false;
                style.IncludePatterns = false;
                style.IncludeProtection = false;
                style.NumberFormat = def.NumberFormat;
            }
        }

        public void ApplyModelRole(string roleKey)
        {
            if (!_ctrl.TryGetSelectedRange(out dynamic rng))
            {
                UiPrompts.ShowWarning("Okely Office - Model Styles", "Select a cell range first.");
                return;
            }
            ModelStyleDefinition def = ModelStyleCatalog.FindByRoleKey(roleKey);
            if (def == null) return;

            dynamic wb = rng.Worksheet.Parent;
            bool useUnprefixed = ResolveWorkbookUsesUnprefixed(wb);
            string targetName = ModelStyleCatalog.GetStyleName(def, useUnprefixed);

            if (!WorkbookHasStyle(wb, targetName))
            {
                if (UiPrompts.ShowConfirm("Okely Office - Model Style Not Loaded",
                    $"Style '{targetName}' is not loaded in this workbook yet. Load the Okely Model Styles now?", isWarning: false))
                {
                    LoadModelStyles(useUnprefixed);
                }
                else
                {
                    return;
                }
            }

            if (!WorkbookHasStyle(wb, targetName))
            {
                UiPrompts.ShowWarning("Okely Office - Model Styles", $"Style '{targetName}' is unavailable in this workbook.");
                return;
            }

            // Re-assert appearance-only flags and apply across both visible and hidden/filtered rows
            dynamic styleObj = wb.Styles[targetName];
            styleObj.IncludeNumber = false;
            styleObj.IncludeAlignment = false;
            styleObj.IncludeProtection = false;
            styleObj.IncludeFont = true;
            styleObj.IncludePatterns = true;
            styleObj.IncludeBorder = true;

            AssignStyleIncludingHiddenRows(rng, targetName);
        }

        public void ToggleProfileQuickStyles(bool enable)
        {
            dynamic wb = GetActiveWorkbookOrWarn();
            if (wb == null) return;
            string wbKey = GetActiveWorkbookKey();

            if (!enable)
            {
                if (_profileQuickStyleBackups.TryGetValue(wbKey, out var backups))
                {
                    foreach (var snap in backups)
                    {
                        try
                        {
                            if (!snap.ExistedBefore)
                            {
                                if (WorkbookHasStyle(wb, snap.Name)) wb.Styles[snap.Name].Delete();
                            }
                            else
                            {
                                dynamic s = GetOrAddStyle(wb, snap.Name);
                                s.Font.Name = snap.FontName;
                                s.Font.Size = snap.FontSize;
                                s.Font.Bold = snap.Bold;
                                s.Font.Italic = snap.Italic;
                                s.Font.Color = snap.FontColor;
                                s.Interior.Pattern = snap.InteriorPattern;
                                if (snap.InteriorPattern != -4142) s.Interior.Color = snap.InteriorColor;
                            }
                        }
                        catch { }
                    }
                    _profileQuickStyleBackups.Remove(wbKey);
                }
                return;
            }

            if (!_ctrl.Profile.HasValidExcelQuickStyles)
            {
                UiPrompts.ShowInfo("Okely Office - Profile Quick Styles", "No valid external profile quick styles are configured.");
                return;
            }

            var specs = _ctrl.Profile.ExcelQuickStyles;
            if (!UiPrompts.ShowConfirm("Okely Office - Profile Quick Styles",
                $"Apply {specs.Count} profile quick style(s) from '{_ctrl.Profile.Label}'? Existing matching definitions will be backed up for restoration."))
            {
                return;
            }

            var snapshots = new List<StyleBackupSnapshot>();
            foreach (var spec in specs)
            {
                bool existed = WorkbookHasStyle(wb, spec.Name);
                var snap = new StyleBackupSnapshot { Name = spec.Name, ExistedBefore = existed };
                if (existed)
                {
                    dynamic cur = wb.Styles[spec.Name];
                    snap.FontName = Convert.ToString(cur.Font.Name);
                    snap.FontSize = Convert.ToDouble(cur.Font.Size);
                    snap.Bold = Convert.ToBoolean(cur.Font.Bold);
                    snap.Italic = Convert.ToBoolean(cur.Font.Italic);
                    snap.FontColor = Convert.ToInt32(cur.Font.Color);
                    snap.InteriorPattern = Convert.ToInt32(cur.Interior.Pattern);
                    try { snap.InteriorColor = Convert.ToInt32(cur.Interior.Color); } catch { }
                }
                snapshots.Add(snap);

                dynamic style = GetOrAddStyle(wb, spec.Name);
                style.IncludeNumber = false;
                style.IncludeAlignment = false;
                style.IncludeProtection = false;
                style.IncludeFont = true;
                style.IncludePatterns = true;
                if (!string.IsNullOrEmpty(spec.FontName)) style.Font.Name = spec.FontName;
                if (spec.FontSize.HasValue) style.Font.Size = spec.FontSize.Value;
                if (spec.Bold.HasValue) style.Font.Bold = spec.Bold.Value;
                if (spec.Italic.HasValue) style.Font.Italic = spec.Italic.Value;
                if (!string.IsNullOrEmpty(spec.FontColorHex) && ColorPalette.TryParseHex(spec.FontColorHex, out Color fc))
                {
                    style.Font.Color = ColorPalette.ToOleColor(fc);
                }
                if (!string.IsNullOrEmpty(spec.FillColorHex) && ColorPalette.TryParseHex(spec.FillColorHex, out Color fill))
                {
                    style.Interior.Pattern = 1;
                    style.Interior.Color = ColorPalette.ToOleColor(fill);
                }
            }
            _profileQuickStyleBackups[wbKey] = snapshots;
        }

        private void ApplyAppearancePreset(bool useFreshExcelDefault)
        {
            if (!_ctrl.TryGetSelectedRange(out dynamic rng))
            {
                UiPrompts.ShowWarning("Okely Office - Appearance", "Select a cell range first.");
                return;
            }

            dynamic wb = rng.Worksheet.Parent;
            if (!useFreshExcelDefault)
            {
                if (WorkbookHasStyle(wb, "Normal"))
                {
                    dynamic normal = wb.Styles["Normal"];
                    bool origNum = Convert.ToBoolean(normal.IncludeNumber);
                    bool origAlign = Convert.ToBoolean(normal.IncludeAlignment);
                    bool origProt = Convert.ToBoolean(normal.IncludeProtection);
                    try
                    {
                        // Temporarily apply appearance-only from workbook Normal via a reusable appearance style
                        dynamic local = GetOrAddStyle(wb, "Okely Workbook Normal");
                        CopyAppearanceOnly(normal, local);
                        AssignStyleIncludingHiddenRows(rng, local.Name);
                    }
                    finally
                    {
                        try
                        {
                            normal.IncludeNumber = origNum;
                            normal.IncludeAlignment = origAlign;
                            normal.IncludeProtection = origProt;
                        }
                        catch { }
                    }
                }
                return;
            }

            // Fresh Excel default: open a temporary single-sheet workbook, copy its clean Normal style
            // into local "Okely Excel Default" (appearance only), apply it, and close temp workbook without saving.
            dynamic tempWb = null;
            bool prevAlerts = true;
            bool prevUpdating = true;
            try
            {
                prevAlerts = Convert.ToBoolean(_ctrl.App.DisplayAlerts);
                prevUpdating = Convert.ToBoolean(_ctrl.App.ScreenUpdating);
                _ctrl.App.DisplayAlerts = false;
                _ctrl.App.ScreenUpdating = false;

                tempWb = _ctrl.App.Workbooks.Add(-4167); // xlWBATWorksheet
                dynamic freshNormal = tempWb.Styles["Normal"];
                wb.Activate();
                dynamic localDefault = GetOrAddStyle(wb, "Okely Excel Default");
                CopyAppearanceOnly(freshNormal, localDefault);
                AssignStyleIncludingHiddenRows(rng, localDefault.Name);
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("Okely Office - Excel Default Appearance",
                    "Could not restore fresh Excel default appearance: " + ex.Message);
            }
            finally
            {
                if (tempWb != null)
                {
                    try { tempWb.Close(false); } catch { }
                    OkelyOffice.ComInterop.ComHelper.SafeRelease(tempWb);
                }
                try { wb.Activate(); } catch { }
                try { _ctrl.App.DisplayAlerts = prevAlerts; } catch { }
                try { _ctrl.App.ScreenUpdating = prevUpdating; } catch { }
            }
        }

        private static void CopyAppearanceOnly(dynamic sourceStyle, dynamic destStyle)
        {
            destStyle.IncludeNumber = false;
            destStyle.IncludeAlignment = false;
            destStyle.IncludeProtection = false;
            destStyle.IncludeFont = true;
            destStyle.IncludePatterns = true;
            destStyle.IncludeBorder = true;

            destStyle.Font.Name = Convert.ToString(sourceStyle.Font.Name);
            destStyle.Font.Size = Convert.ToDouble(sourceStyle.Font.Size);
            destStyle.Font.Bold = Convert.ToBoolean(sourceStyle.Font.Bold);
            destStyle.Font.Italic = Convert.ToBoolean(sourceStyle.Font.Italic);
            destStyle.Font.Color = Convert.ToInt32(sourceStyle.Font.Color);
            destStyle.Font.Underline = Convert.ToInt32(sourceStyle.Font.Underline);
            destStyle.Font.Strikethrough = false;
            destStyle.Font.Subscript = false;
            destStyle.Font.Superscript = false;
            try { destStyle.Font.TintAndShade = 0; } catch { }
            destStyle.Interior.Pattern = -4142; // xlPatternNone
            destStyle.Borders.LineStyle = -4142; // xlLineStyleNone
        }

        private static void AssignStyleIncludingHiddenRows(dynamic targetRange, string styleName)
        {
            // Bulk assign first, then patch contiguous hidden row runs (AutoFilter skips hidden rows on bulk assign)
            targetRange.Style = styleName;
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
                            ws.Range[area.Cells[runStart, 1], area.Cells[r - 1, colCount]].Style = styleName;
                            runStart = 0;
                        }
                    }
                    if (runStart > 0)
                    {
                        ws.Range[area.Cells[runStart, 1], area.Cells[rowCount, colCount]].Style = styleName;
                    }
                }
                catch { }
            }
        }

        private static void SaveWorkbookPrefixProperty(dynamic wb, string prefix)
        {
            try
            {
                try { wb.CustomDocumentProperties["OkelyModelStylePrefix"].Delete(); } catch { }
                wb.CustomDocumentProperties.Add("OkelyModelStylePrefix", false, 4, prefix); // msoPropertyTypeString = 4
            }
            catch { }
        }

        private bool ResolveWorkbookUsesUnprefixed(dynamic wb)
        {
            try
            {
                string prop = Convert.ToString(wb.CustomDocumentProperties["OkelyModelStylePrefix"].Value);
                if (prop != null)
                {
                    return !string.Equals(prop, "A_", StringComparison.OrdinalIgnoreCase);
                }
            }
            catch { }
            string wbKey = GetActiveWorkbookKey();
            return _workbookUsesUnprefixed.TryGetValue(wbKey, out bool u) && u;
        }

        private static void ApplyStyleBorders(dynamic style, ModelStyleDefinition def)
        {
            const int xlEdgeTop = 8;
            const int xlEdgeBottom = 9;
            const int xlEdgeLeft = 7;
            const int xlEdgeRight = 10;
            const int xlLineStyleNone = -4142;

            style.Borders[xlEdgeLeft].LineStyle = xlLineStyleNone;
            style.Borders[xlEdgeRight].LineStyle = xlLineStyleNone;

            int borderColor = ColorPalette.TryParseHex(def.BorderColorHex, out Color bc)
                ? ColorPalette.ToOleColor(bc)
                : ColorPalette.ToOleColor(Color.FromArgb(30, 58, 95));

            ApplySingleBorderEdge(style.Borders[xlEdgeTop], def.TopBorder, borderColor);
            ApplySingleBorderEdge(style.Borders[xlEdgeBottom], def.BottomBorder, borderColor);
        }

        private static void ApplySingleBorderEdge(dynamic edge, BorderEdgeStyle kind, int oleColor)
        {
            const int xlLineStyleNone = -4142;
            const int xlContinuous = 1;
            const int xlDouble = -4119;
            const int xlThin = 2;
            const int xlMedium = -4138;
            const int xlThick = 4;

            switch (kind)
            {
                case BorderEdgeStyle.None:
                    edge.LineStyle = xlLineStyleNone;
                    break;
                case BorderEdgeStyle.Thin:
                    edge.LineStyle = xlContinuous;
                    edge.Weight = xlThin;
                    edge.Color = oleColor;
                    break;
                case BorderEdgeStyle.Medium:
                    edge.LineStyle = xlContinuous;
                    edge.Weight = xlMedium;
                    edge.Color = oleColor;
                    break;
                case BorderEdgeStyle.Double:
                    edge.LineStyle = xlDouble;
                    edge.Weight = xlThick;
                    edge.Color = oleColor;
                    break;
            }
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

        private string GetActiveWorkbookKey()
        {
            try { return Convert.ToString(_ctrl.App.ActiveWorkbook.FullName); } catch { return string.Empty; }
        }

        private static HashSet<string> GetWorkbookStyleNames(dynamic wb)
        {
            var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (dynamic s in wb.Styles)
            {
                try { set.Add(Convert.ToString(s.Name)); } catch { }
            }
            return set;
        }

        private static bool WorkbookHasStyle(dynamic wb, string name)
        {
            try
            {
                dynamic _ = wb.Styles[name];
                return true;
            }
            catch
            {
                return false;
            }
        }

        private static dynamic GetOrAddStyle(dynamic wb, string name)
        {
            if (WorkbookHasStyle(wb, name))
            {
                return wb.Styles[name];
            }
            return wb.Styles.Add(name);
        }
    }
}
