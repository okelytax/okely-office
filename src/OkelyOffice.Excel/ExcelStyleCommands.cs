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
            string wbKey = GetActiveWorkbookKey();
            bool useUnprefixed = _workbookUsesUnprefixed.TryGetValue(wbKey, out bool u) && u;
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

            // Applying the style preserves values, formulas, number formats, alignment, wrapping, and protection
            // because IncludeNumber=false, IncludeAlignment=false, IncludeProtection=false!
            foreach (dynamic area in rng.Areas)
            {
                area.Style = targetName;
            }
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
            string fontName = "Calibri";
            double fontSize = 11.0;
            bool bold = false;
            bool italic = false;
            int fontColor = ColorPalette.ToOleColor(Color.Black);

            if (!useFreshExcelDefault && WorkbookHasStyle(wb, "Normal"))
            {
                dynamic normal = wb.Styles["Normal"];
                fontName = Convert.ToString(normal.Font.Name);
                fontSize = Convert.ToDouble(normal.Font.Size);
                bold = Convert.ToBoolean(normal.Font.Bold);
                italic = Convert.ToBoolean(normal.Font.Italic);
                fontColor = Convert.ToInt32(normal.Font.Color);
            }

            // Apply ONLY appearance properties (font, fill, borders), strictly preserving number format, alignment, wrapping, protection, values, and formulas!
            foreach (dynamic area in rng.Areas)
            {
                area.Font.Name = fontName;
                area.Font.Size = fontSize;
                area.Font.Bold = bold;
                area.Font.Italic = italic;
                area.Font.Underline = -4142; // xlUnderlineStyleNone
                area.Font.Strikethrough = false;
                area.Font.Color = fontColor;
                area.Interior.Pattern = -4142; // xlPatternNone
                area.Borders.LineStyle = -4142; // xlLineStyleNone
            }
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
