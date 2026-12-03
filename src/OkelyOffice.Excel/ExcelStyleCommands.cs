using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Xml;
using OkelyOffice.ComInterop;
using OkelyOffice.ComInterop.Dialogs;
using OkelyOffice.Core;
using OkelyOffice.Core.Excel;

namespace OkelyOffice.Excel
{
    /// <summary>
    /// Implements Load Model Styles (25 A_ styles driven by workbook Normal font/size + profile colour roles),
    /// Load Finance Styles (26 Z_ number-only styles), arbitrary OkelyModelStylePrefix resolution,
    /// Profile Quick Styles (19 built-in Quick Styles backed up &amp; signed in workbook Custom XML),
    /// Normal/Excel Default appearance, and all 25 Headings / Model role shortcut buttons.
    /// </summary>
    internal sealed class ExcelStyleCommands
    {
        private const string QuickStyleBackupXmlNamespace = "urn:okely-office:excel:profile-quick-styles:v1";

        private readonly ExcelController _ctrl;
        private readonly Dictionary<string, string> _workbookPrefixCache = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        public ExcelStyleCommands(ExcelController ctrl)
        {
            _ctrl = ctrl;
        }

        public bool IsProfileQuickStylesActive()
        {
            try
            {
                dynamic wb = _ctrl.App.ActiveWorkbook;
                if (wb == null) return false;
                return FindQuickStyleBackupXmlPart(wb, _ctrl.Profile.ModelBackupMarker) != null;
            }
            catch
            {
                return false;
            }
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

            ReadWorkbookNormalFont(wb, out string baseFontName, out double baseFontSize);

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

                style.Font.Name = baseFontName;
                style.Font.Size = Math.Max(6.0, baseFontSize + def.SizeOffsetPt);
                style.Font.Bold = def.Bold;
                style.Font.Italic = def.Italic;
                style.Font.Color = ColorPalette.ToOleColor(def.ResolveFontColor(_ctrl.Profile));

                Color? fill = def.ResolveFillColor(_ctrl.Profile);
                if (fill.HasValue)
                {
                    style.Interior.Pattern = 1; // xlPatternSolid
                    style.Interior.Color = ColorPalette.ToOleColor(fill.Value);
                }
                else
                {
                    style.Interior.Pattern = -4142; // xlPatternNone
                }

                ApplyFourBorders(style, def.LeftBorder, def.TopBorder, def.BottomBorder, def.RightBorder, ColorPalette.ToOleColor(def.ResolveBorderColor(_ctrl.Profile)));
            }

            string prefix = useUnprefixed ? string.Empty : "A_";
            _workbookPrefixCache[GetActiveWorkbookKey()] = prefix;
            SaveWorkbookPrefixProperty(wb, prefix);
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
            string prefix = ResolveWorkbookPrefix(wb);
            string targetName = ModelStyleCatalog.GetStyleNameForPrefix(def, prefix);

            if (!WorkbookHasStyle(wb, targetName))
            {
                if (UiPrompts.ShowConfirm("Okely Office - Model Style Not Loaded",
                    $"Style '{targetName}' is not loaded in this workbook yet. Load the Okely Model Styles now?", isWarning: false))
                {
                    bool loadUnprefixed = string.IsNullOrEmpty(prefix);
                    LoadModelStyles(loadUnprefixed);
                    prefix = ResolveWorkbookPrefix(wb);
                    targetName = ModelStyleCatalog.GetStyleNameForPrefix(def, prefix);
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

            dynamic styleObj = wb.Styles[targetName];
            styleObj.IncludeNumber = false;
            styleObj.IncludeAlignment = false;
            styleObj.IncludeProtection = false;
            styleObj.IncludeFont = true;
            styleObj.IncludePatterns = true;
            styleObj.IncludeBorder = true;

            AssignStyleIncludingHiddenRows(rng, targetName);
        }

        /// <summary>
        /// Profile Quick Styles (19 built-in Excel Quick Styles):
        /// - ON: Updates existing matching Quick Styles using workbook Normal font/base size + profile colours,
        ///   persisting backup metadata and a SHA-256 property signature in workbook Custom XML (ModelBackupMarker).
        /// - OFF: Checks the stored signature against current styles (prompting if later manual changes were made),
        ///   installs fresh Excel default definitions for the 19 Quick Styles, and removes the Custom XML backup.
        /// </summary>
        public void ToggleProfileQuickStyles(bool enable)
        {
            dynamic wb = GetActiveWorkbookOrWarn();
            if (wb == null) return;

            string marker = string.IsNullOrWhiteSpace(_ctrl.Profile.ModelBackupMarker)
                ? ProfileConfig.DefaultModelBackupMarker
                : _ctrl.Profile.ModelBackupMarker;

            if (!enable)
            {
                dynamic existingPart = FindQuickStyleBackupXmlPart(wb, marker);
                if (existingPart != null)
                {
                    string storedSignature = ExtractXmlAttribute(Convert.ToString(existingPart.XML), "signature");
                    string currentSignature = ComputeQuickStylesSignature(wb);
                    if (!string.IsNullOrEmpty(storedSignature) &&
                        !string.Equals(storedSignature, currentSignature, StringComparison.OrdinalIgnoreCase))
                    {
                        if (!UiPrompts.ShowConfirm("Okely Office - Reset Profile Quick Styles",
                            "One or more Quick Styles appear to have been modified since the profile was applied.\n\n" +
                            "Resetting Profile Quick Styles will replace the 19 built-in Quick Styles with fresh Excel defaults, which may overwrite later edits. Continue?"))
                        {
                            return;
                        }
                    }
                }

                ResetBuiltInQuickStylesToFreshExcelDefaults(wb);
                DeleteQuickStyleBackupXmlParts(wb, marker);
                return;
            }

            if (!_ctrl.Profile.HasBrandProfile)
            {
                UiPrompts.ShowInfo("Okely Office - Profile Quick Styles", "No valid external profile is loaded.");
                return;
            }

            if (!UiPrompts.ShowConfirm("Okely Office - Profile Quick Styles",
                $"Apply profile colours from '{_ctrl.Profile.Label}' to the 19 built-in Excel Quick Styles using the workbook's Normal font and base size?"))
            {
                return;
            }

            // Capture backup metadata BEFORE modifying styles
            string preBackupStylesXml = CaptureBuiltInQuickStylesBackupXml(wb);

            ReadWorkbookNormalFont(wb, out string baseFontName, out double baseFontSize);

            foreach (BuiltInQuickStyleSpec spec in ModelStyleCatalog.BuiltInQuickStyles)
            {
                if (!WorkbookHasStyle(wb, spec.Name)) continue; // Missing styles are skipped

                dynamic style = wb.Styles[spec.Name];
                try
                {
                    style.Font.Name = baseFontName;
                    style.Font.Size = Math.Max(6.0, baseFontSize + spec.SizeOffsetPt);
                    style.Font.Bold = spec.Bold;
                    style.Font.Italic = spec.Italic;
                    style.Font.Underline = spec.Underline ? 2 : -4142; // xlUnderlineStyleSingle=2, xlUnderlineStyleNone=-4142

                    Color? fill = ModelStyleCatalog.ResolveRoleColor(_ctrl.Profile, spec.FillColorRole);
                    Color fontColor;
                    if (spec.FillColorRole == ModelColorRole.Primary && fill.HasValue)
                    {
                        fontColor = _ctrl.Profile.Palette.ChooseContrastingTextColor(fill.Value);
                    }
                    else
                    {
                        fontColor = ModelStyleCatalog.ResolveRoleColor(_ctrl.Profile, spec.FontColorRole) ?? Color.Black;
                    }
                    style.Font.Color = ColorPalette.ToOleColor(fontColor);

                    if (fill.HasValue)
                    {
                        style.Interior.Pattern = 1;
                        style.Interior.Color = ColorPalette.ToOleColor(fill.Value);
                    }
                    else
                    {
                        style.Interior.Pattern = -4142;
                    }

                    Color borderColor = ModelStyleCatalog.ResolveRoleColor(_ctrl.Profile, spec.BorderColorRole) ?? _ctrl.Profile.Palette.GetColor(SwatchKind.Primary);
                    ApplyFourBorders(style, spec.LeftBorder, spec.TopBorder, spec.BottomBorder, spec.RightBorder, ColorPalette.ToOleColor(borderColor));
                }
                catch { }
            }

            // Hash the profiled font, fill, and border properties and persist backup XML in workbook CustomXMLParts
            string signature = ComputeQuickStylesSignature(wb);
            string fullXml =
                $"<OkelyProfileQuickStyles xmlns=\"{QuickStyleBackupXmlNamespace}\" marker=\"{SecurityEscape(marker)}\" " +
                $"profile=\"{SecurityEscape(_ctrl.Profile.Label)}\" signature=\"{signature}\">" +
                preBackupStylesXml +
                "</OkelyProfileQuickStyles>";

            DeleteQuickStyleBackupXmlParts(wb, marker);
            try
            {
                wb.CustomXMLParts.Add(fullXml);
            }
            catch { }
        }

        private void ResetBuiltInQuickStylesToFreshExcelDefaults(dynamic wb)
        {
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
                wb.Activate();

                foreach (BuiltInQuickStyleSpec spec in ModelStyleCatalog.BuiltInQuickStyles)
                {
                    if (!WorkbookHasStyle(wb, spec.Name) || !WorkbookHasStyle(tempWb, spec.Name)) continue;
                    try
                    {
                        CopyCompleteStyleAppearance(tempWb.Styles[spec.Name], wb.Styles[spec.Name]);
                    }
                    catch { }
                }
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("Okely Office - Reset Profile Quick Styles",
                    "Could not reset built-in Quick Styles to fresh Excel defaults: " + ex.Message);
            }
            finally
            {
                if (tempWb != null)
                {
                    try { tempWb.Close(false); } catch { }
                    ComHelper.SafeRelease(tempWb);
                }
                try { wb.Activate(); } catch { }
                try { _ctrl.App.DisplayAlerts = prevAlerts; } catch { }
                try { _ctrl.App.ScreenUpdating = prevUpdating; } catch { }
            }
        }

        private static void CopyCompleteStyleAppearance(dynamic sourceStyle, dynamic destStyle)
        {
            destStyle.Font.Name = Convert.ToString(sourceStyle.Font.Name);
            destStyle.Font.Size = Convert.ToDouble(sourceStyle.Font.Size);
            destStyle.Font.Bold = Convert.ToBoolean(sourceStyle.Font.Bold);
            destStyle.Font.Italic = Convert.ToBoolean(sourceStyle.Font.Italic);
            destStyle.Font.Underline = Convert.ToInt32(sourceStyle.Font.Underline);
            destStyle.Font.Color = Convert.ToInt32(sourceStyle.Font.Color);
            try { destStyle.Font.TintAndShade = Convert.ToDouble(sourceStyle.Font.TintAndShade); } catch { }

            int pat = Convert.ToInt32(sourceStyle.Interior.Pattern);
            destStyle.Interior.Pattern = pat;
            if (pat != -4142)
            {
                destStyle.Interior.Color = Convert.ToInt32(sourceStyle.Interior.Color);
                try { destStyle.Interior.TintAndShade = Convert.ToDouble(sourceStyle.Interior.TintAndShade); } catch { }
            }

            foreach (int edgeId in new[] { 7, 8, 9, 10 })
            {
                try
                {
                    int ls = Convert.ToInt32(sourceStyle.Borders[edgeId].LineStyle);
                    destStyle.Borders[edgeId].LineStyle = ls;
                    if (ls != -4142)
                    {
                        destStyle.Borders[edgeId].Weight = Convert.ToInt32(sourceStyle.Borders[edgeId].Weight);
                        destStyle.Borders[edgeId].Color = Convert.ToInt32(sourceStyle.Borders[edgeId].Color);
                    }
                }
                catch { }
            }
        }

        private static string CaptureBuiltInQuickStylesBackupXml(dynamic wb)
        {
            var sb = new StringBuilder();
            sb.Append("<Styles>");
            foreach (BuiltInQuickStyleSpec spec in ModelStyleCatalog.BuiltInQuickStyles)
            {
                if (!WorkbookHasStyle(wb, spec.Name)) continue;
                try
                {
                    dynamic s = wb.Styles[spec.Name];
                    sb.Append("<Style name=\"").Append(SecurityEscape(spec.Name)).Append("\"");
                    sb.Append(" includeNumber=\"").Append(Convert.ToBoolean(s.IncludeNumber)).Append("\"");
                    sb.Append(" includeFont=\"").Append(Convert.ToBoolean(s.IncludeFont)).Append("\"");
                    sb.Append(" includeAlignment=\"").Append(Convert.ToBoolean(s.IncludeAlignment)).Append("\"");
                    sb.Append(" includeBorder=\"").Append(Convert.ToBoolean(s.IncludeBorder)).Append("\"");
                    sb.Append(" includePatterns=\"").Append(Convert.ToBoolean(s.IncludePatterns)).Append("\"");
                    sb.Append(" includeProtection=\"").Append(Convert.ToBoolean(s.IncludeProtection)).Append("\"");
                    sb.Append(" numberFormat=\"").Append(SecurityEscape(Convert.ToString(s.NumberFormat) ?? "General")).Append("\"");
                    sb.Append(" fontName=\"").Append(SecurityEscape(Convert.ToString(s.Font.Name) ?? string.Empty)).Append("\"");
                    sb.Append(" fontSize=\"").Append(Convert.ToDouble(s.Font.Size).ToString(CultureInfo.InvariantCulture)).Append("\"");
                    sb.Append(" bold=\"").Append(Convert.ToBoolean(s.Font.Bold)).Append("\"");
                    sb.Append(" italic=\"").Append(Convert.ToBoolean(s.Font.Italic)).Append("\"");
                    sb.Append(" fontColor=\"").Append(Convert.ToInt32(s.Font.Color)).Append("\"");
                    int pat = Convert.ToInt32(s.Interior.Pattern);
                    sb.Append(" fillPattern=\"").Append(pat).Append("\"");
                    if (pat != -4142)
                    {
                        sb.Append(" fillColor=\"").Append(Convert.ToInt32(s.Interior.Color)).Append("\"");
                    }
                    sb.Append(" borders=\"").Append(SecurityEscape(DescribeFourBorders(s))).Append("\"");
                    sb.Append(" />");
                }
                catch { }
            }
            sb.Append("</Styles>");
            return sb.ToString();
        }

        private static string ComputeQuickStylesSignature(dynamic wb)
        {
            var sb = new StringBuilder();
            foreach (BuiltInQuickStyleSpec spec in ModelStyleCatalog.BuiltInQuickStyles)
            {
                if (!WorkbookHasStyle(wb, spec.Name)) continue;
                try
                {
                    dynamic s = wb.Styles[spec.Name];
                    int pat = Convert.ToInt32(s.Interior.Pattern);
                    int fillCol = pat != -4142 ? Convert.ToInt32(s.Interior.Color) : -1;
                    sb.Append(spec.Name).Append('|')
                      .Append(Convert.ToString(s.Font.Name)).Append('|')
                      .Append(Convert.ToDouble(s.Font.Size).ToString("F2", CultureInfo.InvariantCulture)).Append('|')
                      .Append(Convert.ToBoolean(s.Font.Bold)).Append('|')
                      .Append(Convert.ToBoolean(s.Font.Italic)).Append('|')
                      .Append(Convert.ToInt32(s.Font.Color)).Append('|')
                      .Append(pat).Append('|').Append(fillCol).Append('|')
                      .Append(DescribeFourBorders(s)).Append('\n');
                }
                catch { }
            }
            using (var sha = SHA256.Create())
            {
                byte[] hash = sha.ComputeHash(Encoding.UTF8.GetBytes(sb.ToString()));
                return BitConverter.ToString(hash).Replace("-", string.Empty).ToLowerInvariant();
            }
        }

        private static string DescribeFourBorders(dynamic style)
        {
            var parts = new List<string>(4);
            foreach (int edgeId in new[] { 7, 8, 9, 10 })
            {
                try
                {
                    int ls = Convert.ToInt32(style.Borders[edgeId].LineStyle);
                    if (ls == -4142)
                    {
                        parts.Add($"{edgeId}:none");
                    }
                    else
                    {
                        int wt = Convert.ToInt32(style.Borders[edgeId].Weight);
                        int col = Convert.ToInt32(style.Borders[edgeId].Color);
                        parts.Add($"{edgeId}:{ls}:{wt}:{col}");
                    }
                }
                catch { parts.Add($"{edgeId}:err"); }
            }
            return string.Join(",", parts);
        }

        private static dynamic FindQuickStyleBackupXmlPart(dynamic wb, string marker)
        {
            try
            {
                int count = Convert.ToInt32(wb.CustomXMLParts.Count);
                for (int i = 1; i <= count; i++)
                {
                    dynamic part = wb.CustomXMLParts[i];
                    string ns = string.Empty;
                    try { ns = Convert.ToString(part.NamespaceURI) ?? string.Empty; } catch { }
                    string xml = string.Empty;
                    try { xml = Convert.ToString(part.XML) ?? string.Empty; } catch { }
                    if (string.Equals(ns, QuickStyleBackupXmlNamespace, StringComparison.OrdinalIgnoreCase) ||
                        (!string.IsNullOrEmpty(marker) && xml.IndexOf($"marker=\"{marker}\"", StringComparison.OrdinalIgnoreCase) >= 0))
                    {
                        return part;
                    }
                }
            }
            catch { }
            return null;
        }

        private static void DeleteQuickStyleBackupXmlParts(dynamic wb, string marker)
        {
            try
            {
                int count = Convert.ToInt32(wb.CustomXMLParts.Count);
                for (int i = count; i >= 1; i--)
                {
                    dynamic part = wb.CustomXMLParts[i];
                    string ns = string.Empty;
                    try { ns = Convert.ToString(part.NamespaceURI) ?? string.Empty; } catch { }
                    string xml = string.Empty;
                    try { xml = Convert.ToString(part.XML) ?? string.Empty; } catch { }
                    if (string.Equals(ns, QuickStyleBackupXmlNamespace, StringComparison.OrdinalIgnoreCase) ||
                        (!string.IsNullOrEmpty(marker) && xml.IndexOf($"marker=\"{marker}\"", StringComparison.OrdinalIgnoreCase) >= 0))
                    {
                        try { part.Delete(); } catch { }
                    }
                }
            }
            catch { }
        }

        private static string ExtractXmlAttribute(string xml, string attrName)
        {
            if (string.IsNullOrWhiteSpace(xml)) return null;
            try
            {
                var doc = new XmlDocument();
                doc.LoadXml(xml);
                return doc.DocumentElement?.GetAttribute(attrName);
            }
            catch
            {
                return null;
            }
        }

        private static string SecurityEscape(string value)
        {
            if (string.IsNullOrEmpty(value)) return string.Empty;
            return value.Replace("&", "&amp;").Replace("\"", "&quot;").Replace("<", "&lt;").Replace(">", "&gt;");
        }

        private static void ReadWorkbookNormalFont(dynamic wb, out string fontName, out double fontSize)
        {
            fontName = "Calibri";
            fontSize = 11.0;
            try
            {
                if (WorkbookHasStyle(wb, "Normal"))
                {
                    dynamic normal = wb.Styles["Normal"];
                    string nm = Convert.ToString(normal.Font.Name);
                    double sz = Convert.ToDouble(normal.Font.Size);
                    if (!string.IsNullOrWhiteSpace(nm)) fontName = nm;
                    if (sz >= 6.0 && sz <= 72.0) fontSize = sz;
                }
            }
            catch { }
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
                    ComHelper.SafeRelease(tempWb);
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

        private string ResolveWorkbookPrefix(dynamic wb)
        {
            try
            {
                object val = wb.CustomDocumentProperties["OkelyModelStylePrefix"].Value;
                if (val != null)
                {
                    return Convert.ToString(val) ?? string.Empty;
                }
            }
            catch { }

            string wbKey = GetActiveWorkbookKey();
            if (_workbookPrefixCache.TryGetValue(wbKey, out string cached))
            {
                return cached;
            }
            return "A_";
        }

        private static void ApplyFourBorders(
            dynamic style,
            BorderEdgeStyle left,
            BorderEdgeStyle top,
            BorderEdgeStyle bottom,
            BorderEdgeStyle right,
            int borderColor)
        {
            const int xlEdgeLeft = 7;
            const int xlEdgeTop = 8;
            const int xlEdgeBottom = 9;
            const int xlEdgeRight = 10;

            ApplySingleBorderEdge(style.Borders[xlEdgeLeft], left, borderColor);
            ApplySingleBorderEdge(style.Borders[xlEdgeTop], top, borderColor);
            ApplySingleBorderEdge(style.Borders[xlEdgeBottom], bottom, borderColor);
            ApplySingleBorderEdge(style.Borders[xlEdgeRight], right, borderColor);
        }

        private static void ApplySingleBorderEdge(dynamic edge, BorderEdgeStyle kind, int oleColor)
        {
            const int xlLineStyleNone = -4142;
            const int xlContinuous = 1;
            const int xlDash = -4115;
            const int xlDot = -4118;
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
                case BorderEdgeStyle.DottedThin:
                    edge.LineStyle = xlDot;
                    edge.Weight = xlThin;
                    edge.Color = oleColor;
                    break;
                case BorderEdgeStyle.DashedThin:
                    edge.LineStyle = xlDash;
                    edge.Weight = xlThin;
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
