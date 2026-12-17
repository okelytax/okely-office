using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Xml.Linq;

namespace OKO.Core
{
    public sealed class SniffedXmlCellColors
    {
        public bool Found { get; set; }
        public string FillHex { get; set; } = string.Empty;
        public bool HasExplicitNoFill { get; set; }
        public string TextColorHex { get; set; } = string.Empty;
    }

    /// <summary>
    /// Pure WordprocessingML / Flat OPC table sniffer (zero Office COM dependency).
    /// Parses <c>Table.Range.WordOpenXML</c>, resolves document theme colours (including tint/shade),
    /// inherits table style definitions and conditional regions (<c>firstRow</c>, <c>lastRow</c>,
    /// <c>band1Horz</c>, <c>band2Horz</c>, <c>firstCol</c>) in <see cref="TableCaptureMode.EffectiveApplied"/> mode,
    /// layers explicit table and cell overrides, and delegates to <see cref="TableZoneAnalyzer"/>.
    /// </summary>
    public static class WordOpenXmlTableSniffer
    {
        private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";

        private sealed class StyleLayer
        {
            public TableBordersSpec TableBorders;
            public TablePaddingSpec TablePadding;
            public string FillHex;
            public bool HasExplicitNoFill;
            public string TextColorHex;
            public string FontName;
            public float? FontSizePt;
            public bool? Bold;
            public bool? Italic;
            public HorizontalAlign? HorizontalAlign;
            public VerticalAlign? VerticalAlign;
            public float? SpaceBeforePt;
            public float? SpaceAfterPt;
            public BorderRuleSpec TopBorder;
            public BorderRuleSpec BottomBorder;
            public BorderRuleSpec LeftBorder;
            public BorderRuleSpec RightBorder;
        }

        private sealed class ParsedTableStyle
        {
            public string StyleId;
            public string BasedOn;
            public StyleLayer WholeTable = new StyleLayer();
            public Dictionary<string, StyleLayer> Conditionals = new Dictionary<string, StyleLayer>(StringComparer.OrdinalIgnoreCase);
        }

        public static TableFormatPreset SniffFromWordOpenXml(
            string wordOpenXml,
            TableHostKind sourceHost = TableHostKind.Word,
            TableCaptureMode captureMode = TableCaptureMode.EffectiveApplied,
            string presetName = null,
            bool? liveAllowAutoFit = null,
            TablePaddingSpec livePaddingFallback = null,
            bool? liveRepeatHeaderFallback = null)
        {
            if (string.IsNullOrWhiteSpace(wordOpenXml))
            {
                throw new ArgumentException("WordOpenXML is empty.", nameof(wordOpenXml));
            }

            XDocument doc;
            using (var sr = new System.IO.StringReader(wordOpenXml))
            using (var xr = System.Xml.XmlReader.Create(sr, new System.Xml.XmlReaderSettings
            {
                DtdProcessing = System.Xml.DtdProcessing.Prohibit,
                XmlResolver = null,
                MaxCharactersInDocument = 16 * 1024 * 1024
            }))
            {
                doc = XDocument.Load(xr);
            }
            var themeColors = ParseThemeColors(doc);
            var docDefaults = ParseDocDefaultsAndNormal(doc, themeColors);
            var tableStyles = ParseTableStyles(doc, themeColors);

            XElement tbl = doc.Descendants(W + "tbl").FirstOrDefault();
            if (tbl == null)
            {
                throw new InvalidOperationException("No Word table element was found in the selected range.");
            }

            XElement tblPr = tbl.Element(W + "tblPr");
            string tblStyleId = (string)tblPr?.Element(W + "tblStyle")?.Attribute(W + "val");
            ParsedTableStyle resolvedStyle = captureMode == TableCaptureMode.EffectiveApplied && !string.IsNullOrWhiteSpace(tblStyleId)
                ? ResolveTableStyleChain(tableStyles, tblStyleId)
                : null;

            // Parse tblLook flags (supports both OOXML attributes and legacy hex bitmask)
            bool lookFirstRow = true, lookLastRow = false, lookFirstCol = false, lookHBand = true;
            XElement tblLook = tblPr?.Element(W + "tblLook");
            if (tblLook != null)
            {
                int mask = ParseHexInt((string)tblLook.Attribute(W + "val"), 0);
                lookFirstRow = ParseLookFlag(tblLook, "firstRow", (mask & 0x0020) != 0);
                lookLastRow = ParseLookFlag(tblLook, "lastRow", (mask & 0x0040) != 0);
                lookFirstCol = ParseLookFlag(tblLook, "firstColumn", (mask & 0x0080) != 0);
                bool noHBand = ParseLookFlag(tblLook, "noHBand", (mask & 0x0200) != 0);
                lookHBand = !noHBand;
            }

            // Table borders: start from resolved style wholeTable borders, overlay direct tblPr/tblBorders
            TableBordersSpec effectiveBorders = resolvedStyle?.WholeTable?.TableBorders?.Clone() ?? new TableBordersSpec();
            XElement directTblBorders = tblPr?.Element(W + "tblBorders");
            if (directTblBorders != null)
            {
                OverlayTableBorders(effectiveBorders, ParseTableBorders(directTblBorders, themeColors));
            }

            // Table cell padding: style -> direct tblPr/tblCellMar -> live COM fallback
            TablePaddingSpec padding = resolvedStyle?.WholeTable?.TablePadding?.Clone();
            TablePaddingSpec directPad = ParseCellMargins(tblPr?.Element(W + "tblCellMar"));
            if (directPad != null) padding = directPad;
            if (padding == null && livePaddingFallback != null) padding = livePaddingFallback.Clone();

            // AllowAutoFit from tblLayout
            bool? allowAutoFit = liveAllowAutoFit;
            string layoutType = (string)tblPr?.Element(W + "tblLayout")?.Attribute(W + "type");
            if (string.Equals(layoutType, "fixed", StringComparison.OrdinalIgnoreCase)) allowAutoFit = false;
            else if (string.Equals(layoutType, "autofit", StringComparison.OrdinalIgnoreCase)) allowAutoFit = true;

            var rows = tbl.Elements(W + "tr").ToList();
            int rowCount = rows.Count;
            int maxCols = 0;

            bool? repeatHeader = liveRepeatHeaderFallback;
            if (rowCount > 0 && rows[0].Element(W + "trPr")?.Element(W + "tblHeader") != null)
            {
                repeatHeader = true;
            }

            var sampledCells = new List<SampledCellStyle>();
            for (int rIdx = 0; rIdx < rowCount; rIdx++)
            {
                int rowNum = rIdx + 1;
                var tcs = rows[rIdx].Elements(W + "tc").ToList();
                if (tcs.Count > maxCols) maxCols = tcs.Count;

                bool isFirstRow = rowNum == 1;
                bool isLastRow = rowCount >= 3 && rowNum == rowCount;

                for (int cIdx = 0; cIdx < tcs.Count; cIdx++)
                {
                    int colNum = cIdx + 1;
                    bool isFirstCol = colNum == 1;
                    XElement tc = tcs[cIdx];

                    // Build layered cell properties: style wholeTable -> conditional regions -> direct cell/p/r
                    var layered = new StyleLayer();
                    if (resolvedStyle != null)
                    {
                        MergeLayer(layered, resolvedStyle.WholeTable);

                        if (lookHBand && !isFirstRow && !isLastRow)
                        {
                            string bandKey = (rowNum % 2 == 0) ? "band1Horz" : "band2Horz";
                            if (resolvedStyle.Conditionals.TryGetValue(bandKey, out StyleLayer bandLayer))
                            {
                                MergeLayer(layered, bandLayer);
                            }
                        }
                        if (lookFirstCol && isFirstCol && !isFirstRow && resolvedStyle.Conditionals.TryGetValue("firstCol", out StyleLayer fcLayer))
                        {
                            MergeLayer(layered, fcLayer);
                        }
                        if (lookFirstRow && isFirstRow && resolvedStyle.Conditionals.TryGetValue("firstRow", out StyleLayer frLayer))
                        {
                            MergeLayer(layered, frLayer);
                        }
                        if (lookLastRow && isLastRow && resolvedStyle.Conditionals.TryGetValue("lastRow", out StyleLayer lrLayer))
                        {
                            MergeLayer(layered, lrLayer);
                        }
                    }

                    // Overlay direct <w:tcPr>
                    XElement tcPr = tc.Element(W + "tcPr");
                    if (tcPr != null)
                    {
                        MergeLayer(layered, ParseCellProperties(tcPr, themeColors));
                    }

                    // Overlay direct paragraph & run formatting from non-empty runs inside cell
                    MergeDirectParagraphAndRunFormatting(layered, tc, themeColors);

                    string cellText = string.Concat(tc.Descendants(W + "t").Select(t => t.Value));
                    sampledCells.Add(new SampledCellStyle
                    {
                        Row = rowNum,
                        Col = colNum,
                        Text = cellText,
                        FillHex = layered.FillHex ?? string.Empty,
                        HasExplicitNoFill = layered.HasExplicitNoFill,
                        TextColorHex = layered.TextColorHex ?? string.Empty,
                        FontName = layered.FontName ?? string.Empty,
                        FontSizePt = layered.FontSizePt,
                        Bold = layered.Bold,
                        Italic = layered.Italic,
                        HorizontalAlign = layered.HorizontalAlign,
                        VerticalAlign = layered.VerticalAlign,
                        SpaceBeforePt = layered.SpaceBeforePt,
                        SpaceAfterPt = layered.SpaceAfterPt,
                        TopBorder = layered.TopBorder?.Clone(),
                        BottomBorder = layered.BottomBorder?.Clone(),
                        LeftBorder = layered.LeftBorder?.Clone(),
                        RightBorder = layered.RightBorder?.Clone()
                    });
                }
            }

            var grid = new SampledTableGrid
            {
                RowCount = rowCount,
                ColCount = maxCols,
                SourceHost = sourceHost,
                CaptureMode = captureMode,
                TableBorders = effectiveBorders,
                Padding = padding,
                AllowAutoFit = allowAutoFit,
                RepeatHeaderRow = repeatHeader,
                StyleFlagLastRow = lookLastRow,
                StyleFlagFirstColumn = lookFirstCol,
                DefaultFontName = docDefaults.FontName ?? string.Empty,
                DefaultFontSizePt = docDefaults.FontSizePt,
                DefaultTextColorHex = string.IsNullOrWhiteSpace(docDefaults.TextColorHex) ? "#000000" : docDefaults.TextColorHex,
                Cells = sampledCells
            };

            return TableZoneAnalyzer.BuildPreset(grid, presetName);
        }

        /// <summary>
        /// Resolves the effective fill colour (or explicit No Fill) and text colour of a single
        /// 1-based (<paramref name="rowIndex"/>, <paramref name="colIndex"/>) cell inside a Word
        /// table's Flat OPC <c>WordOpenXML</c>, inheriting theme colours, table style chains,
        /// conditional regions (<c>firstRow</c>, <c>lastRow</c>, <c>firstCol</c>, <c>lastCol</c>,
        /// <c>band1Horz</c>/<c>band2Horz</c>, <c>band1Vert</c>/<c>band2Vert</c>, corners),
        /// direct cell shading, and direct paragraph/run text colours.
        /// </summary>
        public static SniffedXmlCellColors SniffSingleCellColors(string wordOpenXml, int rowIndex, int colIndex)
        {
            var notFound = new SniffedXmlCellColors { Found = false };
            if (string.IsNullOrWhiteSpace(wordOpenXml) || rowIndex < 1 || colIndex < 1)
            {
                return notFound;
            }

            XDocument doc;
            using (var sr = new System.IO.StringReader(wordOpenXml))
            using (var xr = System.Xml.XmlReader.Create(sr, new System.Xml.XmlReaderSettings
            {
                DtdProcessing = System.Xml.DtdProcessing.Prohibit,
                XmlResolver = null,
                MaxCharactersInDocument = 16 * 1024 * 1024
            }))
            {
                doc = XDocument.Load(xr);
            }

            XElement tbl = doc.Descendants(W + "tbl").FirstOrDefault();
            if (tbl == null) return notFound;

            var rows = tbl.Elements(W + "tr").ToList();
            if (rowIndex > rows.Count) return notFound;

            var themeColors = ParseThemeColors(doc);
            var docDefaults = ParseDocDefaultsAndNormal(doc, themeColors);
            var tableStyles = ParseTableStyles(doc, themeColors);

            XElement tblPr = tbl.Element(W + "tblPr");
            string tblStyleId = (string)tblPr?.Element(W + "tblStyle")?.Attribute(W + "val");
            ParsedTableStyle resolvedStyle = !string.IsNullOrWhiteSpace(tblStyleId)
                ? ResolveTableStyleChain(tableStyles, tblStyleId)
                : null;

            bool lookFirstRow = true, lookLastRow = false, lookFirstCol = false, lookLastCol = false;
            bool lookHBand = true, lookVBand = false;
            XElement tblLook = tblPr?.Element(W + "tblLook");
            if (tblLook != null)
            {
                int mask = ParseHexInt((string)tblLook.Attribute(W + "val"), 0);
                lookFirstRow = ParseLookFlag(tblLook, "firstRow", (mask & 0x0020) != 0);
                lookLastRow = ParseLookFlag(tblLook, "lastRow", (mask & 0x0040) != 0);
                lookFirstCol = ParseLookFlag(tblLook, "firstColumn", (mask & 0x0080) != 0);
                lookLastCol = ParseLookFlag(tblLook, "lastColumn", (mask & 0x0100) != 0);
                lookHBand = !ParseLookFlag(tblLook, "noHBand", (mask & 0x0200) != 0);
                lookVBand = !ParseLookFlag(tblLook, "noVBand", (mask & 0x0400) != 0);
            }

            int totalCols = ComputeLogicalColumnCount(tbl, rows);
            XElement targetTc = FindCellByGridColumn(rows[rowIndex - 1], colIndex);
            if (targetTc == null) return notFound;

            // Follow vertical merge continuation upward to the visible top cell of the merge.
            XElement effectiveTc = targetTc;
            int effectiveRowIndex = rowIndex;
            if (IsVerticalMergeContinuation(targetTc))
            {
                for (int r = rowIndex - 2; r >= 0; r--)
                {
                    XElement upper = FindCellByGridColumn(rows[r], colIndex);
                    if (upper == null) break;
                    effectiveTc = upper;
                    effectiveRowIndex = r + 1;
                    if (!IsVerticalMergeContinuation(upper)) break;
                }
            }

            int rowCount = rows.Count;
            bool isFirstRow = effectiveRowIndex == 1;
            bool isLastRow = rowCount >= 2 && effectiveRowIndex == rowCount;
            bool isFirstCol = colIndex == 1;
            bool isLastCol = totalCols >= 2 && colIndex == totalCols;

            var layered = new StyleLayer();
            if (!string.IsNullOrWhiteSpace(docDefaults.TextColorHex))
            {
                layered.TextColorHex = docDefaults.TextColorHex;
            }

            if (resolvedStyle != null)
            {
                MergeLayer(layered, resolvedStyle.WholeTable);

                if (lookVBand && !(lookFirstCol && isFirstCol) && !(lookLastCol && isLastCol))
                {
                    int vBandIdx = lookFirstCol ? (colIndex - 1) : colIndex;
                    string vBandKey = (vBandIdx % 2 == 1) ? "band1Vert" : "band2Vert";
                    if (resolvedStyle.Conditionals.TryGetValue(vBandKey, out StyleLayer vbLayer))
                    {
                        MergeLayer(layered, vbLayer);
                    }
                }
                if (lookHBand && !(lookFirstRow && isFirstRow) && !(lookLastRow && isLastRow))
                {
                    int hBandIdx = lookFirstRow ? (effectiveRowIndex - 1) : effectiveRowIndex;
                    string hBandKey = (hBandIdx % 2 == 1) ? "band1Horz" : "band2Horz";
                    if (resolvedStyle.Conditionals.TryGetValue(hBandKey, out StyleLayer hbLayer))
                    {
                        MergeLayer(layered, hbLayer);
                    }
                }
                if (lookFirstCol && isFirstCol && resolvedStyle.Conditionals.TryGetValue("firstCol", out StyleLayer fcLayer))
                {
                    MergeLayer(layered, fcLayer);
                }
                if (lookLastCol && isLastCol && resolvedStyle.Conditionals.TryGetValue("lastCol", out StyleLayer lcLayer))
                {
                    MergeLayer(layered, lcLayer);
                }
                if (lookFirstRow && isFirstRow && resolvedStyle.Conditionals.TryGetValue("firstRow", out StyleLayer frLayer))
                {
                    MergeLayer(layered, frLayer);
                }
                if (lookLastRow && isLastRow && resolvedStyle.Conditionals.TryGetValue("lastRow", out StyleLayer lrLayer))
                {
                    MergeLayer(layered, lrLayer);
                }

                // Corner conditional overrides per ECMA-376 tblStylePr precedence
                if (lookFirstRow && isFirstRow && lookFirstCol && isFirstCol &&
                    resolvedStyle.Conditionals.TryGetValue("nwCell", out StyleLayer nwLayer))
                {
                    MergeLayer(layered, nwLayer);
                }
                if (lookFirstRow && isFirstRow && lookLastCol && isLastCol &&
                    resolvedStyle.Conditionals.TryGetValue("neCell", out StyleLayer neLayer))
                {
                    MergeLayer(layered, neLayer);
                }
                if (lookLastRow && isLastRow && lookFirstCol && isFirstCol &&
                    resolvedStyle.Conditionals.TryGetValue("swCell", out StyleLayer swLayer))
                {
                    MergeLayer(layered, swLayer);
                }
                if (lookLastRow && isLastRow && lookLastCol && isLastCol &&
                    resolvedStyle.Conditionals.TryGetValue("seCell", out StyleLayer seLayer))
                {
                    MergeLayer(layered, seLayer);
                }
            }

            // Direct table-level shading (below direct tcPr, above wholeTable style)
            XElement directTblShd = tblPr?.Element(W + "shd");
            if (directTblShd != null && string.IsNullOrWhiteSpace(layered.FillHex) && !layered.HasExplicitNoFill)
            {
                ApplyShadingElement(layered, directTblShd, themeColors);
            }

            // Direct cell properties
            XElement tcPr = effectiveTc.Element(W + "tcPr");
            if (tcPr != null)
            {
                MergeLayer(layered, ParseCellProperties(tcPr, themeColors));
            }
            if (!ReferenceEquals(effectiveTc, targetTc))
            {
                XElement origTcPr = targetTc.Element(W + "tcPr");
                if (origTcPr != null)
                {
                    MergeLayer(layered, ParseCellProperties(origTcPr, themeColors));
                }
            }

            // Direct paragraph & run formatting
            MergeDirectParagraphAndRunFormatting(layered, effectiveTc, themeColors);
            if (HasMajorityExplicitAutoRunColor(effectiveTc))
            {
                layered.TextColorHex = docDefaults.TextColorHex ?? string.Empty;
            }

            return new SniffedXmlCellColors
            {
                Found = true,
                FillHex = layered.FillHex ?? string.Empty,
                HasExplicitNoFill = layered.HasExplicitNoFill || string.IsNullOrWhiteSpace(layered.FillHex),
                TextColorHex = layered.TextColorHex ?? string.Empty
            };
        }

        private static int ComputeLogicalColumnCount(XElement tbl, List<XElement> rows)
        {
            XElement tblGrid = tbl.Element(W + "tblGrid");
            if (tblGrid != null)
            {
                int gridCols = tblGrid.Elements(W + "gridCol").Count();
                if (gridCols > 0) return gridCols;
            }
            int maxCols = 0;
            foreach (XElement row in rows)
            {
                int width = 0;
                XElement gridBefore = row.Element(W + "trPr")?.Element(W + "gridBefore");
                if (gridBefore != null && TryParseInt((string)gridBefore.Attribute(W + "val"), out int gb) && gb > 0)
                {
                    width += gb;
                }
                foreach (XElement tc in row.Elements(W + "tc"))
                {
                    width += GetGridSpan(tc);
                }
                if (width > maxCols) maxCols = width;
            }
            return maxCols;
        }

        private static XElement FindCellByGridColumn(XElement row, int targetColIndex)
        {
            var tcs = row.Elements(W + "tc").ToList();
            int cursor = 1;
            XElement gridBefore = row.Element(W + "trPr")?.Element(W + "gridBefore");
            if (gridBefore != null && TryParseInt((string)gridBefore.Attribute(W + "val"), out int gb) && gb > 0)
            {
                cursor += gb;
            }

            foreach (XElement tc in tcs)
            {
                int span = GetGridSpan(tc);
                if (targetColIndex >= cursor && targetColIndex < cursor + span)
                {
                    return tc;
                }
                cursor += span;
            }

            return targetColIndex >= 1 && targetColIndex <= tcs.Count ? tcs[targetColIndex - 1] : null;
        }

        private static int GetGridSpan(XElement tc)
        {
            XElement gs = tc.Element(W + "tcPr")?.Element(W + "gridSpan");
            if (gs != null && TryParseInt((string)gs.Attribute(W + "val"), out int span) && span > 1)
            {
                return span;
            }
            return 1;
        }

        private static bool IsVerticalMergeContinuation(XElement tc)
        {
            XElement vm = tc.Element(W + "tcPr")?.Element(W + "vMerge");
            if (vm == null) return false;
            string val = (string)vm.Attribute(W + "val");
            return !string.Equals(val, "restart", StringComparison.OrdinalIgnoreCase);
        }

        private static bool HasMajorityExplicitAutoRunColor(XElement tc)
        {
            var paragraphs = tc.Elements(W + "p").ToList();
            if (paragraphs.Count == 0) return false;
            XElement samplePara = paragraphs.FirstOrDefault(p => !string.IsNullOrWhiteSpace(string.Concat(p.Descendants(W + "t").Select(t => t.Value))))
                ?? paragraphs[0];

            var runs = samplePara.Elements(W + "r")
                .Where(r => !string.IsNullOrWhiteSpace(string.Concat(r.Elements(W + "t").Select(t => t.Value))))
                .ToList();
            if (runs.Count == 0) runs = samplePara.Elements(W + "r").ToList();
            if (runs.Count == 0) return false;

            int autoCount = 0;
            foreach (XElement r in runs)
            {
                XElement colEl = r.Element(W + "rPr")?.Element(W + "color");
                if (colEl == null) continue;
                string val = (string)colEl.Attribute(W + "val");
                string themeColor = (string)colEl.Attribute(W + "themeColor");
                if (string.Equals(val, "auto", StringComparison.OrdinalIgnoreCase) && string.IsNullOrWhiteSpace(themeColor))
                {
                    autoCount++;
                }
            }
            return autoCount * 2 >= runs.Count && autoCount > 0;
        }

        private static Dictionary<string, string> ParseThemeColors(XDocument doc)
        {
            var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            XElement clrScheme = doc.Descendants(A + "clrScheme").FirstOrDefault();
            if (clrScheme == null) return map;

            foreach (XElement entry in clrScheme.Elements())
            {
                string key = entry.Name.LocalName;
                XElement srgb = entry.Element(A + "srgbClr");
                XElement sys = entry.Element(A + "sysClr");
                string val = (string)srgb?.Attribute("val") ?? (string)sys?.Attribute("lastClr");
                if (!string.IsNullOrWhiteSpace(val) && val.Length == 6)
                {
                    string hex = "#" + val.ToUpperInvariant();
                    map[key] = hex;
                }
            }

            // Standard OOXML Word theme aliases
            CopyAlias(map, "dk1", "dark1");
            CopyAlias(map, "dk1", "text1");
            CopyAlias(map, "lt1", "light1");
            CopyAlias(map, "lt1", "background1");
            CopyAlias(map, "dk2", "dark2");
            CopyAlias(map, "dk2", "text2");
            CopyAlias(map, "lt2", "light2");
            CopyAlias(map, "lt2", "background2");
            return map;
        }

        private static void CopyAlias(Dictionary<string, string> map, string src, string alias)
        {
            if (map.TryGetValue(src, out string val) && !map.ContainsKey(alias)) map[alias] = val;
        }

        private static StyleLayer ParseDocDefaultsAndNormal(XDocument doc, Dictionary<string, string> themeColors)
        {
            var layer = new StyleLayer();
            XElement rPrDef = doc.Descendants(W + "rPrDefault").FirstOrDefault()?.Element(W + "rPr");
            if (rPrDef != null) MergeRunProps(layer, rPrDef, themeColors);

            XElement normal = doc.Descendants(W + "style").FirstOrDefault(s =>
                string.Equals((string)s.Attribute(W + "type"), "paragraph", StringComparison.OrdinalIgnoreCase) &&
                (string.Equals((string)s.Attribute(W + "default"), "1", StringComparison.Ordinal) ||
                 string.Equals((string)s.Element(W + "name")?.Attribute(W + "val"), "Normal", StringComparison.OrdinalIgnoreCase)));
            if (normal != null)
            {
                XElement rPr = normal.Element(W + "rPr");
                if (rPr != null) MergeRunProps(layer, rPr, themeColors);
            }
            return layer;
        }

        private static Dictionary<string, ParsedTableStyle> ParseTableStyles(XDocument doc, Dictionary<string, string> themeColors)
        {
            var dict = new Dictionary<string, ParsedTableStyle>(StringComparer.OrdinalIgnoreCase);
            foreach (XElement styleEl in doc.Descendants(W + "style"))
            {
                if (!string.Equals((string)styleEl.Attribute(W + "type"), "table", StringComparison.OrdinalIgnoreCase)) continue;
                string id = (string)styleEl.Attribute(W + "styleId");
                if (string.IsNullOrWhiteSpace(id)) continue;

                var ps = new ParsedTableStyle
                {
                    StyleId = id,
                    BasedOn = (string)styleEl.Element(W + "basedOn")?.Attribute(W + "val")
                };

                PopulateStyleLayerFromContainer(ps.WholeTable, styleEl, themeColors);

                foreach (XElement cond in styleEl.Elements(W + "tblStylePr"))
                {
                    string condType = (string)cond.Attribute(W + "type");
                    if (string.IsNullOrWhiteSpace(condType)) continue;
                    var condLayer = new StyleLayer();
                    PopulateStyleLayerFromContainer(condLayer, cond, themeColors);
                    ps.Conditionals[condType] = condLayer;
                }

                dict[id] = ps;
            }
            return dict;
        }

        private static ParsedTableStyle ResolveTableStyleChain(Dictionary<string, ParsedTableStyle> all, string styleId)
        {
            var chain = new List<ParsedTableStyle>();
            var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            string cur = styleId;
            while (!string.IsNullOrWhiteSpace(cur) && visited.Add(cur) && all.TryGetValue(cur, out ParsedTableStyle node))
            {
                chain.Add(node);
                cur = node.BasedOn;
            }
            if (chain.Count == 0) return null;

            chain.Reverse(); // Base style first, child overrides last
            var resolved = new ParsedTableStyle { StyleId = styleId };
            foreach (ParsedTableStyle item in chain)
            {
                MergeLayer(resolved.WholeTable, item.WholeTable);
                foreach (var kv in item.Conditionals)
                {
                    if (!resolved.Conditionals.TryGetValue(kv.Key, out StyleLayer existing))
                    {
                        existing = new StyleLayer();
                        resolved.Conditionals[kv.Key] = existing;
                    }
                    MergeLayer(existing, kv.Value);
                }
            }
            return resolved;
        }

        private static void PopulateStyleLayerFromContainer(StyleLayer layer, XElement container, Dictionary<string, string> themeColors)
        {
            XElement tblPr = container.Element(W + "tblPr");
            if (tblPr != null)
            {
                XElement b = tblPr.Element(W + "tblBorders");
                if (b != null)
                {
                    if (layer.TableBorders == null) layer.TableBorders = new TableBordersSpec();
                    OverlayTableBorders(layer.TableBorders, ParseTableBorders(b, themeColors));
                }
                TablePaddingSpec pad = ParseCellMargins(tblPr.Element(W + "tblCellMar"));
                if (pad != null) layer.TablePadding = pad;
                XElement shd = tblPr.Element(W + "shd");
                if (shd != null) ApplyShadingElement(layer, shd, themeColors);
            }

            XElement tcPr = container.Element(W + "tcPr");
            if (tcPr != null) MergeLayer(layer, ParseCellProperties(tcPr, themeColors));

            XElement pPr = container.Element(W + "pPr");
            if (pPr != null) MergeParagraphProps(layer, pPr);

            XElement rPr = container.Element(W + "rPr");
            if (rPr != null) MergeRunProps(layer, rPr, themeColors);
        }

        private static StyleLayer ParseCellProperties(XElement tcPr, Dictionary<string, string> themeColors)
        {
            var layer = new StyleLayer();
            XElement shd = tcPr.Element(W + "shd");
            if (shd != null) ApplyShadingElement(layer, shd, themeColors);

            XElement tcBorders = tcPr.Element(W + "tcBorders");
            if (tcBorders != null)
            {
                layer.TopBorder = ParseSingleBorder(tcBorders.Element(W + "top"), themeColors);
                layer.BottomBorder = ParseSingleBorder(tcBorders.Element(W + "bottom"), themeColors);
                layer.LeftBorder = ParseSingleBorder(tcBorders.Element(W + "left") ?? tcBorders.Element(W + "start"), themeColors);
                layer.RightBorder = ParseSingleBorder(tcBorders.Element(W + "right") ?? tcBorders.Element(W + "end"), themeColors);
            }

            string vAlign = (string)tcPr.Element(W + "vAlign")?.Attribute(W + "val");
            if (string.Equals(vAlign, "top", StringComparison.OrdinalIgnoreCase)) layer.VerticalAlign = VerticalAlign.Top;
            else if (string.Equals(vAlign, "center", StringComparison.OrdinalIgnoreCase)) layer.VerticalAlign = VerticalAlign.Middle;
            else if (string.Equals(vAlign, "bottom", StringComparison.OrdinalIgnoreCase)) layer.VerticalAlign = VerticalAlign.Bottom;

            return layer;
        }

        private static void MergeDirectParagraphAndRunFormatting(StyleLayer layer, XElement tc, Dictionary<string, string> themeColors)
        {
            var paragraphs = tc.Elements(W + "p").ToList();
            if (paragraphs.Count == 0) return;

            // Prefer the first non-empty paragraph, or the first paragraph if cell is empty
            XElement samplePara = paragraphs.FirstOrDefault(p => !string.IsNullOrWhiteSpace(string.Concat(p.Descendants(W + "t").Select(t => t.Value))))
                ?? paragraphs[0];

            XElement pPr = samplePara.Element(W + "pPr");
            if (pPr != null)
            {
                MergeParagraphProps(layer, pPr);
                XElement pRpr = pPr.Element(W + "rPr");
                if (pRpr != null) MergeRunProps(layer, pRpr, themeColors);
            }

            var runs = samplePara.Elements(W + "r")
                .Where(r => !string.IsNullOrWhiteSpace(string.Concat(r.Elements(W + "t").Select(t => t.Value))))
                .ToList();
            if (runs.Count == 0) runs = samplePara.Elements(W + "r").ToList();

            if (runs.Count > 0)
            {
                // Majority across visible runs in the paragraph so one inline bold word does not mark the whole cell bold
                int boldCount = 0, notBoldCount = 0, italicCount = 0, notItalicCount = 0;
                var fonts = new List<string>();
                var sizes = new List<float>();
                var colors = new List<string>();

                foreach (XElement r in runs)
                {
                    XElement rPr = r.Element(W + "rPr");
                    bool? b = ReadOnOffFlag(rPr?.Element(W + "b"));
                    if (b == true) boldCount++;
                    else if (b == false) notBoldCount++;
                    else if (layer.Bold == true) boldCount++;
                    else notBoldCount++;

                    bool? it = ReadOnOffFlag(rPr?.Element(W + "i"));
                    if (it == true) italicCount++;
                    else if (it == false) notItalicCount++;
                    else if (layer.Italic == true) italicCount++;
                    else notItalicCount++;

                    if (rPr != null)
                    {
                        string f = ReadFontName(rPr.Element(W + "rFonts"));
                        if (!string.IsNullOrWhiteSpace(f)) fonts.Add(f);
                        float? sz = ReadHalfPointSize(rPr.Element(W + "sz"));
                        if (sz.HasValue) sizes.Add(sz.Value);
                        string col = ResolveColorElement(rPr.Element(W + "color"), "val", "themeColor", "themeTint", "themeShade", themeColors);
                        if (!string.IsNullOrWhiteSpace(col)) colors.Add(col);
                    }
                }

                if (boldCount > notBoldCount) layer.Bold = true;
                else if (notBoldCount > 0 && boldCount == 0 && layer.Bold != true) layer.Bold = false;
                else if (boldCount == 0 && notBoldCount > 0) layer.Bold = false;

                if (italicCount > notItalicCount) layer.Italic = true;
                else if (italicCount == 0 && notItalicCount > 0 && layer.Italic.HasValue) layer.Italic = false;

                if (fonts.Count * 2 >= runs.Count) layer.FontName = fonts.GroupBy(x => x, StringComparer.OrdinalIgnoreCase).OrderByDescending(g => g.Count()).First().Key;
                if (sizes.Count * 2 >= runs.Count) layer.FontSizePt = sizes.GroupBy(x => Math.Round(x, 1)).OrderByDescending(g => g.Count()).Select(g => (float)g.Key).First();
                if (colors.Count * 2 >= runs.Count) layer.TextColorHex = colors.GroupBy(x => x, StringComparer.OrdinalIgnoreCase).OrderByDescending(g => g.Count()).First().Key;
            }
        }

        private static void MergeParagraphProps(StyleLayer layer, XElement pPr)
        {
            string jc = (string)pPr.Element(W + "jc")?.Attribute(W + "val");
            if (string.Equals(jc, "left", StringComparison.OrdinalIgnoreCase) || string.Equals(jc, "start", StringComparison.OrdinalIgnoreCase))
                layer.HorizontalAlign = HorizontalAlign.Left;
            else if (string.Equals(jc, "center", StringComparison.OrdinalIgnoreCase))
                layer.HorizontalAlign = HorizontalAlign.Center;
            else if (string.Equals(jc, "right", StringComparison.OrdinalIgnoreCase) || string.Equals(jc, "end", StringComparison.OrdinalIgnoreCase))
                layer.HorizontalAlign = HorizontalAlign.Right;

            XElement spacing = pPr.Element(W + "spacing");
            if (spacing != null)
            {
                if (TryParseInt((string)spacing.Attribute(W + "before"), out int beforeTwips))
                    layer.SpaceBeforePt = beforeTwips / 20f;
                if (TryParseInt((string)spacing.Attribute(W + "after"), out int afterTwips))
                    layer.SpaceAfterPt = afterTwips / 20f;
            }
        }

        private static void MergeRunProps(StyleLayer layer, XElement rPr, Dictionary<string, string> themeColors)
        {
            bool? b = ReadOnOffFlag(rPr.Element(W + "b"));
            if (b.HasValue) layer.Bold = b.Value;
            bool? it = ReadOnOffFlag(rPr.Element(W + "i"));
            if (it.HasValue) layer.Italic = it.Value;

            string f = ReadFontName(rPr.Element(W + "rFonts"));
            if (!string.IsNullOrWhiteSpace(f)) layer.FontName = f;

            float? sz = ReadHalfPointSize(rPr.Element(W + "sz"));
            if (sz.HasValue) layer.FontSizePt = sz.Value;

            string col = ResolveColorElement(rPr.Element(W + "color"), "val", "themeColor", "themeTint", "themeShade", themeColors);
            if (!string.IsNullOrWhiteSpace(col)) layer.TextColorHex = col;
        }

        private static void ApplyShadingElement(StyleLayer layer, XElement shd, Dictionary<string, string> themeColors)
        {
            string val = (string)shd.Attribute(W + "val");
            string fill = ResolveColorElement(shd, "fill", "themeFill", "themeFillTint", "themeFillShade", themeColors);
            if (!string.IsNullOrWhiteSpace(fill))
            {
                layer.FillHex = fill;
                layer.HasExplicitNoFill = false;
            }
            else if (string.Equals(val, "clear", StringComparison.OrdinalIgnoreCase) ||
                     string.Equals(val, "nil", StringComparison.OrdinalIgnoreCase) ||
                     string.Equals((string)shd.Attribute(W + "fill"), "auto", StringComparison.OrdinalIgnoreCase))
            {
                layer.FillHex = string.Empty;
                layer.HasExplicitNoFill = true;
            }
        }

        private static TableBordersSpec ParseTableBorders(XElement bordersEl, Dictionary<string, string> themeColors)
        {
            return new TableBordersSpec
            {
                Top = ParseSingleBorder(bordersEl.Element(W + "top"), themeColors) ?? new BorderRuleSpec(),
                Bottom = ParseSingleBorder(bordersEl.Element(W + "bottom"), themeColors) ?? new BorderRuleSpec(),
                Left = ParseSingleBorder(bordersEl.Element(W + "left") ?? bordersEl.Element(W + "start"), themeColors) ?? new BorderRuleSpec(),
                Right = ParseSingleBorder(bordersEl.Element(W + "right") ?? bordersEl.Element(W + "end"), themeColors) ?? new BorderRuleSpec(),
                InsideH = ParseSingleBorder(bordersEl.Element(W + "insideH"), themeColors) ?? new BorderRuleSpec(),
                InsideV = ParseSingleBorder(bordersEl.Element(W + "insideV"), themeColors) ?? new BorderRuleSpec()
            };
        }

        private static BorderRuleSpec ParseSingleBorder(XElement el, Dictionary<string, string> themeColors)
        {
            if (el == null) return null;
            string val = (string)el.Attribute(W + "val") ?? string.Empty;
            if (val.Length == 0) return null;

            if (string.Equals(val, "none", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(val, "nil", StringComparison.OrdinalIgnoreCase))
            {
                return new BorderRuleSpec { Kind = BorderLineKind.None, WidthPt = 0f, ColorHex = string.Empty, IsExplicit = true };
            }

            BorderLineKind kind = BorderLineKind.Single;
            if (string.Equals(val, "double", StringComparison.OrdinalIgnoreCase) ||
                val.IndexOf("Double", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                kind = BorderLineKind.Double;
            }
            else if (val.IndexOf("dash", StringComparison.OrdinalIgnoreCase) >= 0 ||
                     val.IndexOf("dot", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                kind = BorderLineKind.Dashed;
            }

            float widthPt = 0.5f;
            if (TryParseInt((string)el.Attribute(W + "sz"), out int szEighths) && szEighths > 0)
            {
                widthPt = szEighths / 8f;
            }

            string colorHex = ResolveColorElement(el, "color", "themeColor", "themeTint", "themeShade", themeColors);
            return new BorderRuleSpec
            {
                Kind = kind,
                WidthPt = widthPt,
                ColorHex = colorHex ?? string.Empty,
                IsExplicit = true
            };
        }

        private static TablePaddingSpec ParseCellMargins(XElement marEl)
        {
            if (marEl == null) return null;
            double? top = ParseMarginCm(marEl.Element(W + "top"));
            double? bottom = ParseMarginCm(marEl.Element(W + "bottom"));
            double? left = ParseMarginCm(marEl.Element(W + "left") ?? marEl.Element(W + "start"));
            double? right = ParseMarginCm(marEl.Element(W + "right") ?? marEl.Element(W + "end"));
            if (!top.HasValue && !bottom.HasValue && !left.HasValue && !right.HasValue) return null;
            return new TablePaddingSpec
            {
                TopCm = Math.Round(top ?? 0.0, 3),
                BottomCm = Math.Round(bottom ?? 0.0, 3),
                LeftCm = Math.Round(left ?? 0.0, 3),
                RightCm = Math.Round(right ?? 0.0, 3)
            };
        }

        private static double? ParseMarginCm(XElement sideEl)
        {
            if (sideEl == null) return null;
            if (!TryParseInt((string)sideEl.Attribute(W + "w"), out int w)) return null;
            string type = (string)sideEl.Attribute(W + "type") ?? "dxa";
            if (string.Equals(type, "nil", StringComparison.OrdinalIgnoreCase)) return 0.0;
            if (string.Equals(type, "dxa", StringComparison.OrdinalIgnoreCase))
            {
                double pt = w / 20.0;
                return GeometryHelpers.PointsToCm(pt);
            }
            return null;
        }

        private static void OverlayTableBorders(TableBordersSpec target, TableBordersSpec overlay)
        {
            if (overlay == null) return;
            if (overlay.Top != null && overlay.Top.IsExplicit) target.Top = overlay.Top.Clone();
            if (overlay.Bottom != null && overlay.Bottom.IsExplicit) target.Bottom = overlay.Bottom.Clone();
            if (overlay.Left != null && overlay.Left.IsExplicit) target.Left = overlay.Left.Clone();
            if (overlay.Right != null && overlay.Right.IsExplicit) target.Right = overlay.Right.Clone();
            if (overlay.InsideH != null && overlay.InsideH.IsExplicit) target.InsideH = overlay.InsideH.Clone();
            if (overlay.InsideV != null && overlay.InsideV.IsExplicit) target.InsideV = overlay.InsideV.Clone();
        }

        private static void MergeLayer(StyleLayer target, StyleLayer src)
        {
            if (src == null) return;
            if (src.TableBorders != null)
            {
                if (target.TableBorders == null) target.TableBorders = new TableBordersSpec();
                OverlayTableBorders(target.TableBorders, src.TableBorders);
            }
            if (src.TablePadding != null) target.TablePadding = src.TablePadding.Clone();
            if (!string.IsNullOrWhiteSpace(src.FillHex))
            {
                target.FillHex = src.FillHex;
                target.HasExplicitNoFill = false;
            }
            else if (src.HasExplicitNoFill)
            {
                target.FillHex = string.Empty;
                target.HasExplicitNoFill = true;
            }
            if (!string.IsNullOrWhiteSpace(src.TextColorHex)) target.TextColorHex = src.TextColorHex;
            if (!string.IsNullOrWhiteSpace(src.FontName)) target.FontName = src.FontName;
            if (src.FontSizePt.HasValue) target.FontSizePt = src.FontSizePt;
            if (src.Bold.HasValue) target.Bold = src.Bold;
            if (src.Italic.HasValue) target.Italic = src.Italic;
            if (src.HorizontalAlign.HasValue) target.HorizontalAlign = src.HorizontalAlign;
            if (src.VerticalAlign.HasValue) target.VerticalAlign = src.VerticalAlign;
            if (src.SpaceBeforePt.HasValue) target.SpaceBeforePt = src.SpaceBeforePt;
            if (src.SpaceAfterPt.HasValue) target.SpaceAfterPt = src.SpaceAfterPt;
            if (src.TopBorder != null && src.TopBorder.IsExplicit) target.TopBorder = src.TopBorder.Clone();
            if (src.BottomBorder != null && src.BottomBorder.IsExplicit) target.BottomBorder = src.BottomBorder.Clone();
            if (src.LeftBorder != null && src.LeftBorder.IsExplicit) target.LeftBorder = src.LeftBorder.Clone();
            if (src.RightBorder != null && src.RightBorder.IsExplicit) target.RightBorder = src.RightBorder.Clone();
        }

        /// <summary>
        /// Resolves an OOXML colour element using direct RGB first, or theme colour + tint/shade when specified.
        /// </summary>
        public static string ResolveColorElement(
            XElement el,
            string directAttr,
            string themeAttr,
            string tintAttr,
            string shadeAttr,
            Dictionary<string, string> themeColors)
        {
            if (el == null) return string.Empty;

            string direct = (string)el.Attribute(W + directAttr);
            if (!string.IsNullOrWhiteSpace(direct) &&
                !string.Equals(direct, "auto", StringComparison.OrdinalIgnoreCase) &&
                !string.Equals(direct, "none", StringComparison.OrdinalIgnoreCase) &&
                direct.Length == 6 &&
                ColorPalette.TryParseHex("#" + direct, out Color parsedDirect))
            {
                return TableFormatPreset.ToHex(parsedDirect);
            }

            string themeName = (string)el.Attribute(W + themeAttr);
            if (!string.IsNullOrWhiteSpace(themeName) &&
                themeColors != null &&
                themeColors.TryGetValue(themeName, out string baseHex) &&
                ColorPalette.TryParseHex(baseHex, out Color baseColor))
            {
                string tintHex = (string)el.Attribute(W + tintAttr);
                string shadeHex = (string)el.Attribute(W + shadeAttr);
                if (!string.IsNullOrWhiteSpace(tintHex) && int.TryParse(tintHex, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int tintVal))
                {
                    baseColor = ApplyTint(baseColor, Math.Max(0, Math.Min(255, tintVal)));
                }
                else if (!string.IsNullOrWhiteSpace(shadeHex) && int.TryParse(shadeHex, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int shadeVal))
                {
                    baseColor = ApplyShade(baseColor, Math.Max(0, Math.Min(255, shadeVal)));
                }
                return TableFormatPreset.ToHex(baseColor);
            }

            return string.Empty;
        }

        private static Color ApplyTint(Color c, int tintByte)
        {
            double f = tintByte / 255.0;
            int r = ClampByte(Math.Round(c.R * f + 255.0 * (1.0 - f)));
            int g = ClampByte(Math.Round(c.G * f + 255.0 * (1.0 - f)));
            int b = ClampByte(Math.Round(c.B * f + 255.0 * (1.0 - f)));
            return Color.FromArgb(r, g, b);
        }

        private static Color ApplyShade(Color c, int shadeByte)
        {
            double f = shadeByte / 255.0;
            int r = ClampByte(Math.Round(c.R * f));
            int g = ClampByte(Math.Round(c.G * f));
            int b = ClampByte(Math.Round(c.B * f));
            return Color.FromArgb(r, g, b);
        }

        private static int ClampByte(double v) => Math.Max(0, Math.Min(255, (int)v));

        private static bool? ReadOnOffFlag(XElement el)
        {
            if (el == null) return null;
            string val = (string)el.Attribute(W + "val");
            if (string.IsNullOrWhiteSpace(val)) return true;
            if (string.Equals(val, "0", StringComparison.Ordinal) ||
                string.Equals(val, "false", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(val, "off", StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }
            return true;
        }

        private static string ReadFontName(XElement rFonts)
        {
            if (rFonts == null) return string.Empty;
            return (string)rFonts.Attribute(W + "ascii")
                ?? (string)rFonts.Attribute(W + "hAnsi")
                ?? (string)rFonts.Attribute(W + "cs")
                ?? string.Empty;
        }

        private static float? ReadHalfPointSize(XElement szEl)
        {
            if (szEl == null) return null;
            if (TryParseInt((string)szEl.Attribute(W + "val"), out int halfPts) && halfPts > 0)
            {
                return halfPts / 2f;
            }
            return null;
        }

        private static bool ParseLookFlag(XElement tblLook, string attrName, bool fallbackFromMask)
        {
            string val = (string)tblLook.Attribute(W + attrName);
            if (string.IsNullOrWhiteSpace(val)) return fallbackFromMask;
            return string.Equals(val, "1", StringComparison.Ordinal) || string.Equals(val, "true", StringComparison.OrdinalIgnoreCase);
        }

        private static int ParseHexInt(string hex, int fallback)
        {
            if (string.IsNullOrWhiteSpace(hex)) return fallback;
            return int.TryParse(hex, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int v) ? v : fallback;
        }

        private static bool TryParseInt(string s, out int val)
        {
            return int.TryParse(s, NumberStyles.Integer, CultureInfo.InvariantCulture, out val);
        }
    }
}
