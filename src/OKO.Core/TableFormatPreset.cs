using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Text;

namespace OKO.Core
{
    public enum TableHostKind
    {
        Outlook = 0,
        Word = 1,
        PowerPoint = 2
    }

    public enum TableCaptureMode
    {
        EffectiveApplied = 0,
        DirectOverridesOnly = 1
    }

    public enum TotalRowApplyMode
    {
        AutoDetect = 0,
        Always = 1,
        Never = 2
    }

    public enum BorderLineKind
    {
        None = 0,
        Single = 1,
        Double = 2,
        Dashed = 3
    }

    public sealed class BorderRuleSpec
    {
        public BorderLineKind Kind { get; set; } = BorderLineKind.None;
        public float WidthPt { get; set; } = 0.5f;
        public string ColorHex { get; set; } = string.Empty;
        public bool IsExplicit { get; set; }

        public BorderRuleSpec Clone()
        {
            return new BorderRuleSpec
            {
                Kind = Kind,
                WidthPt = WidthPt,
                ColorHex = ColorHex ?? string.Empty,
                IsExplicit = IsExplicit
            };
        }

        public static bool VisuallyEqual(BorderRuleSpec a, BorderRuleSpec b)
        {
            bool aNone = a == null || !a.IsExplicit || a.Kind == BorderLineKind.None;
            bool bNone = b == null || !b.IsExplicit || b.Kind == BorderLineKind.None;
            if (aNone && bNone) return true;
            if (aNone || bNone) return false;
            return a.Kind == b.Kind &&
                   Math.Abs(a.WidthPt - b.WidthPt) < 0.15f &&
                   string.Equals(a.ColorHex ?? string.Empty, b.ColorHex ?? string.Empty, StringComparison.OrdinalIgnoreCase);
        }

        public string Describe()
        {
            if (!IsExplicit || Kind == BorderLineKind.None) return "None";
            string col = string.IsNullOrWhiteSpace(ColorHex) ? "Auto" : ColorHex;
            return $"{Kind} {WidthPt.ToString("0.##", CultureInfo.InvariantCulture)}pt ({col})";
        }
    }

    public sealed class TableBordersSpec
    {
        public BorderRuleSpec Top { get; set; } = new BorderRuleSpec();
        public BorderRuleSpec Bottom { get; set; } = new BorderRuleSpec();
        public BorderRuleSpec Left { get; set; } = new BorderRuleSpec();
        public BorderRuleSpec Right { get; set; } = new BorderRuleSpec();
        public BorderRuleSpec InsideH { get; set; } = new BorderRuleSpec();
        public BorderRuleSpec InsideV { get; set; } = new BorderRuleSpec();

        public bool HasAnyExplicit()
        {
            return (Top != null && Top.IsExplicit) ||
                   (Bottom != null && Bottom.IsExplicit) ||
                   (Left != null && Left.IsExplicit) ||
                   (Right != null && Right.IsExplicit) ||
                   (InsideH != null && InsideH.IsExplicit) ||
                   (InsideV != null && InsideV.IsExplicit);
        }

        public TableBordersSpec Clone()
        {
            return new TableBordersSpec
            {
                Top = Top?.Clone() ?? new BorderRuleSpec(),
                Bottom = Bottom?.Clone() ?? new BorderRuleSpec(),
                Left = Left?.Clone() ?? new BorderRuleSpec(),
                Right = Right?.Clone() ?? new BorderRuleSpec(),
                InsideH = InsideH?.Clone() ?? new BorderRuleSpec(),
                InsideV = InsideV?.Clone() ?? new BorderRuleSpec()
            };
        }
    }

    public sealed class TablePaddingSpec
    {
        public double TopCm { get; set; }
        public double BottomCm { get; set; }
        public double LeftCm { get; set; }
        public double RightCm { get; set; }

        public TablePaddingSpec Clone()
        {
            return new TablePaddingSpec
            {
                TopCm = TopCm,
                BottomCm = BottomCm,
                LeftCm = LeftCm,
                RightCm = RightCm
            };
        }
    }

    public sealed class TableZoneSpec
    {
        public string FillHex { get; set; } = string.Empty;
        public bool ClearFill { get; set; }
        public string TextColorHex { get; set; } = string.Empty;
        public string FontName { get; set; } = string.Empty;
        public float? FontSizePt { get; set; }
        public bool? Bold { get; set; }
        public bool? Italic { get; set; }
        public HorizontalAlign? HorizontalAlign { get; set; }
        public VerticalAlign? VerticalAlign { get; set; }
        public float? SpaceBeforePt { get; set; }
        public float? SpaceAfterPt { get; set; }
        public BorderRuleSpec TopBorder { get; set; }
        public BorderRuleSpec BottomBorder { get; set; }
        public BorderRuleSpec LeftBorder { get; set; }
        public BorderRuleSpec RightBorder { get; set; }

        public bool HasAnyVisualFormatting()
        {
            return !string.IsNullOrWhiteSpace(FillHex) ||
                   ClearFill ||
                   !string.IsNullOrWhiteSpace(TextColorHex) ||
                   !string.IsNullOrWhiteSpace(FontName) ||
                   FontSizePt.HasValue ||
                   Bold.HasValue ||
                   Italic.HasValue ||
                   HorizontalAlign.HasValue ||
                   VerticalAlign.HasValue ||
                   SpaceBeforePt.HasValue ||
                   SpaceAfterPt.HasValue ||
                   (TopBorder != null && TopBorder.IsExplicit) ||
                   (BottomBorder != null && BottomBorder.IsExplicit) ||
                   (LeftBorder != null && LeftBorder.IsExplicit) ||
                   (RightBorder != null && RightBorder.IsExplicit);
        }

        public TableZoneSpec Clone()
        {
            return new TableZoneSpec
            {
                FillHex = FillHex ?? string.Empty,
                ClearFill = ClearFill,
                TextColorHex = TextColorHex ?? string.Empty,
                FontName = FontName ?? string.Empty,
                FontSizePt = FontSizePt,
                Bold = Bold,
                Italic = Italic,
                HorizontalAlign = HorizontalAlign,
                VerticalAlign = VerticalAlign,
                SpaceBeforePt = SpaceBeforePt,
                SpaceAfterPt = SpaceAfterPt,
                TopBorder = TopBorder?.Clone(),
                BottomBorder = BottomBorder?.Clone(),
                LeftBorder = LeftBorder?.Clone(),
                RightBorder = RightBorder?.Clone()
            };
        }

        public string DescribeCompact()
        {
            var parts = new List<string>();
            if (!string.IsNullOrWhiteSpace(FillHex)) parts.Add("Fill " + FillHex);
            else if (ClearFill) parts.Add("No fill");
            if (Bold == true) parts.Add("Bold");
            else if (Bold == false) parts.Add("Regular");
            if (Italic == true) parts.Add("Italic");
            if (!string.IsNullOrWhiteSpace(TextColorHex)) parts.Add("Text " + TextColorHex);
            if (!string.IsNullOrWhiteSpace(FontName)) parts.Add(FontName);
            if (FontSizePt.HasValue) parts.Add(FontSizePt.Value.ToString("0.#", CultureInfo.InvariantCulture) + "pt");
            if (TopBorder != null && TopBorder.IsExplicit && TopBorder.Kind != BorderLineKind.None) parts.Add("Top " + TopBorder.Describe());
            if (BottomBorder != null && BottomBorder.IsExplicit && BottomBorder.Kind != BorderLineKind.None) parts.Add("Bottom " + BottomBorder.Describe());
            if (RightBorder != null && RightBorder.IsExplicit && RightBorder.Kind != BorderLineKind.None) parts.Add("Right " + RightBorder.Describe());
            return parts.Count == 0 ? "(inherits defaults)" : string.Join(", ", parts);
        }
    }

    public sealed class TableApplyOptions
    {
        public bool ApplyBorders { get; set; } = true;
        public bool ApplyShading { get; set; } = true;
        public bool ApplyPaddingAndSpacing { get; set; } = true;
        public bool ApplyTextStyle { get; set; } = true;
        public bool ApplyFontFamily { get; set; } = false;
        public bool ApplyFontSize { get; set; } = false;
        public bool ApplyLayoutFlags { get; set; } = true;
        public bool SmartNumericAlignment { get; set; } = true;
        public TotalRowApplyMode TotalRowMode { get; set; } = TotalRowApplyMode.AutoDetect;
        public bool ApplyFirstColumn { get; set; } = true;

        public TableApplyOptions Clone()
        {
            return new TableApplyOptions
            {
                ApplyBorders = ApplyBorders,
                ApplyShading = ApplyShading,
                ApplyPaddingAndSpacing = ApplyPaddingAndSpacing,
                ApplyTextStyle = ApplyTextStyle,
                ApplyFontFamily = ApplyFontFamily,
                ApplyFontSize = ApplyFontSize,
                ApplyLayoutFlags = ApplyLayoutFlags,
                SmartNumericAlignment = SmartNumericAlignment,
                TotalRowMode = TotalRowMode,
                ApplyFirstColumn = ApplyFirstColumn
            };
        }
    }

    public sealed class TableFormatPreset
    {
        public string Id { get; set; } = string.Empty;
        public string Name { get; set; } = string.Empty;
        public string SourceHost { get; set; } = "Word";
        public string CapturedUtc { get; set; } = string.Empty;
        public TableCaptureMode CaptureMode { get; set; } = TableCaptureMode.EffectiveApplied;
        public TableBordersSpec Borders { get; set; } = new TableBordersSpec();
        public TablePaddingSpec Padding { get; set; }
        public bool? AllowAutoFit { get; set; }
        public bool? RepeatHeaderRow { get; set; }
        public TableZoneSpec HeaderRow { get; set; } = new TableZoneSpec();
        public TableZoneSpec BodyOddRow { get; set; } = new TableZoneSpec();
        public TableZoneSpec BodyEvenRow { get; set; }
        public TableZoneSpec TotalRow { get; set; }
        public TableZoneSpec FirstColumn { get; set; }
        public bool HasAlternatingRows { get; set; }
        public bool HasDistinctTotalRow { get; set; }
        public bool HasDistinctFirstColumn { get; set; }
        public string TotalRowDetectionReason { get; set; } = string.Empty;
        public string FirstColumnDetectionReason { get; set; } = string.Empty;
        public TableApplyOptions Options { get; set; } = new TableApplyOptions();

        public TableFormatPreset Clone()
        {
            return new TableFormatPreset
            {
                Id = Id ?? string.Empty,
                Name = Name ?? string.Empty,
                SourceHost = SourceHost ?? string.Empty,
                CapturedUtc = CapturedUtc ?? string.Empty,
                CaptureMode = CaptureMode,
                Borders = Borders?.Clone() ?? new TableBordersSpec(),
                Padding = Padding?.Clone(),
                AllowAutoFit = AllowAutoFit,
                RepeatHeaderRow = RepeatHeaderRow,
                HeaderRow = HeaderRow?.Clone() ?? new TableZoneSpec(),
                BodyOddRow = BodyOddRow?.Clone() ?? new TableZoneSpec(),
                BodyEvenRow = BodyEvenRow?.Clone(),
                TotalRow = TotalRow?.Clone(),
                FirstColumn = FirstColumn?.Clone(),
                HasAlternatingRows = HasAlternatingRows,
                HasDistinctTotalRow = HasDistinctTotalRow,
                HasDistinctFirstColumn = HasDistinctFirstColumn,
                TotalRowDetectionReason = TotalRowDetectionReason ?? string.Empty,
                FirstColumnDetectionReason = FirstColumnDetectionReason ?? string.Empty,
                Options = Options?.Clone() ?? new TableApplyOptions()
            };
        }

        public string BuildSummaryText()
        {
            var sb = new StringBuilder();
            string modeLabel = CaptureMode == TableCaptureMode.DirectOverridesOnly
                ? "Direct overrides only"
                : "Effective applied look";
            sb.AppendLine($"Capture mode: {modeLabel}" + (string.IsNullOrWhiteSpace(SourceHost) ? "" : $" (from {SourceHost})"));

            if (Borders != null && Borders.HasAnyExplicit())
            {
                sb.AppendLine($"Outer borders: Top={(Borders.Top ?? new BorderRuleSpec()).Describe()}, Bottom={(Borders.Bottom ?? new BorderRuleSpec()).Describe()}, Left={(Borders.Left ?? new BorderRuleSpec()).Describe()}, Right={(Borders.Right ?? new BorderRuleSpec()).Describe()}");
                sb.AppendLine($"Inner gridlines: H={(Borders.InsideH ?? new BorderRuleSpec()).Describe()}, V={(Borders.InsideV ?? new BorderRuleSpec()).Describe()}");
            }
            else
            {
                sb.AppendLine("Borders: (none explicitly set)");
            }

            if (Padding != null)
            {
                sb.AppendLine(string.Format(
                    CultureInfo.InvariantCulture,
                    "Cell padding (cm): Top={0:0.###}, Bottom={1:0.###}, Left={2:0.###}, Right={3:0.###}",
                    Padding.TopCm, Padding.BottomCm, Padding.LeftCm, Padding.RightCm));
            }

            sb.AppendLine("Header row: " + (HeaderRow != null ? HeaderRow.DescribeCompact() : "(none)"));
            sb.AppendLine("Body rows: " + (BodyOddRow != null ? BodyOddRow.DescribeCompact() : "(none)"));
            if (HasAlternatingRows && BodyEvenRow != null)
            {
                sb.AppendLine("Alternating even rows: " + BodyEvenRow.DescribeCompact());
            }

            if (HasDistinctTotalRow && TotalRow != null)
            {
                string why = string.IsNullOrWhiteSpace(TotalRowDetectionReason) ? string.Empty : $" [{TotalRowDetectionReason}]";
                sb.AppendLine($"Total / last row detected: {TotalRow.DescribeCompact()}{why}");
            }
            else
            {
                sb.AppendLine("Total / last row: none distinct from body rows");
            }

            if (HasDistinctFirstColumn && FirstColumn != null)
            {
                string why = string.IsNullOrWhiteSpace(FirstColumnDetectionReason) ? string.Empty : $" [{FirstColumnDetectionReason}]";
                sb.AppendLine($"First column detected: {FirstColumn.DescribeCompact()}{why}");
            }
            else
            {
                sb.AppendLine("First column: none distinct from body columns");
            }

            return sb.ToString().TrimEnd();
        }

        /// <summary>
        /// Creates OKO's built-in clean executive table preset using the active profile's neutral or brand colours.
        /// Matches Outlook's open-outer-edge executive styling so Word and PowerPoint share the same default look.
        /// </summary>
        public static TableFormatPreset CreateBuiltInDefault(ProfileConfig profile)
        {
            ProfileConfig effective = profile ?? ProfileConfig.CreateDefault();
            Color headerFill = ColorPalette.TryParseHex(effective.TableHeaderHex, out Color th)
                ? th
                : effective.Palette.GetColor(SwatchKind.Primary);
            Color headerText = ColorPalette.TryParseHex(effective.TableHeaderTextHex, out Color tht)
                ? tht
                : effective.Palette.ChooseContrastingTextColor(headerFill);
            Color innerGrid = ColorPalette.TryParseHex(effective.TableGridHex, out Color tg)
                ? tg
                : Color.FromArgb(203, 213, 225);

            string headerFillHex = ToHex(headerFill);
            string headerTextHex = ToHex(headerText);
            string innerGridHex = ToHex(innerGrid);

            return new TableFormatPreset
            {
                Id = string.Empty,
                Name = "Built-in OKO Default",
                SourceHost = "BuiltIn",
                CaptureMode = TableCaptureMode.EffectiveApplied,
                RepeatHeaderRow = true,
                Borders = new TableBordersSpec
                {
                    Top = new BorderRuleSpec { Kind = BorderLineKind.None, IsExplicit = true },
                    Bottom = new BorderRuleSpec { Kind = BorderLineKind.None, IsExplicit = true },
                    Left = new BorderRuleSpec { Kind = BorderLineKind.None, IsExplicit = true },
                    Right = new BorderRuleSpec { Kind = BorderLineKind.None, IsExplicit = true },
                    InsideH = new BorderRuleSpec { Kind = BorderLineKind.Single, WidthPt = 0.5f, ColorHex = innerGridHex, IsExplicit = true },
                    InsideV = new BorderRuleSpec { Kind = BorderLineKind.Single, WidthPt = 0.5f, ColorHex = innerGridHex, IsExplicit = true }
                },
                HeaderRow = new TableZoneSpec
                {
                    FillHex = headerFillHex,
                    TextColorHex = headerTextHex,
                    Bold = true,
                    SpaceBeforePt = 0f,
                    SpaceAfterPt = 0f,
                    BottomBorder = new BorderRuleSpec { Kind = BorderLineKind.Single, WidthPt = 1.0f, ColorHex = headerFillHex, IsExplicit = true }
                },
                BodyOddRow = new TableZoneSpec
                {
                    Bold = false,
                    SpaceBeforePt = 0f,
                    SpaceAfterPt = 0f
                },
                Options = new TableApplyOptions
                {
                    ApplyBorders = true,
                    ApplyShading = true,
                    ApplyPaddingAndSpacing = true,
                    ApplyTextStyle = true,
                    ApplyFontFamily = effective.IsExternalProfileLoaded && !string.IsNullOrWhiteSpace(effective.PreferredFontFamily),
                    ApplyFontSize = false,
                    ApplyLayoutFlags = true,
                    SmartNumericAlignment = true,
                    TotalRowMode = TotalRowApplyMode.AutoDetect,
                    ApplyFirstColumn = true
                }
            };
        }

        public static string ToHex(Color c)
        {
            return $"#{c.R:X2}{c.G:X2}{c.B:X2}";
        }
    }

    public sealed class TablePresetLibrary
    {
        public int SchemaVersion { get; set; } = 1;
        public string DefaultOutlookPresetId { get; set; } = string.Empty;
        public string DefaultWordPresetId { get; set; } = string.Empty;
        public string DefaultPowerPointPresetId { get; set; } = string.Empty;
        public List<TableFormatPreset> Presets { get; set; } = new List<TableFormatPreset>();

        public string GetDefaultId(TableHostKind host)
        {
            switch (host)
            {
                case TableHostKind.Outlook: return DefaultOutlookPresetId ?? string.Empty;
                case TableHostKind.Word: return DefaultWordPresetId ?? string.Empty;
                case TableHostKind.PowerPoint: return DefaultPowerPointPresetId ?? string.Empty;
                default: return string.Empty;
            }
        }

        public void SetDefaultId(TableHostKind host, string presetId)
        {
            string val = presetId ?? string.Empty;
            switch (host)
            {
                case TableHostKind.Outlook: DefaultOutlookPresetId = val; break;
                case TableHostKind.Word: DefaultWordPresetId = val; break;
                case TableHostKind.PowerPoint: DefaultPowerPointPresetId = val; break;
            }
        }

        public TableFormatPreset FindById(string presetId)
        {
            if (string.IsNullOrWhiteSpace(presetId) || Presets == null) return null;
            for (int i = 0; i < Presets.Count; i++)
            {
                if (Presets[i] != null && string.Equals(Presets[i].Id, presetId, StringComparison.OrdinalIgnoreCase))
                {
                    return Presets[i];
                }
            }
            return null;
        }
    }
}
