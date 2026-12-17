using System;
using System.Drawing;

namespace OKO.Core
{
    public enum CellColorPaintMode
    {
        FillOnly = 0,
        FillAndText = 1
    }

    public enum CellColorSelectionDecision
    {
        Inactive = 0,
        IgnoreSameCell = 1,
        ApplyAndDisarm = 2,
        CancelAndDisarm = 3
    }

    /// <summary>
    /// Immutable-style payload of cell fill (or explicit No Fill) and optional text colour
    /// captured by the one-shot cell colour painter across Excel, Word, PowerPoint, and Classic Outlook.
    /// </summary>
    public sealed class SniffedCellColors
    {
        public CellColorPaintMode Mode { get; set; }

        /// <summary>
        /// True when a solid fill colour was sniffed (<see cref="FillOleColor"/>);
        /// false when the source cell has no fill (clear/transparent shading).
        /// </summary>
        public bool HasFill { get; set; }

        /// <summary>
        /// OLE BGR (0x00BBGGRR) fill colour. Meaningful when <see cref="HasFill"/> is true.
        /// </summary>
        public int FillOleColor { get; set; }

        /// <summary>
        /// True when <see cref="Mode"/> is <see cref="CellColorPaintMode.FillAndText"/> and text colour should be pasted.
        /// </summary>
        public bool ApplyText => Mode == CellColorPaintMode.FillAndText;

        /// <summary>
        /// True when an explicit RGB text colour was sniffed (<see cref="TextOleColor"/>);
        /// false when text colour should be reset to Automatic / default.
        /// </summary>
        public bool HasTextColor { get; set; }

        /// <summary>
        /// OLE BGR (0x00BBGGRR) text colour. Meaningful when <see cref="HasTextColor"/> is true.
        /// </summary>
        public int TextOleColor { get; set; }

        /// <summary>
        /// Opaque host-supplied identity of the source cell/selection when armed, used to ignore
        /// redundant selection-change notifications fired on the source cell itself.
        /// </summary>
        public string SourceCellKey { get; set; } = string.Empty;

        public string FillSummary => HasFill
            ? ColorPalette.ToHex(ColorPalette.FromOleColor(FillOleColor))
            : "No Fill";

        public string TextSummary => HasTextColor
            ? ColorPalette.ToHex(ColorPalette.FromOleColor(TextOleColor))
            : "Auto";

        public Color? FillColor => HasFill ? ColorPalette.FromOleColor(FillOleColor) : (Color?)null;

        public Color? TextColor => HasTextColor ? ColorPalette.FromOleColor(TextOleColor) : (Color?)null;

        public SniffedCellColors Clone()
        {
            return new SniffedCellColors
            {
                Mode = Mode,
                HasFill = HasFill,
                FillOleColor = FillOleColor,
                HasTextColor = HasTextColor,
                TextOleColor = TextOleColor,
                SourceCellKey = SourceCellKey ?? string.Empty
            };
        }
    }

    /// <summary>
    /// Host-agnostic one-shot state machine for the Cell Fill / Cell Fill + Text format painter.
    /// Arm on the source cell, apply on the next click onto a different cell, and auto-disarm;
    /// clicking outside a valid target or toggling the armed button cancels cleanly without pasting.
    /// </summary>
    public sealed class CellColorPainterState
    {
        private SniffedCellColors _armed;
        private bool _autoPasteHooked;

        public bool IsArmed => _armed != null;

        public bool IsAutoPasteHooked => _armed != null && _autoPasteHooked;

        public CellColorPaintMode? ActiveMode => _armed?.Mode;

        public SniffedCellColors ActiveColors => _armed?.Clone();

        public bool IsPressed(CellColorPaintMode mode)
        {
            return _armed != null && _armed.Mode == mode;
        }

        public void Arm(SniffedCellColors colors, bool autoPasteHooked = true)
        {
            if (colors == null)
            {
                throw new ArgumentNullException(nameof(colors));
            }
            _armed = colors.Clone();
            _autoPasteHooked = autoPasteHooked;
        }

        public bool Disarm()
        {
            if (_armed == null)
            {
                _autoPasteHooked = false;
                return false;
            }
            _armed = null;
            _autoPasteHooked = false;
            return true;
        }

        /// <summary>
        /// Evaluates a host selection-change event while the painter may be armed.
        /// Transitions to disarmed BEFORE returning <see cref="CellColorSelectionDecision.ApplyAndDisarm"/>
        /// or <see cref="CellColorSelectionDecision.CancelAndDisarm"/> to prevent re-entrancy loops.
        /// </summary>
        public CellColorSelectionDecision EvaluateSelectionChange(
            bool hasValidTargetCell,
            string targetCellKey,
            out SniffedCellColors colorsToApply)
        {
            colorsToApply = null;
            if (_armed == null)
            {
                return CellColorSelectionDecision.Inactive;
            }

            if (!hasValidTargetCell)
            {
                _armed = null;
                _autoPasteHooked = false;
                return CellColorSelectionDecision.CancelAndDisarm;
            }

            if (!string.IsNullOrEmpty(_armed.SourceCellKey) &&
                !string.IsNullOrEmpty(targetCellKey) &&
                string.Equals(_armed.SourceCellKey, targetCellKey, StringComparison.Ordinal))
            {
                return CellColorSelectionDecision.IgnoreSameCell;
            }

            colorsToApply = _armed.Clone();
            _armed = null;
            _autoPasteHooked = false;
            return CellColorSelectionDecision.ApplyAndDisarm;
        }

        public string GetSupertip(CellColorPaintMode mode, bool tableOnlyHost)
        {
            string cellNoun = tableOnlyHost ? "table cell" : "cell";
            if (_armed != null && _armed.Mode == mode)
            {
                string captured = mode == CellColorPaintMode.FillOnly
                    ? $"Fill: {_armed.FillSummary}"
                    : $"Fill: {_armed.FillSummary}, Text: {_armed.TextSummary}";
                return _autoPasteHooked
                    ? $"Armed ({captured}). Click any target {cellNoun} to apply automatically, or click here again to cancel."
                    : $"Armed ({captured}). Select a target {cellNoun} and click here again to apply.";
            }

            if (mode == CellColorPaintMode.FillOnly)
            {
                return $"Sniff the active {cellNoun}'s fill colour (including style-inherited fill or No Fill) and paste it onto the next {cellNoun} you click, without changing text colour or the rest of the table.";
            }

            return $"Sniff the active {cellNoun}'s fill colour and text colour (including style-inherited colours) and paste both onto the next {cellNoun} you click, without affecting the rest of the table.";
        }
    }
}
