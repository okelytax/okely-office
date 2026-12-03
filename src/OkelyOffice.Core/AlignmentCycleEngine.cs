using System;

namespace OkelyOffice.Core
{
    public enum OfficeHostKind
    {
        Excel,
        Word,
        PowerPoint,
        Outlook
    }

    public enum HorizontalAlign
    {
        Left,
        Center,
        Right
    }

    public enum VerticalAlign
    {
        Top,
        Middle,
        Bottom
    }

    public enum AlignmentButtonKind
    {
        TopLeft,
        Centre,
        TopRight
    }

    public struct AlignmentDecision
    {
        public HorizontalAlign Horizontal { get; }
        public VerticalAlign Vertical { get; }

        public AlignmentDecision(HorizontalAlign horizontal, VerticalAlign vertical)
        {
            Horizontal = horizontal;
            Vertical = vertical;
        }
    }

    /// <summary>
    /// Host-accurate alignment cycling state machine.
    /// - Excel &amp; PowerPoint: TopLeft (T-&gt;M-&gt;B), Centre (M-&gt;B-&gt;T), TopRight (T-&gt;M-&gt;B);
    ///   when live uniform vertical anchor is supplied, advances Top-&gt;Middle-&gt;Bottom-&gt;Top on repeat/matching target,
    ///   and mixed selections start at the button's configured starting anchor.
    /// - Word: All three buttons cycle table-cell/text-box vertical alignment Top-&gt;Middle-&gt;Bottom-&gt;Top;
    ///   mixed selections start at Top.
    /// - Classic Outlook: all three are fixed (no cycling).
    /// </summary>
    public sealed class AlignmentCycleEngine
    {
        private readonly OfficeHostKind _host;
        private string _lastTargetKey;
        private AlignmentButtonKind? _lastButton;
        private int _cycleStep;

        public AlignmentCycleEngine(OfficeHostKind host)
        {
            _host = host;
        }

        public void Reset()
        {
            _lastTargetKey = null;
            _lastButton = null;
            _cycleStep = 0;
        }

        public AlignmentDecision Next(
            AlignmentButtonKind button,
            string targetSelectionKey,
            VerticalAlign? currentUniformVertical = null,
            bool inspectLiveState = false,
            bool currentMatchesHorizontal = false)
        {
            HorizontalAlign h = button == AlignmentButtonKind.TopLeft
                ? HorizontalAlign.Left
                : button == AlignmentButtonKind.Centre
                    ? HorizontalAlign.Center
                    : HorizontalAlign.Right;

            if (_host == OfficeHostKind.Outlook)
            {
                VerticalAlign fixedV = button == AlignmentButtonKind.Centre ? VerticalAlign.Middle : VerticalAlign.Top;
                return new AlignmentDecision(h, fixedV);
            }

            if (inspectLiveState)
            {
                VerticalAlign startAnchor = (_host == OfficeHostKind.Word)
                    ? VerticalAlign.Top
                    : (button == AlignmentButtonKind.Centre ? VerticalAlign.Middle : VerticalAlign.Top);

                bool repeatClick = string.Equals(_lastTargetKey, targetSelectionKey, StringComparison.Ordinal)
                    && _lastButton == button;

                _lastTargetKey = targetSelectionKey;
                _lastButton = button;

                if (!currentUniformVertical.HasValue)
                {
                    // Mixed selection starts at configured starting anchor (Top in Word; Top/Middle in PowerPoint/Excel)
                    return new AlignmentDecision(h, startAnchor);
                }

                if (repeatClick || currentMatchesHorizontal)
                {
                    return new AlignmentDecision(h, AdvanceTopMiddleBottom(currentUniformVertical.Value));
                }

                return new AlignmentDecision(h, startAnchor);
            }

            VerticalAlign[] cycle = (_host == OfficeHostKind.Word)
                ? new[] { VerticalAlign.Top, VerticalAlign.Middle, VerticalAlign.Bottom }
                : (button == AlignmentButtonKind.Centre
                    ? new[] { VerticalAlign.Middle, VerticalAlign.Bottom, VerticalAlign.Top }
                    : new[] { VerticalAlign.Top, VerticalAlign.Middle, VerticalAlign.Bottom });

            bool isRepeat = string.Equals(_lastTargetKey, targetSelectionKey, StringComparison.Ordinal)
                && _lastButton == button;

            if (isRepeat)
            {
                _cycleStep = (_cycleStep + 1) % cycle.Length;
            }
            else
            {
                _cycleStep = 0;
                _lastTargetKey = targetSelectionKey;
                _lastButton = button;
            }

            return new AlignmentDecision(h, cycle[_cycleStep]);
        }

        public static VerticalAlign AdvanceTopMiddleBottom(VerticalAlign current)
        {
            switch (current)
            {
                case VerticalAlign.Top: return VerticalAlign.Middle;
                case VerticalAlign.Middle: return VerticalAlign.Bottom;
                default: return VerticalAlign.Top;
            }
        }
    }
}
