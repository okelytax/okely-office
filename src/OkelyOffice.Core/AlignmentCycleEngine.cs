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
    /// - Excel &amp; PowerPoint: TopLeft (T-&gt;M-&gt;B), Centre (M-&gt;B-&gt;T), TopRight (T-&gt;M-&gt;B).
    /// - Word: TopLeft is fixed Top+Left; Centre (M-&gt;B-&gt;T); TopRight (T-&gt;M-&gt;B).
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

        public AlignmentDecision Next(AlignmentButtonKind button, string targetSelectionKey, VerticalAlign? currentUniformVertical = null)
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

            if (_host == OfficeHostKind.Word && button == AlignmentButtonKind.TopLeft)
            {
                _lastTargetKey = targetSelectionKey;
                _lastButton = button;
                _cycleStep = 0;
                return new AlignmentDecision(HorizontalAlign.Left, VerticalAlign.Top);
            }

            VerticalAlign[] cycle = button == AlignmentButtonKind.Centre
                ? new[] { VerticalAlign.Middle, VerticalAlign.Bottom, VerticalAlign.Top }
                : new[] { VerticalAlign.Top, VerticalAlign.Middle, VerticalAlign.Bottom };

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
    }
}
