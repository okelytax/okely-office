using System;

namespace OkelyOffice.Core.Excel
{
    /// <summary>
    /// 5-step sign conditional-formatting cycle shared by Excel Flags and Colour Scale:
    /// 0: Positive = Green, Negative = Red   (+Green / -Red)
    /// 1: Positive = Green, Negative = Green (+Green / -Green)
    /// 2: Positive = Red,   Negative = Red   (+Red / -Red)
    /// 3: Positive = Red,   Negative = Green (+Red / -Green)
    /// 4: Clear / Off
    /// </summary>
    public static class ConditionalFormatCycle
    {
        public const int StepCount = 5;
        public const int ModePosGreenNegRed = 0;
        public const int ModeBothGreen = 1;
        public const int ModeBothRed = 2;
        public const int ModePosRedNegGreen = 3;
        public const int ModeClear = 4;

        public static int DetectMode(bool posIsGreen, bool negIsGreen)
        {
            if (posIsGreen && !negIsGreen) return ModePosGreenNegRed;
            if (posIsGreen && negIsGreen) return ModeBothGreen;
            if (!posIsGreen && !negIsGreen) return ModeBothRed;
            return ModePosRedNegGreen;
        }

        /// <summary>
        /// Advances from <paramref name="currentDetectedMode"/> (0..3) to the next state in the 5-step cycle.
        /// When no matching rule is present (<paramref name="currentDetectedMode"/> == -1), starts at 0 (+Green / -Red).
        /// When rule colours are identical (<paramref name="currentDetectedMode"/> == -2), falls back to <paramref name="fallbackStep"/>.
        /// </summary>
        public static int NextMode(int currentDetectedMode, int fallbackStep = 0)
        {
            if (currentDetectedMode >= 0 && currentDetectedMode < StepCount)
            {
                return (currentDetectedMode + 1) % StepCount;
            }
            if (currentDetectedMode == -2)
            {
                return ((fallbackStep % StepCount) + StepCount) % StepCount;
            }
            return ModePosGreenNegRed;
        }

        public static void GetPolarity(int mode, out bool posIsGreen, out bool negIsGreen)
        {
            switch (mode)
            {
                case ModePosGreenNegRed:
                    posIsGreen = true;
                    negIsGreen = false;
                    return;
                case ModeBothGreen:
                    posIsGreen = true;
                    negIsGreen = true;
                    return;
                case ModeBothRed:
                    posIsGreen = false;
                    negIsGreen = false;
                    return;
                case ModePosRedNegGreen:
                    posIsGreen = false;
                    negIsGreen = true;
                    return;
                default:
                    posIsGreen = false;
                    negIsGreen = false;
                    return;
            }
        }

        public static string BuildColorScaleMinFormula(string absoluteRangeAddress)
        {
            if (string.IsNullOrWhiteSpace(absoluteRangeAddress))
            {
                throw new ArgumentException("Range address is required.", nameof(absoluteRangeAddress));
            }
            return $"=MIN(-0.000000001,IFERROR(AGGREGATE(5,6,{absoluteRangeAddress}),0))";
        }

        public static string BuildColorScaleMaxFormula(string absoluteRangeAddress)
        {
            if (string.IsNullOrWhiteSpace(absoluteRangeAddress))
            {
                throw new ArgumentException("Range address is required.", nameof(absoluteRangeAddress));
            }
            return $"=MAX(0.000000001,IFERROR(AGGREGATE(4,6,{absoluteRangeAddress}),0))";
        }
    }
}
