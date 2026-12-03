using System;
using System.Globalization;

namespace OkelyOffice.Core
{
    public struct BulletGeometry
    {
        public const double TrailingSpaceThresholdCm = 0.15;

        public double MarginToBulletCm { get; }
        public double BulletToTextCm { get; }

        public BulletGeometry(double marginToBulletCm, double bulletToTextCm)
        {
            MarginToBulletCm = Math.Max(0.0, Math.Round(marginToBulletCm, 4));
            BulletToTextCm = Math.Max(0.0, Math.Round(bulletToTextCm, 4));
        }

        public double MarkerPositionPt => GeometryHelpers.CmToPoints(MarginToBulletCm);
        public double TextPositionPt => GeometryHelpers.CmToPoints(MarginToBulletCm + BulletToTextCm);
        public double HangingIndentPt => -GeometryHelpers.CmToPoints(BulletToTextCm);

        /// <summary>
        /// Word/Outlook bullet trailing separator rule: gaps below 0.15 cm (including 0) use a trailing space;
        /// gaps at or above 0.15 cm use a trailing tab.
        /// </summary>
        public bool UsesTrailingSpace => BulletToTextCm < TrailingSpaceThresholdCm;

        public static BulletGeometry DefaultReset => new BulletGeometry(0.0, 0.10);

        public BulletGeometry AdjustMargin(double deltaCm)
        {
            return new BulletGeometry(Math.Max(0.0, MarginToBulletCm + deltaCm), BulletToTextCm);
        }

        public BulletGeometry AdjustGap(double deltaCm, double minGapCm = 0.0)
        {
            double floor = Math.Max(0.0, minGapCm);
            return new BulletGeometry(MarginToBulletCm, Math.Max(floor, BulletToTextCm + deltaCm));
        }

        public static BulletGeometry FromWordIndents(double leftIndentPt, double firstLineIndentPt)
        {
            // In Word/PowerPoint, hanging indent has negative FirstLineIndentPt.
            // Marker sits at LeftIndent + FirstLineIndent; wrapped text starts at LeftIndent.
            double gapPt = firstLineIndentPt < 0 ? -firstLineIndentPt : 0.0;
            double markerPt = Math.Max(0.0, leftIndentPt + firstLineIndentPt);
            return new BulletGeometry(
                GeometryHelpers.PointsToCm(markerPt),
                GeometryHelpers.PointsToCm(gapPt));
        }
    }

    public struct BoxMarginsCm
    {
        public double Top { get; }
        public double Bottom { get; }
        public double Left { get; }
        public double Right { get; }

        public BoxMarginsCm(double top, double bottom, double left, double right)
        {
            Top = Math.Max(0.0, Math.Round(top, 4));
            Bottom = Math.Max(0.0, Math.Round(bottom, 4));
            Left = Math.Max(0.0, Math.Round(left, 4));
            Right = Math.Max(0.0, Math.Round(right, 4));
        }

        public static BoxMarginsCm Uniform(double cm) => new BoxMarginsCm(cm, cm, cm, cm);
        public BoxMarginsCm IncrementTop(double deltaCm) => new BoxMarginsCm(Top + deltaCm, Bottom, Left, Right);
        public BoxMarginsCm IncrementBottom(double deltaCm) => new BoxMarginsCm(Top, Bottom + deltaCm, Left, Right);
        public BoxMarginsCm IncrementLeftRight(double deltaCm) => new BoxMarginsCm(Top, Bottom, Left + deltaCm, Right + deltaCm);
    }

    public static class GeometryHelpers
    {
        public const double PointsPerCm = 72.0 / 2.54;

        public static double CmToPoints(double cm)
        {
            return cm * PointsPerCm;
        }

        public static double PointsToCm(double points)
        {
            return points / PointsPerCm;
        }

        public static bool TryParseNonNegativeCm(string input, out double cm, out string error)
        {
            cm = 0;
            error = null;
            if (string.IsNullOrWhiteSpace(input))
            {
                error = "Please enter a non-negative value in centimetres.";
                return false;
            }
            string cleaned = input.Trim();
            if (cleaned.EndsWith("cm", StringComparison.OrdinalIgnoreCase))
            {
                cleaned = cleaned.Substring(0, cleaned.Length - 2).Trim();
            }
            if (!double.TryParse(cleaned, NumberStyles.Float, CultureInfo.InvariantCulture, out double value) &&
                !double.TryParse(cleaned, NumberStyles.Float, CultureInfo.CurrentCulture, out value))
            {
                error = $"'{input}' is not a valid number.";
                return false;
            }
            if (double.IsNaN(value) || double.IsInfinity(value))
            {
                error = "Value must be a finite number.";
                return false;
            }
            if (value < 0)
            {
                error = "Margin value cannot be negative.";
                return false;
            }
            if (value > 50.0)
            {
                error = "Margin value must be 50 cm or less.";
                return false;
            }
            cm = Math.Round(value, 4);
            return true;
        }
    }
}
