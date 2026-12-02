using OkelyOffice.Core;

namespace OkelyOffice.Tests
{
    public static class GeometryAndAlignmentTests
    {
        [Test]
        public static void CentimetresConvertAccuratelyAndRejectInvalidInputs()
        {
            Assert.AreNear(28.3465, GeometryHelpers.CmToPoints(1.0), 1e-3);
            Assert.AreNear(1.0, GeometryHelpers.PointsToCm(GeometryHelpers.CmToPoints(1.0)), 1e-6);

            Assert.IsTrue(GeometryHelpers.TryParseNonNegativeCm("0.05", out double val, out _));
            Assert.AreNear(0.05, val);

            Assert.IsTrue(GeometryHelpers.TryParseNonNegativeCm("0.25 cm", out double val2, out _));
            Assert.AreNear(0.25, val2);

            Assert.IsFalse(GeometryHelpers.TryParseNonNegativeCm("-0.01", out _, out string errNeg));
            Assert.Contains("negative", errNeg);

            Assert.IsFalse(GeometryHelpers.TryParseNonNegativeCm("abc", out _, out _));
            Assert.IsFalse(GeometryHelpers.TryParseNonNegativeCm("", out _, out _));
        }

        [Test]
        public static void BulletGeometryFloorsAtZeroAndPreservesIndependentDistance()
        {
            var g = BulletGeometry.DefaultReset;
            Assert.AreNear(0.0, g.MarginToBulletCm);
            Assert.AreNear(0.10, g.BulletToTextCm);

            g = g.AdjustMargin(0.10);
            Assert.AreNear(0.10, g.MarginToBulletCm);
            Assert.AreNear(0.10, g.BulletToTextCm);

            // Decrementing margin past zero floors at 0 while preserving gap
            g = g.AdjustMargin(-0.50);
            Assert.AreNear(0.0, g.MarginToBulletCm);
            Assert.AreNear(0.10, g.BulletToTextCm);

            // Adjusting gap preserves margin
            g = g.AdjustMargin(0.30).AdjustGap(0.10);
            Assert.AreNear(0.30, g.MarginToBulletCm);
            Assert.AreNear(0.20, g.BulletToTextCm);

            g = g.AdjustGap(-0.50);
            Assert.AreNear(0.30, g.MarginToBulletCm);
            Assert.AreNear(0.0, g.BulletToTextCm);

            // Wrapped line alignment math: TextPosition = Margin + Gap, Hanging = -Gap
            var g2 = new BulletGeometry(0.25, 0.40);
            Assert.AreNear(GeometryHelpers.CmToPoints(0.65), g2.TextPositionPt, 1e-4);
            Assert.AreNear(-GeometryHelpers.CmToPoints(0.40), g2.HangingIndentPt, 1e-4);
            var back = BulletGeometry.FromWordIndents(g2.TextPositionPt, g2.HangingIndentPt);
            Assert.AreNear(0.25, back.MarginToBulletCm, 1e-3);
            Assert.AreNear(0.40, back.BulletToTextCm, 1e-3);
        }

        [Test]
        public static void AlignmentCyclesMatchEachHostSpecification()
        {
            // Word: TopLeft stays fixed; Centre cycles M->B->T; TopRight cycles T->M->B
            var word = new AlignmentCycleEngine(OfficeHostKind.Word);
            Assert.AreEqual(VerticalAlign.Top, word.Next(AlignmentButtonKind.TopLeft, "sel1").Vertical);
            Assert.AreEqual(VerticalAlign.Top, word.Next(AlignmentButtonKind.TopLeft, "sel1").Vertical);

            Assert.AreEqual(VerticalAlign.Middle, word.Next(AlignmentButtonKind.Centre, "sel1").Vertical);
            Assert.AreEqual(VerticalAlign.Bottom, word.Next(AlignmentButtonKind.Centre, "sel1").Vertical);
            Assert.AreEqual(VerticalAlign.Top, word.Next(AlignmentButtonKind.Centre, "sel1").Vertical);
            Assert.AreEqual(VerticalAlign.Middle, word.Next(AlignmentButtonKind.Centre, "sel1").Vertical);

            Assert.AreEqual(VerticalAlign.Top, word.Next(AlignmentButtonKind.TopRight, "sel1").Vertical);
            Assert.AreEqual(VerticalAlign.Middle, word.Next(AlignmentButtonKind.TopRight, "sel1").Vertical);
            Assert.AreEqual(VerticalAlign.Bottom, word.Next(AlignmentButtonKind.TopRight, "sel1").Vertical);

            // PowerPoint & Excel: TopLeft ALSO cycles T->M->B
            var ppt = new AlignmentCycleEngine(OfficeHostKind.PowerPoint);
            Assert.AreEqual(VerticalAlign.Top, ppt.Next(AlignmentButtonKind.TopLeft, "tbl1").Vertical);
            Assert.AreEqual(VerticalAlign.Middle, ppt.Next(AlignmentButtonKind.TopLeft, "tbl1").Vertical);
            Assert.AreEqual(VerticalAlign.Bottom, ppt.Next(AlignmentButtonKind.TopLeft, "tbl1").Vertical);

            // Fresh selection resets cycle
            Assert.AreEqual(VerticalAlign.Top, ppt.Next(AlignmentButtonKind.TopLeft, "tbl2").Vertical);

            // Outlook: all three fixed, never cycle
            var ol = new AlignmentCycleEngine(OfficeHostKind.Outlook);
            Assert.AreEqual(VerticalAlign.Top, ol.Next(AlignmentButtonKind.TopLeft, "c1").Vertical);
            Assert.AreEqual(VerticalAlign.Top, ol.Next(AlignmentButtonKind.TopLeft, "c1").Vertical);
            Assert.AreEqual(VerticalAlign.Middle, ol.Next(AlignmentButtonKind.Centre, "c1").Vertical);
            Assert.AreEqual(VerticalAlign.Middle, ol.Next(AlignmentButtonKind.Centre, "c1").Vertical);
            Assert.AreEqual(VerticalAlign.Top, ol.Next(AlignmentButtonKind.TopRight, "c1").Vertical);
            Assert.AreEqual(VerticalAlign.Top, ol.Next(AlignmentButtonKind.TopRight, "c1").Vertical);
        }
    }
}
