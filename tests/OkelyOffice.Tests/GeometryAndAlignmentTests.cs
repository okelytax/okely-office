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
        public static void BulletGeometryFloorsTrailingSpaceThresholdAndIndentsWorkCorrectly()
        {
            var g = BulletGeometry.DefaultReset;
            Assert.AreNear(0.0, g.MarginToBulletCm);
            Assert.AreNear(0.10, g.BulletToTextCm);
            Assert.IsTrue(g.UsesTrailingSpace); // < 0.15 cm uses trailing space (Q30)

            g = g.AdjustMargin(0.10);
            Assert.AreNear(0.10, g.MarginToBulletCm);
            Assert.AreNear(0.10, g.BulletToTextCm);

            // Decrementing margin past zero floors at 0 while preserving gap
            g = g.AdjustMargin(-0.50);
            Assert.AreNear(0.0, g.MarginToBulletCm);
            Assert.AreNear(0.10, g.BulletToTextCm);

            // Adjusting gap >= 0.15 cm switches to trailing tab
            g = g.AdjustMargin(0.30).AdjustGap(0.10);
            Assert.AreNear(0.30, g.MarginToBulletCm);
            Assert.AreNear(0.20, g.BulletToTextCm);
            Assert.IsFalse(g.UsesTrailingSpace);

            // Word/Outlook B>T floor at 0.10 cm vs PowerPoint floor at 0.0 cm
            var wordGap = g.AdjustGap(-0.50, minGapCm: 0.10);
            Assert.AreNear(0.10, wordGap.BulletToTextCm);

            var pptGap = g.AdjustGap(-0.50, minGapCm: 0.0);
            Assert.AreNear(0.0, pptGap.BulletToTextCm);

            // Wrapped line alignment math: TextPosition = Margin + Gap, Hanging = -Gap
            var g2 = new BulletGeometry(0.25, 0.40);
            Assert.AreNear(GeometryHelpers.CmToPoints(0.65), g2.TextPositionPt, 1e-4);
            Assert.AreNear(-GeometryHelpers.CmToPoints(0.40), g2.HangingIndentPt, 1e-4);
            var back = BulletGeometry.FromWordIndents(g2.TextPositionPt, g2.HangingIndentPt);
            Assert.AreNear(0.25, back.MarginToBulletCm, 1e-3);
            Assert.AreNear(0.40, back.BulletToTextCm, 1e-3);
        }

        [Test]
        public static void AlignmentCyclesMatchEachHostSpecificationIncludingMixedLiveState()
        {
            // Word (Q33): all three buttons cycle Top -> Middle -> Bottom -> Top; mixed selection starts at Top
            var word = new AlignmentCycleEngine(OfficeHostKind.Word);
            Assert.AreEqual(VerticalAlign.Top, word.Next(AlignmentButtonKind.TopLeft, "sel1", null, inspectLiveState: true).Vertical);
            Assert.AreEqual(VerticalAlign.Middle, word.Next(AlignmentButtonKind.TopLeft, "sel1", VerticalAlign.Top, inspectLiveState: true, currentMatchesHorizontal: true).Vertical);
            Assert.AreEqual(VerticalAlign.Bottom, word.Next(AlignmentButtonKind.TopLeft, "sel1", VerticalAlign.Middle, inspectLiveState: true, currentMatchesHorizontal: true).Vertical);
            Assert.AreEqual(VerticalAlign.Top, word.Next(AlignmentButtonKind.TopLeft, "sel1", VerticalAlign.Bottom, inspectLiveState: true, currentMatchesHorizontal: true).Vertical);

            // Word mixed selection on Centre starts at Top
            Assert.AreEqual(VerticalAlign.Top, word.Next(AlignmentButtonKind.Centre, "selMixed", null, inspectLiveState: true).Vertical);

            // PowerPoint (Q39): mixed selection starts at button anchor (Top for TopLeft, Middle for Centre); uniform advances T->M->B->T
            var ppt = new AlignmentCycleEngine(OfficeHostKind.PowerPoint);
            Assert.AreEqual(VerticalAlign.Top, ppt.Next(AlignmentButtonKind.TopLeft, "tbl1", null, inspectLiveState: true).Vertical);
            Assert.AreEqual(VerticalAlign.Middle, ppt.Next(AlignmentButtonKind.TopLeft, "tbl1", VerticalAlign.Top, inspectLiveState: true, currentMatchesHorizontal: true).Vertical);
            Assert.AreEqual(VerticalAlign.Bottom, ppt.Next(AlignmentButtonKind.TopLeft, "tbl1", VerticalAlign.Middle, inspectLiveState: true, currentMatchesHorizontal: true).Vertical);
            Assert.AreEqual(VerticalAlign.Middle, ppt.Next(AlignmentButtonKind.Centre, "tblMixed", null, inspectLiveState: true).Vertical);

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
