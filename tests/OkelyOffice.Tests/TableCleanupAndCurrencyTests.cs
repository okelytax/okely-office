using OkelyOffice.Core;

namespace OkelyOffice.Tests
{
    public static class TableCleanupAndCurrencyTests
    {
        [Test]
        public static void TableCleanupTrimsLeadingWhitespaceAndIsIdempotent()
        {
            string dirty = "  \t\u00A0\u200B  Revenue total  \r\n   \u00A0Line 2";
            string pass1 = TableCleanupLogic.CleanMultiLineCellText(dirty);
            string pass2 = TableCleanupLogic.CleanMultiLineCellText(pass1);

            Assert.AreEqual("Revenue total  \r\nLine 2", pass1);
            Assert.AreEqual(pass1, pass2);
        }

        [Test]
        public static void CurrencyAmountConverterUsesAwayFromZeroAndSkipsDatesIdsContextAndScaledTokens()
        {
            // Q14: Midpoint rounding away from zero ($1,250,000 -> $1.3m at 1 dp, NOT $1.2m Banker's rounding)
            Assert.AreEqual("$1.3m", CurrencyAmountConverter.FormatScaledNumericValue(1_250_000m, AmountScaleUnit.M, 1, "$"));
            Assert.AreEqual("-$1.3m", CurrencyAmountConverter.FormatScaledNumericValue(-1_250_000m, AmountScaleUnit.M, 1, "$"));

            string sample =
                "On 2026-01-15, Invoice $100000 and Ref: $200000, account 001245 had revenue of $1,250,000, " +
                "expense of ($450,000), growth of 12.5%, prior scaled $2.5m, " +
                "colon-adjacent :$500000, and plain count 500000.";

            var preview = CurrencyAmountConverter.PreviewTextConversion(sample, AmountScaleUnit.M, 2);
            Assert.AreEqual(2, preview.ConvertedCount);
            Assert.IsTrue(preview.SkippedCount >= 6);
            Assert.Contains("$1.25m", preview.ResultText);
            Assert.Contains("($0.45m)", preview.ResultText);
            Assert.Contains("Invoice $100000", preview.ResultText);
            Assert.Contains("Ref: $200000", preview.ResultText);
            Assert.Contains(":$500000", preview.ResultText);
            Assert.Contains("2026-01-15", preview.ResultText);
            Assert.Contains("001245", preview.ResultText);
            Assert.Contains("12.5%", preview.ResultText);
            Assert.Contains("$2.5m", preview.ResultText);
            Assert.Contains("500000", preview.ResultText);
        }
    }
}
