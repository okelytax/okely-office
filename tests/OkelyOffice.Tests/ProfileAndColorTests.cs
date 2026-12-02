using System;
using System.Drawing;
using OkelyOffice.Core;

namespace OkelyOffice.Tests
{
    public static class ProfileAndColorTests
    {
        [Test]
        public static void NeutralPaletteValidatesAndCoversAllNineSwatches()
        {
            var pal = ColorPalette.CreateNeutralDefault();
            Assert.AreEqual(0, pal.Validate().Count);
            foreach (SwatchKind kind in Enum.GetValues(typeof(SwatchKind)))
            {
                Color c = pal.GetColor(kind);
                int ole = ColorPalette.ToOleColor(c);
                Color roundTrip = ColorPalette.FromOleColor(ole);
                Assert.AreEqual(c.R, roundTrip.R);
                Assert.AreEqual(c.G, roundTrip.G);
                Assert.AreEqual(c.B, roundTrip.B);
            }
        }

        [Test]
        public static void DarkAndLightFillChooseHighContrastText()
        {
            var pal = ColorPalette.CreateNeutralDefault();
            var darkResult = pal.ResolveApplication(SwatchKind.Primary, applyText: true, applyFill: true);
            Assert.IsTrue(darkResult.Applied);
            Assert.IsTrue(ColorPalette.ContrastRatio(darkResult.FillColor.Value, darkResult.TextColor.Value) >= 4.5);
            Assert.AreEqual(Color.FromArgb(255, 255, 255), darkResult.TextColor.Value);

            var lightResult = pal.ResolveApplication(SwatchKind.Highlight, applyText: true, applyFill: true);
            Assert.IsTrue(lightResult.Applied);
            Assert.IsTrue(ColorPalette.ContrastRatio(lightResult.FillColor.Value, lightResult.TextColor.Value) >= 4.5);
            Assert.AreEqual(pal.GetColor(SwatchKind.Ink), lightResult.TextColor.Value);
        }

        [Test]
        public static void IndependentTextFillModesAndBothOffHandledCorrectly()
        {
            var pal = ColorPalette.CreateNeutralDefault();

            var neither = pal.ResolveApplication(SwatchKind.Accent, applyText: false, applyFill: false);
            Assert.IsFalse(neither.Applied);
            Assert.Contains("Text", neither.Message);

            var fillOnly = pal.ResolveApplication(SwatchKind.Accent, applyText: false, applyFill: true);
            Assert.IsTrue(fillOnly.Applied);
            Assert.IsTrue(fillOnly.FillColor.HasValue);
            Assert.IsFalse(fillOnly.TextColor.HasValue);

            var textOnly = pal.ResolveApplication(SwatchKind.Positive, applyText: true, applyFill: false);
            Assert.IsTrue(textOnly.Applied);
            Assert.IsTrue(textOnly.TextColor.HasValue);
            Assert.IsFalse(textOnly.FillColor.HasValue);
        }

        [Test]
        public static void ValidAndInvalidExternalProfileJsonHandledSafely()
        {
            string validJson = @"{
                ""label"": ""Neutral Team Profile"",
                ""defaultCurrencySymbol"": ""£"",
                ""preferredFontFamily"": ""Segoe UI"",
                ""preferredBodyFontSizePt"": 10.5,
                ""palette"": { ""primary"": ""#123456"", ""accent"": ""#234567"" },
                ""bulletPreset"": { ""marginToBulletCm"": 0.25, ""bulletToTextCm"": 0.35 }
            }";
            var valid = ProfileConfig.ParseJson(validJson);
            Assert.IsTrue(valid.IsExternalProfileLoaded);
            Assert.IsTrue(valid.HasValidBulletPreset);
            Assert.AreEqual("£", valid.DefaultCurrencySymbol);
            Assert.AreEqual("#123456", valid.Palette.Primary);
            Assert.AreNear(0.25, valid.BulletPreset.MarginToBulletCm);

            string invalidJson = @"{
                ""palette"": { ""primary"": ""not-a-color"" },
                ""bulletPreset"": { ""marginToBulletCm"": -0.5, ""bulletToTextCm"": 0.1 }
            }";
            var invalid = ProfileConfig.ParseJson(invalidJson);
            Assert.IsFalse(invalid.IsExternalProfileLoaded);
            Assert.IsFalse(invalid.HasBrandProfile);
            Assert.IsFalse(invalid.HasValidBulletPreset);
            Assert.IsTrue(invalid.ValidationErrors.Count >= 2);
            // Defaults remain intact and usable!
            Assert.AreEqual("#1E3A5F", invalid.Palette.Primary);
            Assert.IsFalse(ProfileConfig.CreateDefault().HasBrandProfile);
        }

        [Test]
        public static void OfficeProfileIniParsesValidSchemaAndRejectsBadSchema()
        {
            string validIni = @"
Schema=1
ProfileLabel=Custom Theme
Label.primary=Navy
Label.accent=Steel
Colour.primary=112233
Colour.accent=#445566
Colour.positive=008000
Colour.negative=CC0000
BulletIndentCm=0.50
MailFont=Calibri
MailFontSize=10.5
TableHeader=112233
TableHeaderText=FFFFFF
TableGrid=CCCCCC
ApprovalGreeting=Hello team
ApprovalBccPlaceholder=donotsend
";
            var parsed = ProfileConfig.ParseIni(validIni);
            Assert.IsTrue(parsed.HasBrandProfile);
            Assert.AreEqual("Custom Theme", parsed.Label);
            Assert.AreEqual("Navy", parsed.GetSwatchLabel(SwatchKind.Primary));
            Assert.AreEqual("#112233", parsed.Palette.Primary);
            Assert.AreEqual("#445566", parsed.Palette.Accent);
            Assert.IsTrue(parsed.HasValidBulletPreset);
            Assert.AreNear(0.0, parsed.BulletPreset.MarginToBulletCm);
            Assert.AreNear(0.50, parsed.BulletPreset.BulletToTextCm);
            Assert.AreEqual("Calibri", parsed.PreferredFontFamily);
            Assert.AreNear(10.5, parsed.PreferredBodyFontSizePt.Value);
            Assert.AreEqual("Hello team", parsed.ApprovalGreeting);
            Assert.AreEqual("donotsend", parsed.ApprovalBccPlaceholder);

            var badSchema = ProfileConfig.ParseIni("Schema=99\r\nProfileLabel=Bad\r\nColour.primary=ZZZZZZ\r\n");
            Assert.IsFalse(badSchema.HasBrandProfile);
            Assert.IsTrue(badSchema.ValidationErrors.Count >= 2);
        }
    }
}
