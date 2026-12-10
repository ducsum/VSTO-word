using NUnit.Framework;
using WordFontConverterAddin.Features.DocumentTitle;

namespace WordFontConverterAddin.Tests.DocumentTitle
{
    [TestFixture]
    public class DocumentTitleHeaderSpecTests
    {
        [Test]
        public void UnitTitle_ContainsOnlyPhongKtcnWithSingleParagraph()
        {
            DocumentTitleHeaderSpec spec = DocumentTitleHeaderSpec.Unit;

            Assert.That(spec.ParagraphCount, Is.EqualTo(1));
            Assert.That(spec.Lines, Is.EqualTo(new[] { "PHÒNG KTCN" }));
            Assert.That(spec.BuildLeftCellText(), Is.EqualTo("PHÒNG KTCN"));
            Assert.That(spec.BuildLeftCellText(), Does.Not.Contain("\r"));
            Assert.That(spec.HasParentOrganizationLine, Is.False);
            Assert.That(spec.UnitTitleParagraphIndex, Is.EqualTo(1));
            Assert.That(spec.UnitFontSize, Is.EqualTo(13f));
            Assert.That(spec.UnitBold, Is.True);
        }

        [Test]
        public void StandardTitle_PreservesTwoOrganizationLinesAndSecondParagraphAnchor()
        {
            DocumentTitleHeaderSpec spec = DocumentTitleHeaderSpec.Standard;

            Assert.That(spec.ParagraphCount, Is.EqualTo(2));
            Assert.That(spec.Lines, Is.EqualTo(new[]
            {
                "TỔNG CỤC CÔNG NGHIỆP QUỐC PHÒNG",
                "NHÀ MÁY Z199"
            }));
            Assert.That(
                spec.BuildLeftCellText(),
                Is.EqualTo("TỔNG CỤC CÔNG NGHIỆP QUỐC PHÒNG\rNHÀ MÁY Z199"));
            Assert.That(spec.HasParentOrganizationLine, Is.True);
            Assert.That(spec.UnitTitleParagraphIndex, Is.EqualTo(2));
            Assert.That(spec.UnitFontSize, Is.EqualTo(13f));
            Assert.That(spec.UnitBold, Is.True);
        }

        [Test]
        public void UnderlineWidthAdjustments_PreservePr9RelativeProportionWithoutOvershoot()
        {
            // PR #9 approved 0.7f / 1.2f = 0.5833 relative ratio between the
            // unit underline and the motto underline. Under true 100%-scale
            // Word-native Point measurement, motto = 1.0f (exact text width)
            // and unit = 0.58f preserves PR #9's visual proportion without
            // extending 20% past the text.
            Assert.That(
                DocumentTitleHeaderSpec.MottoUnderlineWidthAdjustment,
                Is.EqualTo(1.0f));
            Assert.That(
                DocumentTitleHeaderSpec.UnitUnderlineWidthAdjustment,
                Is.EqualTo(0.58f));

            float mottoLine = UnderlineLayoutCalculator.CalculateLineWidth(
                measuredTextWidthPoints: 163f,
                maximumCellWidthPoints: 222f,
                fraction: 1f,
                widthAdjustment: DocumentTitleHeaderSpec.MottoUnderlineWidthAdjustment);
            Assert.That(mottoLine, Is.EqualTo(163f).Within(0.001f));

            float unitLine = UnderlineLayoutCalculator.CalculateLineWidth(
                measuredTextWidthPoints: 98f,
                maximumCellWidthPoints: 220f,
                fraction: 1f,
                widthAdjustment: DocumentTitleHeaderSpec.UnitUnderlineWidthAdjustment);
            Assert.That(unitLine, Is.EqualTo(56.84f).Within(0.01f));
            Assert.That(unitLine, Is.LessThan(98f));
        }
    }
}
