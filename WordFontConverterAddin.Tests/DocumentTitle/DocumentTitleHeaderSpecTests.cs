using NUnit.Framework;
using WordFontConverterAddin.Features.DocumentTitle;

namespace WordFontConverterAddin.Tests.DocumentTitle
{
    [TestFixture]
    public class DocumentTitleHeaderSpecTests
    {
        [Test]
        public void UnitTitle_ContainsTwoLinesNhaMayZ199AndPhongKtcnWithoutDocNumberOrVv()
        {
            DocumentTitleHeaderSpec spec = DocumentTitleHeaderSpec.Unit;

            Assert.That(spec.ParagraphCount, Is.EqualTo(2));
            Assert.That(spec.Lines, Is.EqualTo(new[]
            {
                "NHÀ MÁY Z199",
                "PHÒNG KTCN"
            }));

            string cellText = spec.BuildLeftCellText();
            Assert.That(cellText, Is.EqualTo("NHÀ MÁY Z199\rPHÒNG KTCN"));
            Assert.That(cellText, Does.Not.Contain("TỔNG CỤC"));

            // Line 1: NHÀ MÁY Z199 — TNR 13, regular weight.
            Assert.That(spec.FirstLineFontSize, Is.EqualTo(13f));
            Assert.That(spec.FirstLineBold, Is.False);
            Assert.That(spec.FirstLineScaling, Is.EqualTo(100));
            Assert.That(spec.FirstLineSpacing, Is.EqualTo(0f));

            // Line 2: PHÒNG KTCN — TNR 13, bold, underline anchored to paragraph 2.
            Assert.That(spec.UnitFontSize, Is.EqualTo(13f));
            Assert.That(spec.UnitBold, Is.True);
            Assert.That(spec.UnitTitleParagraphIndex, Is.EqualTo(2));

            // Lower row: no Số / V/v on the left; date line preserved on the right.
            Assert.That(spec.IncludeDocumentNumberAndSubject, Is.False);
            Assert.That(spec.IncludeDateLine, Is.True);
        }

        [Test]
        public void StandardTitle_PreservesTwoOrganizationLinesDocNumberVvAndDateLine()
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
            Assert.That(spec.FirstLineFontSize, Is.EqualTo(13f));
            Assert.That(spec.FirstLineBold, Is.False);
            Assert.That(spec.FirstLineScaling, Is.EqualTo(90));
            Assert.That(spec.FirstLineSpacing, Is.EqualTo(-1f));
            Assert.That(spec.UnitTitleParagraphIndex, Is.EqualTo(2));
            Assert.That(spec.UnitFontSize, Is.EqualTo(13f));
            Assert.That(spec.UnitBold, Is.True);
            Assert.That(spec.IncludeDocumentNumberAndSubject, Is.True);
            Assert.That(spec.IncludeDateLine, Is.True);
        }

        [Test]
        public void UnderlineWidthAdjustments_PreservePr9RelativeProportionWithoutOvershoot()
        {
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
