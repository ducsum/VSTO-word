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
        public void UnderlineWidthAdjustments_ApplyTwoThirdsReductionToUnitLineAndPreserveMottoLine()
        {
            const float previousUnitAdjustment = 0.58f;
            float expectedUnitAdjustment = previousUnitAdjustment * (2f / 3f);

            // Motto underline ("Độc lập - Tự do - Hạnh phúc") must remain unchanged at 1.0f.
            Assert.That(
                DocumentTitleHeaderSpec.MottoUnderlineWidthAdjustment,
                Is.EqualTo(1.0f));

            // Shared unit underline coefficient used by both CreateTieuDe() and CreateTieuDeDonVi()
            // is reduced to exactly 2/3 of 0.58f (~0.3867f).
            Assert.That(
                DocumentTitleHeaderSpec.UnitUnderlineWidthAdjustment,
                Is.EqualTo(expectedUnitAdjustment).Within(0.0001f));

            float mottoLine = UnderlineLayoutCalculator.CalculateLineWidth(
                measuredTextWidthPoints: 163f,
                maximumCellWidthPoints: 222f,
                fraction: 1f,
                widthAdjustment: DocumentTitleHeaderSpec.MottoUnderlineWidthAdjustment);
            Assert.That(mottoLine, Is.EqualTo(163f).Within(0.001f));

            float previousUnitLine = UnderlineLayoutCalculator.CalculateLineWidth(
                measuredTextWidthPoints: 98f,
                maximumCellWidthPoints: 220f,
                fraction: 1f,
                widthAdjustment: previousUnitAdjustment);

            float newUnitLine = UnderlineLayoutCalculator.CalculateLineWidth(
                measuredTextWidthPoints: 98f,
                maximumCellWidthPoints: 220f,
                fraction: 1f,
                widthAdjustment: DocumentTitleHeaderSpec.UnitUnderlineWidthAdjustment);

            Assert.That(newUnitLine, Is.EqualTo(previousUnitLine * (2f / 3f)).Within(0.001f));
        }
    }
}
