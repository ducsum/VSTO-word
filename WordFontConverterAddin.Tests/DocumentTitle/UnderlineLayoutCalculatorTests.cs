using NUnit.Framework;
using WordFontConverterAddin.Features.DocumentTitle;

namespace WordFontConverterAddin.Tests.DocumentTitle
{
    [TestFixture]
    public class UnderlineLayoutCalculatorTests
    {
        [TestCase(180f, 150f, 1f, 1.22f, 150f)]
        [TestCase(180f, 150f, 2f / 3f, 1f, 120f)]
        [TestCase(100f, 150f, 1f, 1f, 100f)]
        public void CalculateLineWidth_ReturnsWidthWithinCell(
            float measuredWidth, float cellWidth, float fraction,
            float adjustment, float expected)
        {
            float actual = UnderlineLayoutCalculator.CalculateLineWidth(
                measuredWidth, cellWidth, fraction, adjustment, 0f);

            Assert.That(actual, Is.EqualTo(expected).Within(0.001f));
            Assert.That(actual, Is.LessThanOrEqualTo(cellWidth));
        }

        [Test]
        public void CalculateLineWidth_InsetShortensBothEndsByRequestedAmount()
        {
            float actual = UnderlineLayoutCalculator.CalculateLineWidth(
                200f, 250f, 1f, 1f, 7.0866f); // 2.5 mm per side.

            Assert.That(actual, Is.EqualTo(185.8268f).Within(0.001f));
        }

        [Test]
        public void CalculateLineWidth_ReturnsZeroWhenInsetsConsumeTheLine()
        {
            float actual = UnderlineLayoutCalculator.CalculateLineWidth(
                10f, 100f, 1f, 1f, 5f);

            Assert.That(actual, Is.EqualTo(0f));
        }

        [Test]
        public void CalculateLineWidth_ClampsFractionAboveOne()
        {
            float actual = UnderlineLayoutCalculator.CalculateLineWidth(
                100f, 200f, 1.5f, 1f, 0f);

            Assert.That(actual, Is.EqualTo(100f).Within(0.001f));
        }

        [TestCase(0f, 150f, 1f, 1f)]
        [TestCase(100f, 0f, 1f, 1f)]
        [TestCase(100f, 150f, 0f, 1f)]
        [TestCase(100f, 150f, 1f, 0f)]
        [TestCase(float.NaN, 150f, 1f, 1f)]
        [TestCase(float.PositiveInfinity, 150f, 1f, 1f)]
        [TestCase(100f, float.PositiveInfinity, 1f, 1f)]
        public void CalculateLineWidth_InvalidGeometryReturnsZero(
            float measuredWidth, float cellWidth, float fraction, float adjustment)
        {
            float actual = UnderlineLayoutCalculator.CalculateLineWidth(
                measuredWidth, cellWidth, fraction, adjustment, 0f);

            Assert.That(actual, Is.EqualTo(0f));
        }

        [Test]
        public void CalculateLineWidth_RejectsOverflowToInfinity()
        {
            float actual = UnderlineLayoutCalculator.CalculateLineWidth(
                float.MaxValue, float.MaxValue, 1f, float.MaxValue, 0f);

            Assert.That(actual, Is.EqualTo(0f));
        }

        [Test]
        public void TryCalculateRangeWidthFromPositions_ReturnsExactWidthForSingleLine()
        {
            bool ok = UnderlineLayoutCalculator.TryCalculateRangeWidthFromPositions(
                startHorizontalPoints: 112.5f,
                endHorizontalPoints: 212.5f,
                startVerticalPoints: 72f,
                endVerticalPoints: 72f,
                out float widthPoints);

            Assert.That(ok, Is.True);
            Assert.That(widthPoints, Is.EqualTo(100f).Within(0.001f));
        }

        [Test]
        public void TryCalculateRangeWidthFromPositions_RejectsWrappedMultiLineRange()
        {
            bool ok = UnderlineLayoutCalculator.TryCalculateRangeWidthFromPositions(
                startHorizontalPoints: 100f,
                endHorizontalPoints: 180f,
                startVerticalPoints: 72f,
                endVerticalPoints: 88f,
                out float widthPoints);

            Assert.That(ok, Is.False);
            Assert.That(widthPoints, Is.EqualTo(0f));
        }

        [TestCase(-1f, 150f, 72f, 72f)]
        [TestCase(100f, -1f, 72f, 72f)]
        [TestCase(100f, 150f, -1f, 72f)]
        [TestCase(100f, 150f, 72f, -1f)]
        [TestCase(150f, 150f, 72f, 72f)]
        [TestCase(160f, 150f, 72f, 72f)]
        [TestCase(float.NaN, 150f, 72f, 72f)]
        [TestCase(9999999f, 150f, 72f, 72f)]
        [TestCase(100f, 9999999f, 72f, 72f)]
        [TestCase(100f, 150f, 9999999f, 72f)]
        public void TryCalculateRangeWidthFromPositions_RejectsInvalidPositions(
            float startX, float endX, float startY, float endY)
        {
            bool ok = UnderlineLayoutCalculator.TryCalculateRangeWidthFromPositions(
                startX, endX, startY, endY, out float widthPoints);

            Assert.That(ok, Is.False);
            Assert.That(widthPoints, Is.EqualTo(0f));
        }

        [TestCase(160, 96f, 100f, 120f)]
        [TestCase(200, 120f, 100f, 120f)]
        [TestCase(240, 144f, 100f, 120f)]
        [TestCase(320, 192f, 100f, 120f)]
        public void ConvertScreenPixelsToPoints_ProducesIdenticalPointsAcrossMonitorDpis(
            int screenPixels, float monitorDpiX, float zoomPercentage, float expectedPoints)
        {
            float actual = UnderlineLayoutCalculator.ConvertScreenPixelsToPoints(
                screenPixels, monitorDpiX, zoomPercentage);

            Assert.That(actual, Is.EqualTo(expectedPoints).Within(0.001f));
        }

        [TestCase(120, 96f, 75f, 120f)]
        [TestCase(160, 96f, 100f, 120f)]
        [TestCase(200, 96f, 125f, 120f)]
        [TestCase(300, 120f, 150f, 120f)]
        public void ConvertScreenPixelsToPoints_NormalizesZoomAndDpiToIdenticalPoints(
            int screenPixels, float monitorDpiX, float zoomPercentage, float expectedPoints)
        {
            float actual = UnderlineLayoutCalculator.ConvertScreenPixelsToPoints(
                screenPixels, monitorDpiX, zoomPercentage);

            Assert.That(actual, Is.EqualTo(expectedPoints).Within(0.001f));
        }

        [Test]
        public void ConvertScreenPixelsToPoints_PreservesPr9UnderlineWidthsAcrossMonitors()
        {
            // Simulated 100 pt "NHÀ MÁY Z199" and 165 pt "Độc lập - Tự do - Hạnh phúc"
            // across a 125% (120 DPI) 24-inch monitor and a 100% (96 DPI) 19-inch monitor.
            float monitor24UnitTextPt = UnderlineLayoutCalculator.ConvertScreenPixelsToPoints(167, 120f, 100f);
            float monitor19UnitTextPt = UnderlineLayoutCalculator.ConvertScreenPixelsToPoints(133, 96f, 100f);

            float monitor24UnitLine = UnderlineLayoutCalculator.CalculateLineWidth(
                monitor24UnitTextPt, 220f, fraction: 1f, widthAdjustment: 0.7f);
            float monitor19UnitLine = UnderlineLayoutCalculator.CalculateLineWidth(
                monitor19UnitTextPt, 220f, fraction: 1f, widthAdjustment: 0.7f);

            Assert.That(monitor19UnitLine, Is.EqualTo(monitor24UnitLine).Within(0.5f));

            float monitor24MottoTextPt = UnderlineLayoutCalculator.ConvertScreenPixelsToPoints(275, 120f, 100f);
            float monitor19MottoTextPt = UnderlineLayoutCalculator.ConvertScreenPixelsToPoints(220, 96f, 100f);

            float monitor24MottoLine = UnderlineLayoutCalculator.CalculateLineWidth(
                monitor24MottoTextPt, 222f, fraction: 1f, widthAdjustment: 1.2f);
            float monitor19MottoLine = UnderlineLayoutCalculator.CalculateLineWidth(
                monitor19MottoTextPt, 222f, fraction: 1f, widthAdjustment: 1.2f);

            Assert.That(monitor19MottoLine, Is.EqualTo(monitor24MottoLine).Within(0.5f));
        }

        [TestCase(0, 96f, 100f, 0f)]
        [TestCase(-10, 96f, 100f, 0f)]
        [TestCase(160, 0f, 100f, 120f)]
        [TestCase(160, float.NaN, 100f, 120f)]
        [TestCase(160, 96f, 0f, 120f)]
        public void ConvertScreenPixelsToPoints_HandlesInvalidInputsSafely(
            int screenPixels, float monitorDpiX, float zoomPercentage, float expectedPoints)
        {
            float actual = UnderlineLayoutCalculator.ConvertScreenPixelsToPoints(
                screenPixels, monitorDpiX, zoomPercentage);

            Assert.That(actual, Is.EqualTo(expectedPoints).Within(0.001f));
        }
    }
}