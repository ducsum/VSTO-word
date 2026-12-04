using NUnit.Framework;
using WordFontConverterAddin.Features.DocumentTitle;

namespace WordFontConverterAddin.Tests
{
    [TestFixture]
    public class UnderlineLayoutCalculatorTests
    {
        [TestCase(0f, 100f, 1f, 1f)]
        [TestCase(100f, 0f, 1f, 1f)]
        [TestCase(float.NaN, 100f, 1f, 1f)]
        [TestCase(100f, float.PositiveInfinity, 1f, 1f)]
        [TestCase(100f, 100f, 0f, 1f)]
        [TestCase(100f, 100f, 1f, 0f)]
        public void CalculateLineWidth_InvalidGeometry_ReturnsZero(
            float textWidth, float cellWidth, float fraction, float adjustment)
        {
            Assert.That(
                UnderlineLayoutCalculator.CalculateLineWidth(
                    textWidth, cellWidth, fraction, adjustment),
                Is.EqualTo(0f));
        }

        [Test]
        public void CalculateLineWidth_ClampsToUsableCellWidth()
        {
            var result = UnderlineLayoutCalculator.CalculateLineWidth(
                measuredTextWidthPoints: 200f,
                maximumCellWidthPoints: 120f,
                fraction: 1f,
                widthAdjustment: 1f);

            Assert.That(result, Is.EqualTo(120f));
        }

        [Test]
        public void CalculateLineWidth_AppliesRequestedFraction()
        {
            var result = UnderlineLayoutCalculator.CalculateLineWidth(
                measuredTextWidthPoints: 150f,
                maximumCellWidthPoints: 200f,
                fraction: 2f / 3f,
                widthAdjustment: 1f);

            Assert.That(result, Is.EqualTo(100f).Within(0.001f));
        }

        [Test]
        public void CalculateLineWidth_InsetShortensBothEndsByRequestedAmount()
        {
            var result = UnderlineLayoutCalculator.CalculateLineWidth(
                200f, 250f, 1f, 1f, 7.086614f);

            Assert.That(result, Is.EqualTo(185.82677f).Within(0.001f));
        }

        [Test]
        public void CalculateLineWidth_ReturnsZeroWhenInsetsConsumeLine()
        {
            var result = UnderlineLayoutCalculator.CalculateLineWidth(
                10f, 100f, 1f, 1f, 5f);

            Assert.That(result, Is.EqualTo(0f));
        }
    }
}