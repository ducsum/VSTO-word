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
                measuredWidth, cellWidth, fraction, adjustment);

            Assert.That(actual, Is.EqualTo(expected).Within(0.001f));
            Assert.That(actual, Is.LessThanOrEqualTo(cellWidth));
        }

        [Test]
        public void CalculateLineWidth_ClampsFractionAboveOne()
        {
            float actual = UnderlineLayoutCalculator.CalculateLineWidth(
                100f, 200f, 1.5f, 1f);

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
                measuredWidth, cellWidth, fraction, adjustment);

            Assert.That(actual, Is.EqualTo(0f));
        }

        [Test]
        public void CalculateLineWidth_RejectsOverflowToInfinity()
        {
            float actual = UnderlineLayoutCalculator.CalculateLineWidth(
                float.MaxValue, float.MaxValue, 1f, float.MaxValue);

            Assert.That(actual, Is.EqualTo(0f));
        }
    }
}