using NUnit.Framework;
using WordFontConverterAddin.Features.TextConversion;

namespace WordFontConverterAddin.Tests.TextConversion
{
    [TestFixture]
    public class MeasurementConverterTests
    {
        [TestCase(0f, 0f)]
        [TestCase(1f, 2.83465f)]
        [TestCase(10f, 28.3465f)]
        [TestCase(25.4f, 72.00011f)]
        [TestCase(-10f, -28.3465f)]
        public void MillimetersToPoints_UsesEstablishedConversionFactor(float input, float expected)
        {
            Assert.That(MeasurementConverter.MmToPoint(input),
                Is.EqualTo(expected).Within(0.0002f));
        }

        [TestCase(0f, 0f)]
        [TestCase(1f, 28.3465f)]
        [TestCase(2.54f, 72.00011f)]
        [TestCase(-1f, -28.3465f)]
        public void CentimetersToPoints_UsesEstablishedConversionFactor(float input, float expected)
        {
            Assert.That(MeasurementConverter.CmToPoint(input),
                Is.EqualTo(expected).Within(0.0002f));
        }

        [Test]
        public void OneCentimeter_EqualsTenMillimeters()
        {
            Assert.That(MeasurementConverter.CmToPoint(1f),
                Is.EqualTo(MeasurementConverter.MmToPoint(10f)).Within(0.0001f));
        }

        [Test]
        public void Conversion_IsLinear()
        {
            Assert.That(MeasurementConverter.MmToPoint(20f),
                Is.EqualTo(MeasurementConverter.MmToPoint(10f) * 2f).Within(0.0001f));
        }
    }
}
