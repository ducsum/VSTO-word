using NUnit.Framework;
using WordFontConverterAddin.Features.Typography;

namespace WordFontConverterAddin.Tests.Typography
{
    [TestFixture]
    public class ParagraphSpacingValueParserTests
    {
        [TestCase("15", 13.8f)]
        [TestCase("3", 12.36f)]
        [TestCase("05", 12.6f)]
        [TestCase("0", 12f)]
        [TestCase("99", 23.88f)]
        [TestCase(" 15 ", 13.8f)]
        public void TryParseSuffixToPoints_ConvertsLegacySuffix(string input, float expected)
        {
            float actual;
            Assert.That(ParagraphSpacingValueParser.TryParseSuffixToPoints(input, out actual), Is.True);
            Assert.That(actual, Is.EqualTo(expected).Within(0.0001f));
        }

        [TestCase(null)]
        [TestCase("")]
        [TestCase(" ")]
        [TestCase("100")]
        [TestCase("-1")]
        [TestCase("1.5")]
        [TestCase("a1")]
        [TestCase("１２")]
        public void TryParseSuffixToPoints_RejectsInvalidInput(string input)
        {
            float actual;
            Assert.That(ParagraphSpacingValueParser.TryParseSuffixToPoints(input, out actual), Is.False);
            Assert.That(actual, Is.EqualTo(0f));
        }
    }
}
