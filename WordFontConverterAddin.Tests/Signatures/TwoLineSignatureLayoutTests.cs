using NUnit.Framework;
using WordFontConverterAddin.Features.Signatures;

namespace WordFontConverterAddin.Tests.Signatures
{
    [TestFixture]
    public class TwoLineSignatureLayoutTests
    {
        [Test]
        public void DefaultLayout_PreservesFiveBlankParagraphs()
        {
            var layout = TwoLineSignatureLayout.Create("TRƯỞNG PHÒNG", "Thượng tá Nguyễn Văn A");

            Assert.That(layout.Text,
                Is.EqualTo("TRƯỞNG PHÒNG\r\r\r\r\r\rThượng tá Nguyễn Văn A"));
            Assert.That(layout.Text.Substring(layout.TitleLength,
                TwoLineSignatureLayout.BlankParagraphCount + 1),
                Is.EqualTo("\r\r\r\r\r\r"));
            Assert.That(layout.NameStart, Is.EqualTo(layout.TitleLength + 6));
        }

        [Test]
        public void Create_NormalizesCrLfAndLfToWordParagraphMarks()
        {
            var layout = TwoLineSignatureLayout.Create("Dòng 1\r\nDòng 2\nDòng 3", "Tên\r\nngười ký");

            Assert.That(layout.NormalizedTitle, Is.EqualTo("Dòng 1\rDòng 2\rDòng 3"));
            Assert.That(layout.NormalizedName, Is.EqualTo("Tên\rngười ký"));
            Assert.That(layout.Text, Does.Not.Contain("\n"));
        }

        [Test]
        public void Create_NullAndEmptySegmentsRemainValid()
        {
            var layout = TwoLineSignatureLayout.Create(null, string.Empty);

            Assert.That(layout.NormalizedTitle, Is.Empty);
            Assert.That(layout.NormalizedName, Is.Empty);
            Assert.That(layout.Text, Is.EqualTo("\r\r\r\r\r\r"));
            Assert.That(layout.NameLength, Is.Zero);
        }

        [Test]
        public void NameStart_IsBasedOnNormalizedTitleLength()
        {
            var layout = TwoLineSignatureLayout.Create("A\r\nB", "NAME");

            Assert.That(layout.TitleLength, Is.EqualTo(3));
            Assert.That(layout.NameStart, Is.EqualTo(9));
            Assert.That(layout.Text.Substring(layout.NameStart), Is.EqualTo("NAME"));
        }
    }
}
