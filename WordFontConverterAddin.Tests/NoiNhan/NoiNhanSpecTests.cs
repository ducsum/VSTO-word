using NUnit.Framework;
using WordFontConverterAddin.Features.NoiNhan;

namespace WordFontConverterAddin.Tests.NoiNhan
{
    [TestFixture]
    public class NoiNhanSpecTests
    {
        [Test]
        public void Paragraphs_HasExactlyFourParagraphsWithExactStringsAndPunctuation()
        {
            Assert.That(NoiNhanSpec.Paragraphs.Count, Is.EqualTo(4));
            Assert.That(NoiNhanSpec.ExpectedParagraphCount, Is.EqualTo(4));

            Assert.That(NoiNhanSpec.Paragraphs[0].Text, Is.EqualTo("Nơi nhận:"));
            Assert.That(NoiNhanSpec.Paragraphs[1].Text, Is.EqualTo("- Như trên;"));
            Assert.That(NoiNhanSpec.Paragraphs[2].Text, Is.EqualTo("- Lưu: VT, B8. Đ02."));
            Assert.That(NoiNhanSpec.Paragraphs[3].Text, Is.EqualTo("M:"));

            // Literal hyphen prefixes (not automatic bullets).
            Assert.That(NoiNhanSpec.Paragraphs[1].Text, Does.StartWith("- "));
            Assert.That(NoiNhanSpec.Paragraphs[2].Text, Does.StartWith("- "));
        }

        [Test]
        public void BuildWordText_JoinsFourParagraphsWithCrAndNoExtraBlankParagraphs()
        {
            string text = NoiNhanSpec.BuildWordText();

            Assert.That(
                text,
                Is.EqualTo("Nơi nhận:\r- Như trên;\r- Lưu: VT, B8. Đ02.\rM:"));
            Assert.That(text, Does.Not.EndWith("\r"));
            Assert.That(text.Split('\r').Length, Is.EqualTo(4));
        }

        [TestCase(0, 12f, true, true, false)]
        [TestCase(1, 11f, false, false, false)]
        [TestCase(2, 11f, false, false, false)]
        [TestCase(3, 14f, true, false, false)]
        public void Paragraphs_HaveExpectedFontSizeEmphasisAndNoUnderline(
            int index, float expectedSize, bool expectedBold, bool expectedItalic, bool expectedUnderline)
        {
            NoiNhanParagraphSpec spec = NoiNhanSpec.Paragraphs[index];

            Assert.That(spec.FontSize, Is.EqualTo(expectedSize));
            Assert.That(spec.Bold, Is.EqualTo(expectedBold));
            Assert.That(spec.Italic, Is.EqualTo(expectedItalic));
            Assert.That(spec.Underline, Is.EqualTo(expectedUnderline));
        }

        [Test]
        public void BlockDefaults_UseTimesNewRomanLeftAlignmentAnd115LineSpacing()
        {
            Assert.That(NoiNhanSpec.FontName, Is.EqualTo("Times New Roman"));
            Assert.That(NoiNhanSpec.Alignment, Is.EqualTo("Left"));
            Assert.That(NoiNhanSpec.LineSpacingMultiple, Is.EqualTo(1.15f));
        }

        [Test]
        public void ParagraphOffsets_MapExactlyIntoBuiltWordText()
        {
            string fullText = NoiNhanSpec.BuildWordText();

            for (int i = 0; i < NoiNhanSpec.Paragraphs.Count; i++)
            {
                NoiNhanParagraphSpec spec = NoiNhanSpec.Paragraphs[i];
                string slice = fullText.Substring(spec.StartOffset, spec.Length);

                Assert.That(slice, Is.EqualTo(spec.Text), $"Offset mismatch at paragraph {i + 1}");
                Assert.That(spec.EndOffset, Is.EqualTo(spec.StartOffset + spec.Length));
            }
        }

        [Test]
        public void ApplyToText_EmptySelectionInsertsAtCursorAndPreservesSurroundingText()
        {
            string before = "Đoạn trước\r";
            string after = "\rĐoạn sau";
            string document = before + after;

            string result = NoiNhanSpec.ApplyToText(
                document,
                selectionStart: before.Length,
                selectionEnd: before.Length,
                out int cursorPosition);

            string expectedBlock = NoiNhanSpec.BuildWordText();
            Assert.That(result, Is.EqualTo(before + expectedBlock + after));
            Assert.That(cursorPosition, Is.EqualTo(before.Length + expectedBlock.Length));
            Assert.That(result.Substring(cursorPosition - 2, 2), Is.EqualTo("M:"));
        }

        [Test]
        public void ApplyToText_NonEmptySelectionReplacesSelectedTextAndPreservesSurroundingText()
        {
            string before = "Đoạn trước\r";
            string selected = "Văn bản cũ cần thay thế";
            string after = "\rĐoạn sau";
            string document = before + selected + after;

            string result = NoiNhanSpec.ApplyToText(
                document,
                selectionStart: before.Length,
                selectionEnd: before.Length + selected.Length,
                out int cursorPosition);

            string expectedBlock = NoiNhanSpec.BuildWordText();
            Assert.That(result, Is.EqualTo(before + expectedBlock + after));
            Assert.That(result, Does.Not.Contain(selected));
            Assert.That(result, Does.StartWith(before));
            Assert.That(result, Does.EndWith(after));
            Assert.That(cursorPosition, Is.EqualTo(before.Length + expectedBlock.Length));
            Assert.That(result.Substring(cursorPosition - 2, 2), Is.EqualTo("M:"));
        }
    }
}
