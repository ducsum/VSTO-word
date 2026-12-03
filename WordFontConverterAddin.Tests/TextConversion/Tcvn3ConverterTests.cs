using System;
using NUnit.Framework;
using WordFontConverterAddin.Features.TextConversion;

namespace WordFontConverterAddin.Tests.TextConversion
{
    [TestFixture]
    public class Tcvn3ConverterTests
    {
        private const string Source =
            "µ¸¶·¹¨»¾¼½Æ©ÇÊÈÉË®ÌÐÎÏÑªÒÕÓÔÖ×ÝØÜÞßãáâä«åèæçé¬êíëìîïóñòô­õøö÷ùúýûüþ¡¢§£¤¥¦";

        private const string Expected =
            "àáảãạăằắẳẵặâầấẩẫậđèéẻẽẹêềếểễệìíỉĩịòóỏõọôồốổỗộơờớởỡợùúủũụưừứửữựỳýỷỹỵĂÂĐÊÔƠƯ";

        [Test]
        public void EveryLegacyCharacter_MapsToExpectedUnicodeCharacter()
        {
            Assert.That(Source.Length, Is.EqualTo(Expected.Length));
            Assert.That(Source.Length, Is.EqualTo(Tcvn3Converter.MappingCount));

            for (int i = 0; i < Source.Length; i++)
                Assert.That(Tcvn3Converter.Convert(Source[i].ToString()), Is.EqualTo(Expected[i].ToString()), "Mapping index " + i);
        }

        [Test]
        public void MixedText_ConvertsVietnameseAndPreservesOtherCharacters()
        {
            Assert.That(Tcvn3Converter.Convert("ABC 123 µ¸!"), Is.EqualTo("ABC 123 àá!"));
        }

        [Test]
        public void EmptyString_ReturnsEmptyString()
        {
            Assert.That(Tcvn3Converter.Convert(string.Empty), Is.EqualTo(string.Empty));
        }

        [Test]
        public void NullInput_ThrowsArgumentNullException()
        {
            Assert.Throws<ArgumentNullException>(() => Tcvn3Converter.Convert(null));
        }

        [Test]
        public void UnicodeInput_IsPreserved()
        {
            const string value = "Tiếng Việt – Unicode: ăâđêôơư";
            Assert.That(Tcvn3Converter.Convert(value), Is.EqualTo(value));
        }

        [Test]
        [Category("Performance")]
        public void LargeInput_CompletesAndPreservesExpectedOutput()
        {
            string input = string.Concat(new string('µ', 100000), " ABC 123 ");
            var watch = System.Diagnostics.Stopwatch.StartNew();
            string output = Tcvn3Converter.Convert(input);
            watch.Stop();

            Assert.That(output.Length, Is.EqualTo(input.Length));
            Assert.That(output.StartsWith(new string('à', 100000), StringComparison.Ordinal), Is.True);
            TestContext.WriteLine("TCVN3 conversion: {0:N0} chars in {1:N2} ms ({2:N0} chars/sec)",
                input.Length, watch.Elapsed.TotalMilliseconds,
                watch.Elapsed.TotalSeconds <= 0 ? 0 : input.Length / watch.Elapsed.TotalSeconds);
        }
    }
}
