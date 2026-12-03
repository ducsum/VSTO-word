using System;
using NUnit.Framework;
using WordFontConverterAddin.Features.TextConversion;

namespace WordFontConverterAddin.Tests.TextConversion
{
    [TestFixture]
    public class DateTextFormatterTests
    {
        [TestCase(2026, 1, 1, "Ngày 01 tháng 01 năm 2026")]
        [TestCase(2026, 2, 9, "Ngày 09 tháng 02 năm 2026")]
        [TestCase(2026, 3, 3, "Ngày 03 tháng 3 năm 2026")]
        [TestCase(2026, 12, 10, "Ngày 10 tháng 12 năm 2026")]
        public void FormatVietnamese_PreservesEstablishedDateConvention(
            int year, int month, int day, string expected)
        {
            var date = new DateTime(year, month, day);

            Assert.That(DateTextFormatter.FormatVietnamese(date), Is.EqualTo(expected));
        }

        [Test]
        public void FormatVietnamese_SupportsCustomFormat()
        {
            var date = new DateTime(2026, 4, 5);

            Assert.That(DateTextFormatter.FormatVietnamese(date, "{2}/{1}/{0}"),
                Is.EqualTo("2026/4/05"));
        }

        [Test]
        public void FormatVietnamese_NullFormatThrowsArgumentNullException()
        {
            Assert.Throws<ArgumentNullException>(() =>
                DateTextFormatter.FormatVietnamese(new DateTime(2026, 1, 1), null));
        }
    }
}