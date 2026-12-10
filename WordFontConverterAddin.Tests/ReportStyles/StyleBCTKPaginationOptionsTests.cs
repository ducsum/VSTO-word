using System;
using NUnit.Framework;
using WordFontConverterAddin.Features.ReportStyles;

namespace WordFontConverterAddin.Tests.ReportStyles
{
    [TestFixture]
    public class StyleBCTKPaginationOptionsTests
    {
        [Test]
        public void PaginationFlags_UseWordInteropFalseZeroValue()
        {
            Assert.That(StyleBCTKPaginationOptions.WordFalse, Is.EqualTo(0));
            Assert.That(StyleBCTKPaginationOptions.WidowControl, Is.EqualTo(0));
            Assert.That(StyleBCTKPaginationOptions.KeepWithNext, Is.EqualTo(0));
            Assert.That(StyleBCTKPaginationOptions.KeepTogether, Is.EqualTo(0));
        }

        [Test]
        public void ApplyDisabledPagination_ExplicitlyClearsAllThreeFlags()
        {
            int widowControl = -1;
            int keepWithNext = -1;
            int keepTogether = -1;

            StyleBCTKPaginationOptions.ApplyDisabledPagination(
                v => widowControl = v,
                v => keepWithNext = v,
                v => keepTogether = v);

            Assert.That(widowControl, Is.EqualTo(0));
            Assert.That(keepWithNext, Is.EqualTo(0));
            Assert.That(keepTogether, Is.EqualTo(0));
        }

        [Test]
        public void ApplyDisabledPagination_RejectsNullCallbacks()
        {
            Assert.Throws<ArgumentNullException>(() =>
                StyleBCTKPaginationOptions.ApplyDisabledPagination(null, _ => { }, _ => { }));
            Assert.Throws<ArgumentNullException>(() =>
                StyleBCTKPaginationOptions.ApplyDisabledPagination(_ => { }, null, _ => { }));
            Assert.Throws<ArgumentNullException>(() =>
                StyleBCTKPaginationOptions.ApplyDisabledPagination(_ => { }, _ => { }, null));
        }
    }
}
