using System;
using System.Collections.Generic;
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

        [TestCase(0, 0, 0, false)]
        [TestCase(-1, 0, 0, true)]
        [TestCase(0, -1, 0, true)]
        [TestCase(0, 0, -1, true)]
        [TestCase(9999999, 0, 0, true)]
        [TestCase(0, 9999999, 0, true)]
        [TestCase(0, 0, 9999999, true)]
        public void NeedsPaginationReset_DetectsEnabledOrMixedFlags(
            int widowControl, int keepWithNext, int keepTogether, bool expected)
        {
            bool actual = StyleBCTKPaginationOptions.NeedsPaginationReset(
                widowControl, keepWithNext, keepTogether);

            Assert.That(actual, Is.EqualTo(expected));
        }

        [TestCase("Normal", true)]
        [TestCase("heading 1", true)]
        [TestCase("Firgure_table", true)]
        [TestCase("list a", true)]
        [TestCase("TOC 1", false)]
        [TestCase("CustomUnrelatedStyle", false)]
        [TestCase("", false)]
        [TestCase(null, false)]
        public void IsManagedStyleName_MatchesOnlyBctkManagedStyles(
            string styleName, bool expected)
        {
            var managed = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                "Normal",
                "Heading 1",
                "Firgure_table",
                "list a"
            };

            bool actual = StyleBCTKPaginationOptions.IsManagedStyleName(styleName, managed);

            Assert.That(actual, Is.EqualTo(expected));
        }
    }
}
