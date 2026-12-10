using System;
using System.Collections.Generic;
using NUnit.Framework;
using WordFontConverterAddin.Features.ReportStyles;

namespace WordFontConverterAddin.Tests.ReportStyles
{
    [TestFixture]
    public class StyleBCTKMultilevelLayoutTests
    {
        [Test]
        public void ApplyTextIndentToAllLevels_SetsZeroPointsForAllNineLevels()
        {
            var recorded = new Dictionary<int, float>();

            StyleBCTKMultilevelLayout.ApplyTextIndentToAllLevels(
                (level, textPositionPoints) => recorded[level] = textPositionPoints);

            Assert.That(recorded.Count, Is.EqualTo(9));
            for (int level = 1; level <= 9; level++)
            {
                Assert.That(recorded.ContainsKey(level), Is.True, $"Missing level {level}");
                Assert.That(recorded[level], Is.EqualTo(0f), $"Level {level} TextPosition must be 0 pt");
            }
        }

        [Test]
        public void ApplyTextIndentToAllLevels_RejectsNullCallback()
        {
            Assert.Throws<ArgumentNullException>(() =>
                StyleBCTKMultilevelLayout.ApplyTextIndentToAllLevels(null));
        }
    }
}
