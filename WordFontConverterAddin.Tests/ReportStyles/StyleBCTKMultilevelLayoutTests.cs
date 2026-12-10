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
        public void ApplyAlignmentAndTextIndentToAllLevels_SetsLevel1ZeroAndLevels2To9ThirtySixPt()
        {
            var recordedNumberPositions = new Dictionary<int, float>();
            var recordedTextPositions = new Dictionary<int, float>();

            StyleBCTKMultilevelLayout.ApplyAlignmentAndTextIndentToAllLevels(
                (level, numberPositionPoints, textPositionPoints) =>
                {
                    recordedNumberPositions[level] = numberPositionPoints;
                    recordedTextPositions[level] = textPositionPoints;
                });

            Assert.That(StyleBCTKMultilevelLayout.Level1NumberPositionMm, Is.EqualTo(0f));
            Assert.That(StyleBCTKMultilevelLayout.Level1NumberPositionPoints, Is.EqualTo(0f));
            Assert.That(StyleBCTKMultilevelLayout.NumberPositionMm, Is.EqualTo(12.7f));
            Assert.That(StyleBCTKMultilevelLayout.NumberPositionPoints, Is.EqualTo(36f));
            Assert.That(StyleBCTKMultilevelLayout.TextIndentMm, Is.EqualTo(0f));
            Assert.That(StyleBCTKMultilevelLayout.TextIndentPoints, Is.EqualTo(0f));

            Assert.That(recordedNumberPositions.Count, Is.EqualTo(9));
            Assert.That(recordedTextPositions.Count, Is.EqualTo(9));

            Assert.That(recordedNumberPositions[1], Is.EqualTo(0f), "Level 1 NumberPosition must be 0 pt (0 mm)");
            Assert.That(recordedTextPositions[1], Is.EqualTo(0f), "Level 1 TextPosition must be 0 pt (0 mm)");

            for (int level = 2; level <= 9; level++)
            {
                Assert.That(recordedNumberPositions[level], Is.EqualTo(36f), $"Level {level} NumberPosition must be 36 pt (12.7 mm)");
                Assert.That(recordedTextPositions[level], Is.EqualTo(0f), $"Level {level} TextPosition must be 0 pt (0 mm)");
            }
        }

        [TestCase(1, 0f)]
        [TestCase(2, 36f)]
        [TestCase(3, 36f)]
        [TestCase(4, 36f)]
        [TestCase(5, 36f)]
        [TestCase(6, 36f)]
        [TestCase(7, 36f)]
        [TestCase(8, 36f)]
        [TestCase(9, 36f)]
        public void GetNumberPositionPoints_ReturnsExpectedValueForEachOfNineLevels(
            int levelIndex, float expectedPoints)
        {
            Assert.That(
                StyleBCTKMultilevelLayout.GetNumberPositionPoints(levelIndex),
                Is.EqualTo(expectedPoints));
        }

        [TestCase(0)]
        [TestCase(10)]
        public void GetNumberPositionPoints_RejectsOutOfRangeLevel(int invalidLevel)
        {
            Assert.Throws<ArgumentOutOfRangeException>(() =>
                StyleBCTKMultilevelLayout.GetNumberPositionPoints(invalidLevel));
        }

        [Test]
        public void ApplyTextIndentToAllLevels_RejectsNullCallback()
        {
            Assert.Throws<ArgumentNullException>(() =>
                StyleBCTKMultilevelLayout.ApplyTextIndentToAllLevels(null));
        }

        [Test]
        public void ApplyAlignmentAndTextIndentToAllLevels_RejectsNullCallback()
        {
            Assert.Throws<ArgumentNullException>(() =>
                StyleBCTKMultilevelLayout.ApplyAlignmentAndTextIndentToAllLevels(null));
        }
    }
}
