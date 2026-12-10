using System;

namespace WordFontConverterAddin.Features.ReportStyles
{
    /// <summary>
    /// Pure layout specification for the 9-level BCTK heading multilevel list.
    /// </summary>
    public static class StyleBCTKMultilevelLayout
    {
        public const int LevelCount = 9;
        public const float TextIndentMm = 0f;
        public const float TextIndentPoints = 0f;

        /// <summary>
        /// Invokes <paramref name="setLevelTextPositionPoints"/> for every multilevel
        /// list level from 1 through 9 with 0 points (0 mm) for TextPosition.
        /// </summary>
        public static void ApplyTextIndentToAllLevels(
            Action<int, float> setLevelTextPositionPoints)
        {
            if (setLevelTextPositionPoints == null)
                throw new ArgumentNullException(nameof(setLevelTextPositionPoints));

            for (int levelIndex = 1; levelIndex <= LevelCount; levelIndex++)
            {
                setLevelTextPositionPoints(levelIndex, TextIndentPoints);
            }
        }
    }
}
