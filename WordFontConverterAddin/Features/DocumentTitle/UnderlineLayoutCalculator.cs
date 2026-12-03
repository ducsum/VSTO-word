using System;

namespace WordFontConverterAddin.Features.DocumentTitle
{
    /// <summary>
    /// Pure layout calculations for title underline Shapes.
    /// Kept independent of Word COM so edge cases can be covered by NUnit.
    /// </summary>
    public static class UnderlineLayoutCalculator
    {
        public static float CalculateLineWidth(
            float measuredTextWidthPoints,
            float maximumCellWidthPoints,
            float fraction,
            float widthAdjustment)
        {
            if (!IsPositiveFinite(measuredTextWidthPoints) ||
                !IsPositiveFinite(maximumCellWidthPoints) ||
                !IsPositiveFinite(fraction) ||
                !IsPositiveFinite(widthAdjustment))
            {
                return 0f;
            }

            float safeFraction = Math.Min(1f, fraction);
            float requestedWidth = measuredTextWidthPoints * safeFraction * widthAdjustment;

            if (!IsPositiveFinite(requestedWidth))
                return 0f;

            // Never let a floating Shape extend beyond the usable cell width.
            return Math.Min(requestedWidth, maximumCellWidthPoints);
        }

        private static bool IsPositiveFinite(float value)
        {
            return value > 0f && !float.IsNaN(value) && !float.IsInfinity(value);
        }
    }
}