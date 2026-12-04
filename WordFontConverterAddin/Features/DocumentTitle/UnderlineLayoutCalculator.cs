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
            float widthAdjustment,
            float insetPerSidePoints = 0f)
        {
            if (!IsPositiveFinite(measuredTextWidthPoints) ||
                !IsPositiveFinite(maximumCellWidthPoints) ||
                !IsPositiveFinite(fraction) ||
                !IsPositiveFinite(widthAdjustment) ||
                insetPerSidePoints < 0f ||
                float.IsNaN(insetPerSidePoints) ||
                float.IsInfinity(insetPerSidePoints))
            {
                return 0f;
            }

            float safeFraction = Math.Min(1f, fraction);
            float requestedWidth = measuredTextWidthPoints * safeFraction * widthAdjustment;

            if (!IsPositiveFinite(requestedWidth))
                return 0f;

            // Shorten both ends equally so the centered Shape fits the visible text.
            float fittedWidth = requestedWidth - (2f * insetPerSidePoints);
            if (!IsPositiveFinite(fittedWidth))
                return 0f;

            // Never let a floating Shape extend beyond the usable cell width.
            return Math.Min(fittedWidth, maximumCellWidthPoints);
        }

        private static bool IsPositiveFinite(float value)
        {
            return value > 0f && !float.IsNaN(value) && !float.IsInfinity(value);
        }
    }
}