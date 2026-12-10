using System;

namespace WordFontConverterAddin.Features.DocumentTitle
{
    /// <summary>
    /// Pure layout calculations for title underline Shapes.
    /// Kept independent of Word COM so edge cases can be covered by NUnit.
    /// </summary>
    public static class UnderlineLayoutCalculator
    {
        public const float DefaultDpi = 96f;
        public const float PointsPerInch = 72f;
        public const float DefaultZoomPercentage = 100f;
        public const float SingleLineVerticalTolerancePoints = 2f;
        public const float WordUndefinedSentinel = 9999999f;

        /// <summary>
        /// Calculates the horizontal width in Word Points from Word-native
        /// start/end page positions when both endpoints lie on the same visual line.
        /// Returns false if Word reported an unavailable position (e.g. -1 or wdUndefined)
        /// or if the text wrapped across multiple lines.
        /// </summary>
        public static bool TryCalculateRangeWidthFromPositions(
            float startHorizontalPoints,
            float endHorizontalPoints,
            float startVerticalPoints,
            float endVerticalPoints,
            out float widthPoints)
        {
            widthPoints = 0f;

            if (!IsValidWordCoordinate(startHorizontalPoints) ||
                !IsValidWordCoordinate(endHorizontalPoints) ||
                !IsValidWordCoordinate(startVerticalPoints) ||
                !IsValidWordCoordinate(endVerticalPoints))
            {
                return false;
            }

            if (Math.Abs(endVerticalPoints - startVerticalPoints) > SingleLineVerticalTolerancePoints)
                return false;

            float delta = endHorizontalPoints - startHorizontalPoints;
            if (!IsPositiveFinite(delta))
                return false;

            widthPoints = delta;
            return true;
        }

        /// <summary>
        /// Converts a screen-pixel measurement (from Word.Window.GetPoint) to
        /// Word Points using the active monitor's DPI and the window's zoom level.
        /// </summary>
        public static float ConvertScreenPixelsToPoints(
            int screenPixels,
            float monitorDpiX,
            float zoomPercentage = DefaultZoomPercentage)
        {
            if (screenPixels <= 0)
                return 0f;

            float safeDpi = IsPositiveFinite(monitorDpiX) ? monitorDpiX : DefaultDpi;
            float safeZoom = IsPositiveFinite(zoomPercentage) ? zoomPercentage : DefaultZoomPercentage;

            float points = (screenPixels * PointsPerInch) / (safeDpi * (safeZoom / 100f));
            return IsPositiveFinite(points) ? points : 0f;
        }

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

        private static bool IsValidWordCoordinate(float value)
        {
            return value >= 0f &&
                   value < WordUndefinedSentinel &&
                   !float.IsNaN(value) &&
                   !float.IsInfinity(value);
        }
    }
}