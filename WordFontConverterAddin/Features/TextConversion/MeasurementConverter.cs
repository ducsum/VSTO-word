namespace WordFontConverterAddin.Features.TextConversion
{
    /// <summary>
    /// Pure measurement conversions used by Word formatting helpers.
    /// Word uses points for most layout measurements.
    /// </summary>
    public static class MeasurementConverter
    {
        public const float MM_TO_POINT = 2.83465f;
        public const float CM_TO_POINT = 28.3465f;

        public static float MmToPoint(float millimeters)
        {
            return millimeters * MM_TO_POINT;
        }

        public static float CmToPoint(float centimeters)
        {
            return centimeters * CM_TO_POINT;
        }
    }
}
