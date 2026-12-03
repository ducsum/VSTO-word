using System;
using System.Globalization;

namespace WordFontConverterAddin.Features.Typography
{
    /// <summary>
    /// Converts the legacy Ribbon suffix input into Word's multiple-line-spacing
    /// point value. The existing convention is 1 + suffix/100, multiplied by 12 pt.
    /// </summary>
    public static class ParagraphSpacingValueParser
    {
        public static bool TryParseSuffixToPoints(string input, out float points)
        {
            points = 0f;
            if (input == null)
                return false;

            string value = input.Trim();
            if (value.Length < 1 || value.Length > 2)
                return false;

            for (int i = 0; i < value.Length; i++)
            {
                if (value[i] < '0' || value[i] > '9')
                    return false;
            }

            int suffix;
            if (!int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out suffix))
                return false;

            points = (1.0f + suffix / 100f) * 12f;
            return true;
        }
    }
}
