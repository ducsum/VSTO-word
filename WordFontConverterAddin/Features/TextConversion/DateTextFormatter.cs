using System;

namespace WordFontConverterAddin.Features.TextConversion
{
    /// <summary>
    /// Formats a date using the add-in's established Vietnamese date convention.
    /// Kept independent of Word so the exact text can be regression-tested.
    /// </summary>
    public static class DateTextFormatter
    {
        public static string FormatVietnamese(DateTime date, string format = "Ngày {0} tháng {1} năm {2}")
        {
            if (format == null)
                throw new ArgumentNullException(nameof(format));

            // Preserve the existing behavior: pad days 1..9, and pad only
            // January and February for the month component.
            string day = date.Day < 10 ? "0" + date.Day : date.Day.ToString();
            string month = date.Month == 1 || date.Month == 2
                ? "0" + date.Month
                : date.Month.ToString();

            return string.Format(format, day, month, date.Year);
        }
    }
}