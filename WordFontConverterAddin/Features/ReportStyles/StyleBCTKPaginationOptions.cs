using System;

namespace WordFontConverterAddin.Features.ReportStyles
{
    /// <summary>
    /// Word Interop pagination values applied to styles and paragraphs
    /// formatted by Style BCTK (0 = False / unchecked in Word ParagraphFormat).
    /// </summary>
    public static class StyleBCTKPaginationOptions
    {
        public const int WordFalse = 0;

        public static int WidowControl => WordFalse;

        public static int KeepWithNext => WordFalse;

        public static int KeepTogether => WordFalse;

        public static void ApplyDisabledPagination(
            Action<int> setWidowControl,
            Action<int> setKeepWithNext,
            Action<int> setKeepTogether)
        {
            if (setWidowControl == null) throw new ArgumentNullException(nameof(setWidowControl));
            if (setKeepWithNext == null) throw new ArgumentNullException(nameof(setKeepWithNext));
            if (setKeepTogether == null) throw new ArgumentNullException(nameof(setKeepTogether));

            setWidowControl(WidowControl);
            setKeepWithNext(KeepWithNext);
            setKeepTogether(KeepTogether);
        }
    }
}
