using System;
using System.Collections.Generic;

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

        /// <summary>
        /// Returns true if any of the three pagination flags is enabled (-1)
        /// or mixed/undefined (e.g. wdUndefined = 9999999 across a range).
        /// </summary>
        public static bool NeedsPaginationReset(
            int widowControl,
            int keepWithNext,
            int keepTogether)
        {
            return widowControl != WordFalse ||
                   keepWithNext != WordFalse ||
                   keepTogether != WordFalse;
        }

        public static bool IsManagedStyleName(
            string styleName,
            ISet<string> managedStyleNames)
        {
            if (string.IsNullOrWhiteSpace(styleName) || managedStyleNames == null)
                return false;

            return managedStyleNames.Contains(styleName);
        }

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
