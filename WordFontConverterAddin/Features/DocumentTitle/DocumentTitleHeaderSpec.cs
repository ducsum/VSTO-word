using System;

namespace WordFontConverterAddin.Features.DocumentTitle
{
    /// <summary>
    /// Pure specification of the left header cell content, formatting,
    /// and underline anchor paragraph for standard and unit document titles.
    /// </summary>
    public sealed class DocumentTitleHeaderSpec
    {
        /// <summary>
        /// Approved underline proportion for the left unit/organization line
        /// relative to true Word-native text width in Points.
        /// Derived from PR #9's verified 0.7f / 1.2f ratio once PR #11 removed
        /// the ~0.833x screen-pixel underestimate.
        /// </summary>
        public const float UnitUnderlineWidthAdjustment = 0.58f;

        /// <summary>
        /// Approved underline proportion for "Độc lập - Tự do - Hạnh phúc"
        /// relative to true Word-native text width in Points (exact text width).
        /// Derived from PR #9's verified 1.2f / 1.2f = 1.0f once PR #11 removed
        /// the ~0.833x screen-pixel underestimate.
        /// </summary>
        public const float MottoUnderlineWidthAdjustment = 1.0f;

        public const float DefaultFontSize = 13f;

        public static readonly DocumentTitleHeaderSpec Standard = new DocumentTitleHeaderSpec(
            lines: new[]
            {
                "TỔNG CỤC CÔNG NGHIỆP QUỐC PHÒNG",
                "NHÀ MÁY Z199"
            },
            hasParentOrganizationLine: true,
            unitTitleParagraphIndex: 2,
            unitFontSize: DefaultFontSize,
            unitBold: true);

        public static readonly DocumentTitleHeaderSpec Unit = new DocumentTitleHeaderSpec(
            lines: new[]
            {
                "PHÒNG KTCN"
            },
            hasParentOrganizationLine: false,
            unitTitleParagraphIndex: 1,
            unitFontSize: DefaultFontSize,
            unitBold: true);

        private DocumentTitleHeaderSpec(
            string[] lines,
            bool hasParentOrganizationLine,
            int unitTitleParagraphIndex,
            float unitFontSize,
            bool unitBold)
        {
            Lines = lines ?? throw new ArgumentNullException(nameof(lines));
            HasParentOrganizationLine = hasParentOrganizationLine;
            UnitTitleParagraphIndex = unitTitleParagraphIndex;
            UnitFontSize = unitFontSize;
            UnitBold = unitBold;
        }

        public string[] Lines { get; }

        public int ParagraphCount => Lines.Length;

        public bool HasParentOrganizationLine { get; }

        public int UnitTitleParagraphIndex { get; }

        public float UnitFontSize { get; }

        public bool UnitBold { get; }

        public string BuildLeftCellText()
        {
            return string.Join("\r", Lines);
        }
    }
}
