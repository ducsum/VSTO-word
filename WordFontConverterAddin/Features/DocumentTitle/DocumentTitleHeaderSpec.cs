using System;

namespace WordFontConverterAddin.Features.DocumentTitle
{
    /// <summary>
    /// Pure specification of the left header cell content, formatting,
    /// lower-left cell content, and underline anchor paragraph for
    /// standard and unit document titles.
    /// </summary>
    public sealed class DocumentTitleHeaderSpec
    {
        /// <summary>
        /// Approved underline proportion for the left unit/organization line
        /// relative to true Word-native text width in Points:
        /// 2/3 of the previous 0.58f coefficient (~0.3867f), shared by both
        /// CreateTieuDe() ("NHÀ MÁY Z199") and CreateTieuDeDonVi() ("PHÒNG KTCN").
        /// </summary>
        public const float UnitUnderlineWidthAdjustment = 0.58f * (2f / 3f);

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
            firstLineFontSize: DefaultFontSize,
            firstLineBold: false,
            firstLineScaling: 90,
            firstLineSpacing: -1f,
            unitTitleParagraphIndex: 2,
            unitFontSize: DefaultFontSize,
            unitBold: true,
            includeDocumentNumberAndSubject: true,
            includeDateLine: true);

        public static readonly DocumentTitleHeaderSpec Unit = new DocumentTitleHeaderSpec(
            lines: new[]
            {
                "NHÀ MÁY Z199",
                "PHÒNG KTCN"
            },
            firstLineFontSize: DefaultFontSize,
            firstLineBold: false,
            firstLineScaling: 100,
            firstLineSpacing: 0f,
            unitTitleParagraphIndex: 2,
            unitFontSize: DefaultFontSize,
            unitBold: true,
            includeDocumentNumberAndSubject: false,
            includeDateLine: true);

        private DocumentTitleHeaderSpec(
            string[] lines,
            float firstLineFontSize,
            bool firstLineBold,
            int firstLineScaling,
            float firstLineSpacing,
            int unitTitleParagraphIndex,
            float unitFontSize,
            bool unitBold,
            bool includeDocumentNumberAndSubject,
            bool includeDateLine)
        {
            Lines = lines ?? throw new ArgumentNullException(nameof(lines));
            FirstLineFontSize = firstLineFontSize;
            FirstLineBold = firstLineBold;
            FirstLineScaling = firstLineScaling;
            FirstLineSpacing = firstLineSpacing;
            UnitTitleParagraphIndex = unitTitleParagraphIndex;
            UnitFontSize = unitFontSize;
            UnitBold = unitBold;
            IncludeDocumentNumberAndSubject = includeDocumentNumberAndSubject;
            IncludeDateLine = includeDateLine;
        }

        public string[] Lines { get; }

        public int ParagraphCount => Lines.Length;

        public float FirstLineFontSize { get; }

        public bool FirstLineBold { get; }

        public int FirstLineScaling { get; }

        public float FirstLineSpacing { get; }

        public int UnitTitleParagraphIndex { get; }

        public float UnitFontSize { get; }

        public bool UnitBold { get; }

        public bool IncludeDocumentNumberAndSubject { get; }

        public bool IncludeDateLine { get; }

        public string BuildLeftCellText()
        {
            return string.Join("\r", Lines);
        }
    }
}
