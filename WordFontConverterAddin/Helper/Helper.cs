using System;
using WordFontConverterAddin.Features.TextConversion;
using static System.Net.Mime.MediaTypeNames;
using Word = Microsoft.Office.Interop.Word;

namespace WordFontConverterAddin.Helper
{

    public static class UnitHelper
    {
        public const float MM_TO_POINT = MeasurementConverter.MM_TO_POINT;
        public const float CM_TO_POINT = MeasurementConverter.CM_TO_POINT;

        public static float MmToPoint(float mm)
        {
            return MeasurementConverter.MmToPoint(mm);
        }

        public static float CmToPoint(float cm)
        {
            return MeasurementConverter.CmToPoint(cm);
        }
    }

    public static class IndentHelper
    {

        // Hàm đặt indent theo mm
        public static void SetIndent(float leftMm, float rightMm, float FirstLineIndentmm)
        {
            var app = Globals.ThisAddIn.Application;
            var sel = app.Selection;

            //if (sel == null || sel.Range == null || sel.Range.Text.Trim() == "")
            //{
            //    System.Windows.Forms.MessageBox.Show("Vui lòng bôi đen đoạn văn bản cần chỉnh lề.");
            //    return;
            //}

            Word.Range r = null;
            Word.ParagraphFormat pf = null;
            try
            {
                r = sel.Range;
                pf = r.ParagraphFormat;

                pf.LeftIndent = UnitHelper.MmToPoint(leftMm);
                pf.RightIndent = UnitHelper.MmToPoint(rightMm);
                pf.FirstLineIndent = UnitHelper.MmToPoint(FirstLineIndentmm);
            }
            finally
            {
                if (pf != null)
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(pf);
                if (r != null)
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(r);
            }
        }

        /// <summary>
        /// Thiết lập style cho Range và chèn nội dung.
        /// </summary>
        public static void InsertStyledText(
            Word.Range rng,
            string text = "",
            string fontName = "Times New Roman",
            float fontSize = 13f,
            bool bold = false,
            bool italic = true,
            Word.WdParagraphAlignment alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter)
        {
            Word.Font font = null;
            Word.ParagraphFormat paragraphFormat = null;
            try
            {
                // Ghi nội dung
                rng.Text = text;

                // Định dạng ký tự
                font = rng.Font;
                font.Name = fontName;
                font.Size = fontSize;
                font.Bold = bold ? 1 : 0;
                font.Italic = italic ? 1 : 0;

                // Định dạng paragraph
                paragraphFormat = rng.ParagraphFormat;
                paragraphFormat.Alignment = alignment;

                // Giữ nguyên giãn dòng và khoảng cách đoạn đã thiết lập.
                paragraphFormat.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
                paragraphFormat.SpaceBefore = 1f;
                paragraphFormat.SpaceAfter = 1f;
                paragraphFormat.SpaceBeforeAuto = 0;
                paragraphFormat.SpaceAfterAuto = 0;
            }
            finally
            {
                if (paragraphFormat != null)
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(paragraphFormat);
                if (font != null)
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(font);
            }
        }

        /// <summary>
        /// Tự động chèn ngày tháng năm hiện tại theo format Việt Nam.
        /// </summary>
        public static void InsertDateVN(
            Word.Range rng,
            string format = "Ngày {0} tháng {1} năm {2}",
            string fontName = "Times New Roman",
            float fontSize = 13f,
            bool bold = false,
            bool italic = true,
            Word.WdParagraphAlignment alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter)
        {
            DateTime now = DateTime.Now;

            string text = DateTextFormatter.FormatVietnamese(now, format);

            InsertStyledText(rng, text, fontName, fontSize, bold, italic, alignment);
        }

        public static void InsertTwoLineSignature(
            Word.Range rng,
            string title = "Trưởng phòng",
            string name = "Đặng Văn Tăng",
            string fontName = "Times New Roman",
            float titleFontSize = 13f,
            float nameFontSize = 14f,
            bool bold = true,
            bool italic = false,
            Word.WdParagraphAlignment alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter)
        {
            if (rng == null)
                throw new ArgumentNullException(nameof(rng));

            // Word uses a single carriage return as its paragraph mark.
            // Normalize incoming CRLF/LF sequences before calculating Range offsets.
            string normalizedTitle = (title ?? string.Empty)
                .Replace("\r\n", "\r")
                .Replace("\n", "\r");
            string normalizedName = (name ?? string.Empty)
                .Replace("\r\n", "\r")
                .Replace("\n", "\r");

            // Preserve the approved layout: title, five blank paragraphs, name.
            string fullText = normalizedTitle + "\r\r\r\r\r\r" + normalizedName;

            Word.Range insertionRange = null;
            Word.Range insertedRange = null;
            Word.Range titleRange = null;
            Word.Range nameRange = null;
            Word.Font insertedFont = null;
            Word.Font titleFont = null;
            Word.Font nameFont = null;
            Word.ParagraphFormat insertedParagraphFormat = null;

            try
            {
                // A non-empty selection is intentionally replaced by the signature.
                // A collapsed selection inserts at the current caret position.
                insertionRange = rng.Duplicate;
                int insertionStart = insertionRange.Start;
                insertionRange.Text = fullText;

                insertedRange = insertionRange.Duplicate;
                insertedRange.SetRange(insertionStart, insertionStart + fullText.Length);

                // Shared paragraph layout; character formatting is deliberately
                // applied by segment because title and signatory name can differ.
                insertedFont = insertedRange.Font;
                insertedFont.Name = fontName;
                insertedFont.Bold = bold ? 1 : 0;

                insertedParagraphFormat = insertedRange.ParagraphFormat;
                insertedParagraphFormat.Alignment = alignment;
                insertedParagraphFormat.LineSpacingRule =
                    Word.WdLineSpacing.wdLineSpaceSingle;
                insertedParagraphFormat.SpaceBefore = 1f;
                insertedParagraphFormat.SpaceAfter = 1f;
                insertedParagraphFormat.SpaceBeforeAuto = 0;
                insertedParagraphFormat.SpaceAfterAuto = 0;

                int titleLength = normalizedTitle.Length;
                int nameStart = titleLength + 6; // six Word paragraph marks = five blank paragraphs

                if (titleLength > 0)
                {
                    titleRange = insertedRange.Duplicate;
                    titleRange.SetRange(insertionStart, insertionStart + titleLength);
                    titleFont = titleRange.Font;
                    titleFont.Name = fontName;
                    titleFont.Size = titleFontSize;
                    titleFont.Bold = bold ? 1 : 0;
                    titleFont.Italic = italic ? 1 : 0;
                }

                if (!string.IsNullOrEmpty(normalizedName))
                {
                    nameRange = insertedRange.Duplicate;
                    nameRange.SetRange(insertionStart + nameStart,
                        insertionStart + nameStart + normalizedName.Length);
                    nameFont = nameRange.Font;
                    nameFont.Name = fontName;
                    nameFont.Size = nameFontSize;
                    nameFont.Bold = bold ? 1 : 0;
                    nameFont.Italic = italic ? 1 : 0;
                }
            }
            finally
            {
                if (nameFont != null)
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(nameFont);
                if (insertedParagraphFormat != null)
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(insertedParagraphFormat);
                if (titleFont != null)
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(titleFont);
                if (insertedFont != null)
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(insertedFont);
                if (nameRange != null)
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(nameRange);
                if (titleRange != null)
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(titleRange);
                if (insertedRange != null)
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(insertedRange);
                if (insertionRange != null)
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(insertionRange);
            }
        }

    }

    public static class PageSetupHelper
    {
        /// <summary>Định dạng trang Word theo tham số cho toàn tài liệu.</summary>
        public static void SetPageForSection(
            Word.Document doc,
            Word.WdPaperSize paperSize,
            Word.WdOrientation orientation,
            float leftMm,
            float rightMm,
            float topMm,
            float bottomMm)
        {
            if (doc == null) return;

            Word.PageSetup pageSetup = null;
            try
            {
                pageSetup = doc.PageSetup;
                ApplyPageSetup(
                    pageSetup, paperSize, orientation,
                    leftMm, rightMm, topMm, bottomMm);
            }
            finally
            {
                if (pageSetup != null)
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(pageSetup);
            }
        }

        /// <summary>Định dạng trang cho một Section cụ thể.</summary>
        public static void SetPageForSection(
            Word.Section section,
            Word.WdPaperSize paperSize,
            Word.WdOrientation orientation,
            float leftMm,
            float rightMm,
            float topMm,
            float bottomMm)
        {
            if (section == null) return;

            Word.PageSetup pageSetup = null;
            try
            {
                pageSetup = section.PageSetup;
                ApplyPageSetup(
                    pageSetup, paperSize, orientation,
                    leftMm, rightMm, topMm, bottomMm);
            }
            finally
            {
                if (pageSetup != null)
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(pageSetup);
            }
        }

        private static void ApplyPageSetup(
            Word.PageSetup pageSetup,
            Word.WdPaperSize paperSize,
            Word.WdOrientation orientation,
            float leftMm,
            float rightMm,
            float topMm,
            float bottomMm)
        {
            pageSetup.PaperSize = paperSize;
            pageSetup.Orientation = orientation;
            pageSetup.LeftMargin = UnitHelper.MmToPoint(leftMm);
            pageSetup.RightMargin = UnitHelper.MmToPoint(rightMm);
            pageSetup.TopMargin = UnitHelper.MmToPoint(topMm);
            pageSetup.BottomMargin = UnitHelper.MmToPoint(bottomMm);
        }

        /// <summary>Backward-compatible wrapper used by existing callers.</summary>
        public static void SetPage(
            Word.Document doc,
            Word.WdPaperSize paperSize,
            Word.WdOrientation orientation,
            float leftMm,
            float rightMm,
            float topMm,
            float bottomMm)
        {
            SetPageForSection(
                doc, paperSize, orientation,
                leftMm, rightMm, topMm, bottomMm);
        }
    }

    public static class PageNumberHelper
    {
        /// <summary>
        /// Chèn số trang ở HEADER – CANH GIỮA.
        /// Different First Page; mỗi section bắt đầu lại từ 1.
        /// Font Times New Roman – 13.
        /// </summary>
        public static void InsertPageNumberTopCenter(Word.Document doc)
        {
            if (doc == null) return;

            Word.Sections sections = null;
            try
            {
                sections = doc.Sections;
                for (int i = 1; i <= sections.Count; i++)
                {
                    Word.Section section = null;
                    Word.HeadersFooters headers = null;
                    Word.HeaderFooter header = null;
                    Word.Range headerRange = null;
                    Word.ParagraphFormat headerParagraphFormat = null;
                    Word.Fields fields = null;
                    Word.Field pageField = null;
                    Word.Range pageResult = null;
                    Word.Font pageFont = null;
                    Word.PageNumbers pageNumbers = null;
                    Word.PageSetup pageSetup = null;

                    try
                    {
                        section = sections[i];
                        headers = section.Headers;
                        header = headers[
                            Word.WdHeaderFooterIndex.wdHeaderFooterPrimary];

                        // Preserve existing behavior: unlink the primary header
                        // and replace its content with a PAGE field.
                        header.LinkToPrevious = false;
                        headerRange = header.Range;
                        headerRange.Delete();
                        headerParagraphFormat = headerRange.ParagraphFormat;
                        headerParagraphFormat.Alignment =
                            Word.WdParagraphAlignment.wdAlignParagraphCenter;

                        fields = headerRange.Fields;
                        pageField = fields.Add(
                            headerRange,
                            Word.WdFieldType.wdFieldPage);
                        pageField.Update();

                        pageResult = pageField.Result;
                        pageFont = pageResult.Font;
                        pageFont.Name = "Times New Roman";
                        pageFont.Size = 13;

                        pageNumbers = header.PageNumbers;
                        pageNumbers.RestartNumberingAtSection = true;
                        pageNumbers.StartingNumber = 1;

                        pageSetup = section.PageSetup;
                        pageSetup.DifferentFirstPageHeaderFooter = -1;
                    }
                    finally
                    {
                        if (pageSetup != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(pageSetup);
                        if (pageNumbers != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(pageNumbers);
                        if (pageFont != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(pageFont);
                        if (pageResult != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(pageResult);
                        if (pageField != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(pageField);
                        if (fields != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(fields);
                        if (headerParagraphFormat != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(headerParagraphFormat);
                        if (headerRange != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(headerRange);
                        if (header != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(header);
                        if (headers != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(headers);
                        if (section != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(section);
                    }
                }
            }
            finally
            {
                if (sections != null)
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(sections);
            }
        }
    }
}
