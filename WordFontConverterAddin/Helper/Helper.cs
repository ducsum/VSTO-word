using System;
using static System.Net.Mime.MediaTypeNames;
using Word = Microsoft.Office.Interop.Word;

namespace WordFontConverterAddin.Helper
{

    public static class UnitHelper
    {
        public const float MM_TO_POINT = 2.83465f;
        public const float CM_TO_POINT = 28.3465f;

        public static float MmToPoint(float mm)
        {
            return mm * MM_TO_POINT;
        }



        public static float CmToPoint(float cm)
        {
            return cm * CM_TO_POINT;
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

            Word.Range r = sel.Range;
            Word.ParagraphFormat pf = r.ParagraphFormat;

            pf.LeftIndent = UnitHelper.MmToPoint(leftMm);
            pf.RightIndent = UnitHelper.MmToPoint(rightMm);
            pf.FirstLineIndent = UnitHelper.MmToPoint(FirstLineIndentmm);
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
            // Ghi nội dung
            rng.Text = text;

            // Định dạng ký tự
            rng.Font.Name = fontName;
            rng.Font.Size = fontSize;
            rng.Font.Bold = bold ? 1 : 0;
            rng.Font.Italic = italic ? 1 : 0;

            // Định dạng paragraph
            rng.ParagraphFormat.Alignment = alignment;

            // --- BỔ SUNG GIÃN DÒNG THEO YÊU CẦU ---
            rng.ParagraphFormat.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle; // 1.0
            rng.ParagraphFormat.SpaceBefore = 1f; // 1pt
            rng.ParagraphFormat.SpaceAfter = 1f;  // 1pt
            rng.ParagraphFormat.SpaceBeforeAuto = 0;
            rng.ParagraphFormat.SpaceAfterAuto = 0;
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

            // Day: pad with leading zero if 1..9
            string dayStr = now.Day < 10 ? ("0" + now.Day) : now.Day.ToString();

            // Month: per request, only pad months 1 and 2 with leading zero; others remain as-is
            string monthStr = (now.Month == 1 || now.Month == 2) ? ("0" + now.Month) : now.Month.ToString();

            string text = string.Format(format, dayStr, monthStr, now.Year);

            InsertStyledText(rng, text, fontName, fontSize, bold, italic, alignment);
        }

        public static void InsertTwoLineSignature(
    Word.Range rng,
    string title = "Trưởng phòng",
    string name = "Đặng Văn Tăng",
    string fontName = "Times New Roman",
    float fontSize = 14f,
    bool bold = true,
    bool italic = false,
    Word.WdParagraphAlignment alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter
)
        {
            // 1. Chèn toàn bộ text vào một chuỗi duy nhất
            string fullText =
                title + "\r\n" +   // dòng 1
                "\r\n" +           // dòng 2
                "\r\n" +           // dòng 3
                "\r\n" +           // dòng 4
                "\r\n" +           // dòng 5
                "\r\n" +           // dòng 6
                name;              // dòng 7

            rng.InsertAfter(fullText);

            InsertStyledText(rng, fullText, fontName, fontSize, bold, italic, alignment);

        }


    }

    public static class PageSetupHelper
    {
        /// <summary>
        /// Định dạng trang Word theo tham số
        /// </summary>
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

            Word.PageSetup ps = doc.PageSetup;

            // Khổ giấy & hướng giấy
            ps.PaperSize = paperSize;
            ps.Orientation = orientation;

            // Lề trang (mm)
            ps.LeftMargin = UnitHelper.MmToPoint(leftMm);
            ps.RightMargin = UnitHelper.MmToPoint(rightMm);
            ps.TopMargin = UnitHelper.MmToPoint(topMm);
            ps.BottomMargin = UnitHelper.MmToPoint(bottomMm);
        }

        /// <summary>
        /// Set page setup for a specific Section.
        /// </summary>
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

            Word.PageSetup ps = section.PageSetup;

            ps.PaperSize = paperSize;
            ps.Orientation = orientation;

            ps.LeftMargin = UnitHelper.MmToPoint(leftMm);
            ps.RightMargin = UnitHelper.MmToPoint(rightMm);
            ps.TopMargin = UnitHelper.MmToPoint(topMm);
            ps.BottomMargin = UnitHelper.MmToPoint(bottomMm);
        }

        /// <summary>
        /// Backward-compatible wrapper used by callers that expect SetPage.
        /// </summary>
        public static void SetPage(
            Word.Document doc,
            Word.WdPaperSize paperSize,
            Word.WdOrientation orientation,
            float leftMm,
            float rightMm,
            float topMm,
            float bottomMm)
        {
            SetPageForSection(doc, paperSize, orientation, leftMm, rightMm, topMm, bottomMm);
        }
    }

    public static class PageNumberHelper
    {

            /// <summary>
            /// Chèn số trang ở HEADER – CANH GIỮA
            /// Different First Page
            /// Mỗi section bắt đầu lại từ 1
            /// Font Times New Roman – 13
            /// (Logic giống VBA Chen_so_trang)
            /// </summary>
            public static void InsertPageNumberTopCenter(Word.Document doc)
            {
                if (doc == null) return;

                foreach (Word.Section sec in doc.Sections)
                {
                    // Header chính (trang 2 trở đi)
                    Word.HeaderFooter header =
                        sec.Headers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary];

                    header.LinkToPrevious = false;

                Word.Range headerRange = header.Range;
                headerRange.Delete();

                // Canh giữa
                headerRange.ParagraphFormat.Alignment =
                    Word.WdParagraphAlignment.wdAlignParagraphCenter;

                // Thêm tab
                //headerRange.Text = "\t";

                // Chèn FIELD PAGE
                Word.Field pageField = headerRange.Fields.Add(
                    headerRange,
                    Word.WdFieldType.wdFieldPage
                );

                // Update field
                pageField.Update();

                // Font số trang (PHẢI format Field.Result)
                pageField.Result.Font.Name = "Times New Roman";
                pageField.Result.Font.Size = 13;

                // Restart numbering
                header.PageNumbers.RestartNumberingAtSection = true;
                header.PageNumbers.StartingNumber = 1;

                // Different First Page
                sec.PageSetup.DifferentFirstPageHeaderFooter = -1;
            }
        }
        }
    }
