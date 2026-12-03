using Microsoft.VisualBasic;
using Microsoft.Office.Tools.Ribbon;
using Word = Microsoft.Office.Interop.Word;
using System.Windows.Forms;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using WordFontConverterAddin.Helper;
using WordFontConverterAddin.Features.Captions;
using WordFontConverterAddin.Features.ReportStyles;
using WordFontConverterAddin.Features.DocumentTitle;
using WordFontConverterAddin.Features.Signatures;

namespace WordFontConverterAddin
{
    public partial class Ribbon1
    {
        private void Ribbon1_Load(object sender, RibbonUIEventArgs e)
        {

        }

        private void btnSetAll_Click(object sender, RibbonControlEventArgs e)
        {
            var app = Globals.ThisAddIn.Application;
            var doc = app?.ActiveDocument;
            if (doc == null)
            {
                System.Windows.Forms.MessageBox.Show("Không có tài liệu Word đang mở.");
                return;
            }

            PageSetupHelper.SetPage(
                doc,
                Word.WdPaperSize.wdPaperA4,
                Word.WdOrientation.wdOrientPortrait,
                35, 15, 25, 20
            );

            PageNumberHelper.InsertPageNumberTopCenter(doc);
        }

    
        private void button1_Click(object sender, RibbonControlEventArgs e)
        {
            var app = Globals.ThisAddIn.Application;
            var sel = app.Selection;

            if (sel != null && sel.Range != null && sel.Range.Text.Trim() != "")
            {
                string originalText = sel.Range.Text;
                string convertedText = TCVN3ToUnicode(originalText);

                sel.Range.Text = convertedText;
                sel.Font.Name = "Times New Roman";
            }
            else
            {
                System.Windows.Forms.MessageBox.Show("Vui lòng bôi đen đoạn văn bản cần chuyển!");
            }
        }

        public static string TCVN3ToUnicode(string value)
        {
            StringBuilder result = new StringBuilder(value.Length);
            for (int i = 0; i < value.Length; i++)
            {
                char c = value[i];
                int index = Array.IndexOf(tcvnchars, c);
                if (index != -1)
                {
                    result.Append(unichars[index]);
                }
                else
                {
                    result.Append(c); // giữ nguyên ký tự không phải TCVN3
                }
            }
            return result.ToString();
        }


        // TCVN3 characters
        private static char[] tcvnchars = {
        'µ', '¸', '¶', '·', '¹' ,
        '¨', '»', '¾', '¼', '½', 'Æ',
        '©', 'Ç', 'Ê', 'È', 'É', 'Ë',
        '®', 'Ì', 'Ð', 'Î', 'Ï', 'Ñ',
        'ª', 'Ò', 'Õ', 'Ó', 'Ô', 'Ö',
        '×', 'Ý', 'Ø', 'Ü', 'Þ',
        'ß', 'ã', 'á', 'â', 'ä',
        '«', 'å', 'è', 'æ', 'ç', 'é',
        '¬', 'ê', 'í', 'ë', 'ì', 'î',
        'ï', 'ó', 'ñ', 'ò', 'ô',
        '­', 'õ', 'ø', 'ö', '÷', 'ù',
        'ú', 'ý', 'û', 'ü', 'þ',
        '¡', '¢', '§', '£', '¤', '¥', '¦'};

        // Unicode characters
        private static char[] unichars = {
    'à', 'á', 'ả', 'ã', 'ạ',
    'ă', 'ằ', 'ắ', 'ẳ', 'ẵ', 'ặ',
    'â', 'ầ', 'ấ', 'ẩ', 'ẫ', 'ậ',
    'đ', 'è', 'é', 'ẻ', 'ẽ', 'ẹ',
    'ê', 'ề', 'ế', 'ể', 'ễ', 'ệ',
    'ì', 'í', 'ỉ', 'ĩ', 'ị',
    'ò', 'ó', 'ỏ', 'õ', 'ọ',
    'ô', 'ồ', 'ố', 'ổ', 'ỗ', 'ộ',
    'ơ', 'ờ', 'ớ', 'ở', 'ỡ', 'ợ',
    'ù', 'ú', 'ủ', 'ũ', 'ụ',
    'ư', 'ừ', 'ứ', 'ử', 'ữ', 'ự',
    'ỳ', 'ý', 'ỷ', 'ỹ', 'ỵ',
    'Ă', 'Â', 'Đ', 'Ê', 'Ô', 'Ơ', 'Ư'
};

        private void btnBnW_Click(object sender, RibbonControlEventArgs e)
        {
            var app = Globals.ThisAddIn.Application;
            Word.Selection sel = app?.Selection;
            if (sel == null || sel.Range == null)
                return;

            // Nếu Selection rỗng thì không làm gì
            if (string.IsNullOrWhiteSpace(sel.Range.Text) && (sel.ShapeRange == null || sel.ShapeRange.Count == 0))
                return;

            var prevCursor = Cursor.Current;
            Cursor.Current = Cursors.WaitCursor;
            bool prevScreenUpdating = app.ScreenUpdating;
            try
            {
                app.ScreenUpdating = false;

                // (Tùy chọn) thiết lập mặc định highlight cho toàn application (bỏ/comment nếu không muốn ảnh hưởng toàn cục)
                // app.Options.DefaultHighlightColorIndex = Word.WdColorIndex.wdNoHighlight;

                // Áp dụng cho Range của Selection
                ApplyBlackOnWhiteToRange(sel.Range);

                // Nếu selection chứa Shapes/TextFrames thì xử lý chúng
                try
                {
                    if (sel.ShapeRange != null && sel.ShapeRange.Count > 0)
                    {
                        foreach (Word.Shape shp in sel.ShapeRange)
                        {
                            try
                            {
                                if (shp.TextFrame != null && shp.TextFrame.HasText == -1) // -1 == True
                                {
                                    ApplyBlackOnWhiteToRange(shp.TextFrame.TextRange);
                                }
                            }
                            catch { /* bỏ qua shape không xử lý được */ }
                        }
                    }
                }
                catch { /* một số Selection không hỗ trợ ShapeRange -> bỏ qua */ }
            }
            finally
            {
                app.ScreenUpdating = prevScreenUpdating;
                Cursor.Current = prevCursor;
            }
        }

        private void ApplyBlackOnWhiteToRange(Word.Range range)
        {
            if (range == null) return;

            try
            {
                // Đặt màu chữ về "Automatic"
                // Nếu muốn dùng ColorIndex: range.Font.ColorIndex = Word.WdColorIndex.wdAuto;
                range.Font.Color = Word.WdColor.wdColorAutomatic;

                // Bỏ highlight (marker)
                range.HighlightColorIndex = Word.WdColorIndex.wdNoHighlight;

                // Đặt shading (nền đoạn) thành trắng nếu có shading
                range.Shading.BackgroundPatternColor = Word.WdColor.wdColorAutomatic;
               
            }
            catch
            {
                // Bỏ qua nếu không thể thay đổi (readonly, field, v.v.)
            }
        }

        private void ApplyTimes14(Word.Range range)
        {
            if (range == null) return;

            try
            {
                // Đặt màu chữ về "Automatic"
                // Nếu muốn dùng ColorIndex: range.Font.ColorIndex = Word.WdColorIndex.wdAuto;
                range.Font.Name = "Times New Roman";
                range.Font.Size = 14;
            }
            catch
            {
                // Bỏ qua nếu không thể thay đổi (readonly, field, v.v.)
            }
        }

        private void ApplyTimes13(Word.Range range)
        {
            if (range == null) return;

            try
            {
                // Đặt màu chữ về "Automatic"
                // Nếu muốn dùng ColorIndex: range.Font.ColorIndex = Word.WdColorIndex.wdAuto;
                range.Font.Name = "Times New Roman";
                range.Font.Size = 13;
            }
            catch
            {
                // Bỏ qua nếu không thể thay đổi (readonly, field, v.v.)
            }
        }

        private void btnTimes14_Click(object sender, RibbonControlEventArgs e)
        {
            var app = Globals.ThisAddIn.Application;
            Word.Selection sel = app?.Selection;
            if (sel == null || sel.Range == null)
                return;

            // Nếu Selection rỗng thì không làm gì
            if (string.IsNullOrWhiteSpace(sel.Range.Text) && (sel.ShapeRange == null || sel.ShapeRange.Count == 0))
                return;

            var prevCursor = Cursor.Current;
            Cursor.Current = Cursors.WaitCursor;
            bool prevScreenUpdating = app.ScreenUpdating;
            try
            {
                app.ScreenUpdating = false;

                // (Tùy chọn) thiết lập mặc định highlight cho toàn application (bỏ/comment nếu không muốn ảnh hưởng toàn cục)
                // app.Options.DefaultHighlightColorIndex = Word.WdColorIndex.wdNoHighlight;

                // Áp dụng cho Range của Selection
                ApplyTimes14(sel.Range);

                // Nếu selection chứa Shapes/TextFrames thì xử lý chúng
                try
                {
                    if (sel.ShapeRange != null && sel.ShapeRange.Count > 0)
                    {
                        foreach (Word.Shape shp in sel.ShapeRange)
                        {
                            try
                            {
                                if (shp.TextFrame != null && shp.TextFrame.HasText == -1) // -1 == True
                                {
                                    ApplyTimes14(shp.TextFrame.TextRange);
                                }
                            }
                            catch { /* bỏ qua shape không xử lý được */ }
                        }
                    }
                }
                catch { /* một số Selection không hỗ trợ ShapeRange -> bỏ qua */ }
            }
            finally
            {
                app.ScreenUpdating = prevScreenUpdating;
                Cursor.Current = prevCursor;
            }
        }

        private void btmTimes13_Click(object sender, RibbonControlEventArgs e)
        {
            var app = Globals.ThisAddIn.Application;
            Word.Selection sel = app?.Selection;
            if (sel == null || sel.Range == null)
                return;

            // Nếu Selection rỗng thì không làm gì
            if (string.IsNullOrWhiteSpace(sel.Range.Text) && (sel.ShapeRange == null || sel.ShapeRange.Count == 0))
                return;

            var prevCursor = Cursor.Current;
            Cursor.Current = Cursors.WaitCursor;
            bool prevScreenUpdating = app.ScreenUpdating;
            try
            {
                app.ScreenUpdating = false;

                // (Tùy chọn) thiết lập mặc định highlight cho toàn application (bỏ/comment nếu không muốn ảnh hưởng toàn cục)
                // app.Options.DefaultHighlightColorIndex = Word.WdColorIndex.wdNoHighlight;

                // Áp dụng cho Range của Selection
                ApplyTimes13(sel.Range);

                // Nếu selection chứa Shapes/TextFrames thì xử lý chúng
                try
                {
                    if (sel.ShapeRange != null && sel.ShapeRange.Count > 0)
                    {
                        foreach (Word.Shape shp in sel.ShapeRange)
                        {
                            try
                            {
                                if (shp.TextFrame != null && shp.TextFrame.HasText == -1) // -1 == True
                                {
                                    ApplyTimes13(shp.TextFrame.TextRange);
                                }
                            }
                            catch { /* bỏ qua shape không xử lý được */ }
                        }
                    }
                }
                catch { /* một số Selection không hỗ trợ ShapeRange -> bỏ qua */ }
            }
            finally
            {
                app.ScreenUpdating = prevScreenUpdating;
                Cursor.Current = prevCursor;
                Console.WriteLine("Đình Đức");
            }
        }

        private void ApplyParagraphSpacing(
            Word.WdLineSpacing lineRule,
            float lineSpacing,
            float before,
            float after)
        {
            var app = Globals.ThisAddIn.Application;
            var sel = app.Selection;

            if (sel == null || sel.Range == null)
            {
                MessageBox.Show("Không xác định được vùng văn bản.");
                return;
            }

            Word.Range r = sel.Range;
            Word.ParagraphFormat pf = r.ParagraphFormat;

            // Rule giãn dòng
            pf.LineSpacingRule = lineRule;

            if (lineRule == Word.WdLineSpacing.wdLineSpaceMultiple)
                pf.LineSpacing = lineSpacing;

            // Before / After
            pf.SpaceBefore = before;
            pf.SpaceAfter = after;

            // Tắt auto spacing
            pf.SpaceBeforeAuto = 0;
            pf.SpaceAfterAuto = 0;
        }


        private void btnSpace1_Click(object sender, RibbonControlEventArgs e)
        {
            ApplyParagraphSpacing(
                Word.WdLineSpacing.wdLineSpaceSingle,
                0,      // không dùng
                1f,     // before
                1f      // after
            );
        }

        private void btnSpacing1_15_Click(object sender, RibbonControlEventArgs e)
        {
            ApplyParagraphSpacing(
                Word.WdLineSpacing.wdLineSpaceMultiple,
                1.15f * 12f,
                2f,     // before
                1f      // after
            );
        }

        private void btnSpacingUser_Click(object sender, RibbonControlEventArgs e)
        {
            // Hộp thoại nhập chuỗi
            string input = Microsoft.VisualBasic.Interaction.InputBox(
                "Nhập phần đuôi giãn dòng (ví dụ: 3 → giãn 1,3; 26 → 1,26; 05 → 1,05):",
                "Nhập giá trị giãn dòng",
                "15"    // giá trị mặc định
            );

            if (string.IsNullOrWhiteSpace(input))
                return;

            // Làm sạch dữ liệu
            input = input.Trim();

            // Kiểm tra hợp lệ: chỉ được 1–2 chữ số
            if (!System.Text.RegularExpressions.Regex.IsMatch(input, @"^\d{1,2}$"))
            {
                System.Windows.Forms.MessageBox.Show("Vui lòng chỉ nhập số (1–2 chữ số).");
                return;
            }

            // Chuyển thành hệ số giãn dòng 1.xx
            float tail = float.Parse(input) / 100f;
            float spacingValue = 1.0f + tail;

            // Word dùng point → nhân 12
            float lineSpacingPt = spacingValue * 12f;

            // Áp dụng bằng hàm chung
            ApplyParagraphSpacing(
                Word.WdLineSpacing.wdLineSpaceMultiple,
                lineSpacingPt,
                1f,   // before
                1f    // after
            );
        }

        private void btnL0_R0_Click(object sender, RibbonControlEventArgs e)
        {
            IndentHelper.SetIndent(0f, 0f, 0f);
        }

        private void btnL10_R0_Click(object sender, RibbonControlEventArgs e)
        {
            IndentHelper.SetIndent(0f, 0f, 12.7f);
        }

        private void btnHN_DMY_Click(object sender, RibbonControlEventArgs e)
        {
            Word.Application app = Globals.ThisAddIn.Application;
            Word.Range rng = app.Selection.Range;

            // Gọi hàm helper để chèn ngày tháng
            IndentHelper.InsertDateVN(
                rng,
                format: "Hà Nội, ngày {0} tháng {1} năm {2}",
                fontName: "Times New Roman",
                fontSize: 13,
                bold: false,
                italic: true,
                alignment: Word.WdParagraphAlignment.wdAlignParagraphCenter
            );
        }

        private void btnDMY_Click(object sender, RibbonControlEventArgs e)
        {
            Word.Application app = Globals.ThisAddIn.Application;
            Word.Range rng = app.Selection.Range;

            // Gọi hàm helper để chèn ngày tháng
            IndentHelper.InsertDateVN(
                rng,
                format: "Ngày {0} tháng {1} năm {2}",
                fontName: "Times New Roman",
                fontSize: 13,
                bold: false,
                italic: true,
                alignment: Word.WdParagraphAlignment.wdAlignParagraphCenter
            );
        }

        private void btnshort_DMY_Click(object sender, RibbonControlEventArgs e)
        {
            Word.Application app = Globals.ThisAddIn.Application;
            Word.Range rng = app.Selection.Range;

            // Gọi hàm helper để chèn ngày tháng
            IndentHelper.InsertDateVN(
                rng,
                format: "{0}/{1}/{2}",
                fontName: "Times New Roman",
                fontSize: 13,
                bold: false,
                italic: true,
                alignment: Word.WdParagraphAlignment.wdAlignParagraphCenter
            );
        }

        private void btnTP_B8_Click(object sender, RibbonControlEventArgs e)
        {
            Word.Range rng = Globals.ThisAddIn.Application.Selection.Range;

            IndentHelper.InsertTwoLineSignature(
                rng,
                title: "TRƯỞNG PHÒNG",
                name: "Thượng tá Đặng Văn Tăng"
            );
        }

        private void btnPP_B8_Click(object sender, RibbonControlEventArgs e)
        {
            Word.Range rng = Globals.ThisAddIn.Application.Selection.Range;

            IndentHelper.InsertTwoLineSignature(
                rng,
                title: "PHÓ TRƯỞNG PHÒNG",
                name: "Trung tá Nguyễn Văn Hào"
            );
        }

        private void btnKTCN_Tang_Click(object sender, RibbonControlEventArgs e)
        {
            Word.Range rng = Globals.ThisAddIn.Application.Selection.Range;

            IndentHelper.InsertTwoLineSignature(
                rng,
                title: "PHÒNG KTCN",
                name: "Đặng Văn Tăng"
            );
        }

        private void btnKTCN_Hao_Click(object sender, RibbonControlEventArgs e)
        {
            Word.Range rng = Globals.ThisAddIn.Application.Selection.Range;

            IndentHelper.InsertTwoLineSignature(
                rng,
                title: "PHÒNG KTCN",
                name: "Nguyễn Văn Hào"
            );
        }

        private void btnGiamdoc_Click(object sender, RibbonControlEventArgs e)
        {
            Word.Range rng = Globals.ThisAddIn.Application.Selection.Range;

            IndentHelper.InsertTwoLineSignature(
                rng,
                title: "GIÁM ĐỐC",
                name: "Đại tá Nguyễn Đức Dũng"
            );
        }

        private void btnLayout_Click(object sender, RibbonControlEventArgs e)
        {
            var app = Globals.ThisAddIn.Application;
            var doc = app.ActiveDocument;
            if (doc == null) return;

            var sel = app.Selection;
            if (sel != null && sel.Range != null)
            {
                // If selection spans across multiple sections, apply to each involved section
                Word.Range r = sel.Range;
                int startSecIndex = r.Sections[1].Index;
                int endSecIndex = r.Sections[r.Sections.Count].Index;

                for (int i = startSecIndex; i <= endSecIndex; i++)
                {
                    var sec = doc.Sections[i];
                    PageSetupHelper.SetPageForSection(
                        sec,
                        Word.WdPaperSize.wdPaperA4,
                        Word.WdOrientation.wdOrientPortrait,
                        35, 15, 25, 20
                    );
                }
            }
        }

        private void btnA4ngang_Click(object sender, RibbonControlEventArgs e)
        {
            var app = Globals.ThisAddIn.Application;
            var doc = app?.ActiveDocument;
            if (doc == null)
            {
                System.Windows.Forms.MessageBox.Show("Không có tài liệu Word đang mở.");
                return;
            }

            var sel = app.Selection;
            if (sel != null && sel.Range != null)
            {
                Word.Range r = sel.Range;
                int startSecIndex = r.Sections[1].Index;
                int endSecIndex = r.Sections[r.Sections.Count].Index;

                for (int i = startSecIndex; i <= endSecIndex; i++)
                {
                    var sec = doc.Sections[i];
                    PageSetupHelper.SetPageForSection(
                        sec,
                        Word.WdPaperSize.wdPaperA4,
                        Word.WdOrientation.wdOrientLandscape,
                        10f, 10f, 20f, 15f
                    );
                }
            }
        }

        private void btnPageNumber_Click(object sender, RibbonControlEventArgs e)
        {
            var doc = Globals.ThisAddIn.Application.ActiveDocument;

            if (doc == null)
            {
                System.Windows.Forms.MessageBox.Show("Không có tài liệu Word đang mở.");
                return;
            }

            PageNumberHelper.InsertPageNumberTopCenter(doc);
        }

        private void btnThoDuc_Click(object sender, RibbonControlEventArgs e)
        {
            Word.Range rng = Globals.ThisAddIn.Application.Selection.Range;

            IndentHelper.InsertTwoLineSignature(
                rng,
                title: "KT. GIÁM ĐỐC" + "\r\n"+ "PHÓ GIÁM ĐỐC",
                name: "Đại tá Nguyễn Thọ Đức"
            );
        }

        private void btnKhuatDung_Click(object sender, RibbonControlEventArgs e)
        {
            Word.Range rng = Globals.ThisAddIn.Application.Selection.Range;

            IndentHelper.InsertTwoLineSignature(
                rng,
                title: "KT. GIÁM ĐỐC" + "\r\n" + "PHÓ GIÁM ĐỐC",
                name: "Đại tá Khuất Văn Dũng"
            );
        }

        private void btnOneRowSign_Click(object sender, RibbonControlEventArgs e)
        {
            OneRowSignHelper.CreateOneRowSign();
        }

        private void btnNormal_Click(object sender, RibbonControlEventArgs e)
        {
            FontSpacingHelper.SetNormalCharacterSpacing();
        }

        private void btnTieuDe_Click(object sender, RibbonControlEventArgs e)
        {
            TieuDeHelper.CreateTieuDe();
        }

        private void btnStyleBCTK_Click(
    object sender,
    RibbonControlEventArgs e)
        {
            StyleBCTKHelper.CreateOrUpdateStyles();
        }

        private void btnSetFirgure_Click(
            object sender,
            RibbonControlEventArgs e)
        {
            FigureCaptionHelper.InsertCaption();
        }
    }
}
