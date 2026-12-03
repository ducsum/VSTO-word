using Microsoft.VisualBasic;
using Microsoft.Office.Tools.Ribbon;
using Word = Microsoft.Office.Interop.Word;
using System.Windows.Forms;
using System;
using System.Runtime.InteropServices;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using WordFontConverterAddin.Helper;
using WordFontConverterAddin.Features.Captions;
using WordFontConverterAddin.Features.ReportStyles;
using WordFontConverterAddin.Features.DocumentTitle;
using WordFontConverterAddin.Features.Signatures;
using WordFontConverterAddin.Features.TextConversion;
using WordFontConverterAddin.Features.Typography;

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
                string convertedText = Tcvn3Converter.Convert(originalText);

                sel.Range.Text = convertedText;
                sel.Font.Name = "Times New Roman";
            }
            else
            {
                System.Windows.Forms.MessageBox.Show("Vui lòng bôi đen đoạn văn bản cần chuyển!");
            }
        }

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
                            catch (COMException) { /* Shape không hỗ trợ thao tác định dạng này. */ }
                        }
                    }
                }
                catch (COMException) { /* Selection hiện tại không cung cấp ShapeRange hợp lệ. */ }
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    ex.Message,
                    "Word Font Converter",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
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
            catch (COMException ex)
            {
                throw new InvalidOperationException(
                    "Không thể áp dụng "+(method==="ApplyBlackOnWhiteToRange"?"định dạng đen trắng":method==="ApplyTimes14"?"Times New Roman 14":"Times New Roman 13")+" cho vùng văn bản được chọn.",
                    ex);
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
            catch (COMException ex)
            {
                throw new InvalidOperationException(
                    "Không thể áp dụng "+(method==="ApplyBlackOnWhiteToRange"?"định dạng đen trắng":method==="ApplyTimes14"?"Times New Roman 14":"Times New Roman 13")+" cho vùng văn bản được chọn.",
                    ex);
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
            catch (COMException ex)
            {
                throw new InvalidOperationException(
                    "Không thể áp dụng "+(method==="ApplyBlackOnWhiteToRange"?"định dạng đen trắng":method==="ApplyTimes14"?"Times New Roman 14":"Times New Roman 13")+" cho vùng văn bản được chọn.",
                    ex);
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
                            catch (COMException) { /* Shape không hỗ trợ thao tác định dạng này. */ }
                        }
                    }
                }
                catch (COMException) { /* Selection hiện tại không cung cấp ShapeRange hợp lệ. */ }
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    ex.Message,
                    "Word Font Converter",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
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
                            catch (COMException) { /* Shape không hỗ trợ thao tác định dạng này. */ }
                        }
                    }
                }
                catch (COMException) { /* Selection hiện tại không cung cấp ShapeRange hợp lệ. */ }
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    ex.Message,
                    "Word Font Converter",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
            }
            finally
            {
                app.ScreenUpdating = prevScreenUpdating;
                Cursor.Current = prevCursor;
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

            Word.Range range = null;
            Word.ParagraphFormat paragraphFormat = null;
            try
            {
                range = sel.Range;
                paragraphFormat = range.ParagraphFormat;

                // Rule giãn dòng
                paragraphFormat.LineSpacingRule = lineRule;

                if (lineRule == Word.WdLineSpacing.wdLineSpaceMultiple)
                    paragraphFormat.LineSpacing = lineSpacing;

                // Before / After
                paragraphFormat.SpaceBefore = before;
                paragraphFormat.SpaceAfter = after;

                // Tắt auto spacing
                paragraphFormat.SpaceBeforeAuto = 0;
                paragraphFormat.SpaceAfterAuto = 0;
            }
            finally
            {
                if (paragraphFormat != null)
                    Marshal.ReleaseComObject(paragraphFormat);
                if (range != null)
                    Marshal.ReleaseComObject(range);
            }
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

            // Preserve the established 1–2 ASCII digit input convention.
            // The pure parser is independently covered by NUnit tests.
            float lineSpacingPt;
            if (!ParagraphSpacingValueParser.TryParseSuffixToPoints(input, out lineSpacingPt))
            {
                System.Windows.Forms.MessageBox.Show("Vui lòng chỉ nhập số (1–2 chữ số).");
                return;
            }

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
            ApplyPageLayoutToSelection(
                Word.WdPaperSize.wdPaperA4,
                Word.WdOrientation.wdOrientPortrait,
                35f, 15f, 25f, 20f);
        }

        private void btnA4ngang_Click(object sender, RibbonControlEventArgs e)
        {
            ApplyPageLayoutToSelection(
                Word.WdPaperSize.wdPaperA4,
                Word.WdOrientation.wdOrientLandscape,
                10f, 10f, 20f, 15f);
        }

        // Selection and Application belong to the live VSTO host. The Range,
        // Sections collections and Section wrappers acquired here are local
        // COM objects and are released deterministically.
        private static void ApplyPageLayoutToSelection(
            Word.WdPaperSize paperSize,
            Word.WdOrientation orientation,
            float topMm,
            float bottomMm,
            float leftMm,
            float rightMm)
        {
            Word.Application app = Globals.ThisAddIn.Application;
            Word.Document document = app.ActiveDocument;
            Word.Selection selection = app.Selection;
            Word.Range selectionRange = null;
            Word.Sections selectedSections = null;
            Word.Section firstSelectedSection = null;
            Word.Section lastSelectedSection = null;
            Word.Sections documentSections = null;

            try
            {
                if (document == null)
                {
                    MessageBox.Show("Không có tài liệu Word đang mở.");
                    return;
                }

                if (selection == null)
                    return;

                selectionRange = selection.Range;
                selectedSections = selectionRange.Sections;
                if (selectedSections == null || selectedSections.Count == 0)
                    return;

                firstSelectedSection = selectedSections[1];
                lastSelectedSection = selectedSections[selectedSections.Count];
                int startSectionIndex = firstSelectedSection.Index;
                int endSectionIndex = lastSelectedSection.Index;

                documentSections = document.Sections;
                for (int i = startSectionIndex; i <= endSectionIndex; i++)
                {
                    Word.Section section = null;
                    try
                    {
                        section = documentSections[i];
                        PageSetupHelper.SetPageForSection(
                            section,
                            paperSize,
                            orientation,
                            topMm,
                            bottomMm,
                            leftMm,
                            rightMm);
                    }
                    finally
                    {
                        if (section != null)
                            Marshal.ReleaseComObject(section);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "Không thể thiết lập khổ giấy cho vùng đã chọn.\n\n" + ex.Message,
                    "Word Font Converter",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
            finally
            {
                if (documentSections != null) Marshal.ReleaseComObject(documentSections);
                if (lastSelectedSection != null) Marshal.ReleaseComObject(lastSelectedSection);
                if (firstSelectedSection != null) Marshal.ReleaseComObject(firstSelectedSection);
                if (selectedSections != null) Marshal.ReleaseComObject(selectedSections);
                if (selectionRange != null) Marshal.ReleaseComObject(selectionRange);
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
            CaptionWorkflowHelper.ShowMenu();
        }
    }
}
