using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using WordFontConverterAddin.Diagnostics;
using Word = Microsoft.Office.Interop.Word;

namespace WordFontConverterAddin.Features.NoiNhan
{
    public static class NoiNhanHelper
    {
        /// <summary>
        /// Inserts the standardized 4-paragraph "Nơi nhận" recipient block at the
        /// current cursor or end of selection without using the clipboard, formatting
        /// each paragraph independently and releasing all acquired COM wrappers.
        /// </summary>
        public static void CreateNoiNhan()
        {
            Word.Application app = null;     // Shared VSTO host object: do not release.
            Word.Document document = null;   // Active host document: do not release here.
            Word.Selection selection = null; // Live Word selection: do not release.
            Word.Range selectedRange = null;
            Word.Range insertRange = null;
            Word.Paragraphs insertedParagraphs = null;
            Word.Range cursorRange = null;
            string currentStep = "Khởi tạo";

            try
            {
                app = Globals.ThisAddIn.Application;
                document = app.ActiveDocument;
                selection = app.Selection;

                if (document == null)
                {
                    System.Windows.Forms.MessageBox.Show(
                        "Vui lòng mở một tài liệu Word trước.",
                        "Word Font Converter",
                        System.Windows.Forms.MessageBoxButtons.OK,
                        System.Windows.Forms.MessageBoxIcon.Warning);
                    return;
                }

                currentStep = "Xác định vị trí chèn";
                selectedRange = selection.Range;
                insertRange = selectedRange.Duplicate;

                // Preserve existing selected text: insert at selection end rather than replacing it.
                if (insertRange.Start != insertRange.End)
                {
                    insertRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                }

                currentStep = "Chèn nội dung Nơi nhận";
                string blockText = NoiNhanSpec.BuildWordText();
                int blockStart = insertRange.Start;
                insertRange.Text = blockText;

                currentStep = "Định dạng đoạn văn Nơi nhận";
                float lineSpacingPoints = app.LinesToPoints(NoiNhanSpec.LineSpacingMultiple);
                insertedParagraphs = insertRange.Paragraphs;
                int paragraphCount = insertedParagraphs.Count;
                for (int i = 1; i <= paragraphCount; i++)
                {
                    FormatParagraphLayout(insertedParagraphs, i, lineSpacingPoints);
                }

                currentStep = "Định dạng phông chữ từng dòng Nơi nhận";
                IReadOnlyList<NoiNhanParagraphSpec> specs = NoiNhanSpec.Paragraphs;
                for (int i = 0; i < specs.Count; i++)
                {
                    NoiNhanParagraphSpec spec = specs[i];
                    FormatParagraphFont(
                        document,
                        blockStart + spec.StartOffset,
                        blockStart + spec.EndOffset,
                        spec);
                }

                currentStep = "Đặt con trỏ sau khối Nơi nhận";
                cursorRange = insertRange.Duplicate;
                cursorRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                cursorRange.Select();
            }
            catch (Exception ex)
            {
                string diagnosticId = DiagnosticLogger.LogException("Tạo Nơi nhận - " + currentStep, ex);
                System.Windows.Forms.MessageBox.Show(
                    "Không thể chèn khối Nơi nhận.\n\n" +
                    "Công đoạn: " + currentStep + "\n" +
                    "Chi tiết: " + ex.Message + "\nMã chẩn đoán: " + diagnosticId,
                    "Word Font Converter",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Error);
            }
            finally
            {
                ReleaseCom(cursorRange);
                ReleaseCom(insertedParagraphs);
                ReleaseCom(insertRange);
                ReleaseCom(selectedRange);
            }
        }

        private static void FormatParagraphLayout(
            Word.Paragraphs paragraphs,
            int index,
            float lineSpacingPoints)
        {
            Word.Paragraph paragraph = null;
            Word.Range paragraphRange = null;
            Word.ListFormat listFormat = null;
            Word.ParagraphFormat paragraphFormat = null;

            try
            {
                paragraph = paragraphs[index];
                paragraphRange = paragraph.Range;

                // Ensure literal hyphens never turn into automatic Word bullets
                // and do not inherit list formatting from a preceding paragraph.
                listFormat = paragraphRange.ListFormat;
                listFormat.RemoveNumbers();

                paragraphFormat = paragraphRange.ParagraphFormat;
                paragraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphLeft;
                paragraphFormat.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceMultiple;
                paragraphFormat.LineSpacing = lineSpacingPoints;
                paragraphFormat.LeftIndent = 0f;
                paragraphFormat.RightIndent = 0f;
                paragraphFormat.FirstLineIndent = 0f;
                paragraphFormat.SpaceBefore = 0f;
                paragraphFormat.SpaceAfter = 0f;
                paragraphFormat.SpaceBeforeAuto = 0;
                paragraphFormat.SpaceAfterAuto = 0;
            }
            finally
            {
                ReleaseCom(paragraphFormat);
                ReleaseCom(listFormat);
                ReleaseCom(paragraphRange);
                ReleaseCom(paragraph);
            }
        }

        private static void FormatParagraphFont(
            Word.Document document,
            int start,
            int end,
            NoiNhanParagraphSpec spec)
        {
            Word.Range sliceRange = null;
            Word.Font font = null;

            try
            {
                sliceRange = document.Range(start, end);
                font = sliceRange.Font;
                font.Name = NoiNhanSpec.FontName;
                font.Size = spec.FontSize;
                font.Bold = spec.Bold ? -1 : 0;
                font.Italic = spec.Italic ? -1 : 0;
                font.Underline = spec.Underline
                    ? Word.WdUnderline.wdUnderlineSingle
                    : Word.WdUnderline.wdUnderlineNone;
                font.Scaling = 100;
                font.Spacing = 0f;
                font.Position = 0;
                font.AllCaps = 0;
            }
            finally
            {
                ReleaseCom(font);
                ReleaseCom(sliceRange);
            }
        }

        private static void ReleaseCom(object comObject)
        {
            if (comObject != null && Marshal.IsComObject(comObject))
                Marshal.ReleaseComObject(comObject);
        }
    }
}
