using System;
using System.Runtime.InteropServices;
using Word = Microsoft.Office.Interop.Word;

namespace WordFontConverterAddin.Helper
{
    public static class FontSpacingHelper
    {
        /// <summary>
        /// Đưa Character Spacing của vùng văn bản về trạng thái Normal.
        ///
        /// - Có text được chọn: chỉ xử lý vùng được chọn.
        /// - Không có text được chọn: xử lý paragraph chứa con trỏ.
        ///
        /// Chỉ thay đổi Scale, Spacing, Position và Kerning.
        /// Không thay đổi Font Name, Size, Bold, Italic, Underline,
        /// Font Color hoặc Highlight.
        /// </summary>
        public static void SetNormalCharacterSpacing()
        {
            Word.Range selectionRange = null;
            Word.Range paragraphRange = null;
            Word.Range range = null;
            Word.Paragraphs paragraphs = null;
            Word.Paragraph paragraph = null;
            Word.Font font = null;

            try
            {
                Word.Application app = Globals.ThisAddIn.Application;
                Word.Selection selection = app.Selection; // Host-owned; do not release.

                // Capture the live selection range once. Selection itself remains
                // owned by the Word host and is deliberately not released.
                selectionRange = selection.Range;

                if (selectionRange.Start != selectionRange.End)
                {
                    // A non-empty selection: format only the selected text.
                    range = selectionRange.Duplicate;
                }
                else
                {
                    // A collapsed cursor: format its containing paragraph.
                    paragraphs = selection.Paragraphs;
                    paragraph = paragraphs[1];
                    paragraphRange = paragraph.Range;
                    range = paragraphRange.Duplicate;

                    // Exclude the paragraph mark, preserving the original scope.
                    if (range.End > range.Start)
                        range.End--;
                }

                // Capture the Font wrapper once rather than acquiring it through
                // four untracked property-chain calls.
                font = range.Font;
                font.Scaling = 100;
                font.Spacing = 0;
                font.Position = 0;
                font.Kerning = 0;
            }
            catch (Exception ex)
            {
                System.Windows.Forms.MessageBox.Show(
                    "Không thể đưa Character Spacing về Normal.\n\n" +
                    "Chi tiết:\n" + ex.Message,
                    "Word Font Converter",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Error);
            }
            finally
            {
                if (font != null)
                    Marshal.ReleaseComObject(font);
                if (range != null)
                    Marshal.ReleaseComObject(range);
                if (paragraphRange != null)
                    Marshal.ReleaseComObject(paragraphRange);
                if (paragraph != null)
                    Marshal.ReleaseComObject(paragraph);
                if (paragraphs != null)
                    Marshal.ReleaseComObject(paragraphs);
                if (selectionRange != null)
                    Marshal.ReleaseComObject(selectionRange);
            }
        }
    }
}
