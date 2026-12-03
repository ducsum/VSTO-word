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
        /// - Có text được chọn:
        ///     Chỉ xử lý vùng được chọn.
        ///
        /// - Không có text được chọn:
        ///     Xử lý paragraph chứa con trỏ.
        ///
        /// Chỉ thay đổi:
        ///     Scale    = 100%
        ///     Spacing  = Normal
        ///     Position  = Normal
        ///     Kerning  = 0
        ///
        /// Không thay đổi:
        ///     Font Name, Size, Bold, Italic, Underline,
        ///     Font Color, Highlight...
        /// </summary>
        public static void SetNormalCharacterSpacing()
        {
            Word.Range range = null;

            try
            {
                Word.Application app = Globals.ThisAddIn.Application;
                Word.Selection selection = app.Selection;

                // =====================================================
                // 1. XÁC ĐỊNH VÙNG CẦN XỬ LÝ
                // =====================================================

                if (selection.Range.Start != selection.Range.End)
                {
                    // -------------------------------------------------
                    // Có text đang được chọn
                    // → Chỉ xử lý vùng được chọn
                    // -------------------------------------------------
                    range = selection.Range.Duplicate;
                }
                else
                {
                    // -------------------------------------------------
                    // Không có text được chọn
                    // → Xử lý paragraph chứa con trỏ
                    // -------------------------------------------------
                    range = selection.Paragraphs[1].Range.Duplicate;

                    // Bỏ ký tự kết thúc paragraph
                    if (range.End > range.Start)
                    {
                        range.End--;
                    }
                }

                // =====================================================
                // 2. ĐƯA CHARACTER SPACING VỀ NORMAL
                // =====================================================

                // Scale = 100%
                range.Font.Scaling = 100;

                // Spacing = Normal
                range.Font.Spacing = 0;

                // Position = Normal
                range.Font.Position = 0;

                // Kerning = 0
                range.Font.Kerning = 0;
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
                // Giải phóng Range COM object
                if (range != null)
                {
                    Marshal.ReleaseComObject(range);
                    range = null;
                }
            }
        }
    }
}