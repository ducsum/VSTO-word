using System;
using System.Runtime.InteropServices;
using Word = Microsoft.Office.Interop.Word;

namespace WordFontConverterAddin.Helper
{
    public static class OneRowSignHelper
    {
        /// <summary>
        /// Tạo bảng 1 hàng x 2 cột:
        ///
        /// - Chiều rộng = toàn bộ vùng soạn thảo giữa hai lề trái/phải.
        /// - Hai cột bằng nhau.
        /// - Bảng không có đường viền.
        /// - Ô thứ 2:
        ///     + Nội dung căn giữa theo chiều ngang.
        ///     + Nội dung nằm trên cùng.
        ///     + Font Times New Roman.
        ///     + Size 13.
        ///     + Bold.
        ///     + Không Italic.
        ///     + Không Underline.
        /// - Con trỏ được đặt vào ô thứ 2.
        /// </summary>
        public static void CreateOneRowSign()
        {
            Word.Table table = null;
            Word.Range insertRange = null;
            Word.Range cellRange = null;
            Word.Application app = null;

            try
            {
                app = Globals.ThisAddIn.Application;

                Word.Document document = app.ActiveDocument;
                Word.Selection selection = app.Selection;

                // =====================================================
                // 1. XÁC ĐỊNH SECTION HIỆN TẠI
                // =====================================================

                Word.PageSetup pageSetup =
                    selection.Range.Sections[1].PageSetup;

                // =====================================================
                // 2. TÍNH CHIỀU RỘNG VÙNG SOẠN THẢO
                // =====================================================
                //
                // PageWidth
                //      - LeftMargin
                //      - RightMargin
                //
                // Tất cả đều tính bằng point.
                //

                float tableWidth =
                    pageSetup.PageWidth
                    - pageSetup.LeftMargin
                    - pageSetup.RightMargin;

                // Đảm bảo không có giá trị âm do thiết lập trang bất thường
                if (tableWidth <= 0)
                {
                    throw new InvalidOperationException(
                        "Không xác định được chiều rộng vùng soạn thảo.");
                }

                // =====================================================
                // 3. CHUẨN BỊ VỊ TRÍ CHÈN BẢNG
                // =====================================================

                insertRange = selection.Range.Duplicate;

                // Nếu người dùng đang bôi đen text,
                // KHÔNG xóa text đó.
                //
                // Ta thu vùng chọn về cuối selection rồi chèn bảng.
                if (insertRange.Start != insertRange.End)
                {
                    insertRange.Collapse(
                        Word.WdCollapseDirection.wdCollapseEnd);
                }

                // =====================================================
                // 4. TẠO BẢNG 1 ROW x 2 COLUMN
                // =====================================================

                table = document.Tables.Add(
                    Range: insertRange,
                    NumRows: 1,
                    NumColumns: 2);

                // =====================================================
                // 5. ĐẶT CHIỀU RỘNG TOÀN BỘ BẢNG
                // =====================================================

                // Dùng đơn vị point cho PreferredWidth.
                table.PreferredWidthType =
                    Word.WdPreferredWidthType.wdPreferredWidthPoints;

                table.PreferredWidth = tableWidth;

                // Không cho Word tự động thay đổi kích thước
                // khi nhập nội dung.
                table.AllowAutoFit = false;

                table.AutoFitBehavior(
                    Word.WdAutoFitBehavior.wdAutoFitFixed);

                // =====================================================
                // 6. CHIA ĐỀU 2 CỘT
                // =====================================================

                float columnWidth = tableWidth / 2f;

                table.Columns[1].Width = columnWidth;
                table.Columns[2].Width = columnWidth;

                // =====================================================
                // 7. ẨN TOÀN BỘ ĐƯỜNG VIỀN
                // =====================================================

                table.Borders.Enable = 0;

                // Đảm bảo các border riêng lẻ cũng không hiển thị.
                table.Borders[Word.WdBorderType.wdBorderTop]
                    .LineStyle = Word.WdLineStyle.wdLineStyleNone;

                table.Borders[Word.WdBorderType.wdBorderBottom]
                    .LineStyle = Word.WdLineStyle.wdLineStyleNone;

                table.Borders[Word.WdBorderType.wdBorderLeft]
                    .LineStyle = Word.WdLineStyle.wdLineStyleNone;

                table.Borders[Word.WdBorderType.wdBorderRight]
                    .LineStyle = Word.WdLineStyle.wdLineStyleNone;

                table.Borders[Word.WdBorderType.wdBorderHorizontal]
                    .LineStyle = Word.WdLineStyle.wdLineStyleNone;

                table.Borders[Word.WdBorderType.wdBorderVertical]
                    .LineStyle = Word.WdLineStyle.wdLineStyleNone;

                // =====================================================
                // 8. LẤY CELL THỨ 2
                // =====================================================

                Word.Cell cell2 = table.Cell(1, 2);

                // =====================================================
                // 9. CĂN NỘI DUNG CELL 2
                // =====================================================

                // Căn giữa theo chiều ngang
                cell2.Range.ParagraphFormat.Alignment =
                    Word.WdParagraphAlignment.wdAlignParagraphCenter;

                // Căn lên trên theo chiều dọc
                cell2.VerticalAlignment =
                    Word.WdCellVerticalAlignment.wdCellAlignVerticalTop;

                // =====================================================
                // 10. ĐẶT FONT CHO TOÀN BỘ TEXT TRONG BẢNG
                // =====================================================

                table.Range.Font.Name = "Times New Roman";
                table.Range.Font.Size = 13;
                table.Range.Font.Bold = -1;
                table.Range.Font.Italic = 0;
                table.Range.Font.Underline =
                    Word.WdUnderline.wdUnderlineNone;

                // =====================================================
                // 11. ĐẶT FONT CHO VỊ TRÍ NHẬP LIỆU TRONG CELL 2
                // =====================================================
                //
                // Cell.Range bao gồm ký tự kết thúc cell.
                // Đặt Font cho Range này giúp nội dung nhập tiếp theo
                // kế thừa đúng định dạng.

                cellRange = cell2.Range.Duplicate;

                cellRange.Font.Name = "Times New Roman";
                cellRange.Font.Size = 13;
                cellRange.Font.Bold = -1;
                cellRange.Font.Italic = 0;
                cellRange.Font.Underline =
                    Word.WdUnderline.wdUnderlineNone;

                // =====================================================
                // 12. ĐƯA CON TRỎ VÀO CELL 2
                // =====================================================

                Word.Range cursorRange = cell2.Range.Duplicate;

                // Bỏ ký tự kết thúc cell
                if (cursorRange.End > cursorRange.Start)
                {
                    cursorRange.End--;
                }

                cursorRange.Collapse(
                    Word.WdCollapseDirection.wdCollapseStart);

                cursorRange.Select();

                // Đảm bảo định dạng nhập liệu
                app.Selection.Font.Name = "Times New Roman";
                app.Selection.Font.Size = 13;
                app.Selection.Font.Bold = -1;
                app.Selection.Font.Italic = 0;
                app.Selection.Font.Underline =
                    Word.WdUnderline.wdUnderlineNone;

                // Căn giữa ngang
                app.Selection.ParagraphFormat.Alignment =
                    Word.WdParagraphAlignment.wdAlignParagraphCenter;

                // Đặt con trỏ vào cell 2
                app.Selection.Collapse(
                    Word.WdCollapseDirection.wdCollapseStart);
            }
            catch (Exception ex)
            {
                System.Windows.Forms.MessageBox.Show(
                    "Không thể tạo bảng One Row Sign.\n\n" +
                    "Chi tiết:\n" + ex.Message,
                    "Word Font Converter",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Error);
            }
            finally
            {
                // =====================================================
                // GIẢI PHÓNG COM OBJECTS
                // =====================================================

                if (cellRange != null)
                {
                    Marshal.ReleaseComObject(cellRange);
                    cellRange = null;
                }

                if (insertRange != null)
                {
                    Marshal.ReleaseComObject(insertRange);
                    insertRange = null;
                }

                if (table != null)
                {
                    Marshal.ReleaseComObject(table);
                    table = null;
                }
            }
        }
    }
}