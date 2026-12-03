using System;
using System.Runtime.InteropServices;
using Word = Microsoft.Office.Interop.Word;

namespace WordFontConverterAddin.Features.Signatures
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

                // Borders.Enable = 0 đã tắt toàn bộ border của bảng.
                // Không gọi lại từng loại border để giảm các lượt COM dư thừa.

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
                // 10. ĐỊNH DẠNG BẢNG VÀ VỊ TRÍ NHẬP LIỆU
                // =====================================================

                // Một lần định dạng cho toàn bảng là đủ, bao gồm cả ô 2.
                table.Range.Font.Name = "Times New Roman";
                table.Range.Font.Size = 13;
                table.Range.Font.Bold = -1;
                table.Range.Font.Italic = 0;
                table.Range.Font.Underline =
                    Word.WdUnderline.wdUnderlineNone;

                // Tái sử dụng Range của cell 2 cho căn lề và đặt con trỏ.
                // Không format lại Font lần thứ hai trên cùng vùng.
                cellRange = cell2.Range.Duplicate;
                cellRange.ParagraphFormat.Alignment =
                    Word.WdParagraphAlignment.wdAlignParagraphCenter;

                // Bỏ ký tự kết thúc cell trước khi chọn vị trí nhập liệu.
                if (cellRange.End > cellRange.Start)
                    cellRange.End--;

                cellRange.Collapse(
                    Word.WdCollapseDirection.wdCollapseStart);
                cellRange.Select();

                // Đặt con trỏ vào cell 2; định dạng được kế thừa từ table.Range.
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