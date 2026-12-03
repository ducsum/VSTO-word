using System;
using System.Runtime.InteropServices;
using WordFontConverterAddin.Diagnostics;
using Word = Microsoft.Office.Interop.Word;

namespace WordFontConverterAddin.Features.Signatures
{
    public static class OneRowSignHelper
    {
        /// <summary>
        /// Creates the approved 1x2 equal-width, borderless signature table.
        /// Existing selected text is preserved; the table is inserted at the
        /// selection end and the cursor finishes in the second cell.
        /// </summary>
        public static void CreateOneRowSign()
        {
            Word.Application app = null;       // Shared VSTO host object: do not release.
            Word.Document document = null;     // Active host document: do not release here.
            Word.Selection selection = null;   // Live Word selection: do not release.
            Word.Range selectedRange = null;
            Word.Sections sections = null;
            Word.Section section = null;
            Word.PageSetup pageSetup = null;
            Word.Range insertRange = null;
            Word.Table table = null;
            Word.Columns columns = null;
            Word.Column column1 = null;
            Word.Column column2 = null;
            Word.Borders borders = null;
            Word.Range tableRange = null;
            Word.Font tableFont = null;
            Word.Cell cell2 = null;
            Word.Range cellFormattingRange = null;
            Word.ParagraphFormat cellParagraphFormat = null;
            Word.Range cellRange = null;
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

                currentStep = "Xác định section và thiết lập trang";
                selectedRange = selection.Range;
                sections = selectedRange.Sections;
                section = sections[1];
                pageSetup = section.PageSetup;

                float tableWidth =
                    pageSetup.PageWidth
                    - pageSetup.LeftMargin
                    - pageSetup.RightMargin;

                if (tableWidth <= 0)
                {
                    throw new InvalidOperationException(
                        "Không xác định được chiều rộng vùng soạn thảo.");
                }

                currentStep = "Chuẩn bị vị trí chèn";
                insertRange = selectedRange.Duplicate;

                // Preserve selected text: insert at its end, never replace it.
                if (insertRange.Start != insertRange.End)
                {
                    insertRange.Collapse(
                        Word.WdCollapseDirection.wdCollapseEnd);
                }

                currentStep = "Tạo bảng 1 hàng, 2 cột";
                table = document.Tables.Add(
                    Range: insertRange,
                    NumRows: 1,
                    NumColumns: 2);

                currentStep = "Thiết lập chiều rộng và đường viền";
                table.PreferredWidthType =
                    Word.WdPreferredWidthType.wdPreferredWidthPoints;
                table.PreferredWidth = tableWidth;
                table.AllowAutoFit = false;
                table.AutoFitBehavior(
                    Word.WdAutoFitBehavior.wdAutoFitFixed);

                columns = table.Columns;
                column1 = columns[1];
                column2 = columns[2];
                float columnWidth = tableWidth / 2f;
                column1.Width = columnWidth;
                column2.Width = columnWidth;

                borders = table.Borders;
                borders.Enable = 0;

                currentStep = "Định dạng ô thứ hai";
                cell2 = table.Cell(1, 2);
                cellFormattingRange = cell2.Range;
                cellParagraphFormat = cellFormattingRange.ParagraphFormat;
                cellParagraphFormat.Alignment =
                    Word.WdParagraphAlignment.wdAlignParagraphCenter;
                cell2.VerticalAlignment =
                    Word.WdCellVerticalAlignment.wdCellAlignVerticalTop;

                currentStep = "Định dạng bảng và đặt con trỏ";
                tableRange = table.Range;
                tableFont = tableRange.Font;
                tableFont.Name = "Times New Roman";
                tableFont.Size = 13;
                tableFont.Bold = -1;
                tableFont.Italic = 0;
                tableFont.Underline =
                    Word.WdUnderline.wdUnderlineNone;

                // Reuse the second-cell range for alignment and cursor placement.
                cellRange = cellFormattingRange.Duplicate;

                // Exclude the end-of-cell marker before collapsing to the input point.
                if (cellRange.End > cellRange.Start)
                    cellRange.End--;

                cellRange.Collapse(
                    Word.WdCollapseDirection.wdCollapseStart);
                cellRange.Select();
                selection.Collapse(
                    Word.WdCollapseDirection.wdCollapseStart);
            }
            catch (Exception ex)
            {
                string diagnosticId = DiagnosticLogger.LogException("Tạo chữ ký một hàng - " + currentStep, ex);
                System.Windows.Forms.MessageBox.Show(
                    "Không thể tạo bảng One Row Sign.\n\n" +
                    "Công đoạn: " + currentStep + "\n" +
                    "Chi tiết:\n" + ex.Message + "\nMã chẩn đoán: " + diagnosticId,
                    "Word Font Converter",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Error);
            }
            finally
            {
                ReleaseCom(cellParagraphFormat);
                ReleaseCom(cellRange);
                ReleaseCom(cellFormattingRange);
                ReleaseCom(cell2);
                ReleaseCom(tableFont);
                ReleaseCom(tableRange);
                ReleaseCom(borders);
                ReleaseCom(column2);
                ReleaseCom(column1);
                ReleaseCom(columns);
                ReleaseCom(table);
                ReleaseCom(insertRange);
                ReleaseCom(pageSetup);
                ReleaseCom(section);
                ReleaseCom(sections);
                ReleaseCom(selectedRange);
            }
        }

        private static void ReleaseCom(object comObject)
        {
            if (comObject != null && Marshal.IsComObject(comObject))
                Marshal.ReleaseComObject(comObject);
        }
    }
}
