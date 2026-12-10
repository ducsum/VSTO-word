using System;
using System.Runtime.InteropServices;
using WordFontConverterAddin.Diagnostics;
using WordFontConverterAddin.Helper;
using Word = Microsoft.Office.Interop.Word;

namespace WordFontConverterAddin.Features.DocumentTitle
{
    public static class TieuDeHelper
    {
        // ============================================================
        // ĐƠN VỊ
        // ============================================================

        private const float MM_TO_POINT = 2.83464575f;

        private static float MmToPoint(float mm)
        {
            return mm * MM_TO_POINT;
        }

        // ============================================================
        // FONT
        // ============================================================

        private const string FONT_NAME = "Times New Roman";

        // ============================================================
        // THÔNG SỐ SHAPE LINE
        // ============================================================

        // Khoảng cách từ đầu paragraph tới line.
        //
        // Vì Shape được đặt RelativeVerticalPosition = Paragraph,
        // giá trị này không phụ thuộc vào tọa độ trang.
        //
        // Với font 13 pt, khoảng 14-15 pt thường nằm ngay dưới dòng.
        private const float LINE_TOP_OFFSET = 15.9f; // Move underline down by approximately 0.5 mm.

        // Độ dày đường line.
        private const float LINE_WEIGHT = 0.75f;

        [DllImport("user32.dll")]
        private static extern uint GetDpiForWindow(IntPtr hwnd);

        // ============================================================
        // HÀM CHÍNH
        // ============================================================

        /// <summary>
        /// Tạo bảng tiêu đề 2 hàng x 2 cột.
        ///
        /// Cột 1 = 79.5 mm
        /// Cột 2 = 80.5 mm
        ///
        /// Tất cả nội dung:
        /// - Căn giữa ngang
        /// - Căn trên
        ///
        /// Hàng 1:
        ///   Ô 1:
        ///       TỔNG CỤC CÔNG NGHIỆP QUỐC PHÒNG
        ///       NHÀ MÁY Z199
        ///
        ///   Ô 2:
        ///       CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM
        ///       Độc lập - Tự do - Hạnh phúc
        ///
        /// Hàng 2:
        ///   Ô 1:
        ///       [blank]
        ///       Số:      /Z199-KTCN
        ///       V/v
        ///
        ///   Ô 2:
        ///       [blank]
        ///       Hà Nội, ngày ... tháng ... năm ...
        ///
        /// Hai đường gạch dưới là Shape Line,
        /// không sử dụng Underline.
        /// </summary>
        public static void CreateTieuDe()
        {
            CreateTieuDeCore(DocumentTitleHeaderSpec.Standard);
        }

        /// <summary>
        /// Tạo tiêu đề đơn vị với ô tiêu đề trái gồm 2 dòng:
        /// "NHÀ MÁY Z199" (Times New Roman 13, thường, căn giữa) và
        /// "PHÒNG KTCN" (Times New Roman 13, in đậm, căn giữa, có gạch chân),
        /// không có Số/V/v ở ô trái dưới và giữ nguyên dòng ngày tháng bên phải.
        /// </summary>
        public static void CreateTieuDeDonVi()
        {
            CreateTieuDeCore(DocumentTitleHeaderSpec.Unit);
        }

        // Shared implementation keeps geometry, typography, date layout,
        // COM ownership and monitor-independent underline widths consistent.
        private static void CreateTieuDeCore(DocumentTitleHeaderSpec headerSpec)
        {
            int unitTitleParagraph = headerSpec.UnitTitleParagraphIndex;
            Word.Table table = null;
            Word.Document document = null;
            Word.Range insertRange = null;
            Word.Range currentSelectionRange = null;
            string currentStep = "Khởi tạo";

            try
                {
                    Word.Application app = Globals.ThisAddIn.Application;
                    if (!TryGetActiveDocument(app, out document))
                    {
                        System.Windows.Forms.MessageBox.Show(
                            DiagnosticLogger.MissingDocumentWarningMessage,
                            "Word Font Converter",
                            System.Windows.Forms.MessageBoxButtons.OK,
                            System.Windows.Forms.MessageBoxIcon.Warning);
                        return;
                    }

                    Word.Selection selection = app.Selection;
                    if (selection == null)
                    {
                        System.Windows.Forms.MessageBox.Show(
                            "Không xác định được vị trí con trỏ trong tài liệu Word.",
                            "Word Font Converter",
                            System.Windows.Forms.MessageBoxButtons.OK,
                            System.Windows.Forms.MessageBoxIcon.Warning);
                        return;
                    }

                    // =====================================================
                    // 1. XÁC ĐỊNH VỊ TRÍ CHÈN
                    // =====================================================

                    currentStep = "Xác định vị trí chèn";

                    // Read the current selection range once, then release it after
                    // deriving the insertion range. Selection itself is host-owned.
                    currentSelectionRange = selection.Range;
                    bool hasSelection =
                        currentSelectionRange.Start != currentSelectionRange.End;

                    if (hasSelection)
                    {
                        selection.Collapse(
                            Word.WdCollapseDirection.wdCollapseEnd);
                    }

                    // Release the first locally-acquired Range before obtaining
                    // the refreshed selection range. Clear the variable immediately:
                    // if Selection.Range throws, the outer finally must not release
                    // the same RCW a second time.
                    Marshal.ReleaseComObject(currentSelectionRange);
                    currentSelectionRange = null;
                    currentSelectionRange = selection.Range;

                    // Range tại vị trí hiện tại (không chèn dấu Enter thừa)
                    insertRange = currentSelectionRange.Duplicate;

                    // =====================================================
                    // 2. TẠO BẢNG 2 x 2
                    // =====================================================

                    currentStep = "Tạo bảng tiêu đề 2 hàng x 2 cột";
                    table = document.Tables.Add(
                        Range: insertRange,
                        NumRows: 2,
                        NumColumns: 2);

                    currentStep = "Thiết lập kích thước bảng và cột";

                    // =====================================================
                    // 3. KÍCH THƯỚC BẢNG
                    // =====================================================

                    // Use the available text width of the current section. A fixed
                    // 160 mm title does not fit A5 portrait pages and can make
                    // Word.GetPoint fail while positioning the underline Shapes.
                    float availableWidth = GetAvailableTextWidth(insertRange);
                    float requestedCol1Width = MmToPoint(79.5f);
                    float requestedCol2Width = MmToPoint(80.5f);
                    float requestedTotalWidth = requestedCol1Width + requestedCol2Width;
                    float scale = availableWidth > 0 && availableWidth < requestedTotalWidth
                        ? availableWidth / requestedTotalWidth
                        : 1f;

                    float col1Width = requestedCol1Width * scale;
                    float col2Width = requestedCol2Width * scale;
                    float totalWidth = col1Width + col2Width;

                    table.PreferredWidthType =
                        Word.WdPreferredWidthType.wdPreferredWidthPoints;

                    table.PreferredWidth = totalWidth;

                    // Không cho Word tự động thay đổi kích thước.
                    table.AllowAutoFit = false;

                    table.AutoFitBehavior(
                        Word.WdAutoFitBehavior.wdAutoFitFixed);

                    // Thiết lập giãn dòng và khoảng trước/sau cho toàn bộ các paragraph trong bảng
                    // Line spacing = single (1.0), SpaceBefore = 1pt, SpaceAfter = 1pt
                    Word.Range tableRange = null;
                    Word.ParagraphFormat tableParagraphFormat = null;
                    try
                    {
                        tableRange = table.Range;
                        tableParagraphFormat = tableRange.ParagraphFormat;
                        tableParagraphFormat.LineSpacingRule =
                            Word.WdLineSpacing.wdLineSpaceSingle;
                        tableParagraphFormat.SpaceBefore = 1f;
                        tableParagraphFormat.SpaceAfter = 1f;
                        tableParagraphFormat.SpaceBeforeAuto = 0;
                        tableParagraphFormat.SpaceAfterAuto = 0;
                    }
                    catch (COMException ex)
                    {
                        // This layout refinement is optional; keep title creation working,
                        // but retain the COM failure for troubleshooting.
                        DiagnosticLogger.LogException("Định dạng paragraph bảng tiêu đề (tùy chọn)", ex);
                    }
                    finally
                    {
                        if (tableParagraphFormat != null)
                            Marshal.ReleaseComObject(tableParagraphFormat);
                        if (tableRange != null)
                            Marshal.ReleaseComObject(tableRange);
                    }

                    // Set widths through the cells rather than Table.Columns.
                    // Word can report a mixed-width Columns collection when a new
                    // table is inserted immediately after/adjacent to an existing
                    // table with merged or non-uniform cells. Accessing table.Columns
                    // then throws even though the new 2x2 table itself is valid.
                    // Cell.SetWidth works at the cell level and avoids that collection.
                    currentStep = "Thiết lập chiều rộng hai cột";
                    for (int rowIndex = 1; rowIndex <= 2; rowIndex++)
                    {
                        Word.Cell firstCell = null;
                        Word.Cell secondCell = null;
                        try
                        {
                            firstCell = table.Cell(rowIndex, 1);
                            secondCell = table.Cell(rowIndex, 2);

                            firstCell.SetWidth(
                                col1Width,
                                Word.WdRulerStyle.wdAdjustNone);
                            secondCell.SetWidth(
                                col2Width,
                                Word.WdRulerStyle.wdAdjustNone);
                        }
                        finally
                        {
                            if (secondCell != null) Marshal.ReleaseComObject(secondCell);
                            if (firstCell != null) Marshal.ReleaseComObject(firstCell);
                        }
                    }

                    // =====================================================
                    // 4. ẨN TOÀN BỘ BORDER
                    // =====================================================

                    Word.Borders borders = null;
                    try
                    {
                        borders = table.Borders;
                        borders.Enable = 0;
                    }
                    finally
                    {
                        if (borders != null) Marshal.ReleaseComObject(borders);
                    }

                    // =====================================================
                    // 5. CẤU HÌNH TẤT CẢ CELL
                    //
                    // Horizontal = Center
                    // Vertical   = Top
                    // =====================================================

                    currentStep = "Căn giữa và căn trên bốn ô tiêu đề";
                    for (int row = 1; row <= 2; row++)
                    {
                        for (int col = 1; col <= 2; col++)
                        {
                            Word.Cell cell = null;
                            Word.Range cellSourceRange = null;
                            Word.Range cellRange = null;

                            try
                            {
                                cell = table.Cell(row, col);

                                cell.VerticalAlignment =
                                    Word.WdCellVerticalAlignment
                                        .wdCellAlignVerticalTop;

                                cellSourceRange = cell.Range;
                                cellRange = cellSourceRange.Duplicate;

                                SetParagraphAlignment(cellRange, Word.WdParagraphAlignment.wdAlignParagraphCenter);
                            }
                            finally
                            {
                                if (cellRange != null)
                                    Marshal.ReleaseComObject(cellRange);
                                if (cellSourceRange != null)
                                    Marshal.ReleaseComObject(cellSourceRange);

                                if (cell != null)
                                {
                                    Marshal.ReleaseComObject(cell);
                                }
                            }
                        }
                    }

                    currentStep = "Định dạng nội dung các ô tiêu đề";

                    // =====================================================
                    // 6. Ô 1 - HÀNG 1
                    //
                    // TỔNG CỤC CÔNG NGHIỆP QUỐC PHÒNG
                    //
                    // TNR 13
                    // Normal
                    // Scale 90%
                    // Condensed 1 pt
                    // =====================================================

                    SetCellText(
                        table, 1, 1,
                        headerSpec.BuildLeftCellText());

                    // Dòng 1 của ô tiêu đề trái.
                    WithOwnedRange(GetParagraphContent(table, 1, 1, 1), ownedRange =>
                    {
                        SetFont(
                            ownedRange,
                            size: headerSpec.FirstLineFontSize,
                            bold: headerSpec.FirstLineBold,
                            italic: false,
                            underline: Word.WdUnderline.wdUnderlineNone,
                            scaling: headerSpec.FirstLineScaling,
                            spacing: headerSpec.FirstLineSpacing);

                        SetParagraphAlignment(ownedRange, Word.WdParagraphAlignment.wdAlignParagraphCenter);
                    });

                // Dòng 2 của ô tiêu đề trái ("NHÀ MÁY Z199" ở mẫu chuẩn,
                // "PHÒNG KTCN" ở mẫu tiêu đề đơn vị).
                WithOwnedRange(GetParagraphContent(table, 1, 1, unitTitleParagraph), ownedRange =>
                {
                    SetFont(
                        ownedRange,
                        size: headerSpec.UnitFontSize,
                        bold: headerSpec.UnitBold,
                        italic: false,
                        underline: Word.WdUnderline.wdUnderlineNone,
                        scaling: 100,
                        spacing: 0);

                    SetParagraphAlignment(ownedRange, Word.WdParagraphAlignment.wdAlignParagraphCenter);
                });

                // =====================================================
                // 7. Ô 2 - HÀNG 1
                //
                // CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM
                //
                // TNR 13
                // Bold
                // Scale 90%
                // Condensed 1 pt
                // =====================================================

                SetCellText(
                    table, 1, 2,
                    "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\r" +
                    "Độc lập - Tự do - Hạnh phúc");

                // Dòng 1
                WithOwnedRange(GetParagraphContent(table, 1, 2, 1), ownedRange =>
                {

                    SetFont(
                        ownedRange,
                        size: 13,
                        bold: true,
                        italic: false,
                        underline: Word.WdUnderline.wdUnderlineNone,
                        scaling: 90,
                        spacing: -1);

                    SetParagraphAlignment(ownedRange, Word.WdParagraphAlignment.wdAlignParagraphCenter);
                });

                // Dòng 2
                WithOwnedRange(GetParagraphContent(table, 1, 2, 2), ownedRange =>
                {

                    SetFont(
                        ownedRange,
                        size: 13,
                        bold: true,
                        italic: false,
                        underline: Word.WdUnderline.wdUnderlineNone,
                        scaling: 100,
                        spacing: 0);

                    SetParagraphAlignment(ownedRange, Word.WdParagraphAlignment.wdAlignParagraphCenter);
                });

                // =====================================================
                // 8. Ô 1 - HÀNG 2
                //
                // Mẫu chuẩn:
                //   Dòng 1: trống
                //   Dòng 2: Số:      /Z199-KTCN
                //   Dòng 3: V/v
                // Mẫu tiêu đề đơn vị: bỏ trống (không chèn Số và V/v).
                // =====================================================

                if (headerSpec.IncludeDocumentNumberAndSubject)
                {
                    SetCellText(
                        table, 2, 1,
                        "\r" +
                        "Số:      /Z199-KTCN\r" +
                        "V/v");

                    // Toàn bộ cell.
                    WithOwnedRange(GetCellContentRange(table, 2, 1), ownedRange =>
                    {

                        SetBasicFont(
                            ownedRange,
                            bold: false,
                            italic: false,
                            underline: Word.WdUnderline.wdUnderlineNone);

                        SetParagraphAlignment(ownedRange, Word.WdParagraphAlignment.wdAlignParagraphCenter);
                    });

                    // -----------------------------------------------------
                    // Dòng "Số:      /Z199-KTCN"
                    // -----------------------------------------------------

                    WithOwnedRange(GetParagraphContent(table, 2, 1, 2), ownedRange =>
                    {

                        SetFont(
                            ownedRange,
                            size: 13,
                            bold: false,
                            italic: false,
                            underline: Word.WdUnderline.wdUnderlineNone,
                            scaling: 100,
                            spacing: 0);

                        SetParagraphAlignment(ownedRange, Word.WdParagraphAlignment.wdAlignParagraphCenter);
                    });

                    // -----------------------------------------------------
                    // Dòng "V/v"
                    // -----------------------------------------------------

                    WithOwnedRange(GetParagraphContent(table, 2, 1, 3), ownedRange =>
                    {

                        SetFont(
                            ownedRange,
                            size: 12,
                            bold: false,
                            italic: false,
                            underline: Word.WdUnderline.wdUnderlineNone,
                            scaling: 100,
                            spacing: 0);

                        SetParagraphAlignment(ownedRange, Word.WdParagraphAlignment.wdAlignParagraphCenter);
                    });
                }
                // =====================================================
                // 9. Ô 2 - HÀNG 2
                //
                // Dòng 1: trống
                // Dòng 2: Hà Nội, ngày ... tháng ... năm ...
                // =====================================================

                SetCellText(table, 2, 2, "\r");

                // -----------------------------------------------------
                // Dùng chính InsertDateVN của bạn.
                // -----------------------------------------------------

                WithOwnedRange(GetParagraphInsertionRange(table, 2, 2, 2), ownedRange =>
                {

                    IndentHelper.InsertDateVN(
                        ownedRange,
                        format: "Hà Nội, ngày {0} tháng {1} năm {2}",
                        fontName: FONT_NAME,
                        fontSize: 13,
                        bold: false,
                        italic: true,
                        alignment:
                            Word.WdParagraphAlignment
                                .wdAlignParagraphCenter);
                });

                // =====================================================
                // 10. TẠO LINE DƯỚI "NHÀ MÁY Z199"
                //
                // Line dài 2/3 chiều rộng chữ.
                // Nằm chính giữa chữ.
                // =====================================================

                WithOwnedRange(GetParagraphContent(table, 1, 1, unitTitleParagraph), ownedRange =>
                {

                    currentStep = "Tạo đường gạch dưới tiêu đề đơn vị";
                    AddUnderlineShape(
                        document,
                        ownedRange,
                        fraction: 1f,
                        widthAdjustment: DocumentTitleHeaderSpec.UnitUnderlineWidthAdjustment,
                        name: "TieuDe_Line_NhaMayZ199");
                });

                // =====================================================
                // 11. TẠO LINE DƯỚI
                //
                // "Độc lập - Tự do - Hạnh phúc"
                //
                // Line bằng chiều rộng chữ, không nới thêm hai bên.
                // =====================================================

                WithOwnedRange(GetParagraphContent(table, 1, 2, 2), ownedRange =>
                {

                    currentStep = "Tạo đường gạch dưới Độc lập - Tự do - Hạnh phúc";
                    AddUnderlineShape(
                        document,
                        ownedRange,
                        fraction: 1f,
                        widthAdjustment: DocumentTitleHeaderSpec.MottoUnderlineWidthAdjustment,
                        name: "TieuDe_Line_DocLapTuDoHanhPhuc");
                });

                // =====================================================
                // 12. ĐƯA CON TRỎ RA DẤU ENTER NGAY SAU BẢNG
                // =====================================================

                currentStep = "Đặt con trỏ tại dấu Enter sau bảng tiêu đề";
                Word.Range tableEndRange = null;
                Word.Range cursorRange = null;

                try
                {
                    tableEndRange = table.Range;
                    int positionAfterTable = tableEndRange.End;

                    // Word giữ một paragraph mark ngay sau bảng.
                    // Đặt con trỏ tại vị trí này để người dùng nhập tiếp nội dung,
                    // không để con trỏ nằm trước dòng "Hà Nội".
                    cursorRange = document.Range(
                        positionAfterTable,
                        positionAfterTable);
                    cursorRange.Select();
                }
                finally
                {
                    if (cursorRange != null)
                        Marshal.ReleaseComObject(cursorRange);
                    if (tableEndRange != null)
                        Marshal.ReleaseComObject(tableEndRange);
                }
            }
            catch (Exception ex)
            {
                string diagnosticId = DiagnosticLogger.LogException("Tạo tiêu đề văn bản - " + currentStep, ex);
                // Do not delete a partially-created title. The user may want to
                // adjust the table manually after a layout/Shape operation fails.
                if (table != null)
                {
                    Word.Range partialTitleRange = null;
                    try
                    {
                        partialTitleRange = table.Range;
                        partialTitleRange.Select();
                    }
                    catch (COMException selectionException)
                    {
                        // Preserve the original title-creation failure as primary.
                        DiagnosticLogger.LogException("Chọn vùng tiêu đề đã tạo dở để sửa thủ công", selectionException);
                    }
                    finally
                    {
                        if (partialTitleRange != null)
                            Marshal.ReleaseComObject(partialTitleRange);
                    }
                }

                System.Windows.Forms.MessageBox.Show(
                    "Không thể hoàn tất Tiêu đề. Phần đã tạo được giữ nguyên để bạn chỉnh sửa thủ công nếu cần.\n\n" +
                    "Công đoạn: " + currentStep + "\n" +
                    "Chi tiết: " + ex.Message + "\nMã chẩn đoán: " + diagnosticId,
                    "Word Font Converter",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Error);
            }
            finally
            {
                if (currentSelectionRange != null)
                {
                    Marshal.ReleaseComObject(currentSelectionRange);
                    currentSelectionRange = null;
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

                // ActiveDocument is owned by the Word host. Keep its RCW
                // alive for VSTO and other callbacks that may share it.
            }
        }

        private static bool TryGetActiveDocument(
            Word.Application app,
            out Word.Document document)
        {
            document = null;
            if (app == null)
                return false;

            Word.Documents documents = null;
            try
            {
                documents = app.Documents;
                int openCount = documents != null ? documents.Count : 0;
                if (openCount <= 0)
                    return false;

                document = app.ActiveDocument;
                return DiagnosticLogger.HasActiveDocument(openCount, document != null);
            }
            catch (COMException)
            {
                document = null;
                return false;
            }
            finally
            {
                if (documents != null)
                    Marshal.ReleaseComObject(documents);
            }
        }

        private static float GetAvailableTextWidth(Word.Range insertionRange)
        {
            Word.Sections sections = null;
            Word.Section section = null;
            Word.PageSetup pageSetup = null;

            try
            {
                sections = insertionRange.Sections;
                if (sections == null || sections.Count == 0)
                    return 0;

                section = sections[1];
                pageSetup = section.PageSetup;

                // In a multi-column section, the title must fit inside the
                // active text column, not across the full page text area.
                float width;
                Word.TextColumns textColumns = null;
                Word.TextColumn firstTextColumn = null;
                try
                {
                    textColumns = pageSetup.TextColumns;
                    if (textColumns != null && textColumns.Count > 1)
                    {
                        firstTextColumn = textColumns[1];
                        width = firstTextColumn.Width;
                    }
                    else
                    {
                        width = pageSetup.PageWidth
                            - pageSetup.LeftMargin
                            - pageSetup.RightMargin
                            - pageSetup.Gutter;
                    }
                }
                finally
                {
                    if (firstTextColumn != null) Marshal.ReleaseComObject(firstTextColumn);
                    if (textColumns != null) Marshal.ReleaseComObject(textColumns);
                }

                // Keep a small safety allowance for cell margins and rounding.
                return Math.Max(0, width); // Preserve the full 160 mm when the page text area allows it.
            }
            finally
            {
                if (pageSetup != null) Marshal.ReleaseComObject(pageSetup);
                if (section != null) Marshal.ReleaseComObject(section);
                if (sections != null) Marshal.ReleaseComObject(sections);
            }
        }

        // Execute an operation with a locally-created Range and always release
        // its RCW, including when Word throws during formatting or insertion.
        private static void WithOwnedRange(
            Word.Range range,
            Action<Word.Range> action)
        {
            if (range == null)
                throw new ArgumentNullException(nameof(range));
            if (action == null)
                throw new ArgumentNullException(nameof(action));

            try
            {
                action(range);
            }
            finally
            {
                Marshal.ReleaseComObject(range);
            }
        }

        // ============================================================
        // SET FONT
        // ============================================================

        private static void SetFont(
            Word.Range range,
            float size,
            bool bold,
            bool italic,
            Word.WdUnderline underline,
            int scaling,
            float spacing)
        {
            Word.Font font = null;
            try
            {
                font = range.Font;
                font.Name = FONT_NAME;
                font.Size = size;
                font.Bold = bold ? -1 : 0;
                font.Italic = italic ? -1 : 0;
                font.Underline = underline;
                font.Scaling = scaling;
                font.Spacing = spacing;
                font.Position = 0;
            }
            finally
            {
                if (font != null)
                    Marshal.ReleaseComObject(font);
            }
        }

        private static void SetParagraphAlignment(
            Word.Range range,
            Word.WdParagraphAlignment alignment)
        {
            Word.ParagraphFormat paragraphFormat = null;
            try
            {
                paragraphFormat = range.ParagraphFormat;
                paragraphFormat.Alignment = alignment;
            }
            finally
            {
                if (paragraphFormat != null)
                    Marshal.ReleaseComObject(paragraphFormat);
            }
        }

        private static void SetBasicFont(
            Word.Range range,
            bool bold,
            bool italic,
            Word.WdUnderline underline)
        {
            Word.Font font = null;
            try
            {
                font = range.Font;
                font.Name = FONT_NAME;
                font.Bold = bold ? -1 : 0;
                font.Italic = italic ? -1 : 0;
                font.Underline = underline;
            }
            finally
            {
                if (font != null)
                    Marshal.ReleaseComObject(font);
            }
        }

        // ============================================================
        // LẤY RANGE NỘI DUNG CELL
        // ============================================================

        // Acquires and releases the temporary Cell and duplicated Range.
        private static void SetCellText(
            Word.Table table,
            int rowIndex,
            int columnIndex,
            string text)
        {
            Word.Cell cell = null;
            Word.Range range = null;
            try
            {
                cell = table.Cell(rowIndex, columnIndex);
                range = GetCellContentRange(cell);
                range.Text = text;
            }
            finally
            {
                if (range != null) Marshal.ReleaseComObject(range);
                if (cell != null) Marshal.ReleaseComObject(cell);
            }
        }

        // Table overload owns the temporary Cell wrapper; returned Range is caller-owned.
        private static Word.Range GetCellContentRange(
            Word.Table table,
            int rowIndex,
            int columnIndex)
        {
            Word.Cell cell = null;
            try
            {
                cell = table.Cell(rowIndex, columnIndex);
                return GetCellContentRange(cell);
            }
            finally
            {
                if (cell != null) Marshal.ReleaseComObject(cell);
            }
        }

        private static Word.Range GetCellContentRange(
            Word.Cell cell)
        {
            Word.Range sourceRange = null;
            Word.Range range = null;
            bool ownershipTransferred = false;

            try
            {
                sourceRange = cell.Range;
                range = sourceRange.Duplicate;

                // Bỏ end-of-cell marker.
                if (range.End > range.Start)
                    range.End -= 1;

                ownershipTransferred = true;
                return range;
            }
            finally
            {
                if (!ownershipTransferred && range != null)
                    Marshal.ReleaseComObject(range);
                if (sourceRange != null)
                    Marshal.ReleaseComObject(sourceRange);
            }
        }

        // ============================================================
        // LẤY NỘI DUNG PARAGRAPH THỨ N
        // ============================================================

        // Table overload owns and releases the temporary Cell wrapper.
        // The returned duplicated Range remains caller-owned.
        private static Word.Range GetParagraphContent(
            Word.Table table,
            int rowIndex,
            int columnIndex,
            int paragraphIndex)
        {
            Word.Cell cell = null;
            try
            {
                cell = table.Cell(rowIndex, columnIndex);
                return GetParagraphContent(cell, paragraphIndex);
            }
            finally
            {
                if (cell != null)
                    Marshal.ReleaseComObject(cell);
            }
        }

        private static Word.Range GetParagraphContent(
            Word.Cell cell,
            int paragraphIndex)
        {
            Word.Range sourceCellRange = null;
            Word.Range cellRange = null;
            Word.Paragraphs paragraphs = null;
            Word.Paragraph paragraph = null;
            Word.Range paragraphRange = null;
            Word.Range range = null;
            bool ownershipTransferred = false;

            try
            {
                sourceCellRange = cell.Range;
                cellRange = sourceCellRange.Duplicate;
                paragraphs = cellRange.Paragraphs;
                paragraph = paragraphs[paragraphIndex];
                paragraphRange = paragraph.Range;
                range = paragraphRange.Duplicate;

                // Bỏ paragraph mark.
                if (range.End > range.Start)
                    range.End -= 1;

                ownershipTransferred = true;
                return range;
            }
            finally
            {
                if (!ownershipTransferred && range != null)
                    Marshal.ReleaseComObject(range);
                if (paragraphRange != null)
                    Marshal.ReleaseComObject(paragraphRange);
                if (paragraph != null)
                    Marshal.ReleaseComObject(paragraph);
                if (paragraphs != null)
                    Marshal.ReleaseComObject(paragraphs);
                if (cellRange != null)
                    Marshal.ReleaseComObject(cellRange);
                if (sourceCellRange != null)
                    Marshal.ReleaseComObject(sourceCellRange);
            }
        }

        // ============================================================
        // LẤY VỊ TRÍ ĐẦU PARAGRAPH
        // ============================================================

        // Table overload owns the temporary Cell wrapper; returned Range is caller-owned.
        private static Word.Range GetParagraphInsertionRange(
            Word.Table table,
            int rowIndex,
            int columnIndex,
            int paragraphIndex)
        {
            Word.Cell cell = null;
            try
            {
                cell = table.Cell(rowIndex, columnIndex);
                return GetParagraphInsertionRange(cell, paragraphIndex);
            }
            finally
            {
                if (cell != null)
                    Marshal.ReleaseComObject(cell);
            }
        }

        private static Word.Range GetParagraphInsertionRange(
            Word.Cell cell,
            int paragraphIndex)
        {
            Word.Range sourceCellRange = null;
            Word.Range cellRange = null;
            Word.Paragraphs paragraphs = null;
            Word.Paragraph paragraph = null;
            Word.Range paragraphRange = null;
            Word.Range range = null;
            bool ownershipTransferred = false;

            try
            {
                sourceCellRange = cell.Range;
                cellRange = sourceCellRange.Duplicate;
                paragraphs = cellRange.Paragraphs;
                paragraph = paragraphs[paragraphIndex];
                paragraphRange = paragraph.Range;
                range = paragraphRange.Duplicate;
                range.Collapse(Word.WdCollapseDirection.wdCollapseStart);

                ownershipTransferred = true;
                return range;
            }
            finally
            {
                if (!ownershipTransferred && range != null)
                    Marshal.ReleaseComObject(range);
                if (paragraphRange != null)
                    Marshal.ReleaseComObject(paragraphRange);
                if (paragraph != null)
                    Marshal.ReleaseComObject(paragraph);
                if (paragraphs != null)
                    Marshal.ReleaseComObject(paragraphs);
                if (cellRange != null)
                    Marshal.ReleaseComObject(cellRange);
                if (sourceCellRange != null)
                    Marshal.ReleaseComObject(sourceCellRange);
            }
        }

        // ============================================================
        // TẠO SHAPE LINE DƯỚI TEXT
        // ============================================================

        /// <summary>
        /// Tạo một Shape Line nằm dưới dòng text.
        ///
        /// fraction:
        ///     1.0 = bằng toàn bộ chiều rộng text.
        ///     2/3 = dài 2/3 chiều rộng text.
        ///
        /// Shape được:
        /// - Anchor vào chính paragraph của text.
        /// - RelativeHorizontalPosition = Paragraph.
        /// - Left = Center.
        /// - RelativeVerticalPosition = Paragraph.
        ///
        /// Nhờ vậy không phải tự tính tọa độ X/Y trên toàn trang.
        /// </summary>
        private static void AddUnderlineShape(
            Word.Document document,
            Word.Range textRange,
            float fraction,
            string name,
            float widthAdjustment = 1f,
            float insetPerSidePoints = 0f)
        {
            Word.Shape line = null;
            Word.Range anchorRange = null;
            Word.Window window = null;
            Word.WrapFormat wrapFormat = null;
            Word.LineFormat lineFormat = null;
            Word.ColorFormat lineColor = null;

            try
            {
                if (fraction <= 0)
                    return;

                if (fraction > 1)
                    fraction = 1;

                Word.Application app =
                    Globals.ThisAddIn.Application;

                // ActiveWindow is a locally acquired COM wrapper. Keep it
                // scoped to this shape operation; Application remains host-owned.
                window = app.ActiveWindow;

                anchorRange = textRange.Duplicate;

                // =========================================================
                // 1. Đo chiều rộng thực tế của đoạn text theo đơn vị Point
                //    (ưu tiên đo trực tiếp từ layout engine của Word để
                //    không phụ thuộc màn hình, DPI hay mức zoom).
                // =========================================================
                float cellWidthPoints;
                bool hasCellWidth = TryGetCellWidthPoints(anchorRange, out cellWidthPoints);

                float measuredTextWidthPoints;
                if (!TryMeasureTextWidthInPoints(anchorRange, out measuredTextWidthPoints) &&
                    !TryMeasureTextWidthFromWindowPixels(window, anchorRange, out measuredTextWidthPoints))
                {
                    // Word layout/GetPoint may reject ranges that are clipped or wrapped
                    // across pages (common on A5). Fall back directly to the containing
                    // cell width in Points instead of aborting title creation.
                    measuredTextWidthPoints = hasCellWidth ? cellWidthPoints : 0f;
                }

                // =========================================================
                // 2. Giới hạn chiều rộng line trong chiều rộng ô.
                // =========================================================
                if (measuredTextWidthPoints <= 0f)
                {
                    // Shape is optional. If Word cannot provide usable geometry,
                    // leave the title text unchanged and continue without a line.
                    return;
                }

                float maxCellWidthPoints = hasCellWidth
                    ? cellWidthPoints - MmToPoint(2f)
                    : 0f;

                float lineWidth = UnderlineLayoutCalculator.CalculateLineWidth(
                    measuredTextWidthPoints,
                    maxCellWidthPoints,
                    fraction,
                    widthAdjustment,
                    insetPerSidePoints: insetPerSidePoints);

                if (lineWidth <= 0)
                {
                    // Do not substitute character underline; the document format
                    // requires a Shape line or no line at all.
                    return;
                }

                // =========================================================
                // 3. Tạo Shape Line
                // =========================================================
                object anchor = anchorRange;

                line = document.Shapes.AddLine(
                    0,
                    0,
                    lineWidth,
                    0,
                    ref anchor);

                line.Name = name;

                // =========================================================
                // 4. Căn ngang
                //
                // Word KHÔNG có:
                // wdRelativeHorizontalPositionParagraph
                //
                // Vì text nằm trong ô bảng, dùng COLUMN.
                // Khi Left = Center, line sẽ nằm giữa cột/ô.
                // =========================================================
                line.RelativeHorizontalPosition =
                    Word.WdRelativeHorizontalPosition
                        .wdRelativeHorizontalPositionColumn;

                line.Left =
                    (float)Word.WdShapePosition.wdShapeCenter;

                // =========================================================
                // 5. Căn dọc
                //
                // VerticalPositionParagraph có tồn tại trong Word.
                // =========================================================
                line.RelativeVerticalPosition =
                    Word.WdRelativeVerticalPosition
                        .wdRelativeVerticalPositionParagraph;

                // Độ lệch xuống dưới text
                line.Top = LINE_TOP_OFFSET;

                // =========================================================
                // 6. Không cho text wrap quanh line
                // =========================================================
                wrapFormat = line.WrapFormat;
                wrapFormat.Type = Word.WdWrapType.wdWrapNone;

                // Shape nằm bên trong ô bảng
                line.LayoutInCell = -1;

                // =========================================================
                // 7. Định dạng đường kẻ
                // =========================================================
                lineFormat = line.Line;
                lineFormat.Weight = LINE_WEIGHT;
                lineColor = lineFormat.ForeColor;
                lineColor.RGB = System.Drawing.Color.Black.ToArgb();
                lineFormat.Transparency = 0f;

                line.Rotation = 0f;
            }
            catch
            {
                // Do not silently report success when an approved underline
                // could not be created. Remove a partially-created Shape, then
                // propagate the original failure so CreateTieuDe can report the
                // exact operation stage and select the partial title for manual repair.
                if (line != null)
                {
                    try { line.Delete(); }
                    catch { /* Preserve the original Shape creation/formatting failure. */ }
                }

                throw;
            }
            finally
            {
                if (lineColor != null)
                {
                    Marshal.ReleaseComObject(lineColor);
                    lineColor = null;
                }

                if (lineFormat != null)
                {
                    Marshal.ReleaseComObject(lineFormat);
                    lineFormat = null;
                }

                if (wrapFormat != null)
                {
                    Marshal.ReleaseComObject(wrapFormat);
                    wrapFormat = null;
                }

                if (window != null)
                {
                    Marshal.ReleaseComObject(window);
                    window = null;
                }

                if (anchorRange != null)
                {
                    Marshal.ReleaseComObject(anchorRange);
                    anchorRange = null;
                }

                if (line != null)
                {
                    Marshal.ReleaseComObject(line);
                    line = null;
                }
            }
        }

        private static bool TryMeasureTextWidthInPoints(
            Word.Range textRange,
            out float widthPoints)
        {
            widthPoints = 0f;
            Word.Range measureRange = null;
            Word.Range startRange = null;
            Word.Range endRange = null;

            try
            {
                measureRange = textRange.Duplicate;

                // Strip trailing paragraph/end-of-cell markers (\r, \a) and
                // whitespace on the local measurement copy so endRange sits
                // immediately after the last visible glyph (last paragraph in
                // a table cell ends with \r\a, where GetParagraphContent only
                // trims 1 character).
                string rawText = measureRange.Text;
                if (!string.IsNullOrEmpty(rawText))
                {
                    int trimCount = 0;
                    for (int i = rawText.Length - 1; i >= 0; i--)
                    {
                        char c = rawText[i];
                        if (c == '\r' || c == '\a' || c == ' ' || c == '\t')
                            trimCount++;
                        else
                            break;
                    }

                    if (trimCount > 0)
                        measureRange.End = Math.Max(measureRange.Start, measureRange.End - trimCount);
                }

                if (measureRange.End <= measureRange.Start)
                    return false;

                startRange = measureRange.Duplicate;
                startRange.Collapse(Word.WdCollapseDirection.wdCollapseStart);

                endRange = measureRange.Duplicate;
                endRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);

                float startX = Convert.ToSingle(
                    startRange.Information[Word.WdInformation.wdHorizontalPositionRelativeToPage]);
                float endX = Convert.ToSingle(
                    endRange.Information[Word.WdInformation.wdHorizontalPositionRelativeToPage]);
                float startY = Convert.ToSingle(
                    startRange.Information[Word.WdInformation.wdVerticalPositionRelativeToPage]);
                float endY = Convert.ToSingle(
                    endRange.Information[Word.WdInformation.wdVerticalPositionRelativeToPage]);

                return UnderlineLayoutCalculator.TryCalculateRangeWidthFromPositions(
                    startX,
                    endX,
                    startY,
                    endY,
                    out widthPoints);
            }
            catch (COMException)
            {
                return false;
            }
            catch (InvalidCastException)
            {
                return false;
            }
            finally
            {
                if (endRange != null)
                    Marshal.ReleaseComObject(endRange);
                if (startRange != null)
                    Marshal.ReleaseComObject(startRange);
                if (measureRange != null)
                    Marshal.ReleaseComObject(measureRange);
            }
        }

        private static bool TryMeasureTextWidthFromWindowPixels(
            Word.Window window,
            Word.Range anchorRange,
            out float widthPoints)
        {
            widthPoints = 0f;

            try
            {
                int screenLeft = 0;
                int screenTop = 0;
                int screenWidth = 0;
                int screenHeight = 0;
                object rangeObject = anchorRange;

                window.GetPoint(
                    out screenLeft,
                    out screenTop,
                    out screenWidth,
                    out screenHeight,
                    rangeObject);

                if (screenWidth <= 0)
                    return false;

                float dpiX = GetWindowDpiX(window);
                float zoomPercentage = GetWindowZoomPercentage(window);
                widthPoints = UnderlineLayoutCalculator.ConvertScreenPixelsToPoints(
                    screenWidth,
                    dpiX,
                    zoomPercentage);

                return widthPoints > 0f;
            }
            catch (COMException)
            {
                return false;
            }
        }

        private static float GetWindowDpiX(Word.Window window)
        {
            IntPtr hwnd = IntPtr.Zero;
            try
            {
                hwnd = new IntPtr(window.Hwnd);
            }
            catch (COMException)
            {
                hwnd = IntPtr.Zero;
            }

            if (hwnd != IntPtr.Zero)
            {
                try
                {
                    uint windowDpi = GetDpiForWindow(hwnd);
                    if (windowDpi > 0)
                        return windowDpi;
                }
                catch (EntryPointNotFoundException)
                {
                    // Pre-Windows 10 1607 fallback below.
                }
                catch (DllNotFoundException)
                {
                    // Fallback below.
                }
            }

            try
            {
                using (System.Drawing.Graphics g =
                       System.Drawing.Graphics.FromHwnd(hwnd))
                {
                    float dpiX = g.DpiX;
                    if (dpiX > 0f && !float.IsNaN(dpiX) && !float.IsInfinity(dpiX))
                        return dpiX;
                }
            }
            catch (ExternalException)
            {
                // Fall back to standard 96 DPI below.
            }
            catch (ArgumentException)
            {
                // Fall back to standard 96 DPI below.
            }
            catch (InvalidOperationException)
            {
                // Fall back to standard 96 DPI below.
            }

            return UnderlineLayoutCalculator.DefaultDpi;
        }

        private static float GetWindowZoomPercentage(Word.Window window)
        {
            Word.View view = null;
            Word.Zoom zoom = null;

            try
            {
                view = window.View;
                if (view == null)
                    return UnderlineLayoutCalculator.DefaultZoomPercentage;

                zoom = view.Zoom;
                if (zoom == null)
                    return UnderlineLayoutCalculator.DefaultZoomPercentage;

                int percentage = zoom.Percentage;
                return percentage > 0
                    ? percentage
                    : UnderlineLayoutCalculator.DefaultZoomPercentage;
            }
            catch (COMException)
            {
                return UnderlineLayoutCalculator.DefaultZoomPercentage;
            }
            finally
            {
                if (zoom != null)
                    Marshal.ReleaseComObject(zoom);
                if (view != null)
                    Marshal.ReleaseComObject(view);
            }
        }

        private static bool TryGetCellWidthPoints(
            Word.Range range,
            out float cellWidthPoints)
        {
            cellWidthPoints = 0f;
            Word.Cells cells = null;
            Word.Cell cell = null;

            try
            {
                cells = range.Cells;
                if (cells == null || cells.Count == 0)
                    return false;

                cell = cells[1];
                float width = cell.Width;
                if (width <= 0f || float.IsNaN(width) || float.IsInfinity(width))
                    return false;

                cellWidthPoints = width;
                return true;
            }
            catch (COMException)
            {
                return false;
            }
            finally
            {
                if (cell != null)
                    Marshal.ReleaseComObject(cell);
                if (cells != null)
                    Marshal.ReleaseComObject(cells);
            }
        }
    }
}