using Microsoft.VisualBasic;
using Microsoft.Office.Tools.Ribbon;
using Word = Microsoft.Office.Interop.Word;
using System.Windows.Forms;
using System;
using System.Runtime.InteropServices;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using WordFontConverterAddin.Diagnostics;
using WordFontConverterAddin.Helper;
using WordFontConverterAddin.Features.Captions;
using WordFontConverterAddin.Features.ReportStyles;
using WordFontConverterAddin.Features.DocumentTitle;
using WordFontConverterAddin.Features.NoiNhan;
using WordFontConverterAddin.Features.Signatures;
using WordFontConverterAddin.Features.TextConversion;
using WordFontConverterAddin.Features.Typography;

namespace WordFontConverterAddin
{
    public partial class Ribbon1
    {
        private void Ribbon1_Load(object sender, RibbonUIEventArgs e)
        {
            // Distinct role pictograms for the signatory controls. A 24 px source
            // gives the regular Ribbon control a fuller, sharper glyph than the
            // previous generic 16 px signature symbol.
            btnTP_B8.Image = CreateRoleIcon("department-head");
            btnKTCN_Tang.Image = CreateRoleIcon("department-head");
            btnPP_B8.Image = CreateRoleIcon("deputy-department-head");
            btnKTCN_Hao.Image = CreateRoleIcon("deputy-department-head");
            btnGiamdoc.Image = CreateRoleIcon("director");
            btnThoDuc.Image = CreateRoleIcon("deputy-technical");
            btnKhuatDung.Image = CreateRoleIcon("deputy-production");
        }

        private static System.Drawing.Bitmap CreateRoleIcon(string role)
        {
            const int size = 24;
            var bitmap = new System.Drawing.Bitmap(size, size);
            using (var graphics = System.Drawing.Graphics.FromImage(bitmap))
            using (var outline = new System.Drawing.Pen(System.Drawing.Color.FromArgb(32, 54, 75), 1.8f))
            using (var accent = new System.Drawing.Pen(System.Drawing.Color.FromArgb(8, 127, 140), 2.0f))
            using (var fill = new System.Drawing.SolidBrush(System.Drawing.Color.FromArgb(8, 127, 140)))
            {
                graphics.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                graphics.Clear(System.Drawing.Color.Transparent);

                if (role == "director")
                {
                    // Executive office building with a crown.
                    graphics.DrawRectangle(outline, 5, 8, 14, 13);
                    graphics.DrawLine(outline, 8, 12, 8, 14);
                    graphics.DrawLine(outline, 12, 12, 12, 14);
                    graphics.DrawLine(outline, 16, 12, 16, 14);
                    graphics.DrawRectangle(accent, 10, 16, 4, 5);
                    graphics.DrawLine(accent, 5, 5, 8, 2);
                    graphics.DrawLine(accent, 8, 2, 12, 5);
                    graphics.DrawLine(accent, 12, 5, 16, 2);
                    graphics.DrawLine(accent, 16, 2, 19, 5);
                }
                else if (role == "deputy-technical")
                {
                    // Technical function: gear and central hub.
                    graphics.DrawEllipse(outline, 5, 5, 14, 14);
                    graphics.DrawEllipse(accent, 9, 9, 6, 6);
                    graphics.DrawLine(outline, 12, 2, 12, 5);
                    graphics.DrawLine(outline, 12, 19, 12, 22);
                    graphics.DrawLine(outline, 2, 12, 5, 12);
                    graphics.DrawLine(outline, 19, 12, 22, 12);
                    graphics.DrawLine(outline, 5, 5, 7, 7);
                    graphics.DrawLine(outline, 17, 17, 19, 19);
                    graphics.DrawLine(outline, 17, 7, 19, 5);
                    graphics.DrawLine(outline, 5, 19, 7, 17);
                }
                else if (role == "deputy-production")
                {
                    // Production function: factory roof, chimneys and output line.
                    graphics.DrawLine(outline, 3, 20, 21, 20);
                    graphics.DrawLine(outline, 4, 20, 4, 12);
                    graphics.DrawLine(outline, 4, 12, 10, 8);
                    graphics.DrawLine(outline, 10, 8, 10, 12);
                    graphics.DrawLine(outline, 10, 12, 16, 8);
                    graphics.DrawLine(outline, 16, 8, 16, 20);
                    graphics.DrawRectangle(accent, 17, 3, 3, 9);
                    graphics.DrawRectangle(outline, 7, 15, 3, 3);
                    graphics.DrawRectangle(outline, 13, 15, 3, 3);
                }
                else if (role == "deputy-department-head")
                {
                    // Deputy: document with a smaller secondary marker.
                    graphics.DrawRectangle(outline, 5, 3, 12, 18);
                    graphics.DrawLine(accent, 8, 8, 14, 8);
                    graphics.DrawLine(accent, 8, 11, 14, 11);
                    graphics.DrawLine(outline, 8, 15, 12, 15);
                    graphics.FillEllipse(fill, 14, 14, 8, 8);
                    graphics.DrawLine(System.Drawing.Pens.White, 18, 16, 18, 20);
                    graphics.DrawLine(System.Drawing.Pens.White, 16, 18, 20, 18);
                }
                else
                {
                    // Department head: document with a prominent leadership star.
                    graphics.DrawRectangle(outline, 5, 5, 14, 16);
                    graphics.DrawLine(accent, 8, 12, 15, 12);
                    graphics.DrawLine(accent, 8, 15, 15, 15);
                    graphics.DrawLine(outline, 8, 18, 13, 18);
                    var star = new System.Drawing.PointF[] {
                        new System.Drawing.PointF(17, 1), new System.Drawing.PointF(18, 4),
                        new System.Drawing.PointF(21, 4), new System.Drawing.PointF(19, 6),
                        new System.Drawing.PointF(20, 9), new System.Drawing.PointF(17, 7),
                        new System.Drawing.PointF(14, 9), new System.Drawing.PointF(15, 6),
                        new System.Drawing.PointF(13, 4), new System.Drawing.PointF(16, 4)
                    };
                    graphics.FillPolygon(fill, star);
                }
            }
            return bitmap;
        }

        private static void SafeReleaseCom(object comObj)
        {
            if (comObj == null || !Marshal.IsComObject(comObj))
                return;

            try
            {
                Marshal.ReleaseComObject(comObj);
            }
            catch (COMException)
            {
            }
            catch (InvalidComObjectException)
            {
            }
        }

        private static void ShowMissingDocumentWarning()
        {
            MessageBox.Show(
                DiagnosticLogger.MissingDocumentWarningMessage,
                "Word Font Converter",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);
        }

        private static void ShowMissingSelectionWarning()
        {
            MessageBox.Show(
                ActiveDocumentGuard.MissingSelectionWarningMessage,
                "Word Font Converter",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);
        }

        private static void ReportRibbonException(
            string operation,
            string userSummary,
            Exception ex,
            MessageBoxIcon icon)
        {
            string diagnosticId = DiagnosticLogger.LogException(operation, ex);
            MessageBox.Show(
                DiagnosticLogger.FormatUserErrorMessage(userSummary, null, ex, diagnosticId),
                "Word Font Converter",
                MessageBoxButtons.OK,
                icon);
        }

        private void btnSetAll_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                var app = Globals.ThisAddIn.Application;
                Word.Document doc;
                if (!ActiveDocumentGuard.TryGetActiveDocument(app, out doc))
                {
                    ShowMissingDocumentWarning();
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
            catch (Exception ex)
            {
                ReportRibbonException(
                    "Thiết lập khổ giấy và đánh số trang",
                    "Không thể thiết lập khổ giấy và đánh số trang cho tài liệu.",
                    ex,
                    MessageBoxIcon.Error);
            }
        }

    
        // Convert only legacy VnTime-family runs. This includes .VnTime,
        // .VnTimeH, VnTime, VnTimeH and other names containing "VnTime".
        // Inspecting each character avoids Font.Name returning null for mixed-font ranges.
        private static void ConvertLegacyVnTimeRuns(Word.Range targetRange)
        {
            if (targetRange == null)
                return;

            Word.Characters characters = null;
            Word.Range runRange = null;
            int runStart = -1;
            int runEnd = -1;

            try
            {
                characters = targetRange.Characters;
                int count = characters.Count;

                for (int i = 1; i <= count; i++)
                {
                    Word.Range characterRange = null;
                    Word.Font characterFont = null;
                    bool isLegacyFont = false;
                    int charStart = 0;
                    int charEnd = 0;

                    try
                    {
                        characterRange = characters[i];
                        charStart = characterRange.Start;
                        charEnd = characterRange.End;
                        characterFont = characterRange.Font;
                        string fontName = characterFont.Name as string;
                        isLegacyFont = !string.IsNullOrEmpty(fontName) &&
                            fontName.IndexOf("VnTime", StringComparison.OrdinalIgnoreCase) >= 0;
                    }
                    finally
                    {
                        if (characterFont != null) Marshal.ReleaseComObject(characterFont);
                        if (characterRange != null) Marshal.ReleaseComObject(characterRange);
                    }

                    if (isLegacyFont)
                    {
                        if (runStart < 0)
                            runStart = charStart;
                        runEnd = charEnd;
                    }
                    else if (runStart >= 0)
                    {
                        ConvertLegacyRun(targetRange, runStart, runEnd);
                        runStart = -1;
                        runEnd = -1;
                    }
                }

                if (runStart >= 0)
                    ConvertLegacyRun(targetRange, runStart, runEnd);
            }
            finally
            {
                if (runRange != null) Marshal.ReleaseComObject(runRange);
                if (characters != null) Marshal.ReleaseComObject(characters);
            }
        }

        private static void ConvertLegacyRun(Word.Range parentRange, int start, int end)
        {
            Word.Range run = null;
            Word.Font font = null;
            try
            {
                if (parentRange == null || start >= end)
                    return;

                run = parentRange.Duplicate;
                run.SetRange(start, end);
                string sourceText = run.Text;
                if (string.IsNullOrEmpty(sourceText))
                    return;

                string convertedText = Tcvn3Converter.Convert(sourceText);
                if (!string.Equals(sourceText, convertedText, StringComparison.Ordinal))
                    run.Text = convertedText;

                font = run.Font;
                font.Name = "Times New Roman";
            }
            finally
            {
                if (font != null) Marshal.ReleaseComObject(font);
                if (run != null) Marshal.ReleaseComObject(run);
            }
        }

        private void button1_Click(object sender, RibbonControlEventArgs e)
        {
            Word.Application app = Globals.ThisAddIn.Application;
            Word.Selection sel = null;
            Word.Range selectedRange = null;
            Word.Tables selectedTables = null;
            Word.Font selectedFont = null;
            int originalStart = 0;
            int originalEnd = 0;
            bool oldScreenUpdating = true;
            bool screenUpdatingChanged = false;
            bool statusBarChanged = false;

            try
            {
                Word.Document activeDocument;
                if (!ActiveDocumentGuard.TryGetActiveDocument(app, out activeDocument))
                {
                    ShowMissingDocumentWarning();
                    return;
                }

                sel = app.Selection;
                if (sel == null)
                {
                    ShowMissingSelectionWarning();
                    return;
                }

                selectedRange = sel.Range;
                if (selectedRange == null || selectedRange.Start == selectedRange.End)
                {
                    System.Windows.Forms.MessageBox.Show("Vui lòng bôi đen văn bản hoặc chọn các ô trong bảng cần chuyển!");
                    return;
                }

                originalStart = selectedRange.Start;
                originalEnd = selectedRange.End;

                try
                {
                    selectedTables = selectedRange.Tables;
                }
                catch (COMException)
                {
                    selectedTables = null;
                }

                var selectedCellSpans = new List<Tuple<int, int>>();
                var processedCellSpans = new HashSet<string>(StringComparer.Ordinal);
                oldScreenUpdating = app.ScreenUpdating;
                app.ScreenUpdating = false;
                screenUpdatingChanged = true;

                int totalCells = 0;
                if (selectedTables != null)
                {
                    for (int tableIndex = 1; tableIndex <= selectedTables.Count; tableIndex++)
                    {
                        Word.Table table = null;
                        Word.Range tableRange = null;
                        Word.Cells tableCells = null;
                        try
                        {
                            table = selectedTables[tableIndex];
                            tableRange = table.Range;
                            tableCells = tableRange.Cells;
                            totalCells += tableCells.Count;
                        }
                        finally
                        {
                            SafeReleaseCom(tableCells);
                            SafeReleaseCom(tableRange);
                            SafeReleaseCom(table);
                        }
                    }
                }

                int processedCells = 0;
                for (int tableIndex = 1; selectedTables != null && tableIndex <= selectedTables.Count; tableIndex++)
                {
                    Word.Table table = null;
                    Word.Range tableRange = null;
                    Word.Cells tableCells = null;
                    try
                    {
                        table = selectedTables[tableIndex];
                        tableRange = table.Range;
                        tableCells = tableRange.Cells;
                        for (int cellIndex = 1; cellIndex <= tableCells.Count; cellIndex++)
                        {
                            Word.Cell cell = null;
                            Word.Range cellRange = null;
                            Word.Range contentRange = null;
                            try
                            {
                                cell = tableCells[cellIndex];
                                cellRange = cell.Range;
                                int cellStart = cellRange.Start;
                                int cellEnd = cellRange.End;
                                string spanKey = cellStart.ToString() + ":" + cellEnd.ToString();
                                if (!processedCellSpans.Add(spanKey))
                                    continue;

                                int clippedStart = Math.Max(cellStart, originalStart);
                                int clippedEnd = Math.Min(cellEnd - 1, originalEnd);
                                if (clippedStart < clippedEnd)
                                {
                                    selectedCellSpans.Add(Tuple.Create(cellStart, cellEnd));
                                    contentRange = cellRange.Duplicate;
                                    contentRange.SetRange(clippedStart, clippedEnd);
                                    ConvertLegacyVnTimeRuns(contentRange);
                                }
                            }
                            finally
                            {
                                SafeReleaseCom(contentRange);
                                SafeReleaseCom(cellRange);
                                SafeReleaseCom(cell);
                            }

                            processedCells++;
                            if (processedCells == 1 || processedCells == totalCells ||
                                processedCells % Math.Max(1, totalCells / 50) == 0)
                            {
                                app.StatusBar = string.Format("Đang chuyển Unicode trong bảng: {0}/{1} ô ({2}%)",
                                    processedCells, totalCells, totalCells == 0 ? 100 : (processedCells * 100) / totalCells);
                                statusBarChanged = true;
                            }
                        }
                    }
                    finally
                    {
                        SafeReleaseCom(tableCells);
                        SafeReleaseCom(tableRange);
                        SafeReleaseCom(table);
                    }
                }

                Word.Paragraphs paragraphs = null;
                try
                {
                    paragraphs = selectedRange.Paragraphs;
                    int paragraphCount = paragraphs.Count;
                    for (int i = 1; i <= paragraphCount; i++)
                    {
                        Word.Paragraph paragraph = null;
                        Word.Range paragraphRange = null;
                        try
                        {
                            paragraph = paragraphs[i];
                            paragraphRange = paragraph.Range;

                            int paragraphStart = paragraphRange.Start;
                            int paragraphEnd = paragraphRange.End;
                            bool overlapsProcessedCell = selectedCellSpans.Any(span =>
                                paragraphStart < span.Item2 && paragraphEnd > span.Item1);

                            bool paragraphInTable = false;
                            try
                            {
                                object inTable = paragraphRange.get_Information(Word.WdInformation.wdWithInTable);
                                paragraphInTable = inTable is bool && (bool)inTable;

                                if (!paragraphInTable)
                                {
                                    Word.Tables containingTables = null;
                                    try
                                    {
                                        containingTables = paragraphRange.Tables;
                                        paragraphInTable = containingTables != null && containingTables.Count > 0;
                                    }
                                    finally
                                    {
                                        SafeReleaseCom(containingTables);
                                    }
                                }
                            }
                            catch (COMException)
                            {
                                paragraphInTable = true;
                            }

                            if (!paragraphInTable && !overlapsProcessedCell)
                            {
                                Word.Range paragraphContent = null;
                                try
                                {
                                    paragraphContent = paragraphRange.Duplicate;
                                    paragraphContent.Start = Math.Max(paragraphContent.Start, originalStart);
                                    paragraphContent.End = Math.Min(paragraphContent.End - 1, originalEnd);
                                    if (paragraphContent.Start < paragraphContent.End)
                                    {
                                        ConvertLegacyVnTimeRuns(paragraphContent);
                                    }
                                }
                                finally
                                {
                                    SafeReleaseCom(paragraphContent);
                                }
                            }
                        }
                        finally
                        {
                            SafeReleaseCom(paragraphRange);
                            SafeReleaseCom(paragraph);
                        }
                    }
                }
                finally
                {
                    SafeReleaseCom(paragraphs);
                }

                sel.SetRange(originalStart, originalEnd);
                Word.Range convertedRange = null;
                try
                {
                    convertedRange = sel.Range;
                    selectedFont = convertedRange.Font;
                    selectedFont.Name = "Times New Roman";
                }
                finally
                {
                    SafeReleaseCom(convertedRange);
                }
            }
            catch (Exception ex)
            {
                ReportRibbonException(
                    "Chuyển mã TCVN3 sang Unicode",
                    "Không thể chuyển đổi phông chữ cho vùng văn bản đã chọn.",
                    ex,
                    MessageBoxIcon.Error);
            }
            finally
            {
                RibbonCleanupRunner.RunSafely(
                    () => RibbonCleanupRunner.RestoreIfChanged(
                        screenUpdatingChanged && app != null,
                        () => app.ScreenUpdating = oldScreenUpdating),
                    () => RibbonCleanupRunner.RestoreIfChanged(
                        statusBarChanged && app != null,
                        () => app.StatusBar = string.Empty),
                    () => SafeReleaseCom(selectedFont),
                    () => SafeReleaseCom(selectedTables),
                    () => SafeReleaseCom(selectedRange));
            }
        }

        private void btnBnW_Click(object sender, RibbonControlEventArgs e)
        {
            ApplyFormattingToSelection(ApplyBlackOnWhiteToRange);
        }

        private void ApplyFormattingToSelection(Action<Word.Range> formatter)
        {
            if (formatter == null)
                throw new ArgumentNullException(nameof(formatter));

            Word.Application app = Globals.ThisAddIn.Application;
            Word.Selection selection = null;
            Word.Range selectionRange = null;
            Word.ShapeRange selectedShapes = null;
            bool applicationStateChanged = false;
            Cursor previousCursor = Cursor.Current;
            bool previousScreenUpdating = true;

            try
            {
                Word.Document activeDocument;
                if (!ActiveDocumentGuard.TryGetActiveDocument(app, out activeDocument))
                {
                    ShowMissingDocumentWarning();
                    return;
                }

                selection = app.Selection;
                if (selection == null)
                {
                    ShowMissingSelectionWarning();
                    return;
                }

                selectionRange = selection.Range;
                if (selectionRange == null)
                {
                    ShowMissingSelectionWarning();
                    return;
                }

                try
                {
                    selectedShapes = selection.ShapeRange;
                }
                catch (COMException)
                {
                    selectedShapes = null;
                }

                if (string.IsNullOrWhiteSpace(selectionRange.Text) &&
                    (selectedShapes == null || selectedShapes.Count == 0))
                    return;

                previousScreenUpdating = app.ScreenUpdating;
                applicationStateChanged = true;
                Cursor.Current = Cursors.WaitCursor;
                app.ScreenUpdating = false;

                // The main selected Range is required. Its failure is reported.
                formatter(selectionRange);

                // Text in selected Shapes is optional. A non-text/unsupported
                // Shape is skipped without preventing other Shapes from running.
                if (selectedShapes != null)
                {
                    for (int i = 1; i <= selectedShapes.Count; i++)
                    {
                        Word.Shape shape = null;
                        Word.TextFrame textFrame = null;
                        Word.Range shapeTextRange = null;

                        try
                        {
                            shape = selectedShapes[i];
                            textFrame = shape.TextFrame;
                            if (textFrame.HasText == -1)
                            {
                                shapeTextRange = textFrame.TextRange;
                                formatter(shapeTextRange);
                            }
                        }
                        catch (COMException)
                        {
                            // This Shape does not expose a supported text target.
                        }
                        catch (InvalidOperationException)
                        {
                            // The range formatter wraps unsupported Shape COM errors.
                        }
                        finally
                        {
                            try
                            {
                                if (shapeTextRange != null)
                                    Marshal.ReleaseComObject(shapeTextRange);
                            }
                            finally
                            {
                                try
                                {
                                    if (textFrame != null)
                                        Marshal.ReleaseComObject(textFrame);
                                }
                                finally
                                {
                                    if (shape != null)
                                        Marshal.ReleaseComObject(shape);
                                }
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                ReportRibbonException(
                    "Áp dụng định dạng cho vùng đã chọn",
                    "Không thể áp dụng định dạng cho vùng văn bản được chọn.",
                    ex,
                    MessageBoxIcon.Warning);
            }
            finally
            {
                try
                {
                    if (applicationStateChanged)
                    {
                        try
                        {
                            app.ScreenUpdating = previousScreenUpdating;
                        }
                        finally
                        {
                            Cursor.Current = previousCursor;
                        }
                    }
                }
                finally
                {
                    try
                    {
                        if (selectedShapes != null)
                            Marshal.ReleaseComObject(selectedShapes);
                    }
                    finally
                    {
                        if (selectionRange != null)
                            Marshal.ReleaseComObject(selectionRange);
                    }
                }
            }
        }

        private void ApplyBlackOnWhiteToRange(Word.Range range)
        {
            if (range == null) return;

            Word.Font font = null;
            Word.Shading shading = null;
            try
            {
                font = range.Font;
                font.Color = Word.WdColor.wdColorAutomatic;

                range.HighlightColorIndex = Word.WdColorIndex.wdNoHighlight;

                shading = range.Shading;
                shading.BackgroundPatternColor = Word.WdColor.wdColorAutomatic;
            }
            catch (COMException ex)
            {
                throw new InvalidOperationException(
                    "Không thể áp dụng định dạng đen trắng cho vùng văn bản được chọn.",
                    ex);
            }
            finally
            {
                if (shading != null)
                    Marshal.ReleaseComObject(shading);
                if (font != null)
                    Marshal.ReleaseComObject(font);
            }
        }

        private void ApplyTimes14(Word.Range range)
        {
            if (range == null) return;

            Word.Font font = null;
            try
            {
                font = range.Font;
                font.Name = "Times New Roman";
                font.Size = 14;
            }
            catch (COMException ex)
            {
                throw new InvalidOperationException(
                    "Không thể áp dụng Times New Roman 14 cho vùng văn bản được chọn.",
                    ex);
            }
            finally
            {
                if (font != null)
                    Marshal.ReleaseComObject(font);
            }
        }

        private void ApplyTimes13(Word.Range range)
        {
            if (range == null) return;

            Word.Font font = null;
            try
            {
                font = range.Font;
                font.Name = "Times New Roman";
                font.Size = 13;
            }
            catch (COMException ex)
            {
                throw new InvalidOperationException(
                    "Không thể áp dụng Times New Roman 13 cho vùng văn bản được chọn.",
                    ex);
            }
            finally
            {
                if (font != null)
                    Marshal.ReleaseComObject(font);
            }
        }

        private void btnTimes14_Click(object sender, RibbonControlEventArgs e)
        {
            ApplyFormattingToSelection(ApplyTimes14);
        }

        private void btmTimes13_Click(object sender, RibbonControlEventArgs e)
        {
            ApplyFormattingToSelection(ApplyTimes13);
        }

        private void ApplyParagraphSpacing(
            Word.WdLineSpacing lineRule,
            float lineSpacing,
            float before,
            float after)
        {
            Word.Range range = null;
            Word.ParagraphFormat paragraphFormat = null;
            try
            {
                var app = Globals.ThisAddIn.Application;
                Word.Document activeDocument;
                if (!ActiveDocumentGuard.TryGetActiveDocument(app, out activeDocument))
                {
                    ShowMissingDocumentWarning();
                    return;
                }

                var sel = app.Selection;
                if (sel == null)
                {
                    ShowMissingSelectionWarning();
                    return;
                }

                range = sel.Range;
                if (range == null)
                {
                    ShowMissingSelectionWarning();
                    return;
                }

                paragraphFormat = range.ParagraphFormat;

                paragraphFormat.LineSpacingRule = lineRule;

                if (lineRule == Word.WdLineSpacing.wdLineSpaceMultiple)
                    paragraphFormat.LineSpacing = lineSpacing;

                paragraphFormat.SpaceBefore = before;
                paragraphFormat.SpaceAfter = after;

                paragraphFormat.SpaceBeforeAuto = 0;
                paragraphFormat.SpaceAfterAuto = 0;
            }
            catch (Exception ex)
            {
                ReportRibbonException(
                    "Thiết lập giãn dòng đoạn văn",
                    "Không thể áp dụng giãn dòng cho vùng văn bản được chọn.",
                    ex,
                    MessageBoxIcon.Warning);
            }
            finally
            {
                SafeReleaseCom(paragraphFormat);
                SafeReleaseCom(range);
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
            Word.Document activeDocument;
            if (!ActiveDocumentGuard.TryGetActiveDocument(Globals.ThisAddIn.Application, out activeDocument))
            {
                ShowMissingDocumentWarning();
                return;
            }

            string input = Microsoft.VisualBasic.Interaction.InputBox(
                "Nhập phần đuôi giãn dòng (ví dụ: 3 → giãn 1,3; 26 → 1,26; 05 → 1,05):",
                "Nhập giá trị giãn dòng",
                "15"
            );

            if (string.IsNullOrWhiteSpace(input))
                return;

            float lineSpacingPt;
            if (!ParagraphSpacingValueParser.TryParseSuffixToPoints(input, out lineSpacingPt))
            {
                System.Windows.Forms.MessageBox.Show("Vui lòng chỉ nhập số (1–2 chữ số).");
                return;
            }

            ApplyParagraphSpacing(
                Word.WdLineSpacing.wdLineSpaceMultiple,
                lineSpacingPt,
                1f,
                1f
            );
        }

        private void ApplyIndent(float leftMm, float rightMm, float firstLineIndentMm)
        {
            try
            {
                var app = Globals.ThisAddIn.Application;
                Word.Document activeDocument;
                if (!ActiveDocumentGuard.TryGetActiveDocument(app, out activeDocument))
                {
                    ShowMissingDocumentWarning();
                    return;
                }

                var sel = app.Selection;
                if (sel == null)
                {
                    ShowMissingSelectionWarning();
                    return;
                }

                IndentHelper.SetIndent(leftMm, rightMm, firstLineIndentMm);
            }
            catch (Exception ex)
            {
                ReportRibbonException(
                    "Thiết lập thụt lề đoạn văn",
                    "Không thể áp dụng thụt lề cho vùng văn bản được chọn.",
                    ex,
                    MessageBoxIcon.Warning);
            }
        }

        private void btnL0_R0_Click(object sender, RibbonControlEventArgs e)
        {
            ApplyIndent(0f, 0f, 0f);
        }

        private void btnL10_R0_Click(object sender, RibbonControlEventArgs e)
        {
            ApplyIndent(0f, 0f, 12.7f);
        }

        private void WithSelectedRange(Action<Word.Range> action)
        {
            if (action == null)
                throw new ArgumentNullException(nameof(action));

            Word.Range range = null;
            try
            {
                var app = Globals.ThisAddIn.Application;
                Word.Document activeDocument;
                if (!ActiveDocumentGuard.TryGetActiveDocument(app, out activeDocument))
                {
                    ShowMissingDocumentWarning();
                    return;
                }

                var selection = app.Selection;
                if (selection == null)
                {
                    ShowMissingSelectionWarning();
                    return;
                }

                range = selection.Range;
                if (range == null)
                {
                    ShowMissingSelectionWarning();
                    return;
                }

                action(range);
            }
            catch (Exception ex)
            {
                ReportRibbonException(
                    "Chèn nội dung tại vị trí con trỏ",
                    "Không thể chèn nội dung tại vị trí con trỏ hiện tại.",
                    ex,
                    MessageBoxIcon.Warning);
            }
            finally
            {
                SafeReleaseCom(range);
            }
        }

        private void btnHN_DMY_Click(object sender, RibbonControlEventArgs e)
        {
            WithSelectedRange(rng => IndentHelper.InsertDateVN(
                rng,
                format: "Hà Nội, ngày {0} tháng {1} năm {2}",
                fontName: "Times New Roman",
                fontSize: 13,
                bold: false,
                italic: true,
                alignment: Word.WdParagraphAlignment.wdAlignParagraphCenter));
        }
        private void btnDMY_Click(object sender, RibbonControlEventArgs e)
        {
            WithSelectedRange(rng => IndentHelper.InsertDateVN(
                rng,
                format: "Ngày {0} tháng {1} năm {2}",
                fontName: "Times New Roman",
                fontSize: 13,
                bold: false,
                italic: true,
                alignment: Word.WdParagraphAlignment.wdAlignParagraphCenter));
        }
        private void btnshort_DMY_Click(object sender, RibbonControlEventArgs e)
        {
            WithSelectedRange(rng => IndentHelper.InsertDateVN(
                rng,
                format: "{0}/{1}/{2}",
                fontName: "Times New Roman",
                fontSize: 13,
                bold: false,
                italic: true,
                alignment: Word.WdParagraphAlignment.wdAlignParagraphCenter));
        }
        private void btnTP_B8_Click(object sender, RibbonControlEventArgs e)
        {
            WithSelectedRange(rng => IndentHelper.InsertTwoLineSignature(
                rng,
                title: "TRƯỞNG PHÒNG",
                name: "Thượng tá Đặng Văn Tăng"));
        }
        private void btnPP_B8_Click(object sender, RibbonControlEventArgs e)
        {
            WithSelectedRange(rng => IndentHelper.InsertTwoLineSignature(
                rng,
                title: "PHÓ TRƯỞNG PHÒNG",
                name: "Trung tá Nguyễn Văn Hào"));
        }
        private void btnKTCN_Tang_Click(object sender, RibbonControlEventArgs e)
        {
            WithSelectedRange(rng => IndentHelper.InsertTwoLineSignature(
                rng,
                title: "PHÒNG KTCN",
                name: "Đặng Văn Tăng"));
        }
        private void btnKTCN_Hao_Click(object sender, RibbonControlEventArgs e)
        {
            WithSelectedRange(rng => IndentHelper.InsertTwoLineSignature(
                rng,
                title: "PHÒNG KTCN",
                name: "Nguyễn Văn Hào"));
        }
        private void btnGiamdoc_Click(object sender, RibbonControlEventArgs e)
        {
            WithSelectedRange(rng => IndentHelper.InsertTwoLineSignature(
                rng,
                title: "GIÁM ĐỐC",
                name: "Đại tá Nguyễn Đức Dũng"));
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
            Word.Document document = null;
            Word.Selection selection = null;
            Word.Range selectionRange = null;
            Word.Sections selectedSections = null;
            Word.Section firstSelectedSection = null;
            Word.Section lastSelectedSection = null;
            Word.Sections documentSections = null;

            try
            {
                if (!ActiveDocumentGuard.TryGetActiveDocument(app, out document))
                {
                    MessageBox.Show(
                        DiagnosticLogger.MissingDocumentWarningMessage,
                        "Word Font Converter",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);
                    return;
                }

                selection = app.Selection;
                if (selection == null)
                {
                    MessageBox.Show(
                        ActiveDocumentGuard.MissingSelectionWarningMessage,
                        "Word Font Converter",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);
                    return;
                }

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
                string diagnosticId = DiagnosticLogger.LogException(
                    "Thiết lập khổ giấy cho vùng đã chọn",
                    ex);
                MessageBox.Show(
                    DiagnosticLogger.FormatUserErrorMessage(
                        "Không thể thiết lập khổ giấy cho vùng đã chọn.",
                        null,
                        ex,
                        diagnosticId),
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
            try
            {
                var app = Globals.ThisAddIn.Application;
                Word.Document doc;
                if (!ActiveDocumentGuard.TryGetActiveDocument(app, out doc))
                {
                    ShowMissingDocumentWarning();
                    return;
                }

                PageNumberHelper.InsertPageNumberTopCenter(doc);
            }
            catch (Exception ex)
            {
                ReportRibbonException(
                    "Đánh số trang",
                    "Không thể đánh số trang cho tài liệu hiện tại.",
                    ex,
                    MessageBoxIcon.Error);
            }
        }

        private void btnThoDuc_Click(object sender, RibbonControlEventArgs e)
        {
            WithSelectedRange(rng => IndentHelper.InsertTwoLineSignature(
                rng,
                title: "KT. GIÁM ĐỐC" + "\r\n" + "PHÓ GIÁM ĐỐC",
                name: "Đại tá Nguyễn Thọ Đức"));
        }
        private void btnKhuatDung_Click(object sender, RibbonControlEventArgs e)
        {
            WithSelectedRange(rng => IndentHelper.InsertTwoLineSignature(
                rng,
                title: "KT. GIÁM ĐỐC" + "\r\n" + "PHÓ GIÁM ĐỐC",
                name: "Đại tá Khuất Văn Dũng"));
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

        private void btnTieuDeDonVi_Click(object sender, RibbonControlEventArgs e)
        {
            TieuDeHelper.CreateTieuDeDonVi();
        }

        private void btnNoiNhan_Click(object sender, RibbonControlEventArgs e)
        {
            NoiNhanHelper.CreateNoiNhan();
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

        private void btnCreateToc_Click(object sender, RibbonControlEventArgs e)
        {
            Word.Document document = null;
            Word.TablesOfContents tablesOfContents = null;
            Word.TableOfContents createdOrUpdatedToc = null;
            Word.Range selectionRange = null;
            Word.Range insertionRange = null;

            try
            {
                Word.Application app = Globals.ThisAddIn.Application;
                if (!ActiveDocumentGuard.TryGetActiveDocument(app, out document))
                {
                    MessageBox.Show(
                        DiagnosticLogger.MissingDocumentWarningMessage,
                        "Word Font Converter",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);
                    return;
                }

                tablesOfContents = document.TablesOfContents;
                if (tablesOfContents.Count > 0)
                {
                    for (int i = 1; i <= tablesOfContents.Count; i++)
                    {
                        Word.TableOfContents existingToc = null;
                        try
                        {
                            existingToc = tablesOfContents[i];
                            existingToc.UseHeadingStyles = true;
                            existingToc.UpperHeadingLevel = 1;
                            existingToc.LowerHeadingLevel = 6;
                            existingToc.UseFields = false;
                            existingToc.RightAlignPageNumbers = true;
                            existingToc.IncludePageNumbers = true;
                            existingToc.UseHyperlinks = true;
                            existingToc.TabLeader = Word.WdTabLeader.wdTabLeaderDots;
                            existingToc.Update();
                        }
                        finally
                        {
                            if (existingToc != null)
                                Marshal.ReleaseComObject(existingToc);
                        }
                    }

                    MessageBox.Show(
                        "Đã cập nhật mục lục hiện có. Nếu nội dung chưa đầy đủ, hãy kiểm tra các tiêu đề đã được gán Heading 1–6.");
                    return;
                }

                Word.Selection selection = app.Selection; // Host-owned.
                if (selection == null)
                {
                    MessageBox.Show(
                        ActiveDocumentGuard.MissingSelectionWarningMessage,
                        "Word Font Converter",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);
                    return;
                }

                selectionRange = selection.Range;
                insertionRange = selectionRange.Duplicate;
                if (insertionRange.Start != insertionRange.End)
                    insertionRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);

                object useHeadingStyles = true;
                object upperHeadingLevel = 1;
                object lowerHeadingLevel = 6;
                object useFields = false;
                object tableId = Type.Missing;
                object rightAlignPageNumbers = true;
                object includePageNumbers = true;
                object addedStyles = Type.Missing;
                object useHyperlinks = true;
                object hidePageNumbersInWeb = false;
                object useOutlineLevels = false;

                createdOrUpdatedToc = tablesOfContents.Add(
                    insertionRange,
                    ref useHeadingStyles,
                    ref upperHeadingLevel,
                    ref lowerHeadingLevel,
                    ref useFields,
                    ref tableId,
                    ref rightAlignPageNumbers,
                    ref includePageNumbers,
                    ref addedStyles,
                    ref useHyperlinks,
                    ref hidePageNumbersInWeb,
                    ref useOutlineLevels);
                createdOrUpdatedToc.TabLeader = Word.WdTabLeader.wdTabLeaderDots;

                MessageBox.Show(
                    "Đã tạo mục lục tự động từ Heading 1–6. Khi nội dung thay đổi, nhấn nút này lần nữa để cập nhật.");
            }
            catch (Exception ex)
            {
                string diagnosticId = DiagnosticLogger.LogException(
                    "Tạo hoặc cập nhật mục lục",
                    ex);
                MessageBox.Show(
                    DiagnosticLogger.FormatUserErrorMessage(
                        "Không thể tạo hoặc cập nhật mục lục. Hãy kiểm tra tài liệu có sử dụng Heading 1–6.",
                        null,
                        ex,
                        diagnosticId),
                    "Word Font Converter",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
            }
            finally
            {
                if (createdOrUpdatedToc != null)
                    Marshal.ReleaseComObject(createdOrUpdatedToc);
                if (insertionRange != null)
                    Marshal.ReleaseComObject(insertionRange);
                if (selectionRange != null)
                    Marshal.ReleaseComObject(selectionRange);
                if (tablesOfContents != null)
                    Marshal.ReleaseComObject(tablesOfContents);
                // ActiveDocument is host-owned; do not release it here.
            }
        }
    }
}
