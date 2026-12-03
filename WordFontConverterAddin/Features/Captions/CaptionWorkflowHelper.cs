using System;
using System.Runtime.InteropServices;
using Word = Microsoft.Office.Interop.Word;

namespace WordFontConverterAddin.Features.Captions
{
    /// <summary>
    /// Word-native workflow for caption insertion, caption lists and cross-references.
    /// All Word Interop calls run synchronously on Word's main STA thread.
    /// </summary>
    public static class CaptionWorkflowHelper
    {
        private const string FIGURE_LABEL = "Hình";
        private const string TABLE_LABEL = "Bảng";

        public static void ShowMenu()
        {
            WorkflowAction action = AskWorkflowAction();
            switch (action)
            {
                case WorkflowAction.InsertCaption:
                    FigureCaptionHelper.InsertCaption();
                    break;
                case WorkflowAction.InsertFigureList:
                    InsertCaptionList(FIGURE_LABEL);
                    break;
                case WorkflowAction.InsertTableList:
                    InsertCaptionList(TABLE_LABEL);
                    break;
                case WorkflowAction.InsertCrossReference:
                    InsertCrossReference();
                    break;
            }
        }

        private static void InsertCaptionList(string labelName)
        {
            Word.Application app = null;
            Word.Document document = null;
            Word.Selection selection = null;
            Word.Range selectedRange = null;
            Word.Range insertionRange = null;
            Word.TablesOfFigures tablesOfFigures = null;
            Word.TableOfFigures tableOfFigures = null;
            Word.Range generatedListRange = null;
            string currentStep = "Khởi tạo";
            try
            {
                app = Globals.ThisAddIn.Application;
                document = app.ActiveDocument;
                if (document == null)
                {
                    ShowWarning("Vui lòng mở tài liệu Word trước.");
                    return;
                }

                selection = app.Selection;
                selectedRange = selection.Range;
                insertionRange = selectedRange.Duplicate;
                insertionRange.Collapse(Word.WdCollapseDirection.wdCollapseStart);

                object caption = labelName;
                object includeLabel = true;
                object useHeadingStyles = false;
                object upperHeadingLevel = 1;
                object lowerHeadingLevel = 9;
                object useFields = false;
                object tableId = Type.Missing;
                object rightAlignPageNumbers = true;
                object includePageNumbers = true;
                object addedStyles = Type.Missing;
                object useHyperlinks = true;
                object hidePageNumbersInWeb = true;

                tablesOfFigures = document.TablesOfFigures;

                // Re-running the command must refresh an existing list instead
                // of silently inserting duplicate List of Figures/Tables blocks.
                bool updatedExistingList = false;
                currentStep = "Tìm danh mục " + labelName + " đã có";
                for (int i = 1; i <= tablesOfFigures.Count; i++)
                {
                    tableOfFigures = tablesOfFigures[i];
                    try
                    {
                        if (string.Equals(
                            tableOfFigures.Caption,
                            labelName,
                            StringComparison.OrdinalIgnoreCase))
                        {
                            currentStep = "Cập nhật danh mục " + labelName;
                            tableOfFigures.Update();
                            generatedListRange = tableOfFigures.Range;
                            ApplyCaptionListStyle(document, generatedListRange);
                            generatedListRange.Select();
                            updatedExistingList = true;
                        }
                    }
                    finally
                    {
                        Marshal.ReleaseComObject(tableOfFigures);
                        tableOfFigures = null;
                        if (generatedListRange != null)
                        {
                            Marshal.ReleaseComObject(generatedListRange);
                            generatedListRange = null;
                        }
                    }
                }

                if (!updatedExistingList)
                {
                    currentStep = "Tạo danh mục " + labelName;
                    tableOfFigures = tablesOfFigures.Add(
                        insertionRange,
                        ref caption,
                        ref includeLabel,
                        ref useHeadingStyles,
                        ref upperHeadingLevel,
                        ref lowerHeadingLevel,
                        ref useFields,
                        ref tableId,
                        ref rightAlignPageNumbers,
                        ref includePageNumbers,
                        ref addedStyles,
                        ref useHyperlinks,
                        ref hidePageNumbersInWeb);

                    currentStep = "Cập nhật danh mục " + labelName;
                    tableOfFigures.Update();
                    generatedListRange = tableOfFigures.Range;
                    ApplyCaptionListStyle(document, generatedListRange);
                    generatedListRange.Select();
                }
            }
            catch (Exception ex)
            {
                ShowError("Không thể tạo danh mục " + labelName + ".", currentStep, ex);
            }
            finally
            {
                if (generatedListRange != null) Marshal.ReleaseComObject(generatedListRange);
                if (tableOfFigures != null) Marshal.ReleaseComObject(tableOfFigures);
                if (tablesOfFigures != null) Marshal.ReleaseComObject(tablesOfFigures);
                if (insertionRange != null) Marshal.ReleaseComObject(insertionRange);
                if (selectedRange != null) Marshal.ReleaseComObject(selectedRange);
            }
        }

        private static void InsertCrossReference()
        {
            Word.Application app = null;
            Word.Document document = null;
            Word.Selection selection = null;
            object referenceItems = null;
            Word.Range insertedReferenceRange = null;
            string currentStep = "Khởi tạo";
            try
            {
                app = Globals.ThisAddIn.Application;
                document = app.ActiveDocument;
                if (document == null)
                {
                    ShowWarning("Vui lòng mở tài liệu Word trước.");
                    return;
                }

                string labelName = AskCaptionLabel();
                if (string.IsNullOrEmpty(labelName))
                    return;

                currentStep = "Đọc danh sách chú thích " + labelName;
                object referenceType = labelName;
                referenceItems = document.GetCrossReferenceItems(ref referenceType);
                Array items = referenceItems as Array;
                if (items == null || items.Length == 0)
                {
                    ShowWarning("Chưa có chú thích " + labelName +
                        " nào trong tài liệu. Hãy chèn chú thích trước khi tạo tham chiếu.");
                    return;
                }

                int lowerBound = items.GetLowerBound(0);
                int upperBound = items.GetUpperBound(0);
                var displayItems = new System.Collections.Generic.List<string>();
                for (int i = lowerBound; i <= upperBound; i++)
                    displayItems.Add(Convert.ToString(items.GetValue(i)));

                int selectedIndex = AskCrossReferenceItem(displayItems);
                if (selectedIndex < 0)
                    return;

                CrossReferenceKind kind = AskCrossReferenceKind();
                if (kind == CrossReferenceKind.Cancel)
                    return;

                // For caption labels, Word's InsertCrossReference expects the
                // 1-based ordinal shown in the Cross-reference dialog's "For which" list.
                // GetCrossReferenceItems supplies the display text for the picker; do not
                // pass that localized display string back as ReferenceItem.
                object referenceItem = selectedIndex + 1;
                object insertAsHyperlink = true;
                object includePosition = false;
                object separateNumbers = false;
                object separatorString = Type.Missing;
                Word.WdReferenceKind referenceKind =
                    kind == CrossReferenceKind.EntireCaption
                        ? Word.WdReferenceKind.wdEntireCaption
                        : Word.WdReferenceKind.wdOnlyLabelAndNumber;

                selection = app.Selection;
                int insertionStart = selection.Start;
                currentStep = "Chèn tham chiếu chéo " + labelName;
                selection.InsertCrossReference(
                    ref referenceType,
                    referenceKind,
                    ref referenceItem,
                    ref insertAsHyperlink,
                    ref includePosition,
                    ref separateNumbers,
                    ref separatorString);

                // Cross-references must contain only Word's selected reference
                // text. A period belonging to the caption-number separator can
                // be included by Word in some existing caption bookmarks; remove
                // that trailing period from this inserted reference only.
                int insertionEnd = selection.End;
                if (kind == CrossReferenceKind.LabelAndNumber &&
                    insertionEnd > insertionStart)
                {
                    insertedReferenceRange = document.Range(
                        insertionStart,
                        insertionEnd);
                    string insertedText = insertedReferenceRange.Text ?? string.Empty;
                    string visibleText = insertedText.TrimEnd('\r', '\n', '\a');
                    if (visibleText.EndsWith(".", StringComparison.Ordinal))
                    {
                        int periodPosition = insertionStart + visibleText.Length - 1;
                        Word.Range trailingPeriod = document.Range(
                            periodPosition,
                            periodPosition + 1);
                        try
                        {
                            trailingPeriod.Delete();
                        }
                        finally
                        {
                            Marshal.ReleaseComObject(trailingPeriod);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                ShowError("Không thể chèn tham chiếu chéo.", currentStep, ex);
            }
            finally
            {
                // Application.ActiveDocument and Application.Selection are
                // host-owned Word objects. Do not release their RCWs here:
                // VSTO and other callbacks may still be using the same wrappers.
                // Only the Range created locally by Document.Range is owned here.
                if (insertedReferenceRange != null)
                    Marshal.ReleaseComObject(insertedReferenceRange);
            }
        }

        /// <summary>
        /// Copies character/font formatting from TOC 1 (when a TOC exists), or
        /// Normal otherwise. Deliberately does not apply the source paragraph
        /// style: Word's generated TOF paragraph tabs, dot leaders and page-number
        /// alignment must remain intact.
        /// </summary>
        private static void ApplyCaptionListStyle(
            Word.Document document,
            Word.Range listRange)
        {
            Word.TablesOfContents tablesOfContents = null;
            Word.Styles styles = null;
            Word.Style sourceStyle = null;
            Word.Font sourceFont = null;
            Word.Font targetFont = null;
            try
            {
                tablesOfContents = document.TablesOfContents;
                Word.WdBuiltinStyle styleToRead =
                    tablesOfContents.Count > 0
                        ? Word.WdBuiltinStyle.wdStyleTOC1
                        : Word.WdBuiltinStyle.wdStyleNormal;

                styles = document.Styles;
                sourceStyle = styles[styleToRead];
                sourceFont = sourceStyle.Font;
                targetFont = listRange.Font;

                // Copy character formatting only. Do not assign listRange.Style
                // or ParagraphFormat, which would overwrite native TOF layout.
                targetFont.Name = sourceFont.Name;
                targetFont.Size = sourceFont.Size;
                targetFont.Bold = sourceFont.Bold;
                targetFont.Italic = sourceFont.Italic;
                targetFont.Underline = sourceFont.Underline;
                targetFont.Color = sourceFont.Color;
                targetFont.AllCaps = sourceFont.AllCaps;
                targetFont.SmallCaps = sourceFont.SmallCaps;
                targetFont.StrikeThrough = sourceFont.StrikeThrough;
                targetFont.DoubleStrikeThrough = sourceFont.DoubleStrikeThrough;
                targetFont.Superscript = sourceFont.Superscript;
                targetFont.Subscript = sourceFont.Subscript;
                targetFont.Scaling = sourceFont.Scaling;
                targetFont.Spacing = sourceFont.Spacing;
                targetFont.Position = sourceFont.Position;
                targetFont.Kerning = sourceFont.Kerning;
                targetFont.Emboss = sourceFont.Emboss;
                targetFont.Engrave = sourceFont.Engrave;
                targetFont.Shadow = sourceFont.Shadow;
                targetFont.Outline = sourceFont.Outline;
            }
            finally
            {
                if (targetFont != null) Marshal.ReleaseComObject(targetFont);
                if (sourceFont != null) Marshal.ReleaseComObject(sourceFont);
                if (sourceStyle != null) Marshal.ReleaseComObject(sourceStyle);
                if (styles != null) Marshal.ReleaseComObject(styles);
                if (tablesOfContents != null) Marshal.ReleaseComObject(tablesOfContents);
            }
        }

        private enum WorkflowAction
        {
            Cancel,
            InsertCaption,
            InsertFigureList,
            InsertTableList,
            InsertCrossReference
        }

        private enum CrossReferenceKind
        {
            Cancel,
            LabelAndNumber,
            EntireCaption
        }

        private static WorkflowAction AskWorkflowAction()
        {
            using (var form = CreateDialog("Công cụ chú thích", 390, 235))
            using (var caption = CreateButton("Chèn chú thích Hình/Bảng", 16, 18, 350, 32, System.Windows.Forms.DialogResult.Yes))
            using (var figureList = CreateButton("Tạo danh mục hình", 16, 58, 350, 32, System.Windows.Forms.DialogResult.No))
            using (var tableList = CreateButton("Tạo danh mục bảng", 16, 98, 350, 32, System.Windows.Forms.DialogResult.OK))
            using (var crossReference = CreateButton("Chèn tham chiếu chéo", 16, 138, 350, 32, System.Windows.Forms.DialogResult.Retry))
            using (var cancel = CreateButton("Hủy", 281, 184, 85, 30, System.Windows.Forms.DialogResult.Cancel))
            {
                form.Controls.Add(caption);
                form.Controls.Add(figureList);
                form.Controls.Add(tableList);
                form.Controls.Add(crossReference);
                form.Controls.Add(cancel);
                form.CancelButton = cancel;
                System.Windows.Forms.DialogResult result = form.ShowDialog();
                if (result == System.Windows.Forms.DialogResult.Yes) return WorkflowAction.InsertCaption;
                if (result == System.Windows.Forms.DialogResult.No) return WorkflowAction.InsertFigureList;
                if (result == System.Windows.Forms.DialogResult.OK) return WorkflowAction.InsertTableList;
                if (result == System.Windows.Forms.DialogResult.Retry) return WorkflowAction.InsertCrossReference;
                return WorkflowAction.Cancel;
            }
        }

        private static string AskCaptionLabel()
        {
            using (var form = CreateDialog("Chọn loại tham chiếu", 330, 135))
            using (var figure = CreateButton("Hình", 25, 25, 120, 35, System.Windows.Forms.DialogResult.Yes))
            using (var table = CreateButton("Bảng", 160, 25, 120, 35, System.Windows.Forms.DialogResult.No))
            using (var cancel = CreateButton("Hủy", 195, 80, 85, 28, System.Windows.Forms.DialogResult.Cancel))
            {
                form.Controls.Add(figure);
                form.Controls.Add(table);
                form.Controls.Add(cancel);
                form.CancelButton = cancel;
                System.Windows.Forms.DialogResult result = form.ShowDialog();
                if (result == System.Windows.Forms.DialogResult.Yes) return FIGURE_LABEL;
                if (result == System.Windows.Forms.DialogResult.No) return TABLE_LABEL;
                return null;
            }
        }

        private static int AskCrossReferenceItem(System.Collections.Generic.List<string> items)
        {
            using (var form = CreateDialog("Chọn chú thích cần tham chiếu", 520, 155))
            using (var combo = new System.Windows.Forms.ComboBox())
            using (var insert = CreateButton("Chèn", 326, 75, 85, 30, System.Windows.Forms.DialogResult.OK))
            using (var cancel = CreateButton("Hủy", 421, 75, 75, 30, System.Windows.Forms.DialogResult.Cancel))
            {
                combo.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
                combo.Left = 16;
                combo.Top = 22;
                combo.Width = 480;
                foreach (string item in items) combo.Items.Add(item);
                if (combo.Items.Count > 0) combo.SelectedIndex = 0;
                form.Controls.Add(combo);
                form.Controls.Add(insert);
                form.Controls.Add(cancel);
                form.AcceptButton = insert;
                form.CancelButton = cancel;
                if (form.ShowDialog() != System.Windows.Forms.DialogResult.OK)
                    return -1;
                return combo.SelectedIndex;
            }
        }

        private static CrossReferenceKind AskCrossReferenceKind()
        {
            using (var form = CreateDialog("Nội dung tham chiếu", 390, 145))
            using (var labelNumber = CreateButton("Chỉ nhãn và số (Hình 1.1)", 16, 20, 350, 32, System.Windows.Forms.DialogResult.Yes))
            using (var entireCaption = CreateButton("Toàn bộ nội dung chú thích", 16, 60, 350, 32, System.Windows.Forms.DialogResult.No))
            using (var cancel = CreateButton("Hủy", 281, 100, 85, 28, System.Windows.Forms.DialogResult.Cancel))
            {
                form.Controls.Add(labelNumber);
                form.Controls.Add(entireCaption);
                form.Controls.Add(cancel);
                form.CancelButton = cancel;
                System.Windows.Forms.DialogResult result = form.ShowDialog();
                if (result == System.Windows.Forms.DialogResult.Yes) return CrossReferenceKind.LabelAndNumber;
                if (result == System.Windows.Forms.DialogResult.No) return CrossReferenceKind.EntireCaption;
                return CrossReferenceKind.Cancel;
            }
        }

        private static System.Windows.Forms.Form CreateDialog(string title, int width, int height)
        {
            return new System.Windows.Forms.Form
            {
                Text = title,
                FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog,
                StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen,
                MinimizeBox = false,
                MaximizeBox = false,
                ShowInTaskbar = false,
                ClientSize = new System.Drawing.Size(width, height)
            };
        }

        private static System.Windows.Forms.Button CreateButton(
            string text, int left, int top, int width, int height,
            System.Windows.Forms.DialogResult result)
        {
            return new System.Windows.Forms.Button
            {
                Text = text,
                Left = left,
                Top = top,
                Width = width,
                Height = height,
                DialogResult = result
            };
        }

        private static void ShowWarning(string message)
        {
            System.Windows.Forms.MessageBox.Show(
                message, "Chú thích hình/bảng",
                System.Windows.Forms.MessageBoxButtons.OK,
                System.Windows.Forms.MessageBoxIcon.Warning);
        }

        private static void ShowError(string message, string step, Exception ex)
        {
            System.Windows.Forms.MessageBox.Show(
                message + "\n\nCông đoạn: " + step +
                "\nChi tiết: " + ex.Message +
                (ex is COMException
                    ? "\nMã lỗi: 0x" + ((COMException)ex).ErrorCode.ToString("X8")
                    : ""),
                "Chú thích hình/bảng",
                System.Windows.Forms.MessageBoxButtons.OK,
                System.Windows.Forms.MessageBoxIcon.Error);
        }
    }
}