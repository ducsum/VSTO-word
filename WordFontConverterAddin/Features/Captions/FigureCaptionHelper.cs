using System;
using System.Runtime.InteropServices;
using WordFontConverterAddin.Diagnostics;
using Word = Microsoft.Office.Interop.Word;

namespace WordFontConverterAddin.Features.Captions
{
    /// <summary>
    /// Inserts Word captions for figures or tables.
    /// Caption numbering is configured like Word's Caption Numbering dialog:
    /// Include chapter number = Heading 1, separator = period, number style = Arabic.
    /// </summary>
    public static class FigureCaptionHelper
    {
        private const string FIGURE_LABEL = "Hình";
        private const string TABLE_LABEL = "Bảng";
        private const string FIGURE_STYLE = "Firgure_image";
        private const string TABLE_STYLE = "Firgure_table";

        public static void InsertCaption()
        {
            Word.Application app = null;
            Word.Document document = null;
            Word.Selection selection = null;
            Word.Range selectionRange = null;
            Word.CaptionLabel captionLabel = null;
            Word.Range captionRange = null;
            Word.Paragraphs captionParagraphs = null;
            Word.Paragraph captionParagraph = null;
            Word.Range sourceCaptionRange = null;
            Word.Fields captionFields = null;
            Word.Style captionStyle = null;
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

                DialogResultChoice choice = AskCaptionType();
                if (choice == DialogResultChoice.Cancel)
                    return;

                bool isFigure = choice == DialogResultChoice.Figure;
                string labelName = isFigure ? FIGURE_LABEL : TABLE_LABEL;
                string styleName = isFigure ? FIGURE_STYLE : TABLE_STYLE;
                Word.WdCaptionPosition position = isFigure
                    ? Word.WdCaptionPosition.wdCaptionPositionBelow
                    : Word.WdCaptionPosition.wdCaptionPositionAbove;

                currentStep = "Kiểm tra và cấu hình nhãn chú thích";

                // Ensure the caption label exists and configure its numbering.
                captionLabel = GetOrCreateCaptionLabel(app, labelName);
                captionLabel.NumberStyle =
                    Word.WdCaptionNumberStyle.wdCaptionNumberStyleArabic;
                captionLabel.Separator = Word.WdSeparatorType.wdSeparatorPeriod;
                captionLabel.Position = position;

                currentStep = "Xác định vị trí chèn";
                selection = app.Selection;

                // Word's chapter prefix is a STYLEREF to Heading 1.
                // Disable it when no Heading 1 precedes this caption, otherwise
                // Word displays "Error! No text of specified style in document."
                selectionRange = selection.Range;
                bool hasPrecedingHeading1 =
                    HasPrecedingHeading1(document, selectionRange.Start);
                captionLabel.IncludeChapterNumber = hasPrecedingHeading1;
                if (hasPrecedingHeading1)
                    captionLabel.ChapterStyleLevel = 1;

                // InsertCaption uses Word's native SEQ/STYLEREF fields.
                // This keeps numbering updateable when captions or chapters move.
                object label = labelName;
                // Use Missing for optional Word arguments. An empty string for
                // TitleAutoText can make Word's InsertCaption command fail.
                object title = Type.Missing;
                object titleAutoText = Type.Missing;
                object positionObject = position;
                object excludeLabel = false;

                currentStep = "Chèn trường chú thích Word";
                selection.InsertCaption(
                    ref label,
                    ref title,
                    ref titleAutoText,
                    ref positionObject,
                    ref excludeLabel);

                // Apply the project-specific caption paragraph style.
                currentStep = "Áp dụng kiểu đoạn chú thích";
                captionParagraphs = selection.Paragraphs;
                captionParagraph = captionParagraphs[1];
                sourceCaptionRange = captionParagraph.Range;
                captionRange = sourceCaptionRange.Duplicate;
                captionStyle = WordFontConverterAddin.Features.ReportStyles.StyleBCTKHelper
                    .ConfigureCaptionStyle(document, styleName, app);
                object styleObject = captionStyle;
                captionRange.set_Style(ref styleObject);

                currentStep = "Cập nhật trường số thứ tự";

                // Update fields in the inserted caption so the number is visible.
                captionFields = captionRange.Fields;
                captionFields.Update();

                // Add a period AND one following space after the SEQ number:
                // "Hình 1.1. Nội dung chú thích".
                // Keep this punctuation in the caption-insertion workflow only.
                AddCaptionNumberSeparator(captionFields, labelName, captionRange);

                // Put the insertion point at the end of the caption paragraph.
                captionRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                captionRange.Select();
            }
            catch (Exception ex)
            {
                string diagnosticId = DiagnosticLogger.LogException("Chèn chú thích hình/bảng - " + currentStep, ex);
                System.Windows.Forms.MessageBox.Show(
                    "Không thể chèn chú thích hình/bảng.\n\n" +
                    "Công đoạn: " + currentStep + "\n" +
                    "Chi tiết:\n" + ex.Message +
                    (ex is COMException
                        ? "\nMã lỗi: 0x" + ((COMException)ex).ErrorCode.ToString("X8")
                        : "") +
                    "\n\nKiểm tra: tài liệu đang mở, vị trí con trỏ nằm trong phần nội dung chính " +
                    "và đã chọn hình/bảng nếu muốn chèn chú thích sát đối tượng." +
                    "\nMã chẩn đoán: " + diagnosticId,
                    "Chú thích hình/bảng",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Error);
            }
            finally
            {
                if (captionFields != null)
                    Marshal.ReleaseComObject(captionFields);
                if (captionStyle != null)
                    Marshal.ReleaseComObject(captionStyle);
                if (captionRange != null)
                    Marshal.ReleaseComObject(captionRange);
                if (sourceCaptionRange != null)
                    Marshal.ReleaseComObject(sourceCaptionRange);
                if (captionParagraph != null)
                    Marshal.ReleaseComObject(captionParagraph);
                if (captionParagraphs != null)
                    Marshal.ReleaseComObject(captionParagraphs);
                if (captionLabel != null)
                    Marshal.ReleaseComObject(captionLabel);
                if (selectionRange != null)
                    Marshal.ReleaseComObject(selectionRange);
            }
        }


        private static void AddCaptionNumberSeparator(
            Word.Fields fields,
            string labelName,
            Word.Range captionRange)
        {
            Word.Field sequenceField = null;
            Word.Range resultRange = null;
            Word.Range followingCharacters = null;
            try
            {
                for (int i = 1; i <= fields.Count; i++)
                {
                    Word.Field candidate = null;
                    Word.Range candidateCodeRange = null;
                    try
                    {
                        candidate = fields[i];
                        if (candidate.Type == Word.WdFieldType.wdFieldSequence)
                        {
                            candidateCodeRange = candidate.Code;
                            string fieldCode = candidateCodeRange.Text ?? string.Empty;
                            if (fieldCode.IndexOf(
                                labelName,
                                StringComparison.OrdinalIgnoreCase) >= 0)
                            {
                                sequenceField = candidate;
                                candidate = null;
                                break;
                            }
                        }
                    }
                    finally
                    {
                        if (candidateCodeRange != null)
                            Marshal.ReleaseComObject(candidateCodeRange);
                        if (candidate != null)
                            Marshal.ReleaseComObject(candidate);
                    }
                }

                if (sequenceField == null)
                    throw new InvalidOperationException(
                        "Không tìm thấy trường SEQ của chú thích " + labelName + ".");

                // Field has no Range property in the Word Interop API.
                // Result.End is immediately before the field's closing marker;
                // skip that marker (+1) so ". " is inserted as normal document
                // text, outside the SEQ field and safe from Fields.Update.
                resultRange = sequenceField.Result;
                int insertionPosition = resultRange.End + 1;
                if (insertionPosition > captionRange.End)
                    throw new InvalidOperationException(
                        "Không xác định được vị trí sau trường SEQ.");

                followingCharacters = captionRange.Duplicate;
                followingCharacters.SetRange(
                    insertionPosition,
                    Math.Min(insertionPosition + 2, captionRange.End));

                string separator = followingCharacters.Text ?? string.Empty;
                if (!separator.StartsWith(". ", StringComparison.Ordinal))
                {
                    followingCharacters.Collapse(
                        Word.WdCollapseDirection.wdCollapseStart);
                    if (separator.StartsWith(".", StringComparison.Ordinal))
                        followingCharacters.MoveEnd(
                            Word.WdUnits.wdCharacter, 1);
                    followingCharacters.InsertAfter(
                        separator.StartsWith(".", StringComparison.Ordinal)
                            ? " "
                            : ". ");
                }
            }
            finally
            {
                if (followingCharacters != null)
                    Marshal.ReleaseComObject(followingCharacters);
                if (resultRange != null)
                    Marshal.ReleaseComObject(resultRange);
                if (sequenceField != null)
                    Marshal.ReleaseComObject(sequenceField);
            }
        }

        private static bool HasPrecedingHeading1(
            Word.Document document,
            int insertionPosition)
        {
            Word.Paragraphs paragraphs = null;
            Word.Styles styles = null;
            Word.Style heading1Style = null;
            try
            {
                styles = document.Styles;
                heading1Style = styles[
                    Word.WdBuiltinStyle.wdStyleHeading1];
                string heading1Name = heading1Style.NameLocal;
                paragraphs = document.Paragraphs;

                for (int i = 1; i <= paragraphs.Count; i++)
                {
                    Word.Paragraph paragraph = null;
                    Word.Range range = null;
                    object styleObject = null;
                    try
                    {
                        paragraph = paragraphs[i];
                        range = paragraph.Range;
                        if (range.Start >= insertionPosition)
                            break;

                        // Range.get_Style() is declared as object by Interop. It
                        // can return a Word Style RCW; keep the raw object so that
                        // any locally acquired COM wrapper is released exactly once,
                        // even if the runtime value cannot be cast to Word.Style.
                        styleObject = range.get_Style();
                        Word.Style paragraphStyle = styleObject as Word.Style;
                        if (paragraphStyle != null &&
                            string.Equals(paragraphStyle.NameLocal, heading1Name,
                                StringComparison.OrdinalIgnoreCase))
                            return true;
                    }
                    finally
                    {
                        if (styleObject != null && Marshal.IsComObject(styleObject))
                            Marshal.ReleaseComObject(styleObject);
                        if (range != null)
                            Marshal.ReleaseComObject(range);
                        if (paragraph != null)
                            Marshal.ReleaseComObject(paragraph);
                    }
                }
                return false;
            }
            finally
            {
                if (paragraphs != null)
                    Marshal.ReleaseComObject(paragraphs);
                if (heading1Style != null)
                    Marshal.ReleaseComObject(heading1Style);
                if (styles != null)
                    Marshal.ReleaseComObject(styles);
            }
        }

        private static Word.CaptionLabel GetOrCreateCaptionLabel(
            Word.Application app,
            string labelName)
        {
            Word.CaptionLabels labels = null;
            try
            {
                labels = app.CaptionLabels;

                // Inspect the collection instead of treating every COM exception
                // as "label not found". Permission or automation failures must
                // propagate to the caller unchanged.
                for (int i = 1; i <= labels.Count; i++)
                {
                    Word.CaptionLabel candidate = null;
                    try
                    {
                        candidate = labels[i];
                        if (string.Equals(
                            candidate.Name,
                            labelName,
                            StringComparison.OrdinalIgnoreCase))
                        {
                            Word.CaptionLabel result = candidate;
                            candidate = null; // transfer ownership to caller
                            return result;
                        }
                    }
                    finally
                    {
                        if (candidate != null)
                            Marshal.ReleaseComObject(candidate);
                    }
                }

                return labels.Add(labelName);
            }
            finally
            {
                if (labels != null)
                    Marshal.ReleaseComObject(labels);
            }
        }

        private enum DialogResultChoice
        {
            Cancel,
            Figure,
            Table
        }

        private static DialogResultChoice AskCaptionType()
        {
            using (var form = new System.Windows.Forms.Form())
            using (var label = new System.Windows.Forms.Label())
            using (var figureButton = new System.Windows.Forms.Button())
            using (var tableButton = new System.Windows.Forms.Button())
            using (var cancelButton = new System.Windows.Forms.Button())
            {
                form.Text = "Chèn chú thích";
                form.FormBorderStyle =
                    System.Windows.Forms.FormBorderStyle.FixedDialog;
                form.StartPosition =
                    System.Windows.Forms.FormStartPosition.CenterScreen;
                form.MinimizeBox = false;
                form.MaximizeBox = false;
                form.ShowInTaskbar = false;
                form.ClientSize = new System.Drawing.Size(330, 115);

                label.Text = "Bạn muốn chèn chú thích cho đối tượng nào?";
                label.AutoSize = true;
                label.Left = 14;
                label.Top = 15;

                figureButton.Text = "Hình";
                figureButton.Width = 85;
                figureButton.Left = 18;
                figureButton.Top = 58;
                figureButton.DialogResult =
                    System.Windows.Forms.DialogResult.Yes;

                tableButton.Text = "Bảng";
                tableButton.Width = 85;
                tableButton.Left = 119;
                tableButton.Top = 58;
                tableButton.DialogResult =
                    System.Windows.Forms.DialogResult.No;

                cancelButton.Text = "Hủy";
                cancelButton.Width = 85;
                cancelButton.Left = 220;
                cancelButton.Top = 58;
                cancelButton.DialogResult =
                    System.Windows.Forms.DialogResult.Cancel;

                form.Controls.Add(label);
                form.Controls.Add(figureButton);
                form.Controls.Add(tableButton);
                form.Controls.Add(cancelButton);
                form.AcceptButton = figureButton;
                form.CancelButton = cancelButton;

                System.Windows.Forms.DialogResult result = form.ShowDialog();

                if (result == System.Windows.Forms.DialogResult.Yes)
                    return DialogResultChoice.Figure;
                if (result == System.Windows.Forms.DialogResult.No)
                    return DialogResultChoice.Table;

                return DialogResultChoice.Cancel;
            }
        }

        private static void ShowWarning(string message)
        {
            System.Windows.Forms.MessageBox.Show(
                message,
                "Chú thích hình/bảng",
                System.Windows.Forms.MessageBoxButtons.OK,
                System.Windows.Forms.MessageBoxIcon.Warning);
        }
    }
}
