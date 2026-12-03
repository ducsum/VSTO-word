using System;
using System.Runtime.InteropServices;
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
            Word.CaptionLabel captionLabel = null;
            Word.Range captionRange = null;
            Word.Paragraphs captionParagraphs = null;
            Word.Paragraph captionParagraph = null;
            Word.Range sourceCaptionRange = null;
            Word.Fields captionFields = null;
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
                captionLabel.IncludeChapterNumber = true;
                captionLabel.ChapterStyleLevel = 1;
                captionLabel.Separator = Word.WdSeparatorType.wdSeparatorPeriod;
                captionLabel.Position = position;

                currentStep = "Xác định vị trí chèn";
                selection = app.Selection;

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
                object styleObject = styleName;
                captionRange.set_Style(ref styleObject);

                currentStep = "Cập nhật trường số thứ tự";

                // Update fields in the inserted caption so the number is visible.
                captionFields = captionRange.Fields;
                captionFields.Update();

                // Put the insertion point at the end of the caption paragraph.
                captionRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                captionRange.Select();
            }
            catch (Exception ex)
            {
                System.Windows.Forms.MessageBox.Show(
                    "Không thể chèn chú thích hình/bảng.\n\n" +
                    "Công đoạn: " + currentStep + "\n" +
                    "Chi tiết:\n" + ex.Message +
                    (ex is COMException
                        ? "\nMã lỗi: 0x" + ((COMException)ex).ErrorCode.ToString("X8")
                        : "") +
                    "\n\nKiểm tra: tài liệu đang mở, vị trí con trỏ nằm trong phần nội dung chính " +
                    "và đã chọn hình/bảng nếu muốn chèn chú thích sát đối tượng.",
                    "Chú thích hình/bảng",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Error);
            }
            finally
            {
                if (captionFields != null)
                    Marshal.ReleaseComObject(captionFields);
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
                if (selection != null)
                    Marshal.ReleaseComObject(selection);
                if (document != null)
                    Marshal.ReleaseComObject(document);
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
