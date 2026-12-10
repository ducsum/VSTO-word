using System;
using System.Collections.Generic;

namespace WordFontConverterAddin.Features.NoiNhan
{
    public sealed class NoiNhanParagraphSpec
    {
        public NoiNhanParagraphSpec(
            string text,
            float fontSize,
            bool bold,
            bool italic,
            bool underline,
            int startOffset)
        {
            Text = text ?? throw new ArgumentNullException(nameof(text));
            FontSize = fontSize;
            Bold = bold;
            Italic = italic;
            Underline = underline;
            StartOffset = startOffset;
        }

        public string Text { get; }

        public float FontSize { get; }

        public bool Bold { get; }

        public bool Italic { get; }

        public bool Underline { get; }

        public int StartOffset { get; }

        public int Length => Text.Length;

        public int EndOffset => StartOffset + Length;
    }

    /// <summary>
    /// Pure specification of the "Nơi nhận" 4-paragraph recipient block.
    /// Kept independent of Word COM so structure, text, and formatting
    /// rules can be verified directly by NUnit.
    /// </summary>
    public static class NoiNhanSpec
    {
        public const string FontName = "Times New Roman";
        public const float LineSpacingMultiple = 1.15f;
        public const string Alignment = "Left";
        public const int ExpectedParagraphCount = 4;

        private static readonly NoiNhanParagraphSpec[] ParagraphSpecs = BuildParagraphSpecs();

        public static IReadOnlyList<NoiNhanParagraphSpec> Paragraphs => ParagraphSpecs;

        /// <summary>
        /// Joins the 4 paragraphs with Word paragraph marks ('\r') and no
        /// trailing blank paragraph.
        /// </summary>
        public static string BuildWordText()
        {
            var parts = new string[ParagraphSpecs.Length];
            for (int i = 0; i < ParagraphSpecs.Length; i++)
                parts[i] = ParagraphSpecs[i].Text;

            return string.Join("\r", parts);
        }

        /// <summary>
        /// Pure model of Word Range.Text replacement semantics:
        /// inserts the 4-paragraph block when selectionStart == selectionEnd,
        /// or replaces [selectionStart, selectionEnd) when non-empty, returning
        /// the cursor position immediately after "M:".
        /// </summary>
        public static string ApplyToText(
            string documentText,
            int selectionStart,
            int selectionEnd,
            out int cursorPosition)
        {
            if (documentText == null)
                throw new ArgumentNullException(nameof(documentText));
            if (selectionStart < 0 || selectionStart > documentText.Length)
                throw new ArgumentOutOfRangeException(nameof(selectionStart));
            if (selectionEnd < selectionStart || selectionEnd > documentText.Length)
                throw new ArgumentOutOfRangeException(nameof(selectionEnd));

            string blockText = BuildWordText();
            cursorPosition = selectionStart + blockText.Length;
            return documentText.Substring(0, selectionStart)
                + blockText
                + documentText.Substring(selectionEnd);
        }

        private static NoiNhanParagraphSpec[] BuildParagraphSpecs()
        {
            var raw = new[]
            {
                new { Text = "Nơi nhận:", FontSize = 12f, Bold = true, Italic = true },
                new { Text = "- Như trên;", FontSize = 11f, Bold = false, Italic = false },
                new { Text = "- Lưu: VT, B8. Đ02.", FontSize = 11f, Bold = false, Italic = false },
                new { Text = "M:", FontSize = 14f, Bold = true, Italic = false }
            };

            var specs = new NoiNhanParagraphSpec[raw.Length];
            int offset = 0;
            for (int i = 0; i < raw.Length; i++)
            {
                specs[i] = new NoiNhanParagraphSpec(
                    text: raw[i].Text,
                    fontSize: raw[i].FontSize,
                    bold: raw[i].Bold,
                    italic: raw[i].Italic,
                    underline: false,
                    startOffset: offset);

                // Account for the single '\r' paragraph separator between paragraphs.
                offset += raw[i].Text.Length + 1;
            }

            return specs;
        }
    }
}
