using System;

namespace WordFontConverterAddin.Features.Signatures
{
    /// <summary>
    /// Builds the text payload and character offsets for the established two-line
    /// signature layout. This pure helper deliberately has no Word Interop dependency.
    /// </summary>
    public sealed class TwoLineSignatureLayout
    {
        public const int BlankParagraphCount = 5;

        public string Text { get; private set; }
        public string NormalizedTitle { get; private set; }
        public string NormalizedName { get; private set; }
        public int TitleLength { get { return NormalizedTitle.Length; } }
        public int NameStart { get { return TitleLength + BlankParagraphCount + 1; } }
        public int NameLength { get { return NormalizedName.Length; } }

        private TwoLineSignatureLayout(string title, string name)
        {
            NormalizedTitle = NormalizeParagraphBreaks(title);
            NormalizedName = NormalizeParagraphBreaks(name);
            Text = NormalizedTitle + new string('\r', BlankParagraphCount + 1) + NormalizedName;
        }

        public static TwoLineSignatureLayout Create(string title, string name)
        {
            return new TwoLineSignatureLayout(title ?? string.Empty, name ?? string.Empty);
        }

        private static string NormalizeParagraphBreaks(string value)
        {
            return value.Replace("\r\n", "\r").Replace("\n", "\r");
        }
    }
}
