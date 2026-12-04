using System;

namespace WordFontConverterAddin.Features.TextConversion
{
    /// <summary>
    /// Pure TCVN3-to-Unicode character conversion. Contains no Word COM dependency,
    /// so the mapping can be regression-tested without launching Microsoft Word.
    /// </summary>
    public static class Tcvn3Converter
    {
        private const string Tcvn3Characters =
            "µ¸¶·¹¨»¾¼½Æ©ÇÊÈÉË®ÌÐÎÏÑªÒÕÓÔÖ×ÝØÜÞßãáâä«åèæçé¬êíëìîïóñòô­õøö÷ùúýûüþ¡¢§£¤¥¦";

        private const string UnicodeCharacters =
            "àáảãạăằắẳẵặâầấẩẫậđèéẻẽẹêềếểễệìíỉĩịòóỏõọôồốổỗộơờớởỡợùúủũụưừứửữựỳýỷỹỵĂÂĐÊÔƠƯ";

        static Tcvn3Converter()
        {
            if (Tcvn3Characters.Length != UnicodeCharacters.Length)
                throw new InvalidOperationException("Bảng ánh xạ TCVN3/Unicode không đồng nhất.");
        }

        public static int MappingCount
        {
            get { return Tcvn3Characters.Length; }
        }

        public static char GetSourceCharacter(int index)
        {
            if (index < 0 || index >= Tcvn3Characters.Length)
                throw new ArgumentOutOfRangeException(nameof(index));
            return Tcvn3Characters[index];
        }

        public static char GetUnicodeCharacter(int index)
        {
            if (index < 0 || index >= UnicodeCharacters.Length)
                throw new ArgumentOutOfRangeException(nameof(index));
            return UnicodeCharacters[index];
        }

        public static string Convert(string value)
        {
            if (value == null)
                throw new ArgumentNullException(nameof(value));

            var result = new System.Text.StringBuilder(value.Length);
            for (int i = 0; i < value.Length; i++)
            {
                int index = Tcvn3Characters.IndexOf(value[i]);
                result.Append(index >= 0 ? UnicodeCharacters[index] : value[i]);
            }

            return result.ToString();
        }
    }
}
