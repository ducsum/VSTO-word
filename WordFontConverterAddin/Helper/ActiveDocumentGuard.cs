using System.Runtime.InteropServices;
using WordFontConverterAddin.Diagnostics;
using Word = Microsoft.Office.Interop.Word;

namespace WordFontConverterAddin.Helper
{
    /// <summary>
    /// Safely acquires the host-owned ActiveDocument without throwing Word's
    /// no-document COMException when zero documents are open.
    /// </summary>
    internal static class ActiveDocumentGuard
    {
        internal const string MissingSelectionWarningMessage =
            "Không xác định được vị trí con trỏ trong tài liệu Word.";

        internal static bool TryGetActiveDocument(
            Word.Application app,
            out Word.Document document)
        {
            document = null;
            if (app == null)
                return false;

            Word.Documents documents = null;
            try
            {
                // get_Documents() increments the CLR RCW ref count by 1;
                // releasing it once in finally restores the prior ref count
                // without calling FinalReleaseComObject on the host collection.
                documents = app.Documents;
                int openCount = documents != null ? documents.Count : 0;
                if (openCount <= 0)
                    return false;

                // ActiveDocument is host-owned; callers must never release it.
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
                if (documents != null && Marshal.IsComObject(documents))
                    Marshal.ReleaseComObject(documents);
            }
        }
    }
}
