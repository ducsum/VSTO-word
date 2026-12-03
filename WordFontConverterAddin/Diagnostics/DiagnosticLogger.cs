using System;
using System.IO;
using System.Text;

namespace WordFontConverterAddin.Diagnostics
{
    /// <summary>
    /// Writes exception diagnostics to the current user's local application data.
    /// Document text and document paths are deliberately not included.
    /// </summary>
    internal static class DiagnosticLogger
    {
        private static readonly object SyncRoot = new object();

        internal static string LogException(string operation, Exception exception)
        {
            string diagnosticId = Guid.NewGuid().ToString("N").Substring(0, 12);
            if (exception == null)
                return diagnosticId;

            try
            {
                string directory = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "WordFontConverterAddin",
                    "Logs");
                Directory.CreateDirectory(directory);

                string filePath = Path.Combine(
                    directory,
                    "word-addin-" + DateTime.Now.ToString("yyyyMMdd") + ".log");

                var entry = new StringBuilder();
                entry.AppendLine("============================================================");
                entry.Append("Diagnostic ID: ").AppendLine(diagnosticId);
                entry.Append("Timestamp: ").AppendLine(DateTime.Now.ToString("o"));
                entry.Append("Operation: ").AppendLine(operation ?? "(unspecified)");
                entry.AppendLine("Exception:");
                entry.AppendLine(exception.ToString());

                lock (SyncRoot)
                {
                    File.AppendAllText(filePath, entry.ToString(), Encoding.UTF8);
                }
            }
            catch
            {
                // Diagnostics must never mask the original Word operation failure.
            }

            return diagnosticId;
        }
    }
}
