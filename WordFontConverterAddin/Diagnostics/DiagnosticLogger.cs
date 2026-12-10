using System;
using System.IO;
using System.Text;

namespace WordFontConverterAddin.Diagnostics
{
    /// <summary>
    /// Writes exception diagnostics to the current user's local application data
    /// and formats concise user-facing error messages with diagnostic IDs.
    /// Document text and document paths are deliberately not included.
    /// </summary>
    internal static class DiagnosticLogger
    {
        internal const string MissingDocumentWarningMessage =
            "Vui lòng mở một tài liệu Word trước.";

        private static readonly object SyncRoot = new object();

        /// <summary>
        /// Pure guard check used before accessing document-dependent Word APIs.
        /// </summary>
        internal static bool HasActiveDocument(int openDocumentCount, bool hasActiveDocumentInstance)
        {
            return openDocumentCount > 0 && hasActiveDocumentInstance;
        }

        /// <summary>
        /// Formats a concise user-facing Vietnamese error message containing only
        /// the summary, optional step, Exception.Message (never a raw stack trace),
        /// and diagnostic identifier.
        /// </summary>
        internal static string FormatUserErrorMessage(
            string summary,
            string step,
            Exception exception,
            string diagnosticId)
        {
            var sb = new StringBuilder();
            sb.Append(string.IsNullOrWhiteSpace(summary)
                ? "Đã xảy ra lỗi khi thực hiện thao tác."
                : summary.Trim());

            if (!string.IsNullOrWhiteSpace(step))
            {
                sb.AppendLine();
                sb.AppendLine();
                sb.Append("Công đoạn: ").Append(step.Trim());
            }

            string detail = exception?.Message;
            if (!string.IsNullOrWhiteSpace(detail))
            {
                sb.AppendLine();
                sb.Append("Chi tiết: ").Append(detail.Trim());
            }

            if (!string.IsNullOrWhiteSpace(diagnosticId))
            {
                sb.AppendLine();
                sb.Append("Mã chẩn đoán: ").Append(diagnosticId.Trim());
            }

            return sb.ToString();
        }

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
