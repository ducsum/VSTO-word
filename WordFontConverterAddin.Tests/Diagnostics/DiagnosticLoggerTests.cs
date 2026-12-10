using System;
using NUnit.Framework;
using WordFontConverterAddin.Diagnostics;

namespace WordFontConverterAddin.Tests.Diagnostics
{
    [TestFixture]
    public class DiagnosticLoggerTests
    {
        [TestCase(0, false, false)]
        [TestCase(0, true, false)]
        [TestCase(-1, true, false)]
        [TestCase(1, false, false)]
        [TestCase(1, true, true)]
        [TestCase(3, true, true)]
        public void HasActiveDocument_RequiresAtLeastOneOpenDocumentAndNonNullInstance(
            int openCount, bool hasInstance, bool expected)
        {
            Assert.That(
                DiagnosticLogger.HasActiveDocument(openCount, hasInstance),
                Is.EqualTo(expected));
        }

        [Test]
        public void FormatUserErrorMessage_IncludesSummaryStepMessageAndDiagnosticIdWithoutStackTrace()
        {
            Exception caught;
            try
            {
                throw new InvalidOperationException("Simulated COM failure.");
            }
            catch (Exception ex)
            {
                caught = ex;
            }

            string message = DiagnosticLogger.FormatUserErrorMessage(
                "Không thể tạo/cập nhật Style BCTK.",
                "Cấu hình Multilevel List",
                caught,
                "abc123def456");

            Assert.That(message, Does.Contain("Không thể tạo/cập nhật Style BCTK."));
            Assert.That(message, Does.Contain("Công đoạn: Cấu hình Multilevel List"));
            Assert.That(message, Does.Contain("Chi tiết: Simulated COM failure."));
            Assert.That(message, Does.Contain("Mã chẩn đoán: abc123def456"));
            Assert.That(message, Does.Not.Contain("System.InvalidOperationException"));
            Assert.That(message, Does.Not.Contain("DiagnosticLoggerTests"));
        }

        [Test]
        public void FormatUserErrorMessage_HandlesOptionalFieldsGracefully()
        {
            string message = DiagnosticLogger.FormatUserErrorMessage(
                "Không thể thực hiện thao tác.",
                null,
                null,
                "1234567890ab");

            Assert.That(message, Does.Contain("Không thể thực hiện thao tác."));
            Assert.That(message, Does.Not.Contain("Công đoạn:"));
            Assert.That(message, Does.Not.Contain("Chi tiết:"));
            Assert.That(message, Does.Contain("Mã chẩn đoán: 1234567890ab"));
        }

        [Test]
        public void LogException_WithNullException_StillReturnsTwelveCharDiagnosticId()
        {
            string id = DiagnosticLogger.LogException("Null exception test", null);

            Assert.That(id, Is.Not.Null.And.Length.EqualTo(12));
        }
    }
}
