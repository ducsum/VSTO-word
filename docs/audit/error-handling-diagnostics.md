# Error Handling and Diagnostics – PR-03

## Scope of this increment

This PR introduces a first, bounded diagnostics slice for the highest-impact layout and document-editing workflows:
- Document title creation.
- Figure/table caption insertion.
- One Row Sign table creation.

It does not attempt to rewrite every Ribbon callback or every catch block in the repository. Remaining paths are tracked for subsequent focused passes.

## Diagnostic log

DiagnosticLogger writes exception details to:

%LOCALAPPDATA%\WordFontConverterAddin\Logs\word-addin-yyyyMMdd.log

Each entry contains a short diagnostic ID, timestamp, operation/stage label and Exception.ToString() (including inner exceptions and stack trace).

Privacy boundary:
- The logger does not read or record document text.
- It does not record document file paths, selected text, or document contents.
- The log is local to the current Windows user profile.
- The log directory is not synchronized by the application and is not uploaded.
- A logging failure is deliberately prevented from masking the original Word operation failure.

User-facing error dialogs now include a diagnostic ID so the user can send the matching log entry to support without copying a potentially large stack trace.

## Exception handling rules applied

1. Expected user cancellation and missing-document conditions remain normal control flow with a concise prompt.
2. Top-level failures in the three workflows above are logged with operation and current stage, then shown with a contextual, user-safe message.
3. The optional title-table paragraph-format refinement remains best-effort only for COMException; the failure is logged and title generation continues.
4. Failure to select a partially-created title for manual repair is also best-effort only for COMException and is logged. The original title-generation exception remains primary.
5. Shape cleanup after a failed shape operation remains best-effort so it cannot replace the original exception; the original failure is rethrown to the workflow-level handler.
6. No blanket catch was added around normal business logic. Existing catches outside this scope remain for later review.

## Validation boundary

The logger and message integration require Windows/VSTO compilation and Word Desktop execution to verify the filesystem path, permissions, and error-dialog behavior. NUnit tests do not prove Word COM integration. Build and manual validation are intentionally deferred to the Project Owner's next test window.
