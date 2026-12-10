# PR19-A — COM Interop & Ribbon Callback Safety Audit

- **Repository:** `ducsum/VSTO-word`
- **Target:** `WordFontConverterAddin/Ribbon1.cs` (1,206 lines)
- **Baseline Commit:** `main` @ `83e30e21c4559bab77e714ef9f6830eca7f3a710`
- **Reviewer:** `vsto-reviewer` (independent line-by-line static audit cross-checked against `Ribbon1.Designer.cs`, `Helper/ActiveDocumentGuard.cs`, `Helper/Helper.cs`, `Helper/FontSpacingHelper.cs`, `Diagnostics/DiagnosticLogger.cs`, and delegated feature helpers)
- **Mode:** Read-only audit (no source, test, project, or configuration files modified)

---

## 1. Executive Summary

**Overall Verdict: NEEDS REMEDIATION BEFORE RELEASE (NO IMPLEMENTATION BLOCKERS)**

`WordFontConverterAddin/Ribbon1.cs` has a clear split between recently hardened paths (`ApplyPageLayoutToSelection`, `btnCreateToc_Click`) and older Ribbon callbacks that predate `ActiveDocumentGuard` and `DiagnosticLogger`.

- **Confirmed Defects:** **8 total** — **0 Critical**, **5 High**, **3 Medium**, **0 Low**.
  - **5 High:** Intermediate `Word.Range` RCW leaks in `table.Range.Cells` inside `button1_Click` (`CD-1`), and missing `ActiveDocumentGuard` + missing `try/catch` across `WithSelectedRange` (10 buttons, `CD-2`), `btnSetAll_Click` & `btnPageNumber_Click` (`CD-3`), `button1_Click` (`CD-4`), and `btnL0_R0_Click`/`btnL10_R0_Click` -> `IndentHelper.SetIndent` (`CD-5`).
  - **3 Medium:** Missing `ActiveDocumentGuard` & `try/catch` in `ApplyParagraphSpacing` (3 buttons, `CD-6`), unguarded pre-`try` COM reads & raw `MessageBox` in `ApplyFormattingToSelection` (`CD-7`), and unisolated `finally` cleanup + unconditional `ScreenUpdating`/`StatusBar` writes in `button1_Click` (`CD-8`).
- **Potential Risks:** **4 total** — **2 Medium** (`Application.DoEvents()` while `ScreenUpdating = false` in `button1_Click`, partial-operation state on mid-loop failure without `UndoRecord`), **2 Low** (missing `selectionRange == null` checks in `ApplyPageLayoutToSelection`/`btnCreateToc_Click`, unprotected `Ribbon1_Load` and delegated helper guard consistency).
- **Style Recommendations:** **2 total** — **2 Low** (dead `runRange` variable in `ConvertLegacyVnTimeRuns`, repetitive sequential `Marshal.ReleaseComObject` calls).
- **Verified Safe Patterns (Not Broken):** Host-owned COM objects (`Application`, `ActiveDocument`, `Selection`) are never passed to `Marshal.ReleaseComObject`; `Marshal.FinalReleaseComObject` is never used; all 30 Ribbon event wirings in `Ribbon1.Designer.cs` match handlers in `Ribbon1.cs`; `ApplyPageLayoutToSelection` and `btnCreateToc_Click` follow the target guard/logging/RCW pattern.
- **Implementation Blockers:** None. All confirmed defects can be remediated incrementally inside `Ribbon1.cs` (and `Helper/Helper.cs` for `IndentHelper.SetIndent`) without altering document formatting semantics or designer files, followed by Word Desktop manual verification.

---

## 2. Confirmed Defects (Ranked by Severity)

### Critical
None confirmed statically. No host-owned COM objects are released, `FinalReleaseComObject` is not used, and no path permanently disables `ScreenUpdating` on normal exceptions.

---

### High

#### CD-1 (High — Confirmed Defect): Unreleased Intermediate `Word.Range` RCWs in `table.Range.Cells` Chains
- **Location:** `WordFontConverterAddin/Ribbon1.cs#L279-L294` (`#L286`) and `WordFontConverterAddin/Ribbon1.cs#L298-L354` (`#L305`)
- **Method:** `Ribbon1.button1_Click`
- **Evidence:**
  ```csharp
  // Ribbon1.cs#L285-L286 (cell-counting pass)
  table = selectedTables[tableIndex];
  tableCells = table.Range.Cells;

  // Ribbon1.cs#L304-L305 (conversion pass)
  table = selectedTables[tableIndex];
  tableCells = table.Range.Cells;
  ```
- **Failure Mode:** Each two-dot COM expression `table.Range.Cells` allocates an intermediate `Word.Range` RCW that is never captured in a local variable and never released in `finally` (leaking 2 `Word.Range` RCWs per table in the selection until GC finalization).
- **Independent Check of All Other COM Chains in `Ribbon1.cs`:** Every other COM acquisition in `Ribbon1.cs` was verified to have no leaked intermediate RCWs:
  - `Globals.ThisAddIn.Application.Selection.Range` (`#L818`): `Application` and `Selection` are host-owned (must not be released); `range` is released at `#L823-L824`.
  - `paragraphRange.get_Information(...)` (`#L386`): returns boxed `bool`, not a COM wrapper.
  - `firstSelectedSection = selectedSections[1]` (`#L960`) and `lastSelectedSection = selectedSections[selectedSections.Count]` (`#L961`): each COM indexer call increments the RCW ref count, balanced by both releases at `#L1006-L1007`.
- **Recommended Remediation:** Introduce `Word.Range tableRange = null;` inside each loop, split into `tableRange = table.Range; tableCells = tableRange.Cells;`, and release `tableRange` in each loop's `finally` block.

#### CD-2 (High — Confirmed Defect): `WithSelectedRange` (10 Ribbon Buttons) Lacks `ActiveDocumentGuard`, Null Checks, and Exception Handling
- **Location:** `WordFontConverterAddin/Ribbon1.cs#L810-L895`, `WordFontConverterAddin/Ribbon1.cs#L1026-L1039` (callees verified in `WordFontConverterAddin/Helper/Helper.cs#L64-L228`)
- **Methods:** `Ribbon1.WithSelectedRange` and all 10 callers (`btnHN_DMY_Click`, `btnDMY_Click`, `btnshort_DMY_Click`, `btnTP_B8_Click`, `btnPP_B8_Click`, `btnKTCN_Tang_Click`, `btnKTCN_Hao_Click`, `btnGiamdoc_Click`, `btnThoDuc_Click`, `btnKhuatDung_Click`)
- **Evidence:**
  ```csharp
  // Ribbon1.cs#L815-L825
  Word.Range range = null;
  try
  {
      range = Globals.ThisAddIn.Application.Selection.Range;
      action(range);
  }
  finally
  {
      if (range != null && Marshal.IsComObject(range))
          Marshal.ReleaseComObject(range);
  }
  ```
  Verified in `Helper/Helper.cs#L64-L228`: `InsertStyledText`, `InsertDateVN`, and `InsertTwoLineSignature` contain no `catch` blocks.
- **Failure Mode:** Clicking any of these 10 buttons when 0 documents are open or when `Selection` is unavailable/invalid throws an unhandled `NullReferenceException` or `COMException` directly into the Word/VSTO host.
- **Recommended Remediation:** Guard with `ActiveDocumentGuard.TryGetActiveDocument(app, out _)`, check `selection != null` and `range != null`, and add a `catch (Exception ex)` block logging via `DiagnosticLogger.LogException` and showing `DiagnosticLogger.FormatUserErrorMessage`.

#### CD-3 (High — Confirmed Defect): Direct `ActiveDocument` Access Without `Documents.Count` Guard and Missing Exception Handling in `btnSetAll_Click` and `btnPageNumber_Click`
- **Location:** `WordFontConverterAddin/Ribbon1.cs#L121-L139`, `WordFontConverterAddin/Ribbon1.cs#L1013-L1024` (callees verified in `WordFontConverterAddin/Helper/Helper.cs#L232-L405`)
- **Methods:** `Ribbon1.btnSetAll_Click`, `Ribbon1.btnPageNumber_Click`
- **Evidence:**
  - `Ribbon1.cs#L123-L125`: `var app = Globals.ThisAddIn.Application; var doc = app?.ActiveDocument; if (doc == null) ...`
  - `Ribbon1.cs#L1015-L1017`: `var doc = Globals.ThisAddIn.Application.ActiveDocument; if (doc == null) ...`
  - Verified in `Helper/Helper.cs#L235-L319` (`PageSetupHelper`) and `#L328-L405` (`PageNumberHelper`): neither helper catches exceptions.
- **Failure Mode:** In Word COM Interop, accessing `Application.ActiveDocument` when `Documents.Count == 0` throws `COMException` (`0x800A1098`) instead of returning `null`. Neither callback has a `try/catch`, so both crash unhandled with 0 open documents or on page-setup/header-field errors.
- **Recommended Remediation:** Replace direct `ActiveDocument` reads with `ActiveDocumentGuard.TryGetActiveDocument(app, out var doc)` and wrap both handlers in `try/catch (Exception ex)` with `DiagnosticLogger`.

#### CD-4 (High — Confirmed Defect): `button1_Click` Lacks `ActiveDocumentGuard`, Null Checks, and Exception Handling
- **Location:** `WordFontConverterAddin/Ribbon1.cs#L237-L255`, `WordFontConverterAddin/Ribbon1.cs#L463-L471`
- **Method:** `Ribbon1.button1_Click`
- **Evidence:**
  - `#L239-L246`: `var app = Globals.ThisAddIn.Application; var sel = app.Selection; ... bool oldScreenUpdating = app.ScreenUpdating;` executed before `try`, without `ActiveDocumentGuard` or null checks on `app`/`sel`.
  - `#L248-L470`: `try/finally` with no `catch` block.
- **Failure Mode:** Clicking `btnConvert` with 0 open documents or a null `Selection` throws an unhandled `NullReferenceException`/`COMException`; any COM error mid-conversion escapes unhandled to VSTO.
- **Recommended Remediation:** Validate `ActiveDocumentGuard.TryGetActiveDocument(app, out _)` and `sel != null` inside `try` before touching `app.ScreenUpdating` or `sel.Range`, and add `catch (Exception ex)` with `DiagnosticLogger`.

#### CD-5 (High — Confirmed Defect): `btnL0_R0_Click` and `btnL10_R0_Click` Lack `ActiveDocumentGuard`, Null Checks, and Exception Handling Across Entire Call Stack
- **Location:** `WordFontConverterAddin/Ribbon1.cs#L800-L808`; cross-checked in `WordFontConverterAddin/Helper/Helper.cs#L30-L59`
- **Methods:** `Ribbon1.btnL0_R0_Click`, `Ribbon1.btnL10_R0_Click` -> `IndentHelper.SetIndent`
- **Evidence:**
  - `Ribbon1.cs#L800-L808`: Direct calls to `IndentHelper.SetIndent(...)` with no `try/catch`.
  - `Helper/Helper.cs#L32-L46`: Reads `var sel = app.Selection; ... r = sel.Range;` (null check is commented out at `#L35-L39`), with no `ActiveDocumentGuard` and no `catch` block.
- **Failure Mode:** Clicking either indent button with 0 open documents or an unavailable `Selection` throws an unhandled `NullReferenceException`/`COMException`.
- **Recommended Remediation:** Add `ActiveDocumentGuard.TryGetActiveDocument`, `sel != null` / `r != null` checks, and `try/catch (Exception ex)` with `DiagnosticLogger` in `IndentHelper.SetIndent` (or at the Ribbon callback boundary).

---

### Medium

#### CD-6 (Medium — Confirmed Defect): `ApplyParagraphSpacing` (3 Ribbon Buttons) Lacks `ActiveDocumentGuard` and Exception Handling
- **Location:** `WordFontConverterAddin/Ribbon1.cs#L698-L798`
- **Methods:** `Ribbon1.ApplyParagraphSpacing`, `btnSpace1_Click`, `btnSpacing1_15_Click`, `btnSpacingUser_Click`
- **Evidence:**
  - `#L704-L711`: Reads `app.Selection` without `ActiveDocumentGuard` or `app != null` check.
  - `#L715-L746`: `try/finally` with no `catch` block.
  - `#L773-L797`: `btnSpacingUser_Click` displays `Interaction.InputBox` before confirming an active document exists.
- **Failure Mode:** Any `COMException` on `app.Selection`, `sel.Range`, or `range.ParagraphFormat` (0 open documents, protected view, non-text selection) escapes unhandled.
- **Recommended Remediation:** Guard with `ActiveDocumentGuard.TryGetActiveDocument` (before prompting `InputBox` in `btnSpacingUser_Click`) and add `catch (Exception ex)` with `DiagnosticLogger`.

#### CD-7 (Medium — Confirmed Defect): `ApplyFormattingToSelection` Accesses `app.Selection` & `app.ScreenUpdating` Outside `try`, Lacks `ActiveDocumentGuard`, and Bypasses `DiagnosticLogger`
- **Location:** `WordFontConverterAddin/Ribbon1.cs#L478-L508`, `WordFontConverterAddin/Ribbon1.cs#L569-L576`
- **Methods:** `Ribbon1.ApplyFormattingToSelection` (`btnBnW_Click`, `btnTimes14_Click`, `btmTimes13_Click`)
- **Evidence:**
  - `#L483-L489`: `app.Selection` and `app.ScreenUpdating` are read outside `try` (`#L491`), with no `ActiveDocumentGuard`.
  - `#L493`, `#L506`: `selection` and `selectionRange` are dereferenced without null checks.
  - `#L569-L576`: `catch (Exception ex)` displays raw `ex.Message` via `MessageBox.Show` without calling `DiagnosticLogger.LogException`.
- **Failure Mode:** COM/null errors at `#L484`/`#L489` escape unhandled; null `selection` at `#L493` surfaces a raw CLR `NullReferenceException` message to the user with no diagnostic log entry.
- **Recommended Remediation:** Move `ActiveDocumentGuard.TryGetActiveDocument`, `selection != null`, `selectionRange != null`, and `previousScreenUpdating` inside `try`; log and format failures via `DiagnosticLogger`.

#### CD-8 (Medium — Confirmed Defect): Unisolated `finally` Cleanup & Unconditional `ScreenUpdating`/`StatusBar` Writes in `button1_Click`
- **Location:** `WordFontConverterAddin/Ribbon1.cs#L246`, `#L251-L255`, `#L274`, `#L463-L470`
- **Method:** `Ribbon1.button1_Click`
- **Evidence:**
  ```csharp
  // Ribbon1.cs#L463-L470
  finally
  {
      app.ScreenUpdating = oldScreenUpdating;
      app.StatusBar = string.Empty;
      if (selectedFont != null) Marshal.ReleaseComObject(selectedFont);
      if (selectedTables != null) Marshal.ReleaseComObject(selectedTables);
      if (selectedRange != null) Marshal.ReleaseComObject(selectedRange);
  }
  ```
- **Failure Mode:**
  1. If `app.ScreenUpdating = oldScreenUpdating` or `app.StatusBar = string.Empty` throws a `COMException`, lines `#L467-L469` are skipped and `selectedFont`, `selectedTables`, and `selectedRange` leak.
  2. On the empty-selection early return (`#L251-L255`), `finally` writes `app.ScreenUpdating` and clears `app.StatusBar` even though `#L274` was never executed.
- **Recommended Remediation:** Track `bool screenUpdatingChanged = false;` and `bool statusBarChanged = false;`, and isolate UI state restoration from RCW releases in separate `try/finally` (or guarded `try/catch`) blocks, matching `ApplyFormattingToSelection#L577-L606`.

---

## 3. Potential Risks (Context / Runtime-Dependent)

#### PR-1 (Medium — Potential Risk): `Application.DoEvents()` Inside COM Mutation Loop While `ScreenUpdating = false`
- **Location:** `WordFontConverterAddin/Ribbon1.cs#L274`, `#L340-L346` (`button1_Click`)
- **Hazard:** Pumping Word's STA UI message queue via `System.Windows.Forms.Application.DoEvents()` while `ScreenUpdating = false` allows re-entrant Ribbon clicks, selection changes, or document closure mid-conversion, which can invalidate `originalStart`/`originalEnd`, corrupt `ScreenUpdating`, or trigger `RPC_E_CALL_REJECTED`.
- **Recommendation:** Remove `Application.DoEvents()` (retain throttled `app.StatusBar` updates only) and verify responsiveness on large tables in Word Desktop.

#### PR-2 (Medium — Potential Risk): Partial-Operation State on Mid-Loop Failure (No Atomic Undo Grouping)
- **Location:** `button1_Click` (`#L298-L456`), `ApplyFormattingToSelection` (`#L515-L567`), `ApplyPageLayoutToSelection` (`#L966-L986`), `btnCreateToc_Click` (`#L1103-L1124`, `#L1159-L1172`)
- **Hazard:** If a COM error occurs partway through a multi-cell, multi-paragraph, multi-shape, or multi-section loop, earlier items remain mutated while later items are untouched. Without `UndoRecord`, reverting a partially failed `button1_Click` requires dozens or hundreds of `Ctrl+Z` presses.
- **Recommendation:** Apply targeted `UndoRecord` grouping to the multi-step operations listed in Section 5 so a single `Ctrl+Z` cleanly restores pre-operation state.

#### PR-3 (Low — Potential Risk): Missing `selectionRange == null` Checks in `ApplyPageLayoutToSelection` and `btnCreateToc_Click`
- **Location:** `WordFontConverterAddin/Ribbon1.cs#L955-L956`, `WordFontConverterAddin/Ribbon1.cs#L1142-L1143`
- **Hazard:** Both methods check `selection == null` and have `try/catch` with `DiagnosticLogger`, but dereference `selectionRange` without a null check; a null `Range` would surface an error dialog instead of the clean `MissingSelectionWarningMessage` warning.

#### PR-4 (Low — Potential Risk): Unprotected `Ribbon1_Load` and Delegated Helper Guard Consistency
- **Location:** `WordFontConverterAddin/Ribbon1.cs#L24-L36`, `#L1040-L1077`
- **Verified Callee Status:** Cross-checking showed `StyleBCTKHelper.CreateOrUpdateStyles` (`StyleBCTKHelper.cs#L24-L41`) already uses `ActiveDocumentGuard` + `DiagnosticLogger`. `OneRowSignHelper.CreateOneRowSign`, `NoiNhanHelper.CreateNoiNhan`, `CaptionWorkflowHelper.ShowMenu`, and `FontSpacingHelper.SetNormalCharacterSpacing` all have internal `try/catch` blocks (so they do not crash Word), though they read `ActiveDocument`/`Selection` directly inside `try` rather than via `ActiveDocumentGuard` (outside `Ribbon1.cs` scope). `Ribbon1_Load` creates 7 GDI+ bitmaps with no `try/catch`, which is low-risk unless GDI+ fails during Ribbon initialization.

---

## 4. Style Recommendations

#### SR-1 (Low — Style Recommendation): Dead Local Variable `runRange` in `ConvertLegacyVnTimeRuns`
- **Location:** `WordFontConverterAddin/Ribbon1.cs#L151`, `#L203`
- **Detail:** `Word.Range runRange = null;` is declared and null-checked in `finally` but never assigned. Remove it.

#### SR-2 (Low — Style Recommendation): Non-Isolated Sequential `Marshal.ReleaseComObject` Calls
- **Location:** `WordFontConverterAddin/Ribbon1.cs#L180-L181`, `#L203-L204`, `#L232-L233`, `#L291-L292`, `#L334-L336`, `#L351-L352`, `#L438-L439`, `#L467-L469`, `#L633-L636`, `#L742-L745`, `#L1005-L1009`, `#L1194-L1201`
- **Detail:** Unlike `ApplyFormattingToSelection#L545-L606` (nested `try/finally`), other `finally` blocks release RCWs sequentially. Introducing a small private `SafeReleaseCom(object comObj)` helper (checking `comObj != null && Marshal.IsComObject(comObj)` inside `try/catch`) reduces boilerplate and guarantees every RCW release is attempted.

---

## 5. `UndoRecord` Scope Analysis

**Recommended for `UndoRecord` grouping (multi-step mutations owned by `Ribbon1.cs`):**
1. **`button1_Click` (`#L237-L471`):** Highest value — performs run-by-run text and font mutations across potentially hundreds of cells and paragraphs.
2. **`ApplyFormattingToSelection` (`#L478-L607`):** Applies multiple properties (`Color`, `HighlightColorIndex`, `Shading` or `Name`/`Size`) across `selectionRange` and any `selectedShapes`.
3. **`ApplyPageLayoutToSelection` (`#L915-L1011`):** Iterates over multiple sections applying 6 `PageSetup` properties each.
4. **`btnSetAll_Click` (`#L121-L139`):** Combines full-document `PageSetupHelper.SetPage` and multi-section `PageNumberHelper.InsertPageNumberTopCenter`.

*Required COM/exception discipline for `UndoRecord`:* acquire `Word.UndoRecord undo = app.UndoRecord`, call `StartCustomRecord(name)` only when `!undo.IsRecordingCustomRecord`, call `EndCustomRecord()` in `finally` only if started and `undo.IsRecordingCustomRecord`, and release `undo` via `Marshal.ReleaseComObject` in `finally` (isolated from UI restoration).

**Should NOT receive indiscriminate `UndoRecord` wrapping in `Ribbon1.cs`:**
- **Delegated feature handlers (`btnOneRowSign_Click`, `btnNormal_Click`, `btnTieuDe_Click`, `btnTieuDeDonVi_Click`, `btnNoiNhan_Click`, `btnStyleBCTK_Click`, `btnSetFirgure_Click`, `btnL0_R0_Click`, `btnL10_R0_Click`):** `Ribbon1.cs` only dispatches; some open interactive UI (`CaptionWorkflowHelper.ShowMenu`) or return early, and Word does not support nested custom undo records cleanly.
- **`btnCreateToc_Click` (`#L1079-L1204`):** TOC field insertion/updating is a native Word field operation that can behave inconsistently inside custom `UndoRecord` blocks.
- **`ApplyParagraphSpacing` (`#L698-L747`), `btnPageNumber_Click` (`#L1013-L1024`), and `WithSelectedRange` date/signature inserts (`#L828-L895`, `#L1026-L1039`):** Small, localized operations with minimal undo-stack impact.

---

## 6. Suggested Implementation Order

1. **Phase 1 — Guard & Exception Boundary Hardening (`CD-2`, `CD-3`, `CD-4`, `CD-5`, `CD-6`, `CD-7`, `PR-3`, `SR-2`):**
   - Add private `SafeReleaseCom(object)` helper in `Ribbon1.cs`.
   - Add `ActiveDocumentGuard.TryGetActiveDocument`, null checks, and `try/catch` with `DiagnosticLogger` to `WithSelectedRange`, `btnSetAll_Click`, `btnPageNumber_Click`, `button1_Click`, `ApplyParagraphSpacing` (checking document before `InputBox` in `btnSpacingUser_Click`), `ApplyFormattingToSelection`, and `IndentHelper.SetIndent` (`Helper/Helper.cs`).
   - Add `selectionRange == null` checks to `ApplyPageLayoutToSelection` and `btnCreateToc_Click`.
2. **Phase 2 — `button1_Click` RCW & UI State Cleanup (`CD-1`, `CD-8`, `PR-1`, `SR-1`):**
   - Split both `table.Range.Cells` chains (`#L286`, `#L305`) to capture and release `tableRange`.
   - Gate `ScreenUpdating`/`StatusBar` restore with `screenUpdatingChanged`/`statusBarChanged` flags and isolate from RCW releases.
   - Remove `Application.DoEvents()` (`#L345`) and unused `runRange` (`#L151`, `#L203`).
3. **Phase 3 — Targeted `UndoRecord` Grouping (`PR-2` / Section 5):**
   - Add a reusable `UndoRecord` scope helper (respecting `IsRecordingCustomRecord` and releasing `UndoRecord` RCW in `finally`) to `button1_Click`, `ApplyFormattingToSelection`, `ApplyPageLayoutToSelection`, and `btnSetAll_Click`.

---

## 7. Items Requiring Word Desktop Verification

Headless NUnit cannot prove live Word COM behavior. After remediation, verify manually in Microsoft Word Desktop:
1. **Zero-document shell test:** Close all documents (Word open) and click `btnConvert`, `btnBnW`, `btnTimes14`, `btnTimes13`, `btnSpace1`, `btnSpacing1_15`, `btnSpacingUser`, `btnL0_R0`, `btnL10_R0`, `btnHN_DMY`, `btnTP_B8`, `btnSetAll`, `btnPageNumber`, `btnLayout`, `btnA4ngang`, and `btnCreateToc`. Confirm clean Vietnamese warning dialogs, zero unhandled exceptions, and no add-in disablement.
2. **`button1_Click` mixed text + multi-table selection:** Convert a selection spanning plain text and 2+ tables (mixed `.VnTime` and Unicode); confirm no table-boundary corruption, `ScreenUpdating` restored, `StatusBar` cleared, acceptable responsiveness without `DoEvents()`, and single `Ctrl+Z` rollback.
3. **`button1_Click` empty selection early return:** Click `btnConvert` with a collapsed caret; confirm warning displays and `ScreenUpdating`/`StatusBar` remain untouched.
4. **`ApplyFormattingToSelection` edge cases:** Run `btnBnW`, `btnTimes14`, `btnTimes13` on plain text, selected text box/shape with text, selected inline picture/shape without text, and collapsed caret; confirm `Cursor.Current` and `ScreenUpdating` restore cleanly and single `Ctrl+Z` reverts.
5. **Multi-section layout & `btnSetAll`:** Run `btnLayout`, `btnA4ngang`, and `btnSetAll` on a 3-section document; confirm section scoping, page numbers, and single `Ctrl+Z` rollback.
6. **Diagnostic error path (Protected View / locked range):** Trigger a COM failure and confirm `DiagnosticLogger` logs to `%LocalAppData%\WordFontConverterAddin\Logs\word-addin-YYYYMMDD.log` and displays a concise Vietnamese error dialog with a Diagnostic ID.

---

## 8. PR19-B Remediation & Verification Status

- **Branch:** `fix/pr19-ribbon-safety-remediation`
- **Files Changed:**
  - `WordFontConverterAddin/Ribbon1.cs`
  - `WordFontConverterAddin/Diagnostics/RibbonCleanupRunner.cs` (new pure-logic cleanup runner)
  - `WordFontConverterAddin/WordFontConverterAddin.csproj` (registered `Diagnostics\RibbonCleanupRunner.cs`)
  - `WordFontConverterAddin.Tests/Diagnostics/RibbonCleanupRunnerTests.cs` (new NUnit tests)
  - `WordFontConverterAddin.Tests/WordFontConverterAddin.Tests.csproj` (linked `RibbonCleanupRunner.cs`)
  - `docs/audits/PR19_COM_INTEROP_RIBBON_SAFETY_AUDIT.md` (updated remediation record)
- **Designer files:** Untouched (`Ribbon1.Designer.cs`, `ThisAddIn.Designer.cs`, `*.resx`).

| ID | Severity | Classification | Status in PR19-B | Notes |
|---|---|---|---|---|
| `CD-1` | High | Confirmed Defect | **FIXED** | Split `table.Range.Cells` into `tableRange` + `tableCells` in both `button1_Click` loops and release `tableRange` via `SafeReleaseCom` in `finally`. |
| `CD-2` | High | Confirmed Defect | **FIXED** | Hardened `WithSelectedRange` (10 callers) with `ActiveDocumentGuard`, null checks, `ReportRibbonException`, and `SafeReleaseCom`. |
| `CD-3` | High | Confirmed Defect | **FIXED** | Replaced direct `ActiveDocument` reads in `btnSetAll_Click` and `btnPageNumber_Click` with `ActiveDocumentGuard` and `try/catch` + `DiagnosticLogger`. |
| `CD-4` | High | Confirmed Defect | **FIXED** | Hardened `button1_Click` with `ActiveDocumentGuard`, `sel != null`, and `try/catch` + `DiagnosticLogger`. |
| `CD-5` | High | Confirmed Defect | **FIXED** | Routed `btnL0_R0_Click` and `btnL10_R0_Click` through `ApplyIndent` with `ActiveDocumentGuard`, `sel != null`, and `try/catch` + `DiagnosticLogger`. |
| `CD-6` | Medium | Confirmed Defect | **FIXED** | Hardened `ApplyParagraphSpacing` with `ActiveDocumentGuard`, null checks, `try/catch` + `DiagnosticLogger`, and guarded `btnSpacingUser_Click` before `InputBox`. |
| `CD-7` | Medium | Confirmed Defect | **FIXED** | Moved `ActiveDocumentGuard`, `selection`/`selectionRange` null checks, and `previousScreenUpdating` inside `try` in `ApplyFormattingToSelection`, and switched `catch` to `DiagnosticLogger`. |
| `CD-8` | Medium | Confirmed Defect | **FIXED** | Gated `ScreenUpdating`/`StatusBar` restore in `button1_Click` with `screenUpdatingChanged`/`statusBarChanged` and isolated UI restore from RCW releases via `RibbonCleanupRunner`. |
| `PR-1` | Medium | Potential Risk | **FIXED** | Removed `Application.DoEvents()` from `button1_Click` table loop while keeping throttled `StatusBar` updates. |
| `PR-2` | Medium | Potential Risk | **DEFERRED** | `UndoRecord` grouping deferred to a separate PR to avoid speculative Undo behavior changes without live Word Desktop validation. |
| `PR-3` / `PR-4` / `SR-1` | Low | Potential Risk / Style | **DEFERRED** | Outside the 8 confirmed PR19-B defects; no blocking impact. |

### Automated Verification (Local Windows)
- **Debug MSBuild:** PASS (exit `0`, 0 warnings, 0 errors) via Visual Studio 18 MSBuild (`C:\Program Files\Microsoft Visual Studio\18\Community\MSBuild\Current\Bin\MSBuild.exe`).
- **Release MSBuild:** PASS (exit `0`, 0 warnings, 0 errors).
- **NUnit Debug (`--no-build -c Debug`):** PASS — 141/141 passed, 0 failed, 0 skipped (including 5 new `RibbonCleanupRunnerTests`).
- **NUnit Release (`--no-build -c Release`):** PASS — 141/141 passed, 0 failed, 0 skipped.
- **Word Desktop Verification:** **NOT RUN** (cannot be executed headlessly; Section 7 checklist remains required on live Microsoft Word Desktop before merge/release).
