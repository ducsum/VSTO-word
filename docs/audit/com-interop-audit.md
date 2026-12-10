# Word COM Interop and Lifetime Audit

> **Historical snapshot (PR-01):** Preserved as the original COM risk inventory; see `docs/audit/com-lifetime-hardening.md` and PR #11–#16 for subsequent hardening.

## 1. Summary

The code uses `Microsoft.Office.Interop.Word` extensively. Some helpers explicitly release selected COM wrappers, but release coverage is inconsistent and several methods create COM objects through property chains or enumerators. This is a **lifetime-risk inventory**, not proof of a memory leak.

Never apply `Marshal.FinalReleaseComObject` indiscriminately. Word/VSTO may share Runtime Callable Wrappers (RCWs); releasing a wrapper still used elsewhere can break subsequent operations.

## 2. Findings

| ID | Classification | Severity | Evidence | Risk | Proposed handling |
|---|---|---:|---|---|---|
| COM-001 | Addressed in source; runtime validation pending | Medium | `Helper.cs`: `PageNumberHelper.InsertPageNumberTopCenter` | Refactored to indexed section iteration and explicit local ownership for Sections, Section, HeadersFooters, HeaderFooter, Range, Fields, Field, result Range/Font, PageNumbers and PageSetup. | Verify page numbering, Different First Page, section restart behavior and repeated use in Word Desktop. |
| COM-002 | Addressed in source; runtime validation pending | Medium | `Helper.cs`: `PageSetupHelper.SetPageForSection` overloads | Both overloads now scope the locally acquired PageSetup wrapper in try/finally; shared Document/Section arguments are not released. | Verify page size, orientation and margins for document and section overloads in Word Desktop. |
| COM-003 | Addressed in source; runtime validation pending | Medium | `OneRowSignHelper.cs`: `CreateOneRowSign` | Uses explicit local wrappers and finally cleanup for Sections, Section, PageSetup, insertion/table/cell ranges, Table, Columns/Column, Borders, Cell and Font. Shared Application/Document/Selection are deliberately not released. | Verify 1x2 equal-width borderless layout, preserved selected text, cursor in cell 2, no-document and multi-section cases in Word Desktop. |
| COM-004 | Partially addressed in source; runtime validation pending | Medium | `StyleBCTKHelper.cs`: `CreateOrUpdateStyles`, `ApplyDocumentContentStyles`, `ConfigureContinuousPageNumbering`, `ConfigureStyle` | All Style wrappers acquired by `CreateOrUpdateStyles` are tracked and released in reverse order. Built-in Styles collection, caption Font/ParagraphFormat, list-level Font, HeaderFooter variants, document Fields, style Font/ParagraphFormat, Tables, InlineShapes, Shapes, Table/Shape/Range wrappers are explicitly scoped. The latest change also applies `table_normal` to table content and `image_normal` to picture paragraphs. List-template and list-level collection ownership is now explicit; broader story coverage (headers, footers, text boxes) remains a runtime-validation boundary. | Verify numbering in documents with multiple sections, first/even-page headers and footers; continue style-wrapper ownership review. |
| COM-005 | Partially addressed in source; runtime validation pending | Medium | `TieuDeHelper.cs`: `AddUnderlineShape`, range helpers and main workflow | `AddUnderlineShape` scopes Window, WrapFormat and LineFormat. If Shape creation/positioning fails, it deletes any partially-created Shape and rethrows so the main workflow reports the operation stage and selects the partial title table for manual repair. `SetFont`/`SetBasicFont` and paragraph alignment helpers scope Font/ParagraphFormat. Range factory methods release partially-created Ranges if ownership is not transferred. Main workflow scopes selection ranges, table range formatting, Columns/Column and Borders; host-owned ActiveDocument is not released. Cursor placement now targets the document position immediately after the generated table (the paragraph mark for continued typing). Ten formatting/insertion Ranges in the main workflow now use `WithOwnedRange`; source Cell Ranges, Paragraphs collections and Paragraph Ranges in the range factories are also explicitly scoped. A few remaining Cell/Range call sites still need staged review. | Continue a staged ownership refactor of the main workflow without changing title layout, Shape geometry, insertion position or partial-title recovery behavior. Validate blank and populated documents, DPI scaling and partial-failure recovery. |
| COM-006 | Addressed in source; runtime validation pending | Medium | `FontSpacingHelper.cs`: `SetNormalCharacterSpacing` | Captures the selected/paragraph Ranges, Paragraphs collection, Paragraph and Font wrappers explicitly; the host-owned Selection is retained. The Font wrapper is acquired once and released in `finally`. | Verify selected-text scope, collapsed-cursor paragraph scope and mixed character formatting in Word Desktop. |
| COM-007 | Partially addressed in source; runtime validation pending | Low | `Ribbon1.cs`: selection formatting across selected Shapes | The three selection-formatting callbacks now share one indexed ShapeRange loop; Shape, TextFrame and TextRange wrappers are explicitly scoped, the collection is released, and optional unsupported Shape text targets remain best-effort. | Verify ordinary text, editable Shape text, mixed text/non-text Shape selections and Word responsiveness after failures. |
| COM-008 | Improvement opportunity | Medium | Across all helpers | Static helpers read `Globals.ThisAddIn.Application` directly, making Word instance, selection and document dependencies implicit. | Pass explicit Application/Document/Range at service boundaries; retain thin VSTO adapters. PR-05 through PR-09 |

## 3. Specific patterns requiring care

### Property-chain COM calls

Examples include:
- `selection.Paragraphs[1].Range.Duplicate`
- `table.Cell(1, 2).Range.Duplicate`
- `section.Headers[index].PageNumbers`
- `range.Font.Name`

These are concise but can create intermediate RCWs. Not every intermediate object must be released; the correct decision depends on whether the object is independently acquired, retained, shared, or owned by the host. The refactor should make ownership visible only where it materially improves lifetime control.

### Shared host objects

Do not explicitly release global/shared objects such as `Globals.ThisAddIn.Application` or a Selection obtained from the live host unless a specific ownership model demonstrates that this is safe. Avoid static caches of Document, Range, Selection, Section or other COM objects.

### Error paths

Review cleanup not only on the success path but when:
- Word has no active document.
- Selection spans multiple sections.
- A protected/read-only document is active.
- A Shape has no text frame.
- A field or table is malformed.
- Word throws a COMException midway through a multi-step formatting operation.

## 4. Runtime validation protocol

On a Windows test machine with Word Desktop:
1. Record baseline WINWORD.EXE process count and private working set.
2. Open a controlled copy of a representative document.
3. Run each operation repeatedly (at least 20 cycles), close the document, then close Word normally.
4. Repeat with a multi-section document, tables, shapes/text boxes and a protected document.
5. Check whether Word exits, whether memory trends upward across cycles, and whether subsequent commands continue to work.
6. Capture HRESULT, operation name and document context for failures.

A single elevated memory sample is not proof of a leak. Compare repeated-cycle trends and ensure Office has had time to release resources.
## 5. Incremental implementation status

The following COM lifetime changes have been made on the existing PR-01 branch without changing the approved button workflows:

- One Row Sign: made locally acquired Word wrappers explicit and scoped cleanup in finally; retained the 1x2 layout, equal columns, borderless table, TNR 13 bold, insertion at the end of selected text, and cursor placement in cell 2. A follow-up pass also captures the second-cell formatting Range and ParagraphFormat wrappers explicitly, removing inline COM property-chain acquisitions; these wrappers are released in the same finally cleanup.
- Page setup: scoped each locally acquired PageSetup wrapper; retained the existing document-level and section-level overloads and their values.
- Page number: replaced COM collection foreach enumeration with indexed Sections access and explicitly scoped locally acquired header, range, field, font, PageNumbers and PageSetup wrappers. Kept the existing behavior of primary-header replacement, unlinking, Different First Page and restarting each section at 1.

These are source-level ownership improvements only. They are not considered runtime-verified until the owner rebuilds Debug/Release and checks the corresponding Word Desktop scenarios. Shared host Application, Document and Selection objects are intentionally not released by these methods.
## 6. TieuDeHelper and StyleBCTK follow-up review

### TieuDeHelper — source findings

- The approved 2x2 table, fixed 82.5/77.5 mm columns, typography, date insertion, two Shape underline lines and partial-title preservation on failure are business behavior and must remain unchanged. Cursor destination is now explicitly the paragraph mark immediately after the title table, rather than the start of the Hà Nội date paragraph.
- `GetCellContentRange`, `GetParagraphContent` and `GetParagraphInsertionRange` return independently duplicated Ranges. The returned Range is caller-owned; several call sites release it only on the success path, so a COM exception during formatting can bypass release.
- `CreateTieuDe` creates many Cell/Range wrappers inline or in local variables with manual release. This is a real cleanup-coverage gap, but a broad rewrite of the 800+ line workflow is too risky without the owner's Word regression run.
- `AddUnderlineShape` now explicitly tracks and releases its locally acquired `Window`, `WrapFormat` and `LineFormat` wrappers in `finally`. Application and the incoming `textRange` remain caller/host-owned. The `GetPoint` + DPI geometry algorithm is intentionally unchanged.
- Follow-up on 2026-12-03: added a `GetParagraphContent(Word.Table, row, column, paragraph)` overload that owns/releases its temporary `Cell` wrapper in `finally`; six title-line lookups now use it instead of creating inline `table.Cell(...)` wrappers. Returned duplicated Ranges remain caller-owned.
- Follow-up: SetCellText(Word.Table, row, column, text) now owns/releases its temporary Cell and duplicated Range in finally. The title workflow uses it for all four cell text assignments; table-based overloads for cell-content and paragraph-insertion ranges similarly own/release temporary Cell wrappers. This removes several exception-path leaks without changing title text, layout, Shape geometry, or cursor placement.
- The remaining main-workflow Cell/Range call sites have been reviewed; locally-created formatting/insertion Ranges use `WithOwnedRange`, and range factories explicitly release intermediate source Ranges and Paragraphs collections. Shape `LineFormat.ForeColor` is now captured as a `ColorFormat` wrapper and released explicitly. Preserve partial-title recovery and cursor semantics.

### StyleBCTKHelper — source findings

- `ConfigureContinuousPageNumbering` now captures all six HeaderFooter variants (primary/first/even for header/footer) and releases them in a per-section `finally`; the document Fields collection is also explicit and scoped.
- `ConfigureStyle` now scopes its Font and ParagraphFormat wrappers; `RestoreParagraphSettings` scopes ParagraphFormat.
- `CreateOrUpdateStyles` tracks Style wrappers in reverse-order cleanup. `ConfigureCaptionStyle` returns a caller-owned Style wrapper on success and releases it on failure.
- `ConfigureHeadingNumbering`, `ConfigureListLevel` and `ConfigureIndependentListStyle` now explicitly scope `ListTemplate`, `ListTemplates`, `ListLevels`, `ListLevel` and list-level `Font` wrappers. Existing template reuse, heading links, number formats, indentation and continuous page-number semantics are unchanged. Remaining validation is repeated invocation in Word Desktop to confirm numbering does not accumulate or drift.
- A new `image_normal` paragraph style is configured with zero indents. `ApplyDocumentContentStyles` applies `table_normal` to all main-story tables and `image_normal` to inline and floating picture paragraphs. Picture dimensions and non-picture shapes (including title underline lines) are left untouched. Paragraph-style assignment is intended to preserve direct bold/italic character formatting; this must be confirmed in Word Desktop.

Recent changes now include automatic table/image paragraph styling and moving the title cursor to the paragraph mark after the title table. These behaviors are not yet validated in Word Desktop. Run local Debug/Release builds and verify bold/italic preservation, table indentation, inline/floating pictures, and cursor placement before considering the work complete.


### Ribbon page-layout callbacks — follow-up

- The A4 portrait and A4 landscape callbacks now share ApplyPageLayoutToSelection.
- The helper explicitly owns/releases the selected Range, selected Sections collection, endpoint Section wrappers, document Sections collection, and each iterated Section in finally.
- Application, ActiveDocument and Selection are host-facing objects and are not explicitly released here.
- Page sizes, orientations, margins, and the rule to apply the layout to every section touched by the current selection are unchanged.
- Runtime validation required: test a selection contained in one section, a selection spanning multiple sections, and a document with only one section. Also confirm protected-document failures show a controlled message.


### Ribbon selection-formatting callbacks — follow-up

- The three selection-formatting actions (black/white, Times New Roman 14, Times New Roman 13) no longer silently swallow COM failures from the selected text Range. Their helpers now throw a contextual InvalidOperationException; each callback displays a controlled warning and restores ScreenUpdating and the previous cursor in finally.
- Per-Shape COM exceptions remain best-effort because selected Shape/TextFrame collections can contain objects that do not expose editable text. These are optional secondary targets; failure on one Shape must not prevent formatting the main selected Range or other Shapes.
- No debug logging or temporary diagnostic output was added. Ribbon designer/resource files were not touched.
- Runtime validation required: test each formatting action on ordinary text, a selection containing editable text in a Shape, and a mixed selection containing a non-text Shape. Confirm the warning is readable and Word remains responsive after any failure.

### Indent and date-insertion helpers — follow-up

- `IndentHelper.SetIndent` now explicitly scopes the selected Range and ParagraphFormat wrappers and releases both in `finally`. The host Selection/Application are not released.
- `IndentHelper.InsertStyledText` now explicitly scopes the Font and ParagraphFormat wrappers and releases them in `finally`, including when Word throws during formatting.
- Date text, font name/size, bold/italic values, paragraph alignment, line spacing and before/after spacing are unchanged.
- `InsertDateVN` delegates to `InsertStyledText`; the incoming Range remains caller-owned. Ribbon date and signature callbacks now route their locally acquired `Selection.Range` through `WithSelectedRange(Action<Word.Range>)`, which releases that wrapper in `finally` after the helper completes. The shared host Application/Selection are not released.
- `IndentHelper.InsertTwoLineSignature` now explicitly tracks its locally acquired Font and ParagraphFormat wrappers for the inserted block, title and name segments, releasing them in `finally` alongside the duplicated Ranges. The approved title + five blank paragraphs + name structure, insertion-at-selection-end behavior, font sizes, bold/italic values and alignment are unchanged.
- The three date callbacks and seven signature callbacks retain their original text, formatting arguments, and insertion call order. This is a call-site lifetime change only; no runtime behavior is claimed as verified.
- During this pass, a malformed contextual exception expression in the three selection-formatting helpers was corrected to three compile-valid, operation-specific messages. This removes the undefined `method` reference and JavaScript-style `===` operators that would otherwise prevent C# compilation.
- Runtime validation required: test all three date formats and both signature insertion paths in a normal document and in a header/footer story where Word permits the operation; confirm text and formatting remain unchanged.



### Caption cross-reference COM ownership — follow-up

- `CaptionWorkflowHelper.InsertCrossReference` now releases only the locally created inserted-reference `Range`.
- The `Application.ActiveDocument` and `Application.Selection` wrappers are host-owned and are deliberately not explicitly released. This aligns cross-reference cleanup with the caption-list workflow and the VSTO shared-object ownership rule.
- The trailing-period cleanup remains limited to the inserted label-and-number reference when Word includes the caption separator in the selected reference text. It does not append punctuation to references.
- Static source review only; validate both cross-reference display modes, insertion at collapsed and non-empty selections, and repeated insertion in Word Desktop.


### Host-owned Document wrapper correction — follow-up

- `StyleBCTKHelper.CreateOrUpdateStyles` no longer explicitly releases `Application.ActiveDocument` in its `finally` block. The method continues to release locally acquired Style wrappers in reverse order.
- `CaptionWorkflowHelper.InsertCrossReference` likewise retains the host-owned ActiveDocument and Selection wrappers and releases only its locally created Range.
- Ownership rule: a wrapper obtained from the live VSTO host (`Application`, `ActiveDocument`, or `Selection`) is not released by these feature helpers. Locally created ranges, collections, styles, fields and other short-lived wrappers remain explicitly scoped where owned.
- Static review only. Repeated invocation, switching active documents, and cross-reference insertion must still be exercised in Word Desktop to detect host interaction regressions.


### Document-title host ownership correction — follow-up

- `TieuDeHelper.CreateTieuDe` no longer explicitly releases the `Application.ActiveDocument` wrapper in its `finally` block. Locally created insertion/current-selection Ranges and the locally created Table remain explicitly released.
- This is an ownership correction only; the 2x2 title layout, anchored underline Shapes, insertion position, partial-title recovery behavior and formatting are unchanged.
- Static review only. Validate title insertion in blank and populated documents, repeated use, and switching between active documents in Word Desktop.


### Underline Shape failure propagation — follow-up

- `TieuDeHelper.AddUnderlineShape` no longer swallows exceptions from Shape creation or positioning. It attempts to delete a partially-created Shape, preserves the original exception, and rethrows it.
- `CreateTieuDe` can therefore show the failing operation stage and select the partial title table for manual repair instead of reporting success with a missing underline.
- This is source-level behavior only. Validate both underline lines in blank and populated documents and confirm that a deliberately induced Shape failure produces an actionable error while preserving the partial title table for manual repair.


### Follow-up — temporary Range and list collection ownership

- `TieuDeHelper.CreateTieuDe` now routes ten locally-created paragraph/cell/insertion Ranges through `WithOwnedRange`. The Range is released in `finally`, including when font formatting, date insertion or underline Shape creation throws. The approved text, formatting values, insertion order, Shape geometry and partial-title recovery behavior are unchanged.
- `StyleBCTKHelper` now explicitly captures and releases the `ListTemplates` collection used when creating a list template and the `ListLevels` collections used to access individual levels. The existing list-template reuse policy, six heading-level formats, independent style numbering and style links are unchanged.
- `FigureCaptionHelper.AddCaptionNumberSeparator` now captures the SEQ field's Code Range explicitly and releases it for each candidate field, rather than acquiring it through an untracked property chain.
- `FontSpacingHelper.SetNormalCharacterSpacing` now scopes the selection/paragraph Ranges, Paragraphs collection, Paragraph and Font wrappers. The live Word Selection remains host-owned.
- `PageNumberHelper.InsertPageNumberTopCenter` now scopes the header ParagraphFormat wrapper explicitly alongside its existing header/field/page-number wrappers.
- These are source-level COM ownership corrections. Build and Word Desktop regression tests remain required; no runtime result is implied.


### Ribbon and pagination helper follow-up

- `Ribbon1` selection-formatting helpers now capture/release their locally acquired `Font` and `Shading` wrappers. The TCVN3 conversion callback also captures its selected Range and Font explicitly; shared Application/Selection objects remain host-owned.
- `PageNumberHelper.InsertPageNumberTopCenter` now captures and releases the header `ParagraphFormat` wrapper instead of accessing it through a property chain. Existing PAGE field, primary-header, Different First Page and per-section restart behavior is unchanged.
- Word Desktop validation remains required for selected text, Shape text, page numbering and repeated invocation.


### Ribbon selection formatting consolidation

- The Black/White, Times New Roman 14 and Times New Roman 13 callbacks now share `ApplyFormattingToSelection`, preserving the main selected-Range-first behavior and optional selected-Shape text handling.
- The helper captures the selected Range and ShapeRange once, uses indexed Shape access instead of COM `foreach` enumeration, and releases each Shape, TextFrame, TextRange and collection wrapper.
- The main selected Range failure remains visible through the callback warning; unsupported optional Shape text targets are skipped individually. ScreenUpdating and cursor state are restored in nested `finally` blocks.
- Runtime validation remains required for mixed selections and unsupported Shapes.


### Property-chain ownership follow-up

- `TieuDeHelper` now captures the source Cell Range, Paragraphs collection and source Paragraph Range before duplicating them; each intermediate wrapper is released in `finally` in both paragraph-content and insertion-range factories.
- `FigureCaptionHelper.InsertCaption` captures/releases the insertion Selection Range used to determine the preceding Heading 1 position. `HasPrecedingHeading1` now also captures/releases the document Styles collection.
- `CaptionWorkflowHelper.ApplyCaptionListStyle` captures/releases the document Styles collection used to retrieve TOC 1 or Normal.
- These changes remove additional untracked collection/range wrappers without changing caption placement, chapter numbering or list font-copy behavior.

- Final title failure-path pass: the temporary Range used to select a partially-created title table is now released in its own `finally`, even if Word throws while selecting it. The original title-generation exception remains the primary diagnostic.
