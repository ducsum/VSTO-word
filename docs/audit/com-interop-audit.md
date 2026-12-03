# Word COM Interop and Lifetime Audit

## 1. Summary

The code uses `Microsoft.Office.Interop.Word` extensively. Some helpers explicitly release selected COM wrappers, but release coverage is inconsistent and several methods create COM objects through property chains or enumerators. This is a **lifetime-risk inventory**, not proof of a memory leak.

Never apply `Marshal.FinalReleaseComObject` indiscriminately. Word/VSTO may share Runtime Callable Wrappers (RCWs); releasing a wrapper still used elsewhere can break subsequent operations.

## 2. Findings

| ID | Classification | Severity | Evidence | Risk | Proposed handling |
|---|---|---:|---|---|---|
| COM-001 | Addressed in source; runtime validation pending | Medium | `Helper.cs`: `PageNumberHelper.InsertPageNumberTopCenter` | Refactored to indexed section iteration and explicit local ownership for Sections, Section, HeadersFooters, HeaderFooter, Range, Fields, Field, result Range/Font, PageNumbers and PageSetup. | Verify page numbering, Different First Page, section restart behavior and repeated use in Word Desktop. |
| COM-002 | Addressed in source; runtime validation pending | Medium | `Helper.cs`: `PageSetupHelper.SetPageForSection` overloads | Both overloads now scope the locally acquired PageSetup wrapper in try/finally; shared Document/Section arguments are not released. | Verify page size, orientation and margins for document and section overloads in Word Desktop. |
| COM-003 | Addressed in source; runtime validation pending | Medium | `OneRowSignHelper.cs`: `CreateOneRowSign` | Uses explicit local wrappers and finally cleanup for Sections, Section, PageSetup, insertion/table/cell ranges, Table, Columns/Column, Borders, Cell and Font. Shared Application/Document/Selection are deliberately not released. | Verify 1x2 equal-width borderless layout, preserved selected text, cursor in cell 2, no-document and multi-section cases in Word Desktop. |
| COM-004 | Partially addressed in source; runtime validation pending | Medium | `StyleBCTKHelper.cs`: `CreateOrUpdateStyles`, `ConfigureContinuousPageNumbering`, `ConfigureStyle` | All Style wrappers acquired by `CreateOrUpdateStyles` are now tracked and released in reverse order from `finally`; built-in Styles collection, caption Font/ParagraphFormat, list-level Font, HeaderFooter variants, document Fields, and style Font/ParagraphFormat wrappers are explicitly scoped. Remaining review: application property access and Word list-template/level ownership paths. | Verify numbering in documents with multiple sections, first/even-page headers and footers; continue style-wrapper ownership review. |
| COM-005 | Partially addressed in source; runtime validation pending | Medium | `TieuDeHelper.cs`: `AddUnderlineShape`, range helpers and main workflow | `AddUnderlineShape` scopes Window, WrapFormat and LineFormat. `SetFont`/`SetBasicFont` and paragraph alignment helpers scope Font/ParagraphFormat. Range factory methods release partially-created Ranges if ownership is not transferred. Main workflow now scopes ActiveDocument, selection ranges, table range formatting, Columns/Column and Borders. Several locally acquired Cell/Range wrappers are still released only on success paths; call-site cleanup remains incomplete. | Continue a staged ownership refactor of the main workflow without changing title layout, shape geometry, insertion position or rollback behavior. Validate blank and populated documents, DPI scaling and partial-failure rollback. |
| COM-006 | Potential issue | Medium | `FontSpacingHelper.cs`: `SetNormalCharacterSpacing` | Releases duplicated Range, but other objects such as Selection and intermediate Font property wrappers are accessed through chained calls. | Determine which RCWs are independently created and worth tracking; avoid releasing Application-owned objects. PR-04 |
| COM-007 | Potential issue | Low | `Ribbon1.cs`: repeated `foreach (Word.Shape shp in sel.ShapeRange)` loops | COM collection enumeration may create an enumerator RCW; nested Shape/TextFrame/TextRange objects are accessed inline and inner exceptions are suppressed. | Prefer indexed iteration only if measurements/reliability justify it; explicitly scope objects and report skipped shapes. PR-04/10 |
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

- One Row Sign: made locally acquired Word wrappers explicit and scoped cleanup in finally; retained the 1x2 layout, equal columns, borderless table, TNR 13 bold, insertion at the end of selected text, and cursor placement in cell 2.
- Page setup: scoped each locally acquired PageSetup wrapper; retained the existing document-level and section-level overloads and their values.
- Page number: replaced COM collection foreach enumeration with indexed Sections access and explicitly scoped locally acquired header, range, field, font, PageNumbers and PageSetup wrappers. Kept the existing behavior of primary-header replacement, unlinking, Different First Page and restarting each section at 1.

These are source-level ownership improvements only. They are not considered runtime-verified until the owner rebuilds Debug/Release and checks the corresponding Word Desktop scenarios. Shared host Application, Document and Selection objects are intentionally not released by these methods.
## 6. TieuDeHelper and StyleBCTK follow-up review

### TieuDeHelper — source findings

- The approved 2x2 table, fixed 82.5/77.5 mm columns, typography, date insertion, two Shape underline lines, cursor destination and rollback-on-failure are business behavior and must remain unchanged.
- `GetCellContentRange`, `GetParagraphContent` and `GetParagraphInsertionRange` return independently duplicated Ranges. The returned Range is caller-owned; several call sites release it only on the success path, so a COM exception during formatting can bypass release.
- `CreateTieuDe` creates many Cell/Range wrappers inline or in local variables with manual release. This is a real cleanup-coverage gap, but a broad rewrite of the 800+ line workflow is too risky without the owner's Word regression run.
- `AddUnderlineShape` now explicitly tracks and releases its locally acquired `Window`, `WrapFormat` and `LineFormat` wrappers in `finally`. Application and the incoming `textRange` remain caller/host-owned. The `GetPoint` + DPI geometry algorithm is intentionally unchanged.
- Remaining: the main workflow still has success-path-only cleanup for numerous Cell/Range wrappers and inline `table.Cell(...)` calls. These are the next priority. Shape ColorFormat and helper call-site ownership also need review. Preserve rollback and cursor semantics.

### StyleBCTKHelper — source findings

- `ConfigureContinuousPageNumbering` now captures all six HeaderFooter variants (primary/first/even for header/footer) and releases them in a per-section `finally`; the document Fields collection is also explicit and scoped.
- `ConfigureStyle` now scopes its Font and ParagraphFormat wrappers; `RestoreParagraphSettings` scopes ParagraphFormat.
- `CreateOrUpdateStyles` still retains multiple Style wrappers (Heading 1–6, Normal, Table styles, list styles) until method exit without an explicit ownership cleanup block. This is the next concrete COM ownership task.
- `ConfigureCaptionStyle` returns a caller-owned Style wrapper by contract; `GetOrCreateStyle` transfers ownership from the candidate wrapper. Keep that contract explicit and ensure all callers release in `finally`, not only success paths.
- `ConfigureHeadingNumbering` and list-style helpers need a follow-up pass for inline `document.Application`, `style.Font`, `style.ParagraphFormat` and list-level font access. Do not change list-template reuse, heading links, number formats, indentation or continuous page-number semantics.

No business logic or style values were intentionally changed in this review pass. These changes are source-level COM lifetime improvements and still require local Debug/Release build plus Word Desktop regression testing. The latest pass adds reverse-order Style cleanup in Style BCTK and exception-safe ownership transfer in TieuDeHelper's Range factory methods.
