# Word COM Interop and Lifetime Audit

## 1. Summary

The code uses `Microsoft.Office.Interop.Word` extensively. Some helpers explicitly release selected COM wrappers, but release coverage is inconsistent and several methods create COM objects through property chains or enumerators. This is a **lifetime-risk inventory**, not proof of a memory leak.

Never apply `Marshal.FinalReleaseComObject` indiscriminately. Word/VSTO may share Runtime Callable Wrappers (RCWs); releasing a wrapper still used elsewhere can break subsequent operations.

## 2. Findings

| ID | Classification | Severity | Evidence | Risk | Proposed handling |
|---|---|---:|---|---|---|
| COM-001 | Confirmed issue | Medium | `Helper.cs`: `PageNumberHelper.InsertPageNumberTopCenter` | Acquires Section/HeaderFooter/Range/Field through iteration and chained properties without explicit cleanup of locally obtained wrappers. | Track ownership per local acquisition; use narrow try/finally scopes. PR-04 |
| COM-002 | Confirmed issue | Medium | `Helper.cs`: `PageSetupHelper.SetPageForSection` overloads | Acquires `PageSetup` through Document/Section and does not explicitly release the local wrapper. | Review actual RCW ownership and lifetime; release only if safely owned. PR-04 |
| COM-003 | Confirmed issue | Medium | `OneRowSignHelper.cs`: `CreateOneRowSign` | Creates Document, Selection, PageSetup, Cell, cursor Range and accesses Columns/Borders/Selection through property chains; finally releases only table, insertRange and cellRange. | Refactor into explicit locals and ownership scopes; include no-document and multi-section cases. PR-04 |
| COM-004 | Confirmed issue | Medium | `StyleBCTKHelper.cs`: `ConfigureContinuousPageNumbering` | Some Section/HeadersFooters/PageNumbers locals are released, but HeaderFooter objects returned inline to `ConfigureHeaderFooterPageNumber` are not explicitly tracked by caller. | Capture and dispose locally acquired HeaderFooter wrappers in a controlled helper. PR-04 |
| COM-005 | Confirmed issue | Medium | `TieuDeHelper.cs`: methods `GetParagraphContent`, `GetParagraphInsertionRange`, `AddUnderlineShape` and main workflow | The helper releases many explicit objects, but returned Range objects transfer ownership to callers; call sites must release on every path. Main workflow includes manually released temporary ranges and early-return/error paths that require review. | Build ownership table and test failure paths; don't infer completeness from raw Release count. PR-04 |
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
