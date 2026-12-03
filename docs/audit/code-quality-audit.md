# Code Quality Audit

- Audited ref: `main` / `ba5928a892845279481cf37f8dcad638c2b6d12c`
- Method: static source review. Findings are not a substitute for compiler diagnostics or runtime tests.

## 1. Findings

| ID | Classification | Severity | Evidence | Impact / rationale | Proposed handling |
|---|---|---:|---|---|---|
| CQ-001 | Confirmed issue | Medium | `Ribbon1.cs`, `TCVN3ToUnicode` and mapping arrays | Character conversion is implemented in UI class; `Array.IndexOf` scans the mapping for every UTF-16 char. Harder to test independently and unnecessary repeated linear lookup. | Extract pure conversion service; build immutable lookup once; validate mapping lengths and regression cases. PR-05 |
| CQ-002 | Confirmed issue | Medium | `Ribbon1.cs`, repeated handlers `btnBnW_Click`, `btnTimes14_Click`, `btmTimes13_Click` | Nearly identical selection/ShapeRange/ScreenUpdating/cursor workflows are duplicated. Fixes can drift between buttons. | Consolidate common orchestration after behavior is captured; keep formatting operations distinct. PR-06 |
| CQ-003 | Confirmed issue | Medium | `Ribbon1.cs`, `ApplyBlackOnWhiteToRange`, `ApplyTimes13`, `ApplyTimes14` | Broad empty `catch` blocks suppress Word/COM failures without telemetry or user feedback. Partial application is indistinguishable from success. | Define per-range failure policy; log operation/context; report partial failures without flooding the user. PR-03 |
| CQ-004 | Confirmed issue | Low | `Ribbon1.cs`, `btmTimes13_Click` | Contains `Console.WriteLine("Đình Đức")`, which is debug residue in an Office add-in callback. | Remove during the Ribbon cleanup PR after confirming no diagnostic use. PR-09 |
| CQ-005 | Confirmed issue | Medium | `Ribbon1.cs`, `TCVN3ToUnicode(string value)` | No null guard; null input causes `value.Length` failure. The mapping arrays are mutable static fields (private, but not readonly). | Define null contract; use immutable/read-only lookup; add NUnit cases. PR-05 |
| CQ-006 | Potential issue | Medium | `Helper.cs`, `InsertTwoLineSignature` | Calls `rng.InsertAfter(fullText)` and then `InsertStyledText(rng, fullText, ...)`, which assigns `rng.Text` again. Depending on Word Range mutation semantics and whether selection is collapsed, this may duplicate/replace content unexpectedly. | Reproduce with collapsed and non-empty selections before changing; make one insertion path only if confirmed. PR-05 or PR-06 |
| CQ-007 | Confirmed issue | Medium | `Helper.cs`, `PageNumberHelper.InsertPageNumberTopCenter` | The helper iterates sections and obtains HeaderFooter, Range and Field objects through chained COM calls without explicit ownership/cleanup. | Audit object ownership and release only locally acquired RCWs; avoid indiscriminate final release. PR-04 |
| CQ-008 | Confirmed issue | Low | `Helper.cs`, imports | `using static System.Net.Mime.MediaTypeNames;` is unrelated to the Word helper code and unused in the reviewed file. | Remove verified unused imports in scoped cleanup. PR-09 |
| CQ-009 | Confirmed issue | Medium | `FigureCaptionHelper.cs`, `GetOrCreateCaptionLabel`; `StyleBCTKHelper.cs`, `GetOrCreateStyle` | Both use catch-all as an existence check. Any COM failure, permission error, or invalid state is treated as "not found", followed by an Add attempt that can mask the original exception. | Catch only the expected missing-item COM error after confirming HRESULT behavior; preserve unexpected exceptions. PR-03/04 |
| CQ-010 | Confirmed issue | Medium | `TieuDeHelper.cs`, `AddUnderlineShape` | Catches `COMException` and returns silently. The main title operation can appear successful while one or more underline shapes are absent. | Return a structured partial-result/warning or propagate a contextual error; preserve overall workflow policy. PR-03 |
| CQ-011 | Potential issue | Medium | `StyleBCTKHelper.cs`, `ConfigureHeadingNumbering`, `ConfigureIndependentListStyle` | Adds new document ListTemplates whenever the style command runs. Repeated runs may accumulate templates or alter existing numbering associations. | Test repeated invocation on a document copy; make operation idempotent if confirmed. PR-08 |
| CQ-012 | Confirmed issue | Low | `Ribbon2.cs`, `Ribbon2.xml`, `ThisAddIn.cs`, project file | XML Ribbon implementation and generated TODO instructions remain alongside the active Ribbon Designer implementation. `Ribbon2.cs` is compiled and XML embedded, but no override wiring it into VSTO was observed. | Confirm with runtime and project settings; remove or document only in dedicated cleanup PR. PR-09 |
| CQ-013 | Confirmed issue | Low | `WordFontConverterAddin.csproj` | References include broad framework assemblies such as `System.Data`, `System.Xml.Linq`, `Accessibility`, and `Microsoft.CSharp`; actual usage was not established for every reference. | Build/reference usage scan before removing; don't infer unused solely from source imports. PR-02/09 |
| CQ-014 | Confirmed issue | Low | `AssemblyInfo.cs` | Product/company/description metadata are blank and assembly/file version remain 1.0.0.0. | Establish versioning and product metadata before first distributable release. PR-15 |
| CQ-015 | Confirmed issue | Low | Root `Ribbon.cs` vs project `Compile` items | Root file contains a default empty `Class1` and is not included in the project compile list. | Confirm not used by another solution/tool; remove or archive only with approval. PR-09 |

## 2. Additional quality observations

- `Ribbon1.cs` has 654 lines and combines callbacks, conversion tables, Word object manipulation, UI prompts and formatting logic.
- `TieuDeHelper.cs` has 813 lines; `StyleBCTKHelper.cs` has 548 lines. Size alone is not a defect, but each contains multiple sequential Word automation steps and deserves method-level responsibility mapping before extraction.
- Some comments are stale or contradictory (for example, a helper's comments describe one insertion behavior while code performs both InsertAfter and Range.Text assignment). Verify behavior before rewriting comments.
- The project uses explicit Compile entries, so newly added .cs files must be added to the old-style `.csproj`; creating folders/files alone will not compile them.
- Generated files (`*.Designer.cs`, `.resx`, `ThisAddIn.Designer.xml`) should be edited through their owning Visual Studio designers or generation workflow, not hand-refactored casually.

## 3. Code-slop cleanup policy

Do not run a broad automated "remove unused code" pass. For each candidate:
1. Search references in the whole repository.
2. Check explicit project inclusion and generated-resource references.
3. Confirm no reflection, designer, COM callback, or manifest-based usage.
4. Remove only in a dedicated PR with build and Word smoke test.

## 4. Required test cases before conversion/refactor

- Mapping table length equality and every mapped character.
- Mixed TCVN3/Unicode/ASCII strings.
- Null and empty input contract.
- Idempotence expectations (Unicode input must remain unchanged).
- Selected range vs collapsed cursor insertion.
- Text inside tables, headers/footers, text boxes and shapes where supported.
