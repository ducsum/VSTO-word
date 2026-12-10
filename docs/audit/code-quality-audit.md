# Code Quality Audit

> **Historical snapshot (PR-01, `ba5928a`):** Preserved as the original baseline; several items (such as `Tcvn3Converter`, `DiagnosticLogger`, and `Ribbon2` removal) have since been addressed in PR #3–#17.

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
| CQ-006 | Resolved in PR-01 branch; runtime validation pending | Medium | `Helper.cs`, `InsertTwoLineSignature` | The original double-write path was replaced with one insertion. Title and signatory name now receive separate font-size formatting ranges (13 pt / 14 pt defaults), preserving the five blank paragraphs. | Verify on Word Desktop with collapsed/selected ranges and mixed formatting inside a table cell. |
| CQ-007 | Confirmed issue | Medium | `Helper.cs`, `PageNumberHelper.InsertPageNumberTopCenter` | The helper iterates sections and obtains HeaderFooter, Range and Field objects through chained COM calls without explicit ownership/cleanup. | Audit object ownership and release only locally acquired RCWs; avoid indiscriminate final release. PR-04 |
| CQ-008 | Confirmed issue | Low | `Helper.cs`, imports | `using static System.Net.Mime.MediaTypeNames;` is unrelated to the Word helper code and unused in the reviewed file. | Remove verified unused imports in scoped cleanup. PR-09 |
| CQ-009 | Mitigated in PR-01 branch; runtime validation pending | Medium | `FigureCaptionHelper.cs`, `GetOrCreateCaptionLabel`; `StyleBCTKHelper.cs`, `GetOrCreateStyle` | Both helpers now inspect their collections by name and only add when no matching item exists. Unrelated COM exceptions are no longer swallowed as a not-found condition. | Verify label/style lookup and creation in Word Desktop, including localized Office environments. |
| CQ-010 | Confirmed issue | Medium | `TieuDeHelper.cs`, `AddUnderlineShape` | Catches `COMException` and returns silently. The main title operation can appear successful while one or more underline shapes are absent. | Return a structured partial-result/warning or propagate a contextual error; preserve overall workflow policy. PR-03 |
| CQ-011 | Mitigated in PR-01 branch; runtime validation pending | Medium | `StyleBCTKHelper.cs`, `ConfigureHeadingNumbering`, `ConfigureIndependentListStyle` | The helper now reuses the ListTemplate already linked to Heading 1 and each independent list style instead of unconditionally adding a new template. | Repeatedly run Style BCTK on a document copy and verify template count, numbering, and existing heading hierarchy remain stable. |
| CQ-012 | Confirmed issue | Low | `Ribbon2.cs`, `Ribbon2.xml`, `ThisAddIn.cs`, project file | XML Ribbon implementation and generated TODO instructions remain alongside the active Ribbon Designer implementation. `Ribbon2.cs` is compiled and XML embedded, but no override wiring it into VSTO was observed. | Confirm with runtime and project settings; remove or document only in dedicated cleanup PR. PR-09 |
| CQ-013 | Confirmed issue | Low | `WordFontConverterAddin.csproj` | References include broad framework assemblies such as `System.Data`, `System.Xml.Linq`, `Accessibility`, and `Microsoft.CSharp`; actual usage was not established for every reference. | Build/reference usage scan before removing; don't infer unused solely from source imports. PR-02/09 |
| CQ-014 | Confirmed issue | Low | `AssemblyInfo.cs` | Product/company/description metadata are blank and assembly/file version remain 1.0.0.0. | Establish versioning and product metadata before first distributable release. PR-15 |
| CQ-015 | Confirmed issue | Low | Root `Ribbon.cs` vs project `Compile` items | Root file contains a default empty `Class1` and is not included in the project compile list. | Confirm not used by another solution/tool; remove or archive only with approval. PR-09 |

## 2. Additional quality observations

- `Ribbon1.cs` has 654 lines and combines callbacks, conversion tables, Word object manipulation, UI prompts and formatting logic.
- `TieuDeHelper.cs` has 813 lines; `StyleBCTKHelper.cs` has 548 lines. Size alone is not a defect, but each contains multiple sequential Word automation steps and deserves method-level responsibility mapping before extraction.
- Signature insertion was changed on the PR-01 branch to one write with distinct title/name formatting ranges; Word Desktop verification is still required.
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
