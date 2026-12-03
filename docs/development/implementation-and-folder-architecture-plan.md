# VSTO Word Add-in – Implementation and Folder Architecture Plan

Status: owner-approved direction; implementation is incremental on the existing PR-01 branch.
Target framework remains .NET Framework 4.8 / VSTO. No migration to modern .NET or Office.js is implied.

## 1. Confirmed owner requirements

- **A – Style BCTK:** preserve document-wide normalization. Improve repeatability, speed, maintainability, and Navigation Pane behavior. Long official documents must use semantic Heading 1–6 paragraph styles with outline levels so headings appear in Word Navigation Pane and drive an automatic Table of Contents.
- **B – Two-line signature:** preserve title + five blank paragraphs + name and insert exactly once. Format title and signatory name as separate character ranges; current defaults are 13 pt and 14 pt respectively. Preserve shared paragraph alignment and the five blank paragraphs.
- **C – One Row Sign:** preserve 1x2 equal-width, borderless table, TNR 13 bold, cursor in cell 2, and insertion after a non-empty selection without deleting selected text. Optimize COM traffic and execution speed.
- **D – Title block:** repair TieuDeHelper so it works in blank documents and documents containing existing text/content. Current failure message: “Value does not fall within the expected range.” Preserve the established 2x2 official-letter layout and anchored Shape underlines. The Shape technique is intentional: it centers the line and controls its length/position; do not replace it with character underline or paragraph border.
- **E – Figure/table captions:** redesign for long documents. Use native Word caption fields and stable numbering linked to Heading 1 chapter numbering; support automatic List of Figures and List of Tables; provide cross-reference/link workflow so references update when numbering changes. Preserve Vietnamese labels “Hình” and “Bảng”.
- **F – Ribbon:** make logic clear and maintainable, reduce duplicate formatting code and broad silent catches, keep callbacks thin, and avoid changing button behavior.
- **Folder structure:** reorganize incrementally in parallel. Keep VSTO entry points and generated files where Visual Studio expects them; update explicit .csproj Compile/EmbeddedResource entries for moved files.

## 2. Target folder structure

```text
WordFontConverterAddin/
  AddIn/
    ThisAddIn.cs
    Ribbon/
      Ribbon1.cs
      Ribbon1.Designer.cs
      Ribbon1.resx
      Ribbon2.cs
      Ribbon2.xml
  Features/
    Captions/ (FigureCaptionHelper.cs, future caption/reference services)
    ReportStyles/ (StyleBCTKHelper.cs, future heading/TOC services)
    Signatures/ (TwoLineSignatureService.cs, OneRowSignService.cs)
    DocumentTitle/ (DocumentTitleService.cs)
    Captions/ (CaptionService.cs, CaptionLabelService.cs, CrossReferenceService.cs)
    Styles/ (BctkStyleService.cs, HeadingNumberingService.cs)
    PageLayout/ (PageSetupService.cs, PageNumberService.cs)
    Typography/ (FontSpacingService.cs, Tcvn3ConversionService.cs)
  Interop/Word/ (WordRangeFactory.cs, WordComLifetime.cs, WordDocumentContext.cs)
  Infrastructure/
    Diagnostics/ (AddInLogger.cs, OperationError.cs)
    Configuration/ (AddInOptions.cs)
  Properties/
  WordFontConverterAddin.csproj
tests/WordFontConverterAddin.Tests/
  Conversion/
  Formatting/
  TestData/Documents/
docs/
  audit/
  development/
    folder-structure.md
    regression-test-matrix.md
    word-feature-specifications/
```

This is a target, not a demand to create empty abstractions. Create a service only when a real responsibility is extracted. Keep generated files paired with their owner and preserve legacy VSTO project compatibility.

## 3. Implementation sequence

### Phase 0 – Baseline and guardrails
- Capture repository/branch state and build prerequisites.
- On owner Windows machine, build Debug and Release before functional changes.
- Record existing compiler warnings/errors and whether a test project exists.
- Create regression documents and a test matrix.
- Do not claim build or Word runtime success until actually run on Windows with Word installed.

### Phase 1 – Folder structure foundation (parallel, incremental)
- Add development documentation for naming, namespaces, COM ownership, and generated-file rules.
- Move one cohesive feature at a time; update namespace and .csproj in the same commit.
- Captions and Style BCTK helpers have now been moved to `Features/Captions` and `Features/ReportStyles` respectively; generated Ribbon files remain in place.
- First extraction candidates: signatures and captions. Avoid moving Ribbon designer/generated files until source files compile.
- Avoid introducing DI/container frameworks without a concrete need.
- Keep each move behavior-neutral and independently buildable.

### Phase 2 – Signature and One Row Sign
- Signature: one insertion, exact five blank paragraphs, separate title/name character-format ranges (13 pt / 14 pt defaults), and shared paragraph layout; test mixed inherited formatting in the same table cell.
- One Row Sign: cache required dimensions/selection positions, reduce repeated COM property chains, scope owned RCWs in try/finally; preserve selection and insertion behavior.
- Test collapsed cursor, selected text, table cell, repeated use, and mixed source formatting.

### Phase 3 – Title block stabilization
- Add operation-stage diagnostics so failures identify the exact Word operation. Preserve anchored Shape underlines and surface Shape/positioning failures rather than silently swallowing COM exceptions.
- Normalize insertion point at a valid paragraph boundary when inserting into existing body text; do not overwrite existing content.
- Define behavior for insertion inside an existing table (safe supported insertion or clear actionable rejection; never silently corrupt/nest unexpectedly).
- Replace fragile display/DPI-dependent line sizing only after verifying an equivalent stable Word layout strategy.
- Preserve 2x2 table, column widths, labels, date, typography and cursor destination.
- Test blank doc, body text, cursor mid-paragraph, selection, existing-table vicinity, multiple sections, and different page margins.

### Phase 4 – BCTK style system and navigation
- Separate style definitions from numbering linkage and page-number policy.
- Ensure Heading 1–6 use paragraph styles with correct outline levels, so Navigation Pane and TOC work.
- Reuse the multilevel ListTemplate already linked to Heading 1 and the independent templates already linked to list styles; avoid adding a fresh template on every click.
- Keep independent list styles distinct from heading numbering.
- Ensure repeated invocation is idempotent and does not unexpectedly renumber existing content.
- Provide/validate TOC generation from Heading 1–6 and make TOC update behavior explicit.
- Page-number precedence between BCTK continuous numbering and Page Number button restart-per-section remains a separate owner decision.

### Phase 5 – Caption and cross-reference system
- Use Word-native Caption Labels and SEQ fields, not manually typed numbers.
- Configure chapter numbering to derive from Heading 1; verify chapter reset and separator behavior.
- Provide separate Hình and Bảng captions and paragraph styles.
- Add cross-reference insertion using Word-native reference fields/hyperlinks, not hard-coded number text.
- Support automatic List of Figures and List of Tables and field updates.
- Define caption placement defaults and button flow; preserve Vietnamese labels.
- Test insert, delete, reorder, move across chapters, update fields/lists, save/reopen, and cross-reference navigation.

Implementation update (2026-12-03): the Ribbon caption command provides native caption insertion, List of Figures, List of Tables, and caption cross-references. Caption paragraph styles are shared with Style BCTK. List actions use Word's native TablesOfFigures collection; invoking a list command again updates matching existing lists instead of adding duplicates. Generated list entries copy only character/font formatting from TOC 1 when the document contains a table of contents, otherwise Normal; Word-generated paragraph layout, dot leaders, tab stops and right-aligned page numbers are preserved. Cross-references use Word's native InsertCrossReference API, hyperlink mode, and support label+number or entire-caption display; the selected item maps to Word's 1-based ordinal ReferenceItem. Caption insertion appends a terminal period to the caption text (without duplicating an existing period); cross-reference insertion deliberately adds no punctuation. Word Desktop validation for DOC-13–DOC-18 remains pending; do not mark Phase 5 complete until those cases pass.

### Phase 6 – Ribbon and diagnostics
- Make Ribbon callbacks orchestration-only.
- Consolidate duplicate B&W / Times 13 / Times 14 formatting paths.
- Centralize user-facing error display and diagnostic context; no broad empty catches for required operations.
- Keep optional shape operations isolated and report partial completion clearly.
- Verify Ribbon2 activation before removal; do not delete uncertain code.

### Phase 7 – COM and performance
- Review each locally-owned RCW and release it deterministically.
- Never blanket-release shared Application, Selection, Document, or objects that may be reused by VSTO.
- Measure representative 1/10/50-page documents before optimizing.
- Word Interop calls remain on Word's main STA thread; no background/parallel COM calls.
- Release only short-lived RCWs created and owned by the current method (for example, a Range or ParagraphFormat wrapper). Do not explicitly release the shared VSTO Application, ActiveDocument, or Selection wrappers.

### Phase 8 – Compatibility and release readiness
- Test available Microsoft 365 Word versions, Office 32/64-bit where applicable, DPI scaling, protected/read-only docs, and install/update.
- Signing/PFX handling remains deferred to owner. Ignore rules do not untrack the currently committed PFX.

## 4. Work already applied on the branch

- Folder restructuring has started in parallel with code work: `FigureCaptionHelper.cs` moved from `Helper/` to `Features/Captions/`; its namespace, Ribbon import and explicit project Compile entry were updated together. The Ribbon designer/generated files were not moved. See `folder-structure.md` for migration order and future development plan.
- Signature insertion writes once and formats title and name through separate ranges; defaults are title 13 pt and name 14 pt. The five blank paragraphs are preserved.
- One Row Sign removes redundant per-border and repeated font-formatting COM calls while retaining the same table dimensions, appearance, and cursor destination.
- TieuDeHelper now reports the operation stage when an exception escapes, no longer silently suppresses COM failures while creating the two anchored underline Shapes, and selects the partially created title table for manual repair if a later operation fails; it does not silently discard the user's work. The Shape technique and its positioning logic are intentionally retained.
- Follow-up: `AddUnderlineShape` now deletes a partially-created Shape and rethrows the original creation/positioning exception. The main title workflow can therefore show the exact underline stage and select the partial title table for manual repair; it no longer silently completes with a missing underline.
- Style BCTK now reuses existing linked ListTemplates for Heading 1–6 and independent list styles, and releases each locally acquired ListLevel wrapper after configuration. This reduces template accumulation on repeated clicks; Word runtime behavior remains to be verified.
- Caption label and paragraph-style lookup now enumerate existing collection members instead of using catch-all exception handling; unexpected COM errors propagate. Word runtime behavior remains to be verified.
- Caption and cross-reference workflows no longer explicitly release shared Application/ActiveDocument/Selection wrappers. Ribbon paragraph-spacing formatting releases its locally acquired Range and ParagraphFormat wrappers. Ribbon debug output was removed and best-effort formatting catches were narrowed to COMException.
- These changes are static-source changes only; they still require Debug/Release build and Word Desktop tests.

## 5. Cross-cutting acceptance criteria
- No deletion/replacement of user content unless explicitly required by feature behavior.
- No regression to Vietnamese text, official-document formatting, signature names, page layout, or field numbering.
- Repeated button execution must be predictable.
- Every Word COM failure should identify feature and stage.
- Every structural move updates namespaces, project compile/resource entries, and documentation in the same change.
- Each implementation commit lists files, rationale, risk, tests performed/pending, and owner-side test steps.

## 6. Later enhancements (tracked, not required now)
- Complete a consistent Ribbon icon family after inventorying and preserving existing owner-designed artwork; see `ribbon-icon-design-plan.md`.
- Versioned official-document `.dotx` template with page setup, semantic styles, numbering, headers/footers, page-number policy, caption labels and TOC defaults.
- Document preflight/inspector for heading hierarchy, paragraphs without semantic styles, stale fields, broken references and inconsistent captions.
- Caption manager for List of Figures/Tables regeneration and cross-reference audit.
- Configurable profiles for different official-document standards.
- Office.js companion feasibility study for portable features only; no assumption of parity for complex VSTO layout/numbering.
- Release packaging, update/uninstall validation, versioning, diagnostics export and owner-approved signing procedure.
- One-click official-document template (.dotx) with styles, headers, page numbering, TOC and caption labels.
- Document inspector for paragraphs without semantic styles, heading-level gaps, broken fields, and inconsistent caption numbering.
- Dedicated Navigation/TOC panel or Ribbon group for long documents.
- Caption manager for renumbering, list regeneration, and cross-reference audit.
- Preset profiles for different official-document formats/issuing authorities.
- Structured diagnostic log export.
- NUnit tests for pure logic plus separate Word integration/manual tests; avoid brittle tests requiring live Word COM.

## 7. Milestone delivery and PR workflow

- Work is grouped into coherent, reviewable milestones rather than keeping every future change in one long-lived PR.
- The Project Owner may approve merging a milestone PR after its scope, quality gates, and required owner-side validation are complete.
- After a milestone is merged, create a new focused PR from the updated `main` branch for the next milestone. Do not base unrelated future work on an already-merged feature branch.
- Never merge automatically. A merge requires explicit Project Owner approval for that milestone.
- Each milestone PR must state completed scope, deferred scope, changed files, automated test evidence, Windows/Word Desktop validation still required, regression risks, and rollback notes.
