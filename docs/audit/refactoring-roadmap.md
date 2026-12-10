# Refactoring Roadmap (Updated Through PR #17)

## 0. Current Milestone Status Summary (Post-PR #16)

| Status | Merged / Active Work |
|---|---|
| **Completed** | PR-01 (initial audit), PR-02 (local build/test baseline, no GitHub Actions), PR-03 (initial `DiagnosticLogger`), PR-04 (COM lifetime hardening), PR-05 (`Tcvn3Converter`), PR-06 (Ribbon formatting deduplication), PR-07 (`TwoLineSignatureLayout`), PR #9–#14 (unit title button `Tiêu đề đơn vị`, multi-monitor/zoom-independent underline measurement & `0.58f * (2f/3f)` / `1.0f` ratios, StyleBCTK pagination disabling & 9-level multilevel alignment, `Nơi nhận` button with selection replacement and `M` label), PR #15 (`.agents/mcp_config.json`), PR #16 (`ActiveDocumentGuard` + `DiagnosticLogger` consistency across title, StyleBCTK, page setup, and TOC). |
| **In progress** | PR #17 (remove duplicate root `UnderlineLayoutCalculatorTests.cs`, remove unused `Ribbon2.*`, refresh active docs, add project-scoped Antigravity agents/skills and root `AGENTS.md`). |
| **Proposed** | Shared `MM_TO_POINT` consolidation, pure-logic NUnit coverage for `Captions/`, incremental extraction of remaining inline `Ribbon1.cs` handlers (Page Layout, TOC, Grayscale, TCVN3). |
| **Deferred** | Mixed-selection TCVN3 range partitioning optimization, Office.js feasibility spike, performance profiling (`PERF-003`). |
| **Owner decision required** | PFX signing-key disposition (`WordFontConverterAddin_TemporaryKey.pfx`), Ribbon icon/label polish (`btnTieuDeDonVi`/`btnNoiNhan` icons, `"Cài firgure"`/`"Times13"`), historical branch/stash cleanup. |

## 1. Original Dependency-Aware Work Package Table (PR-01 Historical Reference)

The earlier broad 15-work-package outline is refined here based on source evidence. These rows are implementation work packages, not a requirement to open 15 GitHub PRs. Group related packages into coherent milestone PRs; merge a completed milestone only after the Project Owner explicitly approves it, then open the next focused PR from updated `main`. Do not push directly to `main` or silently broaden an approved work package.

| Order | Proposed PR | Scope | Depends on | Exit criteria |
|---:|---|---|---|---|
| 00 | Security containment decision (owner-led) | Decide PFX status, replacement signing model and whether history sanitization is required | None; urgent before release | No reusable production private key remains exposed; signing plan documented |
| 01 | Audit documentation | This report only | None | Seven audit documents reviewed; no source/config changes |
| 02 | Build baseline & local test infrastructure | Reproducible Debug/Release build on supported Windows/VS/VSTO environment; compiler-warning baseline; local NUnit/test artifact workflow; documented manual Word gate. No GitHub Actions per Project Owner direction. | PR-01 | Build script and environment prerequisites documented; local build/test logs retained but ignored; CI intentionally out of scope |
| 03 | Error handling & diagnostics | Add local diagnostic logging and contextual user-safe failures to document title, caption and One Row Sign workflows; continue focused catch-block audit in later PRs | PR-01, PR-02 | Diagnostic IDs correlate UI errors to local logs; optional COM failures are explicitly logged; no document content is logged |
| 04 | COM lifetime hardening | Close two concrete RCW ownership gaps in caption style inspection and title selection-range refresh; continue the helper-by-helper audit in later increments | PR-02, PR-03 | Every locally acquired RCW in the touched paths is released once on success/failure; host-owned Application/Document/Selection objects remain untouched |
| 05 | TCVN3 conversion extraction | Already present on main: pure `Tcvn3Converter` plus complete character-map and boundary NUnit coverage; do not duplicate | PR-02 | Existing implementation remains covered; verify Word selection behavior in Desktop regression |
| 06 | Ribbon formatting deduplication | Already present on main: shared `ApplyFormattingToSelection` handles B&W and Times 13/14; retain and extend only if a concrete gap is found | PR-03, PR-04 | Existing button behavior preserved; partial shape failures observable |
| 07 | Shared text/date/signature helpers | Extract pure two-line signature payload/offset calculation and cover line-ending normalization, five blank paragraphs and segment offsets; retain existing date formatter and Word insertion semantics | PR-03, PR-04 | Pure layout tests pass; Word insertion occurs exactly once and preserves collapsed/non-empty selection behavior |
| 08 | Title helper stabilization | Separate title workflow concerns only after baseline screenshots; stabilize shape positioning/DPI | PR-03, PR-04 | Pixel/layout regression checks at common DPI values |
| 09 | Style BCTK idempotence and decomposition | Test repeated invocation; preserve Heading 1–6 and list template behavior | PR-03, PR-04 | Repeated runs do not accumulate/alter numbering unexpectedly |
| 10 | Caption workflow | Narrow missing-label exception handling; style and chapter numbering tests | PR-03, PR-04 | Figure/table caption numbering and position verified |
| 11 | Ribbon/add-in cleanup | Confirm Ribbon2/root Ribbon.cs usage; remove dead template only after proof; metadata and import cleanup | PR-02, PR-05 through PR-10 as relevant | No generated designer corruption; build and Word smoke test pass |
| 12 | Performance optimization | Benchmark-driven COM call reduction and batching | Relevant feature PRs complete | Before/after benchmark and equivalent document output |

**Deferred follow-up from PR-06 (TCVN3 mixed selection):** The current implementation correctly separates table-cell conversion from ordinary paragraph conversion and has passed the owner's latest Word Desktop check. Do not rewrite it in the current PR. In a future focused optimization/refactoring pass, evaluate partitioning a mixed selection into ordered, non-overlapping Text and Table ranges, then dispatch each segment to the existing text/table processors. Preserve partial-cell selection, nested tables, paragraph marks, cell-end markers, VnTime-family font detection, and exactly-once conversion. Require before/after correctness fixtures and COM/performance measurements before adopting the refactor.
| 13 | Microsoft 365 compatibility matrix | Test current supported Microsoft 365 Word desktop builds, 32/64-bit deployment scenarios where supported | PR-02, PR-04 through PR-12 | Tested Office build/channel and OS matrix recorded |
| 14 | Office.js feasibility spike | Separate small proof-of-concept for selected portable features; no changes to VSTO host | PR-01; can run in parallel after requirements defined | Feature/API/platform matrix and go/no-go recommendation |
| 15 | Release readiness | Signing, installer/update strategy, versioning, documentation, final regression | All approved feature PRs and security decision | Clean install/update/uninstall and release checklist pass |

## 2. Recommended target architecture

Retain the current VSTO .NET Framework 4.8 host. Incrementally evolve toward:

- Ribbon callbacks: input validation and delegation only.
- Feature services: use-case orchestration.
- Pure services: conversion, mapping, unit calculations and validation (NUnit-testable).
- Word interop adapters: explicit Word object operations and COM ownership.
- Infrastructure: diagnostics, configuration and deployment signing.
- Integration tests: Windows + installed Word Desktop; no attempt to run Word COM tests in generic Linux CI.

Do not create a large abstraction layer around every Word property. Add an abstraction only when it isolates a testable rule, repeated operation or lifetime boundary.

## 3. Office 365 and Office.js strategy

Microsoft documents VSTO as a .NET Framework-based platform; .NET Framework 4.8 is the last major version for VSTO and VSTO add-ins cannot simply be retargeted to modern .NET because of in-process runtime constraints. Maintain this project on .NET Framework 4.8.

Office.js is a separate, cross-platform Office Add-in model. Word API availability is expressed through requirement sets and varies by Word on the web, Windows, Mac and iPad. The feasibility spike should map each desired operation to the minimum WordApi set and verify gaps—especially complex multilevel numbering, floating shapes, section/header/footer behavior and specialized formatting. Do not assume feature parity with Word Interop.

Suggested first Office.js candidates: pure TCVN3 conversion, basic font formatting and simple paragraph formatting. Keep advanced administrative title generation, complex numbering and layout-sensitive Word automation in VSTO unless a proof-of-concept demonstrates parity.

## 4. Branch and PR policy

- Never push feature work directly to `main`.
- Branch naming: `audit/pr-01-...`, `fix/pr-03-...`, `refactor/pr-05-...`, `perf/pr-12-...`.
- One PR = one coherent outcome.
- Every PR description includes scope, out-of-scope items, changed files, build/test evidence, manual Word test steps, regression risks and rollback notes.
- Merge completed PRs at owner-approved major milestones after the required build and feature-specific acceptance checks; do not treat all roadmap work as one long-lived PR.
- Open a new focused PR for the next milestone, based on the updated `main` after the previous milestone is merged. Keep dependencies explicit in the PR description.
- If a PR changes Word layout, require before/after DOCX and screenshots from a controlled test document.
- Do not automatically delete branches until the owner confirms the merge and local sync.

## 5. Quality gates

**All PRs**
- Build Debug and Release on Windows with Visual Studio Office/VSTO tooling.
- No new compiler warnings without explanation.
- Review diff for generated files, signing artifacts, secrets and unrelated changes.
- No swallowed exceptions in touched code.

**Pure C# logic**
- NUnit tests, including boundary and regression cases.

**Word Interop changes**
- Test in Word Desktop on the target Office build.
- Test no-document, read-only/protected, multi-section and complex selection cases as relevant.
- Verify document content, styles, numbering, fields, shapes and layout.
- Repeat operation to check idempotence and stability.

**Performance PRs**
- Include baseline and candidate timing on same machine/documents.
- Include correctness equivalence evidence; no speed-only acceptance.

## 6. Project Owner decisions and implementation constraints

### Confirmed business behavior

- **Style BCTK:** intentionally normalizes the entire active document's style system, regardless of selection. Preserve this document-wide scope. Optimize implementation for repeatability (idempotence), controlled Word COM access, and clear failure reporting; do not narrow it to the selection.
- **Two-line signature:** preserve title/name content and five blank paragraphs; insert exactly once. Title and name are separate formatting segments (13 pt / 14 pt defaults). Verify selected/collapsed ranges and mixed formatting in Word.
- **One Row Sign:** preserve the 1x2 equal-width, borderless table, Times New Roman 13 bold formatting, cursor in cell 2, and insertion at the end of a non-empty selection without deleting selected text.
- **Signing material (historical owner decision):** add deny-by-default `.gitignore` rules for PFX/P12/private-key files. This was implemented in PR-01. The currently tracked PFX is intentionally not untracked or deleted yet; ignore rules do not remove already tracked files. Certificate disposition and any Git history cleanup remain deferred to the owner. This historical record must **not** be interpreted as permission to modify signing settings, certificates, or `.pfx` files without fresh explicit Project Owner approval.

### Recommended implementation sequence across milestone PRs

1. **Build and test baseline:** capture supported Windows/Visual Studio/VSTO prerequisites; build Debug and Release; record existing warnings and confirm whether an NUnit/test project exists. Do not mix baseline failures with code changes.
2. **Regression harness and test documents:** prepare controlled DOCX fixtures for blank documents, selected text, collapsed insertion points, multi-section documents, tables, shapes, headers/footers, protected/read-only documents, and repeated button execution.
3. **Signature insertion:** remove the redundant write, preserve the five blank paragraphs, and validate one-time insertion and formatting.
4. **Style BCTK:** split configuration into focused internal methods only where useful; reuse the ListTemplate already linked to Heading 1 and the independent list styles instead of creating new templates on every click; verify repeated invocation and preserve document-wide effects.
5. **COM lifetime and helper hardening:** address ownership scopes in OneRowSign, PageNumber, TieuDe, FigureCaption, FontSpacing and StyleBCTK. Avoid blanket `FinalReleaseComObject`; release only locally-owned RCWs and avoid releasing shared application/selection objects without a clear ownership contract.
6. **Error handling and diagnostics:** replace broad silent catches in touched paths with specific exception handling and user-safe contextual messages. Preserve graceful handling only for explicitly optional operations.
7. **Ribbon cleanup and formatting deduplication:** consolidate duplicate Times/B&W workflows after regression baselines; verify Ribbon2 and root Ribbon.cs before any deletion.
8. **Performance and compatibility:** measure before optimizing; test supported Microsoft 365 Word builds and DPI/layout-sensitive title behavior.
9. **Release/signing readiness:** only after owner resolves the certificate; verify clean install/update and signing configuration.

### Parallel workstreams added by the Project Owner

- **Folder architecture:** proceed alongside feature fixes, not as a final cleanup phase. Move one cohesive helper at a time into `Features/<FeatureName>/`, updating namespace, call sites, explicit `.csproj` Compile entries and documentation together. Keep VSTO-generated Ribbon/ThisAddIn files and resource pairs in their current locations until a dedicated Visual Studio validation step.
- **Ribbon icon system:** the original PR-01 pass inventoried all 28 baseline controls and current resource keys; the current Ribbon baseline (through PR #16) has **31 controls**, adding `btnTieuDeDonVi`, `btnNoiNhan`, and `btnCreateToc`. Preserve the owner's existing custom icons; define one consistent visual language; render any remaining missing or distinct 16x16/32x32 transparent assets (including distinct icons for `btnTieuDeDonVi` and `btnNoiNhan` if approved) in small owner-approved batches; import via `Ribbon1.resx`; validate actual Word Ribbon display at common scaling factors. Detailed acceptance criteria are in `docs/development/ribbon-icon-design-plan.md`.
- **Future product development:** official-document `.dotx` profiles, Heading/TOC manager, Figure/Table list and cross-reference manager, document preflight inspector, diagnostics export, NUnit pure-logic tests, Word integration regression suite, compatibility matrix and release packaging remain tracked future work rather than being mixed into the current stabilization scope.

### Additional source-review findings to carry into the plan

- `TieuDeHelper.CreateTieuDe` builds a 2x2 table and many local ranges/cells; ten locally-created formatting/insertion Ranges are now released through `WithOwnedRange` in `finally`, including on exceptional exits. Remaining local Cell/Range ownership sites still need staged review. `AddUnderlineShape` now deletes any partially-created Shape and rethrows creation/positioning failures so the main workflow can report the operation stage and select the partial title table for manual repair. Its `GetPoint`/DPI-derived line width remains display- and zoom-sensitive and needs Word tests at common DPI/scaling settings.
- `FigureCaptionHelper.GetOrCreateCaptionLabel` enumerates the CaptionLabels collection and creates the label only when no case-insensitive name match exists; unexpected COM failures propagate. Its caption range/field update and placement still need tests for Heading 1 chapter numbering and insertion location.
- `OneRowSignHelper` follows the approved insertion behavior and explicitly scopes locally acquired Sections, Section, PageSetup, Ranges, Table, Columns/Column, Borders, Cell, Font and ParagraphFormat wrappers in `finally`. The host-owned Application, ActiveDocument and Selection wrappers are deliberately not released. Word Desktop validation remains required.
- `PageNumberHelper` currently documents that each section restarts at 1, while Style BCTK configures continuous page numbering. These are separate buttons/operations with potentially conflicting document-wide effects; preserve both until the owner confirms intended precedence and test the interaction. Do not silently unify them.
- `Ribbon2.cs` contains the standard unimplemented Ribbon XML activation TODO; `ThisAddIn.cs` has no observed `CreateRibbonExtensibilityObject` override. `Ribbon2.xml` contains an empty Add-ins group. Treat as likely inactive, but do not delete until runtime/solution evidence confirms it is not used.
- `TieuDeHelper` and `OneRowSignHelper` are layout-heavy table/shape workflows; require DOCX and screenshot comparisons rather than unit tests alone.
- **Roadmap PR-08 underline fit adjustment:** retain the existing table geometry, text measurement, centering and 2/3-vs-full-width policies; shorten each centered underline by a configurable 2.5 mm at each end to compensate for the observed Word measurement overrun. Validate with NUnit and Word Desktop screenshots; tune only the inset if the visual baseline still shows a measurable mismatch.

## 7. Automated test harness (implemented incrementally)

- Added a .NET Framework 4.8 NUnit test project to the solution.
- Extracted the TCVN3-to-Unicode mapping into a pure service so tests can run without Word/COM.
- Added mapping, mixed-content, passthrough, empty/null and large-input performance smoke tests.
- Added `scripts/test-word-addin.ps1` and a Windows GitHub Actions workflow for the NUnit project.
- The performance test reports throughput but deliberately has no machine-dependent timing threshold.
- This is an initial test slice, not complete feature coverage. Add further tests as pure logic is extracted; retain Word Desktop as Stage 2 for all Interop/UI behavior.

## 8. PR-01 completion criteria

- Audit reports are updated to reflect owner decisions and current ignore policy.
- Deliver approved implementation work in reviewable milestone PRs; create the next PR from updated `main` after each owner-approved milestone merge.
- Each work package records exact changed files, build/test evidence, manual Word steps, regression risks and rollback notes.
- The existing PFX remains tracked until the owner explicitly authorizes its untracking/removal/history treatment.
- Keep the current PR open and draft while its milestone is under development. Merge only after the Project Owner explicitly approves the completed milestone and required quality gates are met.
