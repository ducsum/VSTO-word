# Refactoring Roadmap After PR-01

## 1. Dependency-aware PR sequence

The earlier broad 15-PR outline is refined here based on source evidence. PRs must remain small, independently reviewable and branch from the latest `main`. No PR should combine unrelated feature refactors.

| Order | Proposed PR | Scope | Depends on | Exit criteria |
|---:|---|---|---|---|
| 00 | Security containment decision (owner-led) | Decide PFX status, replacement signing model and whether history sanitization is required | None; urgent before release | No reusable production private key remains exposed; signing plan documented |
| 01 | Audit documentation | This report only | None | Seven audit documents reviewed; no source/config changes |
| 02 | Build baseline & CI | Reproducible Debug/Release build on supported Windows/VS/VSTO environment; compiler warnings; CI build if runner supports VSTO | PR-01 | Build logs retained; environment prerequisites documented; CI limitations explicit |
| 03 | Error handling & diagnostics | Replace silent catches with contextual handling; define user-safe messages and diagnostic log | PR-01, PR-02 | No unexplained swallowed exceptions in touched code; failure paths tested |
| 04 | COM lifetime hardening | Explicit local ownership scopes in selected helpers; no blanket FinalReleaseComObject | PR-02, PR-03 | Repeated-use and failure-path tests; Word closes normally |
| 05 | TCVN3 conversion extraction | Pure mapping service and NUnit test project | PR-02 | Full mapping tests pass; Word selection behavior unchanged |
| 06 | Ribbon formatting deduplication | Consolidate common selection/shape/screen-update flow for B&W and Times 13/14 | PR-03, PR-04 | Existing button behavior preserved; partial shape failures observable |
| 07 | Shared text/date/signature helpers | Review InsertTwoLineSignature double-write suspicion; clarify date format and range semantics | PR-03, PR-04 | No duplicate or deleted text across collapsed/non-empty selections |
| 08 | Title helper stabilization | Separate title workflow concerns only after baseline screenshots; stabilize shape positioning/DPI | PR-03, PR-04 | Pixel/layout regression checks at common DPI values |
| 09 | Style BCTK idempotence and decomposition | Test repeated invocation; preserve Heading 1–6 and list template behavior | PR-03, PR-04 | Repeated runs do not accumulate/alter numbering unexpectedly |
| 10 | Caption workflow | Narrow missing-label exception handling; style and chapter numbering tests | PR-03, PR-04 | Figure/table caption numbering and position verified |
| 11 | Ribbon/add-in cleanup | Confirm Ribbon2/root Ribbon.cs usage; remove dead template only after proof; metadata and import cleanup | PR-02, PR-05 through PR-10 as relevant | No generated designer corruption; build and Word smoke test pass |
| 12 | Performance optimization | Benchmark-driven COM call reduction and batching | Relevant feature PRs complete | Before/after benchmark and equivalent document output |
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
- Do not merge a PR that has not passed the required build and feature-specific tests.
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

## 6. PR-01 completion criteria

- Seven documents exist under `docs/audit/`.
- Only audit documentation changes are present.
- Branch is separate from `main`.
- PR remains open for owner review; do not merge until approved.
