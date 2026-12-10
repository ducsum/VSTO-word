# Architecture Audit — VSTO Word Add-in

> **Historical snapshot (PR-01, `ba5928a`):** Preserved as the original pre-refactor baseline. For current post-PR #16 architecture, see `docs/development/folder-structure.md` and `docs/audit/PR17_REPOSITORY_HYGIENE_AUDIT.md`.

- Audit date: 2026-12-03
- Audited ref: `main` at `ba5928a892845279481cf37f8dcad638c2b6d12c`
- Scope: static review of repository contents; no source/configuration edits and no build/runtime execution.
- Repository visibility at audit time: **Public**.

## 1. Executive assessment

The repository contains one legacy-style VSTO Word add-in targeting .NET Framework 4.8. The functional surface is concentrated in a large Ribbon event-handler class and six static helper files. This is a viable baseline for incremental maintenance; a rewrite is not justified by the available evidence.

The most important architectural constraints are:
1. VSTO and Word Interop are in-process, Windows/desktop technologies. Keep the VSTO host project on .NET Framework 4.8; do not retarget this project to .NET 8/10.
2. Ribbon UI, business rules, and Word COM operations are mixed in `Ribbon1.cs` and Helper classes.
3. The code has no visible automated test project, CI workflow, or documented build/release process.
4. A second RibbonX implementation (`Ribbon2.cs` + embedded `Ribbon2.xml`) is compiled but no `CreateRibbonExtensibilityObject` override is present in `ThisAddIn.cs`; it appears to be unused template residue, subject to runtime confirmation.
5. A temporary signing PFX is tracked in a **public** repository and is configured as the manifest signing key. This is the highest-priority finding; see the security audit.

## 2. Current project shape

Repository inventory at the audited commit:
- Root: solution, `.gitignore`, root-level `Ribbon.cs`.
- Project: `WordFontConverterAddin/WordFontConverterAddin.csproj`.
- Runtime code: `Ribbon1.cs`, `ThisAddIn.cs`, six files under `Helper/`.
- Generated/designer files: Ribbon designer/resources, ThisAddIn designer/XML, Properties generated files.
- Assets: eight PNGs (resource folder) and a PFX.
- No `Tests/`, `.github/workflows/`, README, package manifest, or release documentation was present in the repository tree.

The root `Ribbon.cs` is not listed in the project file's `Compile` items. It is therefore not part of the current project build unless included by an external mechanism (none was observed).

## 3. Responsibility map

| Current component | Observed responsibility | Architectural concern |
|---|---|---|
| `Ribbon1.cs` | Ribbon callbacks; font conversion; font/color formatting; paragraph spacing; date/signature insertion; page layout; dispatch to helpers | UI event handlers also contain business logic and Word automation |
| `Helper.cs` | Unit conversion, indent, styled text/date/signature, page setup, page numbering | Several unrelated responsibilities in one file; methods access global Word application |
| `FontSpacingHelper.cs` | Reset character spacing on selection/current paragraph | Word-specific logic is static and globally coupled |
| `FigureCaptionHelper.cs` | Caption label setup and native InsertCaption | UI dialog, Word operations, error display and COM ownership combined |
| `OneRowSignHelper.cs` | Create and format a 1x2 signature table | Many direct COM property chains and local COM objects |
| `StyleBCTKHelper.cs` | Configure document styles, multilevel numbering, page numbering | Large stateful workflow; many Word style/list operations |
| `TieuDeHelper.cs` | Build formatted administrative heading table and underline shapes | Large helper with geometry/Word UI dependencies and partial-failure handling |
| `Ribbon2.cs` + `Ribbon2.xml` | RibbonX template | No activation hook observed; potential dead implementation |

## 4. Target architecture (incremental, not a rewrite)

Keep the existing VSTO project and introduce boundaries only as each PR touches a feature:

```text
WordFontConverterAddin/
  Ribbon/                 # thin VSTO event handlers
  Features/
    FontConversion/
    DocumentFormatting/
    ReportStyles/
    Captions/
    Signature/
    DocumentHeader/
  Services/               # orchestration and use cases
  WordInterop/            # narrow wrappers/helpers for Word COM
  Infrastructure/
    Logging/
    ErrorHandling/
  Properties/             # preserve designer-generated structure
Tests/
  UnitTests/              # pure C# mapping/formatting logic
  WordIntegrationTests/   # Windows + Word + VSTO/Interop environment
docs/
  audit/
```

Do not move generated files or rename controls during early PRs. Avoid a generic COM framework or dependency-injection container unless a demonstrated need appears. Prefer explicit dependencies and small internal services compatible with .NET Framework 4.8.

## 5. Architecture decisions to settle

- Preserve VSTO as the Windows desktop implementation.
- Extract pure transformations (for example, TCVN3 mapping) from Word Interop first; these are testable without Word.
- Keep Word COM calls on the Office main STA thread; do not introduce background Task/parallel execution around Word objects.
- Use explicit feature-level orchestration rather than one giant shared "WordManager".
- Treat Office.js as a separate future host/add-in, not a replacement project hidden inside this VSTO solution.
- Preserve the Ribbon designer until a separate, tested decision is made about RibbonX.

## 6. Audit limitations

Static repository inspection cannot prove runtime behavior, actual COM leaks, Word build compatibility, visual layout correctness, or build success. The PFX bytes and PNG visual content were not decoded in this review. Those require controlled local inspection and Word Desktop testing.
