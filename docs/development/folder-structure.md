# Folder Structure and Development Architecture

Status: incremental target architecture for the existing VSTO project.
Runtime constraint: .NET Framework 4.8 + VSTO; classic non-SDK project with explicit Compile/EmbeddedResource entries.

## 1. Current structural baseline (updated through PR #17)

The project retains classic `.NET Framework 4.8` VSTO entry points (`ThisAddIn.*`, `Ribbon1.*`) at the project root, shared guards/legacy helpers under `Helper/`, local diagnostic logging under `Diagnostics/`, and feature modules under `Features/`:

- `WordFontConverterAddin/Diagnostics/DiagnosticLogger.cs`
- `WordFontConverterAddin/Features/Captions/CaptionWorkflowHelper.cs`, `FigureCaptionHelper.cs`
- `WordFontConverterAddin/Features/DocumentTitle/DocumentTitleHeaderSpec.cs`, `TieuDeHelper.cs`, `UnderlineLayoutCalculator.cs`
- `WordFontConverterAddin/Features/NoiNhan/NoiNhanHelper.cs`, `NoiNhanSpec.cs`
- `WordFontConverterAddin/Features/ReportStyles/StyleBCTKHelper.cs`, `StyleBCTKMultilevelLayout.cs`, `StyleBCTKPaginationOptions.cs`
- `WordFontConverterAddin/Features/Signatures/OneRowSignHelper.cs`, `TwoLineSignatureLayout.cs`
- `WordFontConverterAddin/Features/TextConversion/DateTextFormatter.cs`, `MeasurementConverter.cs`, `Tcvn3Converter.cs`
- `WordFontConverterAddin/Features/Typography/ParagraphSpacingValueParser.cs`
- `WordFontConverterAddin/Helper/ActiveDocumentGuard.cs`, `FontSpacingHelper.cs`, `Helper.cs`
- `WordFontConverterAddin.Tests/` (SDK-style NUnit 3.14 project linking pure production classes with no Word COM dependency)
- `.agents/mcp_config.json`, `.agents/agents/`, `.agents/skills/`, and root `AGENTS.md` (project-scoped Antigravity agent configuration)

Unused `Ribbon2.cs` / `Ribbon2.xml` template files and duplicate root `WordFontConverterAddin.Tests/UnderlineLayoutCalculatorTests.cs` were removed in PR #17. No generated `Ribbon1` or `ThisAddIn` files were moved.

## 2. Target layout

```text
WordFontConverterAddin/
  ThisAddIn.cs
  ThisAddIn.Designer.cs
  ThisAddIn.Designer.xml
  Ribbon1.cs
  Ribbon1.Designer.cs
  Ribbon1.resx
  Diagnostics/
    DiagnosticLogger.cs
  Features/
    Captions/
      CaptionWorkflowHelper.cs
      FigureCaptionHelper.cs
    DocumentTitle/
      DocumentTitleHeaderSpec.cs
      TieuDeHelper.cs
      UnderlineLayoutCalculator.cs
    NoiNhan/
      NoiNhanHelper.cs
      NoiNhanSpec.cs
    ReportStyles/
      StyleBCTKHelper.cs
      StyleBCTKMultilevelLayout.cs
      StyleBCTKPaginationOptions.cs
    Signatures/
      OneRowSignHelper.cs
      TwoLineSignatureLayout.cs
    TextConversion/
      DateTextFormatter.cs
      MeasurementConverter.cs
      Tcvn3Converter.cs
    Typography/
      ParagraphSpacingValueParser.cs
  Helper/
    ActiveDocumentGuard.cs
    FontSpacingHelper.cs
    Helper.cs                          # legacy shared methods; shrink incrementally
  Properties/
    AssemblyInfo.cs
    Resources.resx
    Resources.Designer.cs
    Settings.settings
    Settings.Designer.cs
  WordFontConverterAddin.csproj
WordFontConverterAddin.Tests/          # NUnit 3.14 pure-logic test project
.agents/
  mcp_config.json
  agents/
  skills/
AGENTS.md
docs/
  audit/
  development/
```

This is a responsibility map, not a requirement to create empty classes or folders now. The project may retain a physical file in the current folder until its behavior-neutral move is ready.

## 3. Folder and namespace rules

1. A folder move is a separate, reviewable commit or a very small commit group.
2. Update all of the following together: physical path, namespace (if chosen), all references/usings, explicit `.csproj` Compile/EmbeddedResource entries, and documentation.
3. Do not move `*.Designer.cs`, `*.Designer.xml`, `*.resx`, `Properties/Resources.Designer.cs`, or VSTO-generated entry-point files without a dedicated Visual Studio validation step.
4. Do not rename Ribbon controls or event handlers as part of folder restructuring.
5. Prefer feature-oriented namespaces such as `WordFontConverterAddin.Features.Captions`; avoid one giant `Services` or `WordManager` namespace.
6. Keep feature orchestration separate from pure transformations and Word COM access. Do not add dependency injection or generic repositories without a concrete need.
7. Word COM calls remain on Word's main STA thread. Do not pass live COM objects to background tasks.
8. Release only locally-owned RCWs. Never blanket-release shared Application, Selection, or Document objects.
9. Preserve the classic project format and target framework. Do not convert the VSTO project to SDK-style during this refactor.

## 4. Migration order

| Order | Move/extraction | Preconditions | Verification |
|---:|---|---|---|
| 1 | Captions helper (completed on PR-01 branch) | No generated files; one Ribbon call site | .csproj include, namespace import, reference search, Debug/Release build |
| 2 | Style BCTK helper -> Features/ReportStyles (completed on PR-01 branch) | One Ribbon call site; no generated files | .csproj Compile entry and Ribbon namespace import updated; Debug/Release build and repeated Word style run still pending |
| 3 | Title helper -> Features/DocumentTitle (completed on PR-01 branch) | One Ribbon call site; no generated files | .csproj Compile entry and Ribbon namespace import updated; Debug/Release build and blank/populated document test pending |
| 4 | One Row Sign -> Features/Signatures (completed on PR-01 branch) | One Ribbon call site | .csproj Compile entry and Ribbon namespace import updated; Debug/Release build and insertion/cursor regression pending |
| 5 | Font spacing -> Features/Typography | Initial pure spacing-suffix parser extracted and wired to Ribbon; remaining COM formatting extraction stays separate | .csproj, NUnit parser tests, selected/current paragraph Word regression |
| 6 | Split Helper.cs by responsibility | Map every method and call site first | Compile after each extracted service; no behavior change |
| 7 | Ribbon source organization | Only after feature namespaces stabilize | Keep designer/resx pairing; Visual Studio build and Ribbon smoke test |
| 8 | Interop and diagnostics helpers | Extract only repeated, proven patterns | COM lifetime review and error-path tests |

## 5. Future development plan

### Near term – stabilize the existing add-in
- Establish reproducible Debug/Release build baseline on Windows/Visual Studio with Office developer tools.
- Fix populated-document title insertion and verify anchored Shape underline placement.
- Complete semantic Heading 1–6 behavior, Navigation Pane, automatic TOC, and stable multilevel numbering.
- Complete native Caption/SEQ/REF workflow, List of Figures/Tables, and cross-reference navigation.
- Add contextual diagnostics and review COM ownership in layout-heavy helpers.
- Establish the Ribbon icon inventory and visual style board; preserve existing owner-designed artwork and render approved icon batches under `ribbon-icon-design-plan.md`.

### Medium term – improve authoring workflow
- Complete the Ribbon icon family for current controls after the owner approves representative concepts; add future TOC/reference/preflight icons only when those commands are implemented.
- Add a controlled official-document `.dotx` template containing page setup, Normal/Heading styles, numbering, headers/footers, page-number policy, caption labels and TOC defaults.
- Add a document preflight/inspector: missing semantic styles, heading-level gaps, stale fields, duplicate/broken captions and references.
- Add a caption manager to update lists, inspect references and detect captions not attached to expected objects.
- Add configurable document profiles for different official-document standards; keep defaults explicit and versioned.
- Add NUnit tests for pure C# logic and a Windows-only Word integration/manual regression suite.

### Longer term – platform and release
- Evaluate an Office.js companion only for features with demonstrated API parity (for example, pure text conversion and basic paragraph formatting). Keep complex layout, anchored shapes and advanced numbering in VSTO until proven otherwise.
- Add release packaging, install/update/uninstall validation, versioning, diagnostics export and a documented signing process after the owner resolves certificate handling.
- Consider telemetry only if explicitly approved and designed to avoid collecting document contents or sensitive data.

## 6. Explicit non-goals

- No rewrite to modern .NET inside the VSTO host.
- No bulk move of all files in one commit.
- No automatic deletion of apparently unused Ribbon files or generated code.
- No broad COM abstraction layer or DI container without evidence.
- No certificate/PFX untracking, replacement, or history rewrite without owner authorization.
