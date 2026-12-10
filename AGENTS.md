# AGENTS.md — WordFontConverterAddin (VSTO Word Add-in)

## Project Identity & Baseline
- **Type:** Classic Microsoft Word VSTO Add-in (`WordFontConverterAddin.sln`)
- **Stack:** C#, `.NET Framework 4.8`, Microsoft Office Word Object Model / COM Interop, NUnit 3.14 (pure-logic tests in `WordFontConverterAddin.Tests`)
- **CI Policy:** Local Windows validation only — no GitHub Actions workflows.

## Repository-Wide Engineering & Safety Rules
1. **Build tool:** Never run `dotnet build` on `WordFontConverterAddin.csproj` or the VSTO solution. Use Visual Studio MSBuild (`vswhere`) for Debug/Release builds; use `dotnet test` only for `WordFontConverterAddin.Tests`.
2. **Preserve behavior:** Do not alter Word document formatting, title geometry, StyleBCTK numbering/pagination, `Nơi nhận` layout, or font-conversion behavior unless explicitly requested.
3. **Designer files:** Do not casually modify generated VSTO/Ribbon designer files (`Ribbon1.Designer.cs`, `ThisAddIn.Designer.cs`, `*.resx`). Keep `.csproj` `<Compile>` and `<EmbeddedResource>` registrations accurate.
4. **COM Interop ownership:** Release only locally acquired RCWs in `finally` blocks (`Marshal.ReleaseComObject`). Never release host-owned `Application`, `ActiveDocument`, or `Selection` objects, and never apply `FinalReleaseComObject` indiscriminately.
5. **Signing & release:** Never modify signing settings, certificates/PFX files, version numbers, or publish release artifacts without explicit Project Owner approval.
6. **Encoding tables:** Never infer or recreate TCVN3/VNI character mappings from memory; treat `Tcvn3Converter.cs` and `Ribbon1.cs` as the single source of truth.
7. **Testing boundary:** Keep pure business/layout logic COM-free and covered by NUnit. Headless NUnit never proves live Word COM behavior — Word Desktop manual testing is required for all Interop/UI verification.
8. **Preservation:** Preserve `.agents/mcp_config.json`, existing stashes, and historical branches unless explicitly authorized.

## Project Agents & Skills

Detailed step-by-step workflows belong in their dedicated skills rather than here:

- **Agents (`.agents/agents/`):**
  - `vsto-reviewer` — read-only code/PR reviewer for Ribbon wiring, `.csproj`, COM lifetimes, UI safety, and Word `StoryRanges` scope.
  - `office-researcher` — read-only Word Object Model & Office COM Interop researcher using Microsoft Learn (`ms-learn` MCP).
- **Skills (`.agents/skills/`):**
  - `build-vsto` — Debug/Release MSBuild discovery, build diagnostics, and NUnit execution.
  - `font-convert-rules` — source-backed TCVN3 conversion, font detection, table/selection, and formatting invariants.
  - `release-addin` — versioning, signing gates, publish preparation, clean-machine install checks, and rollback.
