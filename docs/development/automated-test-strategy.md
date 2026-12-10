# Automated and Word Desktop Test Strategy

## Two-stage validation model

This project uses two distinct test stages. They complement each other; neither replaces the other.

### Stage 1 — automated scripts / NUnit (repeatable, fast)

Run from the repository root on Windows:

```powershell
.\scripts\test-word-addin.ps1
```

This runs the fast NUnit suite and writes a TRX report under `TestResults\`.

Include the performance measurement category when requested:

```powershell
.\scripts\test-word-addin.ps1 -IncludePerformance
```

Or run the project directly:

```powershell
dotnet test .\WordFontConverterAddin.Tests\WordFontConverterAddin.Tests.csproj -c Release
dotnet test .\WordFontConverterAddin.Tests\WordFontConverterAddin.Tests.csproj -c Release --filter "Category=Performance"
```

The NUnit project targets .NET Framework 4.8 and links only pure production code that has no Word COM dependency. This deliberately avoids launching Word or automating Office from automated tests. NUnit is run locally by the project owner; this repository does not use GitHub Actions for test execution.

Current automated coverage (11 fixtures, 136 tests after PR #17 deduplication):
- **TCVN3-to-Unicode (`Tcvn3ConverterTests`):** every mapping pair (74 chars), mixed text, ASCII/Unicode passthrough, empty/null input, and an informational 100,000-character throughput smoke test.
- **Measurement conversion (`MeasurementConverterTests`):** mm/cm to Word points, zero/negative values, 1 cm = 10 mm equivalence, and linearity.
- **Vietnamese date formatting (`DateTextFormatterTests`):** day/month padding conventions, custom format strings, and null-format validation.
- **Paragraph spacing parser (`ParagraphSpacingValueParserTests`):** legacy 1–2 ASCII digit suffixes, whitespace trimming, `(1 + suffix / 100) * 12` pt formula, and invalid-input boundaries.
- **Two-line signatures (`TwoLineSignatureLayoutTests`):** line-ending normalization, five blank paragraphs, and title/name segment offsets.
- **Document title & multi-monitor underline (`UnderlineLayoutCalculatorTests`, `DocumentTitleHeaderSpecTests`):** `CalculateLineWidth` clamping/insets/overflow, Word-native position delta (`TryCalculateRangeWidthFromPositions` incl. `wdUndefined` and wrapped-line rejection), multi-monitor DPI/zoom normalization (`ConvertScreenPixelsToPoints`), standard vs two-line unit title specs, and `0.58f * (2f/3f)` / `1.0f` underline ratios.
- **Nơi nhận (`NoiNhanSpecTests`):** exact 4-paragraph text (`Nơi nhận:`, `- Như trên;`, `- Lưu: VT, B8. Đ02.`, `M`), font sizes/emphasis, no underline, Left alignment, 1.15 spacing, slice offsets, and pure selection-replacement/empty-cursor semantics.
- **StyleBCTK (`StyleBCTKPaginationOptionsTests`, `StyleBCTKMultilevelLayoutTests`):** Word `0` False constants for `WidowControl`/`KeepWithNext`/`KeepTogether`, managed-style filtering (TOC exclusion), and 9-level `NumberPosition` (Level 1 = `0 pt`, Levels 2–9 = `36 pt`) + `TextPosition = 0 pt`.
- **Diagnostics (`DiagnosticLoggerTests`):** `HasActiveDocument` guard logic, concise Vietnamese error formatting without stack traces, and 12-char diagnostic ID generation.

### How to add new tests
1. Extract pure, Word-COM-free calculation/specification logic into a class under `WordFontConverterAddin/Features/<Feature>/`.
2. Register the file in `WordFontConverterAddin/WordFontConverterAddin.csproj` (`<Compile Include="..." />`).
3. Link the pure file into `WordFontConverterAddin.Tests/WordFontConverterAddin.Tests.csproj` (`<Compile Include="..\WordFontConverterAddin\..." Link="Production\..." />`).
4. Add a matching NUnit `[TestFixture]` under `WordFontConverterAddin.Tests/<Feature>/` and run both Debug and Release NUnit suites.

### Stage 2 — actual product in Microsoft Word Desktop

Required after building/installing the add-in in the target Windows + Word environment:
- Build the VSTO solution in Visual Studio (Debug and Release).
- Load the add-in in Word and exercise the approved regression matrix in `regression-test-matrix.md`.
- Use disposable copies of DOCX files; verify content, styles, numbering, fields, tables, shapes and layout.
- Test repeated invocations and long documents; capture screenshots and before/after DOCX files for layout-sensitive features.
- Record Word version/build, Office bitness, Windows version/display scaling, test document characteristics, button sequence, outcome and any error details.

NUnit success does not prove Word Interop correctness, Ribbon loading, COM lifetime correctness, visual layout or Office compatibility.

## Performance test policy

- Automated pure-code tests report elapsed time and throughput for repeatable inputs.
- Do not use a universal millisecond threshold across different PCs/CI agents.
- For Word/COM performance, compare baseline and candidate on the same machine, same Word build, same document copy and same operation sequence. Record document size/page count and repeat at least five runs; compare median time.
- Confirm output equivalence before accepting a speed improvement.
- Never run Word COM calls in parallel/background threads as a performance shortcut.

## Current limitations

- Headless NUnit covers pure .NET logic only; live Word COM calls (`StyleBCTKHelper`, `TieuDeHelper`, `NoiNhanHelper`, `FigureCaptionHelper`, `CaptionWorkflowHelper`, `OneRowSignHelper`, `FontSpacingHelper`, `ActiveDocumentGuard`, and `Ribbon1.cs` handlers) remain Stage 2 manual Word Desktop checks.
- Pure logic has not yet been extracted/tested for `Features/Captions/` or `Helper/FontSpacingHelper.cs`.
- The VSTO solution build requires Visual Studio with Office/VSTO tooling and local signing certificate configuration. There is no GitHub Actions workflow.
