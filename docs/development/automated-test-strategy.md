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

Current automated coverage:
- TCVN3-to-Unicode mapping: every mapping pair, mixed text, ASCII and non-overlapping Unicode passthrough, empty input and null input. Legacy TCVN3 byte values decoded through Windows code pages can overlap Unicode code points; the converter preserves its existing character-by-character mapping behavior and cannot infer the source font/encoding from text alone.
- Measurement conversion: millimeters/centimeters to Word points, zero/negative values, equivalence between 1 cm and 10 mm, and linearity.
- Vietnamese date text formatting: deterministic day/month padding rules, custom format strings and null-format validation.
- Paragraph-spacing input parsing: legacy 1–2 ASCII digit suffixes, whitespace trimming, conversion to Word's multiple-spacing point value, and invalid-input boundaries. The established formula is preserved exactly: `(1 + suffix / 100) * 12` points.
- A performance smoke measurement over 100,000 characters. It asserts output correctness and reports throughput; it is informational, not a flaky machine-dependent pass/fail time threshold.

As pure logic is extracted from UI/Interop helpers, add tests for boundary conditions, malformed inputs, deterministic formatting calculations and regression cases. Keep tests independent from Word COM.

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

- The current NUnit slice tests extracted pure text-conversion, measurement-conversion and date-formatting logic.
- Word-dependent features (Style BCTK, captions, title Shapes, signatures and page numbering) remain Stage 2 integration/manual tests until a safe Word-hosted integration harness is designed.
- The VSTO solution build still requires Visual Studio with Office/VSTO tooling and a local signing certificate configuration. The NUnit project is intended to be run locally; there is no GitHub Actions test workflow. No automated test claims to build or run the VSTO add-in.
