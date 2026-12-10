---
name: font-convert-rules
description: >-
  Enforces source-backed Vietnamese legacy-to-Unicode font conversion rules for
  WordFontConverterAddin. Use before modifying TCVN3 conversion, font detection,
  table/selection conversion, or adding encoding tests.
---

# Font Conversion Rules (Source-Backed)

## Purpose

Preserve the exact verified Vietnamese encoding conversion behavior of `WordFontConverterAddin` using the committed source code as the single authority — never model memory.

## When to Use

- Modifying or reviewing `Tcvn3Converter.cs`, `Ribbon1.button1_Click`, `ConvertLegacyVnTimeRuns`, `ConvertLegacyRun`, or `Tcvn3ConverterTests.cs`.
- Evaluating requests to support additional fonts, encodings, or mixed selections.

## When Not to Use

- Unrelated layout, title, StyleBCTK, caption, or Nơi nhận changes.

## Required Input / Context

Always inspect these authoritative source files before any edit:
- `WordFontConverterAddin/Features/TextConversion/Tcvn3Converter.cs`
- `WordFontConverterAddin/Ribbon1.cs` (`ConvertLegacyVnTimeRuns` lines ~145–206, `ConvertLegacyRun` lines ~208–235, `button1_Click` lines ~237–465)
- `WordFontConverterAddin.Tests/TextConversion/Tcvn3ConverterTests.cs`

## Verified Encoding & Mapping Rules

1. **Single source of truth:** `Tcvn3Converter` (`Tcvn3Characters` → `UnicodeCharacters`, **74 single-character 1:1 mappings**). Static constructor throws `InvalidOperationException` if table lengths diverge.
2. **Never recreate maps from memory:** Always extract/verify mappings directly from `Tcvn3Converter.cs`.
3. **Supported vs unsupported encodings (VERIFIED from source):**
   - **TCVN3-to-Unicode:** Implemented (`Tcvn3Converter.Convert(string)`), character-by-character single-UTF-16-char lookup (`IndexOf`).
   - **VNI-to-Unicode (including two-character VNI sequences):** **NOT implemented** in this repository. Do not invent or assume VNI mapping tables.
   - **Unicode-to-legacy:** **NOT implemented** in this repository.
4. **Font-family detection (`Ribbon1.ConvertLegacyVnTimeRuns`, VERIFIED by source inspection):**
   - Scans `targetRange.Characters` character-by-character to avoid `Font.Name` returning null on mixed-font ranges.
   - Matches any character whose `Font.Name` contains `"VnTime"` (`StringComparison.OrdinalIgnoreCase`), covering `.VnTime`, `.VnTimeH`, `VnTime`, `VnTimeH`, and related `VnTime`-named fonts.
   - **Limitation:** Non-`VnTime` TCVN3 fonts (e.g., `.VnArial`, `.VnCourier`) are not matched; `.VnTimeH` (all-caps TCVN3) receives the same 74-char map without separate uppercase synthesis.
5. **Input edge cases (VERIFIED by `Tcvn3ConverterTests`):**
   - `null` → throws `ArgumentNullException`.
   - `""` → returns `""`.
   - ASCII, digits, punctuation, and non-overlapping Unicode characters → preserved unchanged (`MixedText_ConvertsVietnameseAndPreservesOtherCharacters`, `UnicodeInput_IsPreserved`).

## Verified Word Range, Table & Formatting Invariants

1. **Selection & tables (`Ribbon1.button1_Click`, VERIFIED by source inspection):**
   - Empty selection shows warning and returns without modifying the document.
   - Enumerates `selectedRange.Tables`, clips each cell to `[Math.Max(cellStart, originalStart), Math.Min(cellEnd - 1, originalEnd)]` (preserving end-of-cell markers), and records `selectedCellSpans`.
   - Outside-table paragraphs skip any paragraph overlapping `selectedCellSpans` or inside a table (`wdWithInTable` + `paragraphRange.Tables.Count`, fail-closed on `COMException`) and never replace trailing `\r` paragraph marks.
2. **Formatting touched (`Ribbon1.ConvertLegacyRun`, VERIFIED by source inspection):**
   - Replaces `run.Text` only when `convertedText != sourceText`, then sets `run.Font.Name = "Times New Roman"`.
   - Does **not** explicitly modify `Size`, `Bold`, `Italic`, `Underline`, `Color`, `Spacing`, or `ParagraphFormat`.
   - **Caveat (requires Word Desktop verification):** Assigning `run.Text` across a contiguous `VnTime` run with mixed character emphasis inside that run can cause Word to apply the first character's formatting to the replaced run.
3. **Idempotence & safety (pure converter vs complete Word workflow):**
   - **Pure converter idempotence (verified by NUnit):** `Tcvn3Converter.Convert` preserves standard Unicode Vietnamese input unchanged (`UnicodeInput_IsPreserved`).
   - **Complete Word selection workflow (source inspection + Word Desktop required):** Converted runs have `Font.Name` set to `"Times New Roman"`, so re-running `button1_Click` skips them (`isLegacyFont == false`). However, **idempotence of the pure converter does not prove idempotence of the complete Word selection workflow. Mixed-font runs, partial table selections, nested tables, and repeated execution require Word Desktop verification.**

## Step-by-Step Workflow

1. Read `Tcvn3Converter.cs`, `Ribbon1.cs` (`ConvertLegacyVnTimeRuns`, `ConvertLegacyRun`, `button1_Click`), and `Tcvn3ConverterTests.cs`.
2. Verify any proposed change against the invariants above; stop if a requested encoding/mapping is absent or ambiguous.
3. Update `Tcvn3ConverterTests.cs` for any pure-logic change; never weaken existing 74-pair assertions.
4. Build Debug/Release via `build-vsto` and run NUnit Debug/Release.
5. Specify Word Desktop manual verification cases (`TXT-01`, `TXT-02`, `TXT-03`).

## Constraints

- Never guess or hand-author TCVN3/VNI tables from memory.
- Never replace `\r` paragraph marks or table cell-end markers during conversion.
- Restore `app.ScreenUpdating` in `finally` and release all locally acquired COM wrappers.

## Validation

- `Tcvn3ConverterTests` passes in Debug and Release (pure logic).
- Word Desktop manual verification covers plain text, full/partial table cells, mixed legacy/Unicode selections, and repeated execution.

## Expected Output

Source-cited analysis or minimal change with NUnit results and explicit classification of what was verified by NUnit vs source inspection vs Word Desktop.

## Failure / Stop Conditions

- Requested encoding (e.g., VNI) has no authoritative source table in the repository → stop and ask the Project Owner for an approved reference table.
- Any mapping length mismatch or existing `Tcvn3ConverterTests` regression → stop immediately.
