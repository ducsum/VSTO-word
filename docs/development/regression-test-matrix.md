# Word Add-in Regression Test Matrix

Run on a disposable copy of each DOCX. Record Word version/build, Office bitness, Windows display scaling, document page size/margins, and exact button sequence.

| ID | Scenario | Features | Expected result |
|---|---|---|---|
| DOC-01 | New blank document | Title, signatures, One Row Sign, Style BCTK, captions | No exceptions; expected structure inserted once |
| DOC-02 | Existing body text; cursor at paragraph start/middle/end | Title, signatures, One Row Sign | Existing text preserved; insertion point behavior is deterministic |
| DOC-03 | Non-empty selected text | Signatures, One Row Sign, title | Signature buttons replace the selected text; One Row Sign preserves selected text and inserts its table at the approved insertion point; title insertion remains deterministic |
| DOC-04 | Existing 2x2 and multi-column tables | Title, signatures, One Row Sign, captions | No invalid-range exception or unintended nested table |
| DOC-05 | Mixed formatting within one table cell | Signatures | Title and name are consistently formatted within their own segments (13 pt title, 14 pt name by default); paragraph alignment and five blank paragraphs are preserved |
| DOC-06 | Long document (100–500 pages), multiple Heading 1–6 | Style BCTK, TOC, captions | Navigation Pane hierarchy and TOC are correct; numbering stable |
| DOC-07 | Heading numbering already exists | Style BCTK | No unexpected renumbering or duplicate list definitions |
| DOC-08 | Repeated Style BCTK invocation (1, 2, 5 times) | Style BCTK | No duplicate numbering templates or formatting drift |
| DOC-09 | Figures/tables across multiple chapters | Captions, lists, cross-references | Chapter-based numbering, lists and links update correctly |
| DOC-10 | Insert/delete/move figure or table | Captions, cross-references | SEQ/cross-reference fields update without stale hard-coded numbers |
| DOC-13 | Apply Style BCTK, inspect Firgure_image and Firgure_table, then insert new captions | Report styles, captions | Existing and newly inserted captions use identical Times New Roman 13 pt, italic, alignment, paragraph spacing and color settings from the Style BCTK definitions; a period appears immediately after the SEQ number and before the caption description (for example, “Hình 1.1. Nội dung”), without adding punctuation to cross-references |
| TXT-01 | Select normal body text and convert TCVN3 to Unicode | Unicode conversion | Text converts correctly; paragraph/body formatting path remains unchanged |
| TXT-02 | Select an entire table or multiple table cells and convert TCVN3 to Unicode | Unicode conversion | Each cell is converted independently; row/column count, cell boundaries, merged cells and table structure remain unchanged; Times New Roman is applied to converted cell content |
| TXT-03 | Select text within a single table cell and convert TCVN3 to Unicode | Unicode conversion | Only the containing selected cell is processed; end-of-cell marker remains intact and content does not move into another cell |
| DOC-13A | Insert captions in a document without either custom caption style | Captions | Caption helper creates/applies the exact same shared Style BCTK specification; no generic Word Caption fallback formatting remains |
| DOC-14 | Insert caption in a document without Firgure_image/Firgure_table custom styles | Captions | Helper creates the missing paragraph style and insertion succeeds without changing unrelated styles |
| DOC-14A | Insert caption where no Heading 1 precedes the insertion point | Captions | Caption uses simple Arabic sequence without chapter prefix; no STYLEREF error text appears |
| DOC-14B | Insert Hình/Bảng caption, then run Style BCTK and update fields repeatedly | Captions, Style BCTK | The period-space separator after the SEQ number remains visible and outside the SEQ field after every style application and field update; expected text: “Hình 1.1. Nội dung” |
| DOC-15 | Insert Hình/Bảng caption, then change chapter/order and update fields | Captions | Native SEQ fields retain Heading 1 chapter prefix and Arabic sequence; number updates after field refresh |
| DOC-16 | Generate List of Figures and List of Tables at a collapsed insertion point; repeat with and without an existing TOC | Captions, lists, styles | Separate native tables-of-figures include only the matching Vietnamese label, page numbers and hyperlinks; copy only font/character formatting (font name, size, bold/italic, underline, color and related character attributes) from TOC 1 when a TOC exists, otherwise Normal; preserve Word-generated paragraph layout, dot leaders, tab stops, right-aligned page numbers and indentation |
| DOC-17 | Insert cross-reference to first/middle/last Hình or Bảng caption | Captions, cross-references | Selected display item maps to its 1-based ordinal in the Word cross-reference list; Word-native REF-style cross-reference is inserted as a hyperlink; label+number and entire-caption modes resolve to the selected target; no punctuation is added automatically to the reference |
| DOC-18 | Delete or move a caption target, then update fields and follow cross-reference | Captions, lists, cross-references | Caption numbering/list entries/page numbers refresh; references remain field-based and navigate to the target or show an explicit broken-reference state |
| DOC-11 | Multiple sections, different first page, linked headers/footers | Page numbering, Style BCTK | Explicitly verified numbering policy; no silent policy override |
| DOC-12 | Protected/read-only document | All modifying features | Clear actionable error; no partial destructive modification |
| DOC-21 | DPI 100%, 125%, 150%, Word zoom 80%, 100%, 150% | Title | Line placement/length and table layout remain stable |
| DOC-22 | Repeated feature use in one Word session | All | No progressive slowdown, orphan WINWORD process, or formatting drift |
| DOC-25 | Black/White, Times New Roman 14 and Times New Roman 13 on ordinary text, editable Shape text and mixed text/non-text Shape selections | Ribbon formatting | Main selected text is formatted; supported Shape text is formatted; unsupported Shapes are skipped without stopping other Shapes; ScreenUpdating and cursor state are restored after failures |
| DOC-24 | Character Spacing Normal with selected text and collapsed cursor | Typography | A non-empty selection is formatted only within the selection; a collapsed cursor formats only its containing paragraph (excluding the paragraph mark); unrelated character formatting is preserved |
| DOC-23 | Underline Shape creation/positioning failure during title generation | Title | Actionable error identifies the underline operation; any partial Shape is removed; the partial title table is selected for manual repair; no false success message appears |

| DOC-19 | One Row Sign with collapsed cursor and non-empty text selection | One Row Sign | Table remains 1x2, equal-width and borderless; selected text is not deleted; cursor ends in cell 2; formatting remains TNR 13 bold |
| DOC-20 | Page numbering in a multi-section document with Different First Page | Page Number, Style BCTK | Primary header is centered with PAGE field in TNR 13; each section restarts at 1 and first-page header behavior is preserved; explicitly record interaction with Style BCTK continuous numbering |
| DOC-26 | Select a word, sentence, and multi-paragraph range before each signature button | Signatures | Selected content is replaced by the inserted signature; no selected text remains; collapsed-caret insertion still inserts at the caret |
| DOC-27 | Insert TT Đức and TT K. Dũng signatures | Signatures | Every character in both title lines and rank/name line is bold; rank text such as “Đại tá” is not partially unbolded; title/name font sizes and five blank paragraphs remain correct |
| DOC-28 | Create document title on A4 portrait and supported narrower page layouts | Document title | On a page with at least 160 mm usable width, table width is 160 mm with 79.5 mm left column and 80.5 mm right column; on narrower layouts, both columns scale proportionally to available text width without overflow |
| DOC-29 | Create TOC with Heading 1–6, then modify headings and page flow and press the TOC button again | TOC | First invocation creates a native Word TOC with right-aligned page numbers, dot leaders and hyperlinks; subsequent invocation updates existing TOC(s) without inserting duplicates; only Heading 1–6 are included |
| DOC-30 | Inspect all Ribbon groups at 100%, 125% and 150% Windows scaling | Ribbon icons | All 24 previously unillustrated buttons and the new TOC button display their intended 16 × 16 images at normal control size; the four pre-existing large images remain unchanged; no missing-resource errors appear |
| DOC-31 | Inspect signature controls in each Ribbon group at 100%, 125% and 150% Windows scaling | Signature icons | Director, deputy technical director (TT Đức), deputy production director (K. Dũng), department head (Tăng) and deputy department head (Hào) are visually distinguishable; duplicate controls for the same role use the same role pictogram; no resource or initialization errors appear |
| DOC-32 | Create title on a page with at least 160 mm usable text width; inspect both underline shapes | Document title | Table measures 160 mm total with 79.5/80.5 mm columns; underlines sit ~0.5 mm below text; `MottoUnderlineWidthAdjustment = 1.0f` fits `Độc lập - Tự do - Hạnh phúc` and `UnitUnderlineWidthAdjustment = 0.58f * (2f/3f)` fits the unit line |
| DOC-33 | Create unit title (`Tiêu đề đơn vị`) on A4/A5 across 24" and 19" monitors | Unit title, multi-monitor | Left cell `(1,1)` has exactly 2 lines (`NHÀ MÁY Z199` regular TNR 13 + `PHÒNG KTCN` bold TNR 13, centered), underline anchored to paragraph 2 (`PHÒNG KTCN`), lower-left cell `(2,1)` empty (no `Số:`/`V/v`), right date line retained, identical underline proportions after dragging Word between monitors |
| DOC-34 | Click `Nơi nhận` at empty cursor and with non-empty text selection | Nơi nhận | Inserts 4 paragraphs (`Nơi nhận:` 12 B+I, `- Như trên;` 11 R, `- Lưu: VT, B8. Đ02.` 11 R, `M` 14 B), Left-aligned, 1.15 spacing, literal hyphens (not bullets), replaces selected text when non-empty, preserves surrounding text, cursor finishes right after `M` |
| DOC-35 | Click `StyleBCTK` on document with Normal, Heading 1–6, tables, pictures, captions, lists, TOC, and pre-existing direct pagination overrides | StyleBCTK pagination & 9-level list | Paragraph > Line and Page Breaks has `Widow/Orphan`, `Keep with next`, `Keep lines together` unchecked on all BCTK-managed paragraphs; Define New Multilevel List shows Level 1 `Aligned at = 0 mm` / `Text indent at = 0 mm` and Levels 2–9 `Aligned at = 12.7 mm` / `Text indent at = 0 mm`; TOC and `Normal.dotm` unchanged |
| DOC-36 | Close all Word documents while keeping Word open; click `Tiêu đề`, `Tiêu đề đơn vị`, `StyleBCTK`, `A4 đứng/ngang`, `Tạo / cập nhật` | Entry-point guards (PR #16) | Each button shows concise Vietnamese warning (`Vui lòng mở một tài liệu Word trước.`) with no unhandled exception or stack trace |

## Required evidence per run
- Screenshot before/after for layout-sensitive cases.
- DOCX copy before and after.
- Exact button sequence and cursor/selection location.
- Error dialog text and operation stage if a failure occurs.
- Build configuration and build output; do not report only “build succeeded”.

## Automated Stage 1 coverage vs Manual Stage 2 vs Not-Yet-Implemented

- **NUnit-automated (Stage 1, pure .NET logic only — no Word COM):** `Tcvn3ConverterTests`, `MeasurementConverterTests`, `DateTextFormatterTests`, `ParagraphSpacingValueParserTests`, `TwoLineSignatureLayoutTests`, `UnderlineLayoutCalculatorTests`, `DocumentTitleHeaderSpecTests`, `NoiNhanSpecTests`, `StyleBCTKPaginationOptionsTests`, `StyleBCTKMultilevelLayoutTests`, `DiagnosticLoggerTests` (136 tests after removing the duplicate root `UnderlineLayoutCalculatorTests.cs` in PR #17).
- **Manual Word Desktop (Stage 2):** All `DOC-*` and `TXT-*` rows above, including Ribbon load smoke check after `Ribbon2` removal.
- **Not yet automated:** `Captions/` pure numbering/formatting logic, `FontSpacingHelper`, `TOC`/`Grayscale`/`PageSetup` inline `Ribbon1.cs` logic, and any Word-hosted COM integration harness.

## Current execution status
Word Desktop scenarios remain acceptance criteria for owner-side validation unless explicitly confirmed in the conversation. NUnit results must not be treated as evidence that the add-in works inside live Word Desktop.