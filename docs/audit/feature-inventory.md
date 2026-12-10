# Feature Inventory and Regression Baseline

This inventory reflects controls and call paths visible in the committed Ribbon designer/code and helper methods. It is not a claim that every operation has passed runtime testing.

## 1. Ribbon controls and observed behavior

| Ribbon control / callback | Visible behavior / call target | Main source |
|---|---|---|
| Chuyển sang Unicode / `button1_Click` | Convert selected text using TCVN3 mapping; set Times New Roman | `Ribbon1.cs` |
| Chuyển trắng đen / `btnBnW_Click` | Set selected range text color automatic, remove highlight, set shading automatic; attempt selected Shape text frames | `Ribbon1.cs` |
| Times 14 / `btnTimes14_Click` | Set Times New Roman 14 on selected range and supported selected shape text | `Ribbon1.cs` |
| Times 13 / `btmTimes13_Click` | Set Times New Roman 13 on selected range and supported selected shape text | `Ribbon1.cs` |
| Dãn dòng 1 | Single line spacing; before/after 1 pt | `Ribbon1.cs` |
| Dãn dòng 1,15 | Multiple spacing; passes 1.15 × 12 pt; before 2 pt, after 1 pt | `Ribbon1.cs` |
| Dãn dòng nhập vào | Accepts 1–2 digit suffix and maps it to 1.xx; applies multiple spacing | `Ribbon1.cs` |
| Trái 0 Phải 0 | Sets left/right/first-line indent to zero | `Ribbon1.cs`, `Helper.cs` |
| Trái 12,7 Phải 0 | Sets first-line indent to 12.7 mm | `Ribbon1.cs`, `Helper.cs` |
| HN, ngày tháng năm | Inserts italic date text with Hanoi prefix | `Ribbon1.cs`, `Helper.cs` |
| Ngày tháng năm | Inserts italic date text | `Ribbon1.cs`, `Helper.cs` |
| DD/MM/YYYY | Inserts numeric date text | `Ribbon1.cs`, `Helper.cs` |
| Seven signature buttons | Inserts configured title/name strings using `InsertTwoLineSignature` | `Ribbon1.cs`, `Helper.cs` |
| TT Đức / `btnThoDuc_Click` | Inserts configured signature text for TT Đức | `Ribbon1.cs`, `Helper.cs` |
| TT K. Dũng / `btnKhuatDung_Click` | Inserts configured signature text for TT K. Dũng | `Ribbon1.cs`, `Helper.cs` |
| A4 đứng | Applies A4 portrait and margins to sections covered by selection | `Ribbon1.cs`, `Helper.cs` |
| Số trang | Inserts PAGE field in primary header; restarts numbering by section and enables Different First Page | `Ribbon1.cs`, `Helper.cs` |
| A4 ngang | Applies A4 landscape to selected sections | `Ribbon1.cs`, `Helper.cs` |
| Set All | Sets A4 portrait margins then inserts top-center page numbers | `Ribbon1.cs`, `Helper.cs` |
| tbl 1 row | Creates 1-row, 2-column borderless signature table | `Ribbon1.cs`, `OneRowSignHelper.cs` |
| Normal | Resets character spacing to normal (`FontSpacingHelper.SetNormalCharacterSpacing`) | `Ribbon1.cs`, `Helper/FontSpacingHelper.cs` |
| Tiêu đề / `btnTieuDe_Click` | Creates 2×2 official header table (`TỔNG CỤC CÔNG NGHIỆP QUỐC PHÒNG` / `NHÀ MÁY Z199`), `Số:` + `V/v`, Vietnamese date, and monitor-independent underline Shapes (`UnitUnderlineWidthAdjustment = 0.58f * (2f/3f)`, `MottoUnderlineWidthAdjustment = 1.0f`) | `Ribbon1.cs`, `Features/DocumentTitle/TieuDeHelper.cs`, `DocumentTitleHeaderSpec.cs`, `UnderlineLayoutCalculator.cs` |
| Tiêu đề đơn vị / `btnTieuDeDonVi_Click` | Creates 2×2 unit header table with 2 left lines (`NHÀ MÁY Z199` regular, `PHÒNG KTCN` bold with underline anchored to paragraph 2), no `Số:`/`V/v` in lower-left cell, retaining right-side date line | `Ribbon1.cs`, `Features/DocumentTitle/TieuDeHelper.cs`, `DocumentTitleHeaderSpec.cs` |
| Nơi nhận / `btnNoiNhan_Click` | Inserts 4-paragraph recipient block (`Nơi nhận:`, `- Như trên;`, `- Lưu: VT, B8. Đ02.`, `M`) with Left alignment, 1.15 spacing, literal hyphens, replacing non-empty selection or inserting at empty cursor, cursor after `M` | `Ribbon1.cs`, `Features/NoiNhan/NoiNhanHelper.cs`, `NoiNhanSpec.cs` |
| StyleBCTK / `btnStyleBCTK_Click` | Configures 15 document-local report styles (`Normal`, `Heading_font`, `Heading 1–6`, `Table_heading`, `table_normal`, `image_normal`, `Firgure_table`, `Firgure_image`, `list a/-/+`), disables `WidowControl`/`KeepWithNext`/`KeepTogether` (0) on styles and BCTK-managed paragraphs, sets 9-level multilevel list alignment (Level 1 `0 mm` / Levels 2–9 `12.7 mm`, all `TextPosition = 0 mm`), continuous page numbering, and `DiagnosticLogger` error reporting | `Ribbon1.cs`, `Features/ReportStyles/StyleBCTKHelper.cs`, `StyleBCTKPaginationOptions.cs`, `StyleBCTKMultilevelLayout.cs` |
| Cài firgure / `btnSetFirgure_Click` | Opens native caption insertion (`Hình`/`Bảng`), List of Figures, List of Tables, and hyperlink cross-reference workflow | `Ribbon1.cs`, `Features/Captions/CaptionWorkflowHelper.cs`, `FigureCaptionHelper.cs` |
| Tạo / cập nhật / `btnCreateToc_Click` | Creates or updates native Word TOC (Heading 1–6, right-aligned page numbers, dot leaders, hyperlinks) with active-document/selection guards and `DiagnosticLogger` | `Ribbon1.cs`, `Helper/ActiveDocumentGuard.cs` |

**Inventory note (updated through PR #16):** `Ribbon1.Designer.cs` declares **31 button controls** (including 7 signature controls, `btnTieuDeDonVi`, `btnNoiNhan`, and `btnCreateToc`). Entry-point active-document and selection guards (`ActiveDocumentGuard`) and `DiagnosticLogger` reporting are implemented across `TieuDeHelper`, `StyleBCTKHelper`, `ApplyPageSetupToSelection`, and `btnCreateToc_Click`. Callback mapping should be rechecked in the generated designer and Ribbon event code before changing labels or grouping.

## 2. High-risk regression areas

| Area | Why it is sensitive | Required assertions |
|---|---|---|
| TCVN3 conversion | Character map must preserve every intended Vietnamese glyph and non-TCVN3 content | Exact mapping, mixed strings, empty/null, Unicode input unchanged |
| Heading numbering | Linked multilevel list and style settings can alter numbering, outline and indents | Heading 1–6 format, reset rules, Arabic/Roman mix, restart behavior |
| Page numbering | Two helper paths have different semantics: restart each section vs continuous | Primary/first/even header/footer, section links, field result |
| Administrative title | Uses tables, multiple paragraphs, shapes anchored to text and screen geometry | Cell dimensions, alignment, line placement, DPI scaling, existing content |
| Captions | Native SEQ/STYLEREF fields, chapter numbering and caption styles | Hình/Bảng label, Heading 1 chapter number, separator, position, update fields |
| Signature table/text | Table insertion and fixed whitespace are layout-sensitive | No accidental text deletion/duplication, 1x2 widths, borderless, caret position |
| Shape text formatting | ShapeRange support varies by selection context | Shapes with/without text, mixed selection, grouped/anchored shapes |

## 3. Test document set

Create sanitized copies of:
1. Blank document.
2. 1-page and 10-page normal text.
3. Existing report with Heading 1–6 and multilevel numbering.
4. Multi-section document with different first page and linked/unlinked headers.
5. Document with tables, figures, text boxes and floating shapes.
6. Protected/read-only document.
7. Existing document containing both legacy TCVN3 and Unicode text.

Preserve before/after DOCX copies and screenshots for layout-sensitive features.
