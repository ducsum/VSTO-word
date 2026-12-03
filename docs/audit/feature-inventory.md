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
| Normal | Applies/configures normal style/formatting (callback delegates to helper) | `Ribbon1.cs`, `StyleBCTKHelper.cs` / helper path to verify |
| Tiêu đề | Creates formatted administrative heading table and underline shapes | `Ribbon1.cs`, `TieuDeHelper.cs` |
| StyleBCTK | Configures Heading 1–6, report/table/caption styles, list styles and continuous page numbering | `Ribbon1.cs`, `StyleBCTKHelper.cs` |
| Cài firgure | Inserts figure or table caption using native Word caption fields | `Ribbon1.cs`, `FigureCaptionHelper.cs` |
| Caption workflow menu | Opens native caption insertion, List of Figures, List of Tables, and hyperlink cross-reference actions (label+number or entire caption) | `Ribbon1.cs`, `CaptionWorkflowHelper.cs`, `FigureCaptionHelper.cs` |

**Inventory caveat:** the designer has 28 button controls, including 7 signature controls. Callback mapping should be rechecked in the generated designer and Ribbon event code before changing labels or grouping. The visible controls are not proof that every handler is used in production.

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
