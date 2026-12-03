# Ribbon icon concept assets

These are editable SVG concept masters for the next visual pass on the Word VSTO Ribbon.

## Style direction

- 32 × 32 viewBox, transparent backgrounds, no text embedded in runtime icons.
- Consistent 2.0–2.1 px rounded strokes.
- Restrained palette: slate `#20364B`, teal `#087F8C`, amber `#D28A32`.
- Simple document-office metaphors; legible at small Ribbon sizes.
- SVG is the editable source. Do not add these to `Ribbon1.resx` until the owner reviews the style and the assets are rasterized and checked at 16 × 16 and 32 × 32.

## First five representative concepts

| Concept | Candidate controls | Meaning |
|---|---|---|
| `spacing.svg` | `btnSpace1`, `btnSpacing1_15`, `btnSpacingUser`, `btnL0_R0`, `btnL10_R0` | Paragraph spacing and indentation |
| `date-calendar.svg` | `btnHN_DMY`, `btnDMY`, `btnshort_DMY` | Date insertion and date formats |
| `signature.svg` | `btnTP_B8`, `btnPP_B8`, `btnKTCN_Tang`, `btnKTCN_Hao`, `btnGiamdoc`, `btnThoDuc`, `btnKhuatDung` | Signatory insertion |
| `page-layout.svg` | `btnLayout`, `btnA4ngang`, `btnSetAll` | Paper orientation and combined page setup |
| `report-style.svg` | `btnStyleBCTK` | Heading hierarchy and report formatting standard |

The existing four owner-designed images (`btnConvert.Image`, `btnBnW.Image`, `btnTimes14.Image`, `btnTimes13.Image`) are preserved and are not included in this redesign batch.

## Review boundary

These five files are a style-board draft only. No Ribbon designer, callback, resource key or runtime image assignment has been changed. After the owner approves the visual direction, prepare the remaining individual concepts, raster derivatives and a resource mapping before importing anything into `Ribbon1.resx`.


## Ribbon inventory (source-backed)

Inventory extracted from `Ribbon1.Designer.cs`. No `ScreenTipText` or `SuperTip` is currently assigned to these controls. Only the four existing image-backed buttons explicitly set `ControlSize=Large` and `ShowImage=true`; the other 24 have no image assignment or explicit image display setting.

| Group | Control | Current label | Callback | Current image |
|---|---|---|---|---|
| Format | `btnConvert` | Chuyển sang Unicode | `button1_Click` | Existing `btnConvert.Image` |
| Format | `btnBnW` | Chuyển trắng đen | `btnBnW_Click` | Existing `btnBnW.Image` |
| Format | `btnTimes14` | Times 14 | `btnTimes14_Click` | Existing `btnTimes14.Image` |
| Format | `btnTimes13` | Times13 | `btmTimes13_Click` | Existing `btnTimes13.Image` |
| Format | `btnSpace1` | Dãn dòng 1 | `btnSpace1_Click` | Missing |
| Format | `btnSpacing1_15` | Dãn dòng 1,15 | `btnSpacing1_15_Click` | Missing |
| Format | `btnSpacingUser` | Dãn dòng nhập vào (đuôi) | `btnSpacingUser_Click` | Missing |
| Định dạng | `btnL0_R0` | Trái 0 Phải 0 | `btnL0_R0_Click` | Missing |
| Định dạng | `btnL10_R0` | Trái 12,7 Phải 0 | `btnL10_R0_Click` | Missing |
| Ngày tháng | `btnHN_DMY` | HN, ngày tháng năm | `btnHN_DMY_Click` | Missing |
| Ngày tháng | `btnDMY` | Ngày tháng năm | `btnDMY_Click` | Missing |
| Ngày tháng | `btnshort_DMY` | DD/MM/YYYY | `btnshort_DMY_Click` | Missing |
| Các chữ ký | `btnTP_B8` | Anh Tăng (TP) | `btnTP_B8_Click` | Missing |
| Các chữ ký | `btnPP_B8` | Anh Hào (PP) | `btnPP_B8_Click` | Missing |
| Các chữ ký | `btnKTCN_Tang` | Anh Tăng (KTCN) | `btnKTCN_Tang_Click` | Missing |
| Các chữ ký | `btnKTCN_Hao` | Anh Hào (KTCN) | `btnKTCN_Hao_Click` | Missing |
| Các chữ ký | `btnGiamdoc` | Giám đốc | `btnGiamdoc_Click` | Missing |
| Các chữ ký | `btnThoDuc` | TT Đức | `btnThoDuc_Click` | Missing |
| Các chữ ký | `btnKhuatDung` | TT K. Dũng | `btnKhuatDung_Click` | Missing |
| Bố cục | `btnLayout` | A4 đứng | `btnLayout_Click` | Missing |
| Bố cục | `btnPageNumber` | Số trang | `btnPageNumber_Click` | Missing |
| Bố cục | `btnA4ngang` | A4 ngang | `btnA4ngang_Click` | Missing |
| Bố cục | `btnSetAll` | Set All | `btnSetAll_Click` | Missing |
| Bố cục | `btnOneRowSign` | tbl 1 row | `btnOneRowSign_Click` | Missing |
| Bố cục | `btnNormal` | Normal | `btnNormal_Click` | Missing |
| Bố cục | `btnTieuDe` | Tiêu đề | `btnTieuDe_Click` | Missing |
| Bố cục | `btnStyleBCTK` | StyleBCTK | `btnStyleBCTK_Click` | Missing |
| Bố cục | `btnSetFirgure` | Cài firgure | `btnSetFirgure_Click` | Missing |

The callback mapping above is authoritative even where legacy control labels are abbreviated or misspelled. Do not rename controls or callbacks during icon work.


Additional controls intentionally need their own semantic concepts in the next batch: `btnPageNumber` (page number), `btnOneRowSign` (two-cell signature table), `btnNormal` (reset character spacing), `btnTieuDe` (official document title) and `btnSetFirgure` (figure/table caption and list workflow). `btnSetAll` shares the page-setup concept but should have a distinct composite variation if the style is approved.
