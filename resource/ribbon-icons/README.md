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
| `signature.svg` | `btnTP_B8`, `btnPP_B8`, `btnKTCN_Tang`, `btnKTCN_Hao`, `btnGiamdoc`, `btnThoDuc`, `btnKhuatDung`, `btnOneRowSign` | Signatory insertion |
| `page-layout.svg` | `btnLayout`, `btnA4ngang`, `btnPageNumber` | Paper orientation, margins and page numbering |
| `report-style.svg` | `btnSetAll`, `btnNormal`, `btnTieuDe`, `btnStyleBCTK`, `btnSetFirgure` | Document standard, title, report styles and figure formatting |

The existing four owner-designed images (`btnConvert.Image`, `btnBnW.Image`, `btnTimes14.Image`, `btnTimes13.Image`) are preserved and are not included in this redesign batch.

## Review boundary

These five files are a style-board draft only. No Ribbon designer, callback, resource key or runtime image assignment has been changed. After the owner approves the visual direction, prepare the remaining individual concepts, raster derivatives and a resource mapping before importing anything into `Ribbon1.resx`.
