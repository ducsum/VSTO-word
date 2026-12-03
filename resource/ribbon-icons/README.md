# Ribbon icon concept assets

Editable SVG masters for the Word VSTO Ribbon icon set.

## Visual and display specification

- Every master uses a 32 × 32 viewBox with a transparent outer background.
- Runtime target: **16 × 16 px**, matching the visual footprint of Word's built-in Bold / Italic / Underline controls.
- The larger 32 × 32 vector master is retained for clean downsampling and future high-DPI variants; it does **not** mean the Ribbon button should be displayed as a large control.
- Consistent rounded strokes (generally 1.5–2 px), slate `#20364B`, teal `#087F8C`, and amber `#D28A32`.
- No baked-in text in runtime icon artwork. Button labels remain the source of wording.
- Use normal/small Ribbon control sizing with image visible; do not enlarge the button just because its source master is 32 × 32.

## Complete mapping for the 24 previously unillustrated buttons

| Control | Proposed icon | Meaning |
|---|---|---|
| `btnSpace1` | `icons/spacing-1.svg` | Single line spacing |
| `btnSpacing1_15` | `icons/spacing-115.svg` | Slightly expanded line spacing |
| `btnSpacingUser` | `icons/spacing-custom.svg` | User-defined spacing |
| `btnL0_R0` | `icons/indent-zero.svg` | No left/right paragraph indent |
| `btnL10_R0` | `icons/indent-left.svg` | Left paragraph indent |
| `btnHN_DMY` | `icons/date-official.svg` | Official place/date line |
| `btnDMY` | `icons/date-long.svg` | Long date format |
| `btnshort_DMY` | `icons/date-short.svg` | Compact numeric date |
| `btnTP_B8` | `concepts/signature.svg` | Signatory / signature |
| `btnPP_B8` | `concepts/signature.svg` | Signatory / signature |
| `btnKTCN_Tang` | `concepts/signature.svg` | Signatory / signature |
| `btnKTCN_Hao` | `concepts/signature.svg` | Signatory / signature |
| `btnGiamdoc` | `concepts/signature.svg` | Signatory / signature |
| `btnThoDuc` | `concepts/signature.svg` | Signatory / signature |
| `btnKhuatDung` | `concepts/signature.svg` | Signatory / signature |
| `btnLayout` | `icons/page-portrait.svg` | Portrait page |
| `btnPageNumber` | `icons/page-number.svg` | Page numbering |
| `btnA4ngang` | `icons/page-landscape.svg` | Landscape page |
| `btnSetAll` | `icons/page-setup-all.svg` | Apply combined page setup |
| `btnOneRowSign` | `icons/signature-table.svg` | One-row signature table |
| `btnNormal` | `icons/normal-reset.svg` | Reset to Normal character formatting |
| `btnTieuDe` | `icons/document-title.svg` | Official document title |
| `btnStyleBCTK` | `concepts/report-style.svg` | Report style / heading hierarchy |
| `btnSetFirgure` | `icons/figure-caption.svg` | Figure/table caption workflow |
| `btnCreateToc` | `icons/table-of-contents.svg` | Create/update native Word TOC |

Signatory controls use role-specific pictograms: department head, deputy department head, director, deputy technical director, and deputy production director. The duplicate B8/KTCN buttons for the same role reuse the corresponding role icon. The three date controls use related calendar symbols with distinct visual density.

## Existing images preserved

The four owner-designed images are unchanged and excluded from this redesign:
- `btnConvert.Image`
- `btnBnW.Image`
- `btnTimes14.Image`
- `btnTimes13.Image`

## Source concepts

The original representative concept files remain in `concepts/`:
- `spacing.svg`
- `date-calendar.svg`
- `signature.svg`
- `page-layout.svg`
- `report-style.svg`

The additional button-specific masters are in `icons/`.

## Runtime integration

The icon set is now integrated into the Word VSTO Ribbon:
- 24 previously unillustrated buttons have image assignments.
- The seven signatory controls receive five distinct role pictograms at Ribbon load; duplicate controls for the same person/role reuse the corresponding icon.
- Role pictograms are drawn as 24 × 24 px runtime bitmaps to provide a fuller glyph while retaining regular Ribbon control sizing.
- The newly added TOC button has its own table-of-contents icon.
- The four existing owner-designed images remain unchanged.
- All new icons are embedded as 16 × 16 PNG resources in `Ribbon1.resx`, rasterized from the editable 32 × 32 SVG masters.
- New image-bearing controls use the normal/small Ribbon size; no existing control size was enlarged.

The runtime resource keys follow the Ribbon control names (for example, `btnSpace1.Image`); the shared signatory resource is `signature.Image`.

## QA

On Windows with Word Desktop:
1. Rebuild the full VSTO solution in Debug and Release.
2. Confirm all icons load with no missing-resource or Ribbon initialization errors.
3. Compare the new icons at actual Ribbon size with Word's Bold / Italic / Underline controls.
4. Confirm the four pre-existing icons are unchanged.
5. Test each new button callback, including the native TOC create/update action.
6. Check at 100%, 125%, and 150% Windows display scaling.

No Word Desktop visual verification is claimed until the owner tests the updated build.
