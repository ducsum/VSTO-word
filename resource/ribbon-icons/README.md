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

The seven signatory controls intentionally share one recognizable signature symbol; their button captions distinguish the individual roles. The three date controls use related calendar symbols with distinct visual density.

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

## Import / QA boundary

This commit adds editable artwork and mapping only. It does **not** change `Ribbon1.Designer.cs`, `Ribbon1.resx`, callback code, or runtime image assignment.

Before runtime import:
1. Rasterize the 32 × 32 masters to 16 × 16 PNG assets using high-quality downsampling.
2. Inspect every result at actual 16 × 16 size against Word's Bold / Italic / Underline controls.
3. Check transparent edges, stroke clarity, contrast, and visual consistency on the Word Ribbon.
4. Add resources and assign images while keeping the 24 controls at normal/small size with image display enabled.
5. Preserve the four existing images and all control names/callbacks.

No build, NUnit, or Word Desktop test is claimed by this artwork-only change.
