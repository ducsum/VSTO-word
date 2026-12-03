# COM Lifetime Hardening – PR-04

## Scope of this increment

This is a focused ownership-correction pass, not a repository-wide COM rewrite. It addresses two concrete RCW lifetime hazards found during the post-PR-03 audit.

### 1. FigureCaptionHelper.HasPrecedingHeading1

Range.get_Style() returns object through Office Interop. The previous implementation released the value only when it successfully cast to Word.Style. If Word returned a different COM-backed value, that locally acquired RCW could be left unreleased.

The updated code retains the raw returned object and releases it when Marshal.IsComObject is true. It does not release a managed value and does not separately release the cast alias, avoiding double release.

### 2. TieuDeHelper.CreateTieuDe

The workflow released its first local currentSelectionRange, then immediately assigned a refreshed selection.Range to the same variable. If obtaining the refreshed range threw, the outer finally could attempt to release the already-released RCW again.

The updated code sets the variable to null immediately after release and before reacquiring the range. This preserves the existing selection and insertion behavior while making exceptional cleanup safe.

## Ownership rules preserved

- Globals.ThisAddIn.Application, Application.ActiveDocument, and Application.Selection are host-owned and are not released by these helpers.
- Locally acquired Range, Style, collection, and other child RCWs are released by the code path that owns them.
- No blanket FinalReleaseComObject was introduced.
- No formatting, caption numbering, selection, insertion, or title-layout behavior was intentionally changed.

## Audit observations carried forward

- OneRowSignHelper already scopes its locally acquired Sections, Section, PageSetup, Range, Table, Columns, Column, Borders, Cell, Font and ParagraphFormat wrappers in finally; host-owned Application/Document/Selection remain untouched.
- FontSpacingHelper already releases its local Range, Paragraphs, Paragraph and Font wrappers in finally.
- CaptionWorkflowHelper already releases the locally created cross-reference Range and the local TableOfFigures/Range/Font/Style wrappers in its workflows.
- StyleBCTKHelper has explicit release paths for the traversed story, table, image, shape, header/footer and style wrappers. Its broad traversal and failure behavior warrant a separate focused review; this PR does not alter document-wide style normalization.
- TieuDeHelper remains a large layout-sensitive workflow. This increment fixes only the identified double-release window; it is not a claim that every COM ownership site in the file has been exhaustively proven.

## Validation boundary

The Project Owner will run the Windows build and NUnit suite after pull. These changes require Word Desktop smoke testing as well, especially:
- Create title with a collapsed cursor and with a non-empty selection.
- Exercise title creation when Word cannot provide a refreshed Selection.Range, if a safe reproducible failure can be arranged.
- Insert a figure/table caption in a document with and without a preceding Heading 1.
- Repeat these operations and confirm Word remains responsive and closes normally.

NUnit does not prove Word COM lifetime behavior.
