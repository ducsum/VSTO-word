using System;
using System.Drawing;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using WordFontConverterAddin.Diagnostics;
using Word = Microsoft.Office.Interop.Word;
using Office = Microsoft.Office.Core;

namespace WordFontConverterAddin.Features.ReportStyles
{
    public static class StyleBCTKHelper
    {
        private const string FONT_NAME = "Times New Roman";
        private const float FONT_SIZE = 14f;
        private const float CAPTION_FONT_SIZE = 13f;
        private const float MM_TO_POINT = 72f / 25.4f;
        private const float INDENT_MM = 12.7f;
        private const float BODY_BEFORE = 2f;
        private const float BODY_AFTER = 1f;
        private const float TABLE_BEFORE = 1f;
        private const float TABLE_AFTER = 1f;

        public static void CreateOrUpdateStyles()
        {
            Word.Document document = null;
            var ownedStyles = new List<Word.Style>();
            string currentStep = "Khởi tạo";

            try
            {
                Word.Application app = Globals.ThisAddIn.Application;
                if (!TryGetActiveDocument(app, out document))
                {
                    System.Windows.Forms.MessageBox.Show(
                        DiagnosticLogger.MissingDocumentWarningMessage,
                        "Style BCTK",
                        System.Windows.Forms.MessageBoxButtons.OK,
                        System.Windows.Forms.MessageBoxIcon.Warning);
                    return;
                }

                // Finalize Normal first; derived styles inherit from it before overrides.
                currentStep = "Cấu hình Normal (style gốc)";
                Word.Style normal = TrackStyle(ownedStyles, GetBuiltinStyle(document, Word.WdBuiltinStyle.wdStyleNormal));
                normal.AutomaticallyUpdate = false;
                ConfigureStyle(normal, FONT_SIZE, false, false,
                    Word.WdParagraphAlignment.wdAlignParagraphJustify,
                    INDENT_MM, 0, BODY_BEFORE, BODY_AFTER, 1.15f,
                    Word.WdOutlineLevel.wdOutlineLevelBodyText, app);

                currentStep = "Cấu hình Heading_font";
                Word.Style headingFont = TrackStyle(ownedStyles, GetOrCreateStyle(document, "Heading_font"));
                SetBaseStyle(headingFont, normal);
                ConfigureStyle(headingFont, FONT_SIZE, true, false,
                    Word.WdParagraphAlignment.wdAlignParagraphCenter,
                    0, 0, BODY_BEFORE, BODY_AFTER, 1.15f,
                    Word.WdOutlineLevel.wdOutlineLevelBodyText, app);

                currentStep = "Cấu hình Heading 1-6";
                Word.Style heading1 = TrackStyle(ownedStyles, GetBuiltinStyle(document, Word.WdBuiltinStyle.wdStyleHeading1));
                SetBaseStyle(heading1, normal);
                Word.Style heading2 = TrackStyle(ownedStyles, GetBuiltinStyle(document, Word.WdBuiltinStyle.wdStyleHeading2));
                SetBaseStyle(heading2, normal);
                Word.Style heading3 = TrackStyle(ownedStyles, GetBuiltinStyle(document, Word.WdBuiltinStyle.wdStyleHeading3));
                SetBaseStyle(heading3, normal);
                Word.Style heading4 = TrackStyle(ownedStyles, GetBuiltinStyle(document, Word.WdBuiltinStyle.wdStyleHeading4));
                SetBaseStyle(heading4, normal);
                Word.Style heading5 = TrackStyle(ownedStyles, GetBuiltinStyle(document, Word.WdBuiltinStyle.wdStyleHeading5));
                SetBaseStyle(heading5, normal);
                Word.Style heading6 = TrackStyle(ownedStyles, GetBuiltinStyle(document, Word.WdBuiltinStyle.wdStyleHeading6));
                SetBaseStyle(heading6, normal);

                // Indentation is set here; list numbering positions are configured separately.
                ConfigureStyle(heading1, FONT_SIZE, true, false,
                    Word.WdParagraphAlignment.wdAlignParagraphCenter,
                    0, 0, BODY_BEFORE, BODY_AFTER, 1.15f,
                    Word.WdOutlineLevel.wdOutlineLevel1, app);

                ConfigureStyle(heading2, FONT_SIZE, true, false,
                    Word.WdParagraphAlignment.wdAlignParagraphJustify,
                    INDENT_MM, 0, BODY_BEFORE, BODY_AFTER, 1.15f,
                    Word.WdOutlineLevel.wdOutlineLevel2, app);

                // Display Heading 1 and Heading 2 in all capitals.
                SetStyleAllCaps(heading1, -1);
                SetStyleAllCaps(heading2, -1);

                ConfigureStyle(heading3, FONT_SIZE, true, false,
                    Word.WdParagraphAlignment.wdAlignParagraphJustify,
                    INDENT_MM, 0, BODY_BEFORE, BODY_AFTER, 1.15f,
                    Word.WdOutlineLevel.wdOutlineLevel3, app);

                ConfigureStyle(heading4, FONT_SIZE, false, false,
                    Word.WdParagraphAlignment.wdAlignParagraphJustify,
                    INDENT_MM, 0, BODY_BEFORE, BODY_AFTER, 1.15f,
                    Word.WdOutlineLevel.wdOutlineLevel4, app);

                ConfigureStyle(heading5, FONT_SIZE, false, false,
                    Word.WdParagraphAlignment.wdAlignParagraphJustify,
                    INDENT_MM, 0, BODY_BEFORE, BODY_AFTER, 1.15f,
                    Word.WdOutlineLevel.wdOutlineLevel5, app);

                ConfigureStyle(heading6, FONT_SIZE, false, false,
                    Word.WdParagraphAlignment.wdAlignParagraphJustify,
                    INDENT_MM, 0, BODY_BEFORE, BODY_AFTER, 1.15f,
                    Word.WdOutlineLevel.wdOutlineLevel6, app);

                currentStep = "Cấu hình Table_heading";
                Word.Style tableHeading = TrackStyle(ownedStyles, GetOrCreateStyle(document, "Table_heading"));
                SetBaseStyle(tableHeading, normal);
                ConfigureStyle(tableHeading, FONT_SIZE, true, false,
                    Word.WdParagraphAlignment.wdAlignParagraphCenter,
                    0, 0, TABLE_BEFORE, TABLE_AFTER, 1f,
                    Word.WdOutlineLevel.wdOutlineLevelBodyText, app);
                // Ensure Left = 0 and Special = None.
                ResetStyleIndents(tableHeading);

                currentStep = "Cấu hình table_normal";
                Word.Style tableNormal = TrackStyle(ownedStyles, GetOrCreateStyle(document, "table_normal"));
                SetBaseStyle(tableNormal, normal);

                // table_normal inherits from the finalized Normal style; its
                // paragraph properties below explicitly override Normal indents.
                tableNormal.AutomaticallyUpdate = false;

                ConfigureStyle(tableNormal, FONT_SIZE, false, false,
                    Word.WdParagraphAlignment.wdAlignParagraphCenter,
                    0, 0, TABLE_BEFORE, TABLE_AFTER, 1f,
                    Word.WdOutlineLevel.wdOutlineLevelBodyText, app);
                // Ensure Left = 0 and Special = None.
                ResetStyleIndents(tableNormal);

                currentStep = "Cấu hình image_normal";
                Word.Style imageNormal = TrackStyle(ownedStyles, GetOrCreateStyle(document, "image_normal"));
                SetBaseStyle(imageNormal, normal);
                ConfigureStyle(imageNormal, FONT_SIZE, false, false,
                    Word.WdParagraphAlignment.wdAlignParagraphCenter,
                    0, 0, BODY_BEFORE, BODY_AFTER, 1.15f,
                    Word.WdOutlineLevel.wdOutlineLevelBodyText, app);
                ResetStyleIndents(imageNormal);

                currentStep = "Cấu hình Firgure_table";
                Word.Style figureTable = TrackStyle(ownedStyles, ConfigureCaptionStyle(
                    document, "Firgure_table", app));

                currentStep = "Cấu hình Firgure_image";
                Word.Style figureImage = TrackStyle(ownedStyles, ConfigureCaptionStyle(
                    document, "Firgure_image", app));

                currentStep = "Cấu hình Multilevel List";
                ConfigureHeadingNumbering(document, heading1, heading2, heading3, heading4, heading5, heading6);

                // Page numbers must be plain sequential numbers (1, 2, 3...),
                // without a chapter prefix such as II-2.
                currentStep = "Cấu hình số trang liên tục";
                ConfigureContinuousPageNumbering(document);

                // Linking Heading styles to a multilevel list can alter paragraph
                // formatting in Word. Reassert the intended alignment afterwards.
                SetStyleAlignment(heading1, Word.WdParagraphAlignment.wdAlignParagraphCenter);
                SetStyleAllCaps(heading1, -1);
                SetStyleAllCaps(heading2, -1);
                SetStyleAlignment(heading2, Word.WdParagraphAlignment.wdAlignParagraphJustify);
                SetStyleAlignment(heading3, Word.WdParagraphAlignment.wdAlignParagraphJustify);
                SetStyleAlignment(heading4, Word.WdParagraphAlignment.wdAlignParagraphJustify);
                SetStyleAlignment(heading5, Word.WdParagraphAlignment.wdAlignParagraphJustify);
                SetStyleAlignment(heading6, Word.WdParagraphAlignment.wdAlignParagraphJustify);

                // Final pass on the live ListTemplate bound to Heading 1 after all
                // style-linking, paragraph restoration, and alignment updates so
                // Levels 1-9 retain exact NumberPosition and TextPosition values.
                EnforceHeadingMultilevelPositions(heading1);

                currentStep = "Cấu hình list a";
                Word.Style listA = TrackStyle(ownedStyles, GetOrCreateStyle(document, "list a"));
                SetBaseStyle(listA, normal);
                Word.Style listDash = TrackStyle(ownedStyles, GetOrCreateStyle(document, "list -"));
                SetBaseStyle(listDash, normal);
                Word.Style listPlus = TrackStyle(ownedStyles, GetOrCreateStyle(document, "list +"));
                SetBaseStyle(listPlus, normal);

                ConfigureStyle(listA, FONT_SIZE, false, false,
                    Word.WdParagraphAlignment.wdAlignParagraphJustify,
                    INDENT_MM, 0, BODY_BEFORE, BODY_AFTER, 1.15f,
                    Word.WdOutlineLevel.wdOutlineLevelBodyText, app);
                ConfigureIndependentListStyle(
                    document, listA,
                    Word.WdListNumberStyle.wdListNumberStyleLowercaseLetter,
                    "a)");

                currentStep = "Cấu hình list -";
                ConfigureStyle(listDash, FONT_SIZE, false, false,
                    Word.WdParagraphAlignment.wdAlignParagraphJustify,
                    INDENT_MM, 0, BODY_BEFORE, BODY_AFTER, 1.15f,
                    Word.WdOutlineLevel.wdOutlineLevelBodyText, app);
                ConfigureIndependentListStyle(
                    document, listDash,
                    Word.WdListNumberStyle.wdListNumberStyleArabic,
                    "-");

                currentStep = "Cấu hình list +";
                ConfigureStyle(listPlus, FONT_SIZE, false, false,
                    Word.WdParagraphAlignment.wdAlignParagraphJustify,
                    INDENT_MM, 0, BODY_BEFORE, BODY_AFTER, 1.15f,
                    Word.WdOutlineLevel.wdOutlineLevelBodyText, app);
                ConfigureIndependentListStyle(
                    document, listPlus,
                    Word.WdListNumberStyle.wdListNumberStyleArabic,
                    "+");

                // Reassert table_normal after list-template linking, which can
                // cause Word to copy numbering indents into paragraph styles.
                currentStep = "Chốt indent table_normal";
                ResetStyleIndents(tableNormal);

                // Automatically normalize paragraph styles inside tables and
                // paragraphs that contain pictures, and clear direct pagination
                // overrides on paragraphs using BCTK-managed styles. Applying
                // paragraph styles preserves direct character formatting such as
                // bold/italic.
                currentStep = "Áp Style cho nội dung bảng và hình ảnh";
                HashSet<string> managedStyleNames = CollectManagedStyleNames(ownedStyles);
                ApplyDocumentContentStyles(document, tableNormal, imageNormal, managedStyleNames);

                System.Windows.Forms.MessageBox.Show(
                    "Đã tạo/cập nhật các Style báo cáo.\n\n" +
                    "Bao gồm:\n" +
                    "• Heading_font và Heading 1–6\n" +
                    "• Table_heading và table_normal\n" +
                    "• Firgure_table và Firgure_image\n" +
                    "• image_normal (tự động áp cho đoạn chứa hình ảnh)\n" +
                    "• Tự động áp table_normal cho nội dung các bảng\n" +
                    "• Normal\n" +
                    "• list a, list -, list +\n\n" +
                    "Lưu ý: hãy kiểm tra định dạng và đánh số trên bản sao tài liệu trước khi áp dụng cho tài liệu chính.",
                    "Style BCTK",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                string diagnosticId = DiagnosticLogger.LogException(
                    "Tạo/cập nhật Style BCTK - " + currentStep,
                    ex);
                System.Windows.Forms.MessageBox.Show(
                    DiagnosticLogger.FormatUserErrorMessage(
                        "Không thể tạo/cập nhật Style BCTK.",
                        currentStep,
                        ex,
                        diagnosticId),
                    "Style BCTK",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Error);
            }
            finally
            {
                for (int i = ownedStyles.Count - 1; i >= 0; i--)
                {
                    if (ownedStyles[i] != null && Marshal.IsComObject(ownedStyles[i]))
                        Marshal.ReleaseComObject(ownedStyles[i]);
                }
                ownedStyles.Clear();

                // ActiveDocument is owned by the Word host. Do not release
                // its RCW from an add-in helper; other callbacks may share it.
            }
        }


        // ==========================================================
        // TỰ ĐỘNG ÁP STYLE CHO BẢNG VÀ HÌNH ẢNH
        // ==========================================================

        private static bool TryGetActiveDocument(
            Word.Application app,
            out Word.Document document)
        {
            document = null;
            if (app == null)
                return false;

            Word.Documents documents = null;
            try
            {
                documents = app.Documents;
                int openCount = documents != null ? documents.Count : 0;
                if (openCount <= 0)
                    return false;

                document = app.ActiveDocument;
                return DiagnosticLogger.HasActiveDocument(openCount, document != null);
            }
            catch (COMException)
            {
                document = null;
                return false;
            }
            finally
            {
                if (documents != null)
                    Marshal.ReleaseComObject(documents);
            }
        }

        private static HashSet<string> CollectManagedStyleNames(IList<Word.Style> ownedStyles)
        {
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < ownedStyles.Count; i++)
            {
                Word.Style style = ownedStyles[i];
                if (style == null)
                    continue;

                string name = style.NameLocal;
                if (!string.IsNullOrWhiteSpace(name))
                    names.Add(name);
            }

            return names;
        }

        private static void ApplyDocumentContentStyles(
            Word.Document document,
            Word.Style tableStyle,
            Word.Style imageStyle,
            ISet<string> managedStyleNames)
        {
            Word.StoryRanges storyRanges = null;

            try
            {
                // Word stores the main body, headers, footers, footnotes,
                // comments and text-box text in separate stories. Process
                // every available story instead of document.Tables alone.
                storyRanges = document.StoryRanges;

                for (int storyTypeValue = 1; storyTypeValue <= 17; storyTypeValue++)
                {
                    Word.Range story = null;
                    try
                    {
                        try
                        {
                            story = storyRanges[(Word.WdStoryType)storyTypeValue];
                        }
                        catch (COMException)
                        {
                            // This document does not contain this story type.
                            continue;
                        }

                        while (story != null)
                        {
                            ApplyStoryRangeStyles(story, tableStyle, imageStyle, managedStyleNames);

                            Word.Range nextStory = null;
                            try
                            {
                                nextStory = story.NextStoryRange;
                            }
                            catch (COMException)
                            {
                                // Some story types do not expose a next range.
                            }

                            Marshal.ReleaseComObject(story);
                            story = nextStory;
                        }
                    }
                    finally
                    {
                        if (story != null) Marshal.ReleaseComObject(story);
                    }
                }
            }
            finally
            {
                if (storyRanges != null) Marshal.ReleaseComObject(storyRanges);
            }
        }

        private static void ApplyStoryRangeStyles(
            Word.Range story,
            Word.Style tableStyle,
            Word.Style imageStyle,
            ISet<string> managedStyleNames)
        {
            Word.Tables tables = null;
            Word.InlineShapes inlineShapes = null;
            Word.ShapeRange shapeRange = null;

            try
            {
                // Tables in this story: explicitly clear paragraph indents
                // after applying the style. This also overrides inherited
                // Normal first-line indentation (12.7 mm).
                tables = story.Tables;
                for (int i = 1; i <= tables.Count; i++)
                {
                    Word.Table table = null;
                    Word.Range tableRange = null;
                    try
                    {
                        table = tables[i];
                        tableRange = table.Range;
                        ApplyParagraphStyle(tableRange, tableStyle);
                        ResetRangeParagraphIndents(tableRange);
                    }
                    finally
                    {
                        if (tableRange != null) Marshal.ReleaseComObject(tableRange);
                        if (table != null) Marshal.ReleaseComObject(table);
                    }
                }

                // Inline pictures in the current story, including header,
                // footer and text-box stories.
                inlineShapes = story.InlineShapes;
                for (int i = 1; i <= inlineShapes.Count; i++)
                {
                    Word.InlineShape inlineShape = null;
                    Word.Range imageRange = null;
                    try
                    {
                        inlineShape = inlineShapes[i];
                        if (inlineShape.Type != Word.WdInlineShapeType.wdInlineShapePicture &&
                            inlineShape.Type != Word.WdInlineShapeType.wdInlineShapeLinkedPicture)
                            continue;

                        imageRange = inlineShape.Range;
                        ApplyParagraphStyle(imageRange, imageStyle);
                        ResetRangeParagraphIndents(imageRange);
                    }
                    finally
                    {
                        if (imageRange != null) Marshal.ReleaseComObject(imageRange);
                        if (inlineShape != null) Marshal.ReleaseComObject(inlineShape);
                    }
                }

                // Floating picture shapes anchored in this story. Text boxes
                // and decorative/title-line shapes are deliberately excluded.
                try
                {
                    shapeRange = story.ShapeRange;
                }
                catch (COMException)
                {
                    // Most stories have no floating shapes.
                }

                if (shapeRange != null)
                {
                    for (int i = 1; i <= shapeRange.Count; i++)
                    {
                        Word.Shape shape = null;
                        Word.Range anchorRange = null;
                        try
                        {
                            shape = shapeRange[i];
                            if (shape.Type != Office.MsoShapeType.msoPicture &&
                                shape.Type != Office.MsoShapeType.msoLinkedPicture)
                                continue;

                            anchorRange = shape.Anchor;
                            ApplyParagraphStyle(anchorRange, imageStyle);
                            ResetRangeParagraphIndents(anchorRange);
                        }
                        finally
                        {
                            if (anchorRange != null) Marshal.ReleaseComObject(anchorRange);
                            if (shape != null) Marshal.ReleaseComObject(shape);
                        }
                    }
                }

                ClearDirectPaginationOverridesOnManagedParagraphs(story, managedStyleNames);
            }
            finally
            {
                if (shapeRange != null) Marshal.ReleaseComObject(shapeRange);
                if (inlineShapes != null) Marshal.ReleaseComObject(inlineShapes);
                if (tables != null) Marshal.ReleaseComObject(tables);
            }
        }

        private static void ResetRangeParagraphIndents(Word.Range range)
        {
            Word.ParagraphFormat paragraphFormat = null;
            try
            {
                paragraphFormat = range.ParagraphFormat;
                paragraphFormat.LeftIndent = 0;
                paragraphFormat.RightIndent = 0;
                paragraphFormat.FirstLineIndent = 0;
                DisableParagraphPagination(paragraphFormat);
            }
            finally
            {
                if (paragraphFormat != null) Marshal.ReleaseComObject(paragraphFormat);
            }
        }

        private static void DisableParagraphPagination(Word.ParagraphFormat paragraphFormat)
        {
            // Explicitly turn off the three Line and Page Breaks pagination flags
            // using Word's integer False value (0).
            paragraphFormat.WidowControl = StyleBCTKPaginationOptions.WidowControl;
            paragraphFormat.KeepWithNext = StyleBCTKPaginationOptions.KeepWithNext;
            paragraphFormat.KeepTogether = StyleBCTKPaginationOptions.KeepTogether;
        }

        private static void ClearDirectPaginationOverridesOnManagedParagraphs(
            Word.Range story,
            ISet<string> managedStyleNames)
        {
            if (managedStyleNames == null || managedStyleNames.Count == 0)
                return;

            Word.ParagraphFormat storyFormat = null;
            Word.Paragraphs paragraphs = null;
            try
            {
                // Fast path: if every paragraph in the story already has all three
                // flags set to 0, avoid iterating individual paragraphs over COM.
                storyFormat = story.ParagraphFormat;
                if (!StyleBCTKPaginationOptions.NeedsPaginationReset(
                        storyFormat.WidowControl,
                        storyFormat.KeepWithNext,
                        storyFormat.KeepTogether))
                {
                    return;
                }

                paragraphs = story.Paragraphs;
                int count = paragraphs.Count;
                for (int i = 1; i <= count; i++)
                {
                    Word.Paragraph paragraph = null;
                    Word.ParagraphFormat paragraphFormat = null;
                    Word.Style paragraphStyle = null;
                    try
                    {
                        paragraph = paragraphs[i];
                        paragraphFormat = paragraph.Format;
                        if (!StyleBCTKPaginationOptions.NeedsPaginationReset(
                                paragraphFormat.WidowControl,
                                paragraphFormat.KeepWithNext,
                                paragraphFormat.KeepTogether))
                        {
                            continue;
                        }

                        paragraphStyle = paragraph.get_Style() as Word.Style;
                        if (paragraphStyle != null &&
                            StyleBCTKPaginationOptions.IsManagedStyleName(
                                paragraphStyle.NameLocal,
                                managedStyleNames))
                        {
                            DisableParagraphPagination(paragraphFormat);
                        }
                    }
                    finally
                    {
                        if (paragraphStyle != null) Marshal.ReleaseComObject(paragraphStyle);
                        if (paragraphFormat != null) Marshal.ReleaseComObject(paragraphFormat);
                        if (paragraph != null) Marshal.ReleaseComObject(paragraph);
                    }
                }
            }
            finally
            {
                if (paragraphs != null) Marshal.ReleaseComObject(paragraphs);
                if (storyFormat != null) Marshal.ReleaseComObject(storyFormat);
            }
        }

        private static void ApplyParagraphStyle(
            Word.Range range,
            Word.Style style)
        {
            object styleObject = style;
            range.set_Style(ref styleObject);
        }

        // ==========================================================
        // SỐ TRANG: 1, 2, 3... KHÔNG KÈM SỐ CHƯƠNG
        // ==========================================================
        private static void ConfigureContinuousPageNumbering(
            Word.Document document)
        {
            Word.Sections sections = null;
            Word.Fields documentFields = null;

            try
            {
                sections = document.Sections;

                for (int i = 1; i <= sections.Count; i++)
                {
                    Word.Section section = null;
                    Word.HeadersFooters headers = null;
                    Word.HeadersFooters footers = null;

                    Word.HeaderFooter headerPrimary = null;
                    Word.HeaderFooter headerFirst = null;
                    Word.HeaderFooter headerEven = null;
                    Word.HeaderFooter footerPrimary = null;
                    Word.HeaderFooter footerFirst = null;
                    Word.HeaderFooter footerEven = null;

                    try
                    {
                        section = sections[i];
                        headers = section.Headers;
                        footers = section.Footers;

                        // Acquire each HeaderFooter explicitly so its locally owned
                        // RCW is released even if a later variant fails.
                        headerPrimary = headers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary];
                        ConfigureHeaderFooterPageNumber(headerPrimary);

                        headerFirst = headers[Word.WdHeaderFooterIndex.wdHeaderFooterFirstPage];
                        ConfigureHeaderFooterPageNumber(headerFirst);

                        headerEven = headers[Word.WdHeaderFooterIndex.wdHeaderFooterEvenPages];
                        ConfigureHeaderFooterPageNumber(headerEven);

                        footerPrimary = footers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary];
                        ConfigureHeaderFooterPageNumber(footerPrimary);

                        footerFirst = footers[Word.WdHeaderFooterIndex.wdHeaderFooterFirstPage];
                        ConfigureHeaderFooterPageNumber(footerFirst);

                        footerEven = footers[Word.WdHeaderFooterIndex.wdHeaderFooterEvenPages];
                        ConfigureHeaderFooterPageNumber(footerEven);
                    }
                    finally
                    {
                        if (footerEven != null) Marshal.ReleaseComObject(footerEven);
                        if (footerFirst != null) Marshal.ReleaseComObject(footerFirst);
                        if (footerPrimary != null) Marshal.ReleaseComObject(footerPrimary);
                        if (headerEven != null) Marshal.ReleaseComObject(headerEven);
                        if (headerFirst != null) Marshal.ReleaseComObject(headerFirst);
                        if (headerPrimary != null) Marshal.ReleaseComObject(headerPrimary);
                        if (footers != null) Marshal.ReleaseComObject(footers);
                        if (headers != null) Marshal.ReleaseComObject(headers);
                        if (section != null) Marshal.ReleaseComObject(section);
                    }
                }

                // Refresh fields so displayed page numbers reflect the settings.
                documentFields = document.Fields;
                documentFields.Update();
            }
            finally
            {
                if (documentFields != null) Marshal.ReleaseComObject(documentFields);
                if (sections != null) Marshal.ReleaseComObject(sections);
            }
        }

        private static void ConfigureHeaderFooterPageNumber(
            Word.HeaderFooter headerFooter)
        {
            Word.PageNumbers pageNumbers = null;

            try
            {
                if (headerFooter == null)
                    return;

                pageNumbers = headerFooter.PageNumbers;

                // Use Arabic page numbers: 1, 2, 3...
                pageNumbers.NumberStyle =
                    Word.WdPageNumberStyle.wdPageNumberStyleArabic;

                // Disable chapter prefix, e.g. "II-2".
                // The chapter-style dropdown is irrelevant while this is false.
                pageNumbers.IncludeChapterNumber = false;

                // Keep numbering continuous across sections.
                pageNumbers.RestartNumberingAtSection = false;
            }
            finally
            {
                if (pageNumbers != null)
                    Marshal.ReleaseComObject(pageNumbers);
            }
        }

        /// <summary>
        /// Creates or reapplies the exact caption style specification used by Style BCTK.
        /// This is the single source of truth for captions created before or after normalization.
        /// Caller owns and must release the returned Word.Style COM wrapper.
        /// </summary>
        public static Word.Style ConfigureCaptionStyle(
            Word.Document document,
            string styleName,
            Word.Application app)
        {
            if (document == null) throw new ArgumentNullException(nameof(document));
            if (app == null) throw new ArgumentNullException(nameof(app));

            bool isTableCaption = string.Equals(
                styleName, "Firgure_table", StringComparison.OrdinalIgnoreCase);
            bool isFigureCaption = string.Equals(
                styleName, "Firgure_image", StringComparison.OrdinalIgnoreCase);
            if (!isTableCaption && !isFigureCaption)
                throw new ArgumentException("Tên Style chú thích không hợp lệ.", nameof(styleName));

            Word.Style style = GetOrCreateStyle(document, styleName);
            Word.ParagraphFormat paragraphFormat = null;
            Word.Font font = null;
            bool ownershipTransferred = false;

            try
            {
                // Inherit from the finalized Normal style, then override caption formatting.
                SetBaseStyle(style, GetNormalStyleName(document));
                style.AutomaticallyUpdate = false;

                ConfigureStyle(
                    style,
                    CAPTION_FONT_SIZE,
                    false,
                    true,
                    isTableCaption
                        ? Word.WdParagraphAlignment.wdAlignParagraphRight
                        : Word.WdParagraphAlignment.wdAlignParagraphCenter,
                    0, 0,
                    BODY_BEFORE, BODY_AFTER, 1.15f,
                    Word.WdOutlineLevel.wdOutlineLevelBodyText,
                    app);

                paragraphFormat = style.ParagraphFormat;

                // Persist all three zero-indent values on the paragraph style
                // itself (not only on paragraphs currently using the style).
                // This prevents table_normal inheriting Normal's 12.7 mm indent.
                paragraphFormat.LeftIndent = 0;
                paragraphFormat.RightIndent = 0;
                paragraphFormat.FirstLineIndent = 0;

                font = style.Font;
                font.Color = (Word.WdColor)ColorTranslator.ToOle(
                    isTableCaption ? Color.DarkOrange : Color.Purple);

                ownershipTransferred = true;
                return style;
            }
            finally
            {
                if (font != null) Marshal.ReleaseComObject(font);
                if (paragraphFormat != null) Marshal.ReleaseComObject(paragraphFormat);

                // The caller owns the Style only after a successful return.
                if (!ownershipTransferred && style != null)
                    Marshal.ReleaseComObject(style);
            }
        }

        private static void SetBaseStyle(Word.Style style, Word.Style baseStyle)
        {
            if (baseStyle == null) throw new ArgumentNullException(nameof(baseStyle));
            SetBaseStyle(style, baseStyle.NameLocal);
        }

        private static void SetBaseStyle(Word.Style style, string baseStyleName)
        {
            if (style == null) throw new ArgumentNullException(nameof(style));
            if (string.IsNullOrWhiteSpace(baseStyleName))
                throw new ArgumentException("Tên style kế thừa không được để trống.", nameof(baseStyleName));

            // Classic Word PIA exposes BaseStyle through set_BaseStyle(ref object).
            // Pass the localized style name so this works for built-in and custom styles.
            object baseStyleNameObject = baseStyleName;
            style.set_BaseStyle(ref baseStyleNameObject);
            style.AutomaticallyUpdate = false;
        }

        private static string GetNormalStyleName(Word.Document document)
        {
            Word.Style normal = null;
            try
            {
                normal = GetBuiltinStyle(document, Word.WdBuiltinStyle.wdStyleNormal);
                return normal.NameLocal;
            }
            finally
            {
                if (normal != null) Marshal.ReleaseComObject(normal);
            }
        }

        private static Word.Style TrackStyle(
            IList<Word.Style> ownedStyles,
            Word.Style style)
        {
            if (style != null)
                ownedStyles.Add(style);
            return style;
        }

        private static void SetStyleAllCaps(Word.Style style, int value)
        {
            Word.Font font = null;
            try
            {
                font = style.Font;
                font.AllCaps = value;
            }
            finally
            {
                if (font != null) Marshal.ReleaseComObject(font);
            }
        }

        private static void SetStyleAlignment(
            Word.Style style,
            Word.WdParagraphAlignment alignment)
        {
            Word.ParagraphFormat paragraphFormat = null;
            try
            {
                paragraphFormat = style.ParagraphFormat;
                paragraphFormat.Alignment = alignment;
            }
            finally
            {
                if (paragraphFormat != null) Marshal.ReleaseComObject(paragraphFormat);
            }
        }

        private static void ResetStyleIndents(Word.Style style)
        {
            Word.ParagraphFormat paragraphFormat = null;
            try
            {
                paragraphFormat = style.ParagraphFormat;

                // Persist all three zero-indent values on the style itself.
                // In particular, table_normal must not inherit Normal's 12.7 mm indent.
                paragraphFormat.LeftIndent = 0;
                paragraphFormat.RightIndent = 0;
                paragraphFormat.FirstLineIndent = 0;

                // Word can retain the character-unit first-line indent from the
                // style's base style even when the point-based value is zero.
                // Clear both representations so the Paragraph dialog shows
                // Special = (none), not First line = 12.7 mm.
                paragraphFormat.CharacterUnitLeftIndent = 0;
                paragraphFormat.CharacterUnitRightIndent = 0;
                paragraphFormat.CharacterUnitFirstLineIndent = 0;
            }
            finally
            {
                if (paragraphFormat != null) Marshal.ReleaseComObject(paragraphFormat);
            }
        }

        private static Word.Style GetOrCreateStyle(
            Word.Document document,
            string styleName)
        {
            Word.Styles styles = null;
            try
            {
                styles = document.Styles;

                // Enumerate names so an unrelated COM failure is never
                // misinterpreted as a missing style.
                for (int i = 1; i <= styles.Count; i++)
                {
                    Word.Style candidate = null;
                    try
                    {
                        candidate = styles[i];
                        if (string.Equals(
                            candidate.NameLocal,
                            styleName,
                            StringComparison.OrdinalIgnoreCase))
                        {
                            Word.Style result = candidate;
                            candidate = null; // transfer ownership to caller
                            return result;
                        }
                    }
                    finally
                    {
                        if (candidate != null)
                            Marshal.ReleaseComObject(candidate);
                    }
                }

                return styles.Add(
                    Name: styleName,
                    Type: Word.WdStyleType.wdStyleTypeParagraph);
            }
            finally
            {
                if (styles != null)
                    Marshal.ReleaseComObject(styles);
            }
        }

        private static Word.Style GetBuiltinStyle(
            Word.Document document,
            Word.WdBuiltinStyle builtinStyle)
        {
            Word.Styles styles = null;
            try
            {
                styles = document.Styles;
                return styles[builtinStyle];
            }
            finally
            {
                if (styles != null)
                    Marshal.ReleaseComObject(styles);
            }
        }

        private static void ConfigureStyle(
            Word.Style style,
            float fontSize,
            bool bold,
            bool italic,
            Word.WdParagraphAlignment alignment,
            float leftMm,
            float rightMm,
            float beforePt,
            float afterPt,
            float lineSpacingMultiple,
            Word.WdOutlineLevel outlineLevel,
            Word.Application app)
        {
            Word.Font font = null;
            Word.ParagraphFormat paragraphFormat = null;

            try
            {
                // Avoid NameFarEast/NameOther: some Word Interop versions
                // reject these assignments with 0x800A16D4.
                font = style.Font;
                font.Name = FONT_NAME;
                font.Size = fontSize;
                font.Bold = bold ? -1 : 0;
                font.Italic = italic ? -1 : 0;
                font.Underline = Word.WdUnderline.wdUnderlineNone;

                paragraphFormat = style.ParagraphFormat;
                paragraphFormat.Alignment = alignment;

                // Indented styles use First line, not a Left indent.
                // Thus the Paragraph dialog shows Left = 0 and Special = First line.
                paragraphFormat.LeftIndent = 0;
                paragraphFormat.RightIndent = rightMm * MM_TO_POINT;
                paragraphFormat.FirstLineIndent = leftMm * MM_TO_POINT;

                paragraphFormat.SpaceBefore = beforePt;
                paragraphFormat.SpaceAfter = afterPt;
                paragraphFormat.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceMultiple;

                // Word expects a points value representing the line multiple.
                // LinesToPoints(1.15) maps to the actual Multiple 1.15 in Word.
                paragraphFormat.LineSpacing = app.LinesToPoints(lineSpacingMultiple);
                paragraphFormat.OutlineLevel = outlineLevel;
                DisableParagraphPagination(paragraphFormat);
            }
            finally
            {
                if (paragraphFormat != null) Marshal.ReleaseComObject(paragraphFormat);
                if (font != null) Marshal.ReleaseComObject(font);
            }
        }

        private static void ConfigureHeadingNumbering(
            Word.Document document,
            Word.Style heading1,
            Word.Style heading2,
            Word.Style heading3,
            Word.Style heading4,
            Word.Style heading5,
            Word.Style heading6)
        {
            Word.ListTemplate listTemplate = null;
            Word.ListTemplates listTemplates = null;

            try
            {
                // Reuse the outline-numbered template already linked to Heading 1.
                // If Heading 1 has no template or is linked to a single-level
                // (non-outline) template, create a 9-level outline-numbered template.
                listTemplate = heading1.ListTemplate;
                if (listTemplate != null && !listTemplate.OutlineNumbered)
                {
                    Marshal.ReleaseComObject(listTemplate);
                    listTemplate = null;
                }

                if (listTemplate == null)
                {
                    listTemplates = document.ListTemplates;
                    listTemplate = listTemplates.Add(OutlineNumbered: true);
                }

                ConfigureListLevel(listTemplate,
                    1, Word.WdListNumberStyle.wdListNumberStyleArabic,
                    "Phần %1.", 1, 0, heading1.NameLocal,
                    StyleBCTKMultilevelLayout.Level1NumberPositionMm,
                    StyleBCTKMultilevelLayout.TextIndentMm);

                ConfigureListLevel(listTemplate,
                    2, Word.WdListNumberStyle.wdListNumberStyleUppercaseRoman,
                    "%2.", 2, 1, heading2.NameLocal,
                    StyleBCTKMultilevelLayout.NumberPositionMm,
                    StyleBCTKMultilevelLayout.TextIndentMm);

                ConfigureListLevel(listTemplate,
                    3, Word.WdListNumberStyle.wdListNumberStyleLegal,
                    "%1.%3.", 3, 2, heading3.NameLocal,
                    StyleBCTKMultilevelLayout.NumberPositionMm,
                    StyleBCTKMultilevelLayout.TextIndentMm);

                ConfigureListLevel(listTemplate,
                    4, Word.WdListNumberStyle.wdListNumberStyleLegal,
                    "%1.%3.%4.", 4, 3, heading4.NameLocal,
                    StyleBCTKMultilevelLayout.NumberPositionMm,
                    StyleBCTKMultilevelLayout.TextIndentMm);

                ConfigureListLevel(listTemplate,
                    5, Word.WdListNumberStyle.wdListNumberStyleLegal,
                    "%1.%3.%4.%5.", 5, 4, heading5.NameLocal,
                    StyleBCTKMultilevelLayout.NumberPositionMm,
                    StyleBCTKMultilevelLayout.TextIndentMm);

                ConfigureListLevel(listTemplate,
                    6, Word.WdListNumberStyle.wdListNumberStyleLegal,
                    "%1.%3.%4.%5.%6.", 6, 5, heading6.NameLocal,
                    StyleBCTKMultilevelLayout.NumberPositionMm,
                    StyleBCTKMultilevelLayout.TextIndentMm);

                LinkStyleToListLevel(heading1, listTemplate, 1);
                LinkStyleToListLevel(heading2, listTemplate, 2);
                LinkStyleToListLevel(heading3, listTemplate, 3);
                LinkStyleToListLevel(heading4, listTemplate, 4);
                LinkStyleToListLevel(heading5, listTemplate, 5);
                LinkStyleToListLevel(heading6, listTemplate, 6);

                RestoreParagraphSettings(heading1, 0, BODY_BEFORE, BODY_AFTER, 1.15f, document.Application);
                RestoreParagraphSettings(heading2, INDENT_MM, BODY_BEFORE, BODY_AFTER, 1.15f, document.Application);
                RestoreParagraphSettings(heading3, INDENT_MM, BODY_BEFORE, BODY_AFTER, 1.15f, document.Application);
                RestoreParagraphSettings(heading4, INDENT_MM, BODY_BEFORE, BODY_AFTER, 1.15f, document.Application);
                RestoreParagraphSettings(heading5, INDENT_MM, BODY_BEFORE, BODY_AFTER, 1.15f, document.Application);
                RestoreParagraphSettings(heading6, INDENT_MM, BODY_BEFORE, BODY_AFTER, 1.15f, document.Application);

                // Explicitly set NumberPosition (Level 1 = 0 pt / 0 mm;
                // Levels 2-9 = 36 pt / 12.7 mm) and TextPosition = 0 pt (0 mm)
                // across all 9 levels after linking and paragraph restoration.
                SetAllMultilevelPositions(listTemplate);
            }
            finally
            {
                if (listTemplate != null)
                    Marshal.ReleaseComObject(listTemplate);
                if (listTemplates != null)
                    Marshal.ReleaseComObject(listTemplates);
            }
        }

        private static void ConfigureListLevel(
            Word.ListTemplate template,
            int levelIndex,
            Word.WdListNumberStyle numberStyle,
            string numberFormat,
            int level,
            int restartAfter,
            string linkedStyle,
            float numberPositionMm,
            float textPositionMm)
        {
            Word.ListLevel listLevel = null;
            Word.ListLevels listLevels = null;
            try
            {
                listLevels = template.ListLevels;
                listLevel = listLevels[levelIndex];
                listLevel.NumberStyle = numberStyle;
                listLevel.NumberFormat = numberFormat;
                listLevel.TrailingCharacter = Word.WdTrailingCharacter.wdTrailingSpace;
                listLevel.ResetOnHigher = restartAfter;
                // Link the style before setting positions so Word does not overwrite
                // NumberPosition/TextPosition with the style's prior indents.
                listLevel.LinkedStyle = linkedStyle;
                listLevel.NumberPosition = numberPositionMm * MM_TO_POINT;
                listLevel.TextPosition = textPositionMm * MM_TO_POINT;
                listLevel.TabPosition = textPositionMm * MM_TO_POINT;
            }
            finally
            {
                if (listLevel != null)
                    Marshal.ReleaseComObject(listLevel);
                if (listLevels != null)
                    Marshal.ReleaseComObject(listLevels);
            }
        }

        private static void EnforceHeadingMultilevelPositions(Word.Style heading1)
        {
            Word.ListTemplate liveTemplate = null;
            try
            {
                liveTemplate = heading1.ListTemplate;
                if (liveTemplate != null)
                    SetAllMultilevelPositions(liveTemplate);
            }
            finally
            {
                if (liveTemplate != null)
                    Marshal.ReleaseComObject(liveTemplate);
            }
        }

        private static void SetAllMultilevelPositions(Word.ListTemplate template)
        {
            Word.ListLevels listLevels = null;
            try
            {
                listLevels = template.ListLevels;
                int availableLevels = listLevels.Count;

                StyleBCTKMultilevelLayout.ApplyAlignmentAndTextIndentToAllLevels(
                    (levelIndex, numberPositionPoints, textPositionPoints) =>
                    {
                        if (levelIndex > availableLevels)
                            return;

                        Word.ListLevel listLevel = null;
                        try
                        {
                            listLevel = listLevels[levelIndex];
                            listLevel.NumberPosition = numberPositionPoints;
                            listLevel.TextPosition = textPositionPoints;
                        }
                        finally
                        {
                            if (listLevel != null)
                                Marshal.ReleaseComObject(listLevel);
                        }
                    });
            }
            finally
            {
                if (listLevels != null)
                    Marshal.ReleaseComObject(listLevels);
            }
        }

        private static void ConfigureIndependentListStyle(
            Word.Document document,
            Word.Style style,
            Word.WdListNumberStyle numberStyle,
            string numberFormat)
        {
            Word.ListTemplate template = null;
            Word.ListLevels listLevels = null;
            Word.ListLevel level = null;
            Word.Font levelFont = null;
            Word.ListTemplates listTemplates = null;

            try
            {
                // Reuse the list template already linked to this paragraph style.
                // This makes repeated Style BCTK runs idempotent.
                template = style.ListTemplate;
                if (template == null)
                {
                    listTemplates = document.ListTemplates;
                    template = listTemplates.Add(OutlineNumbered: false);
                }

                listLevels = template.ListLevels;
                level = listLevels[1];

                level.NumberStyle = numberStyle;
                level.NumberFormat = numberFormat;
                level.TrailingCharacter = Word.WdTrailingCharacter.wdTrailingSpace;
                level.NumberPosition = 0;
                level.TextPosition = INDENT_MM * MM_TO_POINT;
                level.TabPosition = INDENT_MM * MM_TO_POINT;
                levelFont = level.Font;
                levelFont.Name = FONT_NAME;

                object levelNumber = 1;
                style.LinkToListTemplate(template, ref levelNumber);

                // Reapply paragraph settings after linking, since Word may copy
                // list indentation into the style during LinkToListTemplate.
                RestoreParagraphSettings(
                    style, INDENT_MM, BODY_BEFORE, BODY_AFTER, 1.15f,
                    document.Application);
            }
            finally
            {
                if (levelFont != null)
                    Marshal.ReleaseComObject(levelFont);

                if (level != null)
                {
                    Marshal.ReleaseComObject(level);
                    level = null;
                }

                if (listLevels != null)
                {
                    Marshal.ReleaseComObject(listLevels);
                    listLevels = null;
                }

                if (template != null)
                {
                    Marshal.ReleaseComObject(template);
                    template = null;
                }

                if (listTemplates != null)
                {
                    Marshal.ReleaseComObject(listTemplates);
                    listTemplates = null;
                }
            }
        }

        private static void LinkStyleToListLevel(
            Word.Style style,
            Word.ListTemplate listTemplate,
            int level)
        {
            object levelObject = level;
            style.LinkToListTemplate(listTemplate, ref levelObject);
        }

        private static void RestoreParagraphSettings(
            Word.Style style,
            float leftMm,
            float beforePt,
            float afterPt,
            float lineSpacingMultiple,
            Word.Application app)
        {
            Word.ParagraphFormat paragraphFormat = null;
            try
            {
                paragraphFormat = style.ParagraphFormat;
                paragraphFormat.LeftIndent = 0;
                paragraphFormat.RightIndent = 0;
                paragraphFormat.FirstLineIndent = leftMm * MM_TO_POINT;
                paragraphFormat.SpaceBefore = beforePt;
                paragraphFormat.SpaceAfter = afterPt;
                paragraphFormat.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceMultiple;
                paragraphFormat.LineSpacing = app.LinesToPoints(lineSpacingMultiple);
                DisableParagraphPagination(paragraphFormat);
            }
            finally
            {
                if (paragraphFormat != null)
                    Marshal.ReleaseComObject(paragraphFormat);
            }
        }
    }
}
