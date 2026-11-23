using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

using OpenXml.Wrappers.Word;

using static E2e4.Office.Reflow.Examples.Builder;

namespace E2e4.Office.Reflow.Examples;

/// <summary>
/// 04: a technical report. Numbered sections with STYLEREF in the text, endnotes with page references, a sidebar in a text box with
/// fields in it, tables captioned above with a list of tables, PAGEREF \p, and an index with chapter-page numbers (\s from a SEQ field
/// in each chapter) and run-in subentries.
/// </summary>
internal static class TechnicalReport
{
    public static byte[] Create()
    {
        byte[] document;
        using (MemoryStream stream = new())
        {
            using (WordprocessingDocumentWrapper d = WordprocessingDocumentWrapper.Create(stream, true, false))
            {
                Write(d);
            }
            document = stream.ToArray();
        }

        using (MemoryStream stream = new())
        {
            stream.Write(document);
            using (WordprocessingDocument word = WordprocessingDocument.Open(stream, true))
            {
                Ooxml.NumberHeadings(word, (_, text) => text != "Index",
                    ("Heading1", "%1", NumberFormatValues.Decimal), ("Heading2", "%1.%2", NumberFormatValues.Decimal));
            }
            return stream.ToArray();
        }
    }

    private static void Write(WordprocessingDocumentWrapper d)
    {
        Builder b = new(d);
        Prose prose = Prose.Survey;

        b.Paragraph("Title", "Coastal Erosion Survey 2026");
        b.Paragraph("Subtitle", "Technical report for the North Shore Coastal Partnership");
        b.Paragraph(null, "This report has ", Field("NUMPAGES"), " pages. The key findings are summarised in the box on page ",
            Field("PAGEREF KeyFindings \\h"), ", and the recommendations start on page ", Field("PAGEREF Recommendations \\h"), ".");
        ParagraphWrapper contentsTitle = b.Paragraph(null, "Contents");
        contentsTitle.Range.Font.Bold = true;
        contentsTitle.Range.ParagraphFormat.PageBreakBefore = true;
        ParagraphWrapper contents = b.Paragraph(null);
        ParagraphWrapper tablesTitle = b.Paragraph(null, "List of tables");
        tablesTitle.Range.Font.Bold = true;
        ParagraphWrapper tables = b.Paragraph(null);

        Chapter(b, "Introduction", "Why the survey was carried out, and what it covered.");
        ParagraphWrapper intro = b.Prose(prose, 2);
        b.Entry(intro, "Survey area");
        b.Prose(prose, 1);

        Chapter(b, "Methods", "How the coast was measured and sampled.");
        b.Heading(2, "Topographic survey");
        ParagraphWrapper method = b.Prose(prose, 2);
        b.Entry(method, "Methods:lidar");
        b.Entry(method, "Methods:profiles");
        Append(method.Range.Endnotes.Add(method.Range, null, "Profile locations are mapped in the figure on page ").Range,
            Field("PAGEREF ProfileMap \\h"), ".");
        ParagraphWrapper map = b.Paragraph(null, "[Map: location of the 205 survey profiles]");
        d.Bookmarks.Add("ProfileMap", map.Range);
        map.Range.InsertCaption("Figure", " Location of the survey profiles");
        b.Heading(2, "Sediment sampling");
        b.Entry(b.Prose(prose, 2), "Methods:sediment sampling");
        ParagraphWrapper uncertainty = b.Heading(2, "Uncertainty");
        d.Bookmarks.Add("Uncertainty", uncertainty.Range);
        b.Entry(b.Prose(prose, 2), "Uncertainty");

        Chapter(b, "Results", "What has changed since the 2021 baseline.");
        b.Paragraph(null, "Table 1 (", Field("PAGEREF ProfileTable \\p"), ") gives the retreat of the cliff top in each sector.");
        ParagraphWrapper sidebar = b.Prose(prose, 1);
        ShapeWrapper box = d.Shapes.AddTextbox(TextOrientation.Horizontal, 330, 420, 200, 105, sidebar.Range);
        box.WrapFormat.Type = WrapType.Square;
        box.TextFrame.TextRange.Text = "Key findings: the cliff top retreated by 0.8 metres on average, and beach volumes fell after the October storms.";
        //The paragraph's range: the wrapper (1.9.0) cannot add a field to a text box's whole range (E2e4.OpenXml.Wrappers issue #89).
        Append(box.TextFrame.TextRange.Paragraphs[0].Range, " Details from page ", Field("PAGEREF VolumeTable \\h"), "; this box is on page ", Field("PAGE"), ".");
        d.Bookmarks.Add("KeyFindings", sidebar.Range);
        b.Heading(2, "Cliff-top retreat");
        Table(b, "ProfileTable", "[Table: cliff-top retreat by sector, 2021 to 2026]", " Cliff-top retreat by sector");
        b.Entry(b.Prose(prose, 2), "Cliffs:retreat", "\\b");
        b.Heading(2, "Beach volumes");
        ParagraphWrapper volumes = b.Prose(prose, 2);
        b.Entry(volumes, "Beach:volumes", "\\b");
        Append(volumes.Range.Endnotes.Add(volumes.Range, null, "The uncertainty of these volumes is discussed on page ").Range,
            Field("PAGEREF Uncertainty \\h"), ".");
        Table(b, "VolumeTable", "[Table: change in beach volume by sector and season]", " Change in beach volume");
        b.Heading(2, "Sediment");
        b.Entry(b.Prose(prose, 2), "Beach:sediment");

        Chapter(b, "Discussion", "What the changes mean for the coast.");
        b.Paragraph(null, "This is section ", Field("STYLEREF \"Heading 1\" \\n"), " (", Field("STYLEREF \"Heading 1\""),
            "). Table 2, with the beach volumes, is ", Field("PAGEREF VolumeTable \\p"), ".");
        ParagraphWrapper discussion = b.Prose(prose, 3);
        b.Entry(discussion, "Cliffs:groundwater");
        b.Entry(discussion, "Storms", "\\t \"See Beach\"");

        ParagraphWrapper recommendations = Chapter(b, "Recommendations", "What the partnership should do next.");
        d.Bookmarks.Add("Recommendations", recommendations.Range);
        b.Entry(b.Prose(prose, 2), "Monitoring");

        b.Heading(1, "Index", newPage: true);
        b.Paragraph(null, Field("INDEX \\s Chapter \\d \"-\" \\r \\h \"A\""));

        d.TablesOfContents.Add(d.Range(contents.Range.Start, contents.Range.Start));
        d.TablesOfFigures.Add(tables.Range, "Table");
        d.Sections[0].PageSetup.DifferentFirstPageHeaderFooter = true;
        d.Sections[0].Headers[HeaderFooterIndex.FirstPage].Range.Text = string.Empty;
        d.Sections[0].Footers[HeaderFooterIndex.FirstPage].Range.Text = string.Empty;
        HeaderFooter(d.Sections[0].Headers[HeaderFooterIndex.Primary].Range, "Header", ParagraphAlignment.Right,
            "Coastal Erosion Survey 2026  |  ", Field("STYLEREF \"Heading 1\""));
        HeaderFooter(d.Sections[0].Footers[HeaderFooterIndex.Primary].Range, "Footer", ParagraphAlignment.Center, Field("PAGE"));

        Builder.UpdateFields(d);
    }

    //A chapter on a new page: a Heading 1, then a summary line holding a hidden SEQ Chapter field (not in the heading, which the table of
    //contents copies), which the index's \s switch uses for chapter-page numbers.
    private static ParagraphWrapper Chapter(Builder b, string title, string summary)
    {
        ParagraphWrapper heading = b.Heading(1, title, newPage: true);
        b.Paragraph(null, Field("SEQ Chapter \\h", string.Empty), summary);
        return heading;
    }

    //A table (a placeholder paragraph), bookmarked, with its caption ("Table n" and the title) above it.
    private static void Table(Builder b, string bookmark, string placeholder, string title)
    {
        ParagraphWrapper table = b.Paragraph(null, placeholder);
        b.Document.Bookmarks.Add(bookmark, table.Range);
        table.Range.InsertCaption("Table", title, string.Empty, CaptionPosition.Above);
    }
}
