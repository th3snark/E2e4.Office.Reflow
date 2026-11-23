using OpenXml.Wrappers.Word;

using static E2e4.Office.Reflow.Examples.Builder;

namespace E2e4.Office.Reflow.Examples;

/// <summary>
/// 01: an annual report. A table of contents, a running head (STYLEREF "Heading 1" in the header), "Page n of m" in the footer, page
/// references in the text (PAGEREF), the page count in the text (NUMPAGES), and figure captions with a list of figures.
/// </summary>
internal static class AnnualReport
{
    public static byte[] Create()
    {
        using MemoryStream stream = new();
        using (WordprocessingDocumentWrapper d = WordprocessingDocumentWrapper.Create(stream, true, false))
        {
            Builder b = new(d);
            Prose prose = Prose.Logistics;

            b.Paragraph("Title", "Harbourline Logistics plc");
            b.Paragraph("Subtitle", "Annual Report and Accounts 2026");
            b.Paragraph(null, "This report runs to ", Field("NUMPAGES"), " pages. The financial review starts on page ",
                Field("PAGEREF FinancialReview \\h"), ", and the list of figures is on page ", Field("PAGEREF ListOfFigures \\h"), ".");
            ParagraphWrapper contentsTitle = b.Paragraph(null, "Contents");
            contentsTitle.Range.Font.Bold = true;
            ParagraphWrapper contents = b.Paragraph(null);

            b.Heading(1, "Chairman's statement", newPage: true);
            b.Prose(prose, 3);
            b.Paragraph(null, "Our operations are described in the operations review on page ", Field("PAGEREF OperationsReview \\h"),
                ", and the results in the financial review on page ", Field("PAGEREF FinancialReview \\h"), ".");
            b.Prose(prose, 2);

            ParagraphWrapper operations = b.Heading(1, "Operations review", newPage: true);
            d.Bookmarks.Add("OperationsReview", operations.Range);
            b.Heading(2, "Network and hubs");
            b.Prose(prose, 3);
            Figure(b, "TonnageChart", "[Chart: tonnes handled at each hub, 2022 to 2026]", " Tonnes handled at each hub");
            b.Prose(prose, 2);
            b.Heading(2, "Fleet");
            b.Prose(prose, 3);
            Figure(b, "FleetChart", "[Chart: age of the fleet by vehicle type]", " Age profile of the fleet");
            b.Prose(prose, 2);
            b.Heading(2, "People and safety");
            b.Prose(prose, 4);

            ParagraphWrapper financial = b.Heading(1, "Financial review", newPage: true);
            d.Bookmarks.Add("FinancialReview", financial.Range);
            b.Prose(prose, 2);
            b.Paragraph(null, "Tonnes handled at each hub are shown in the chart on page ", Field("PAGEREF TonnageChart \\h"),
                ", and the age of the fleet on page ", Field("PAGEREF FleetChart \\h"), ".");
            b.Heading(2, "Revenue");
            b.Prose(prose, 3);
            Figure(b, "RevenueChart", "[Chart: revenue by sector, 2025 and 2026]", " Revenue by sector");
            b.Heading(2, "Costs and margins");
            b.Prose(prose, 3);
            b.Heading(2, "Cash flow and investment");
            b.Prose(prose, 3);

            b.Heading(1, "Outlook", newPage: true);
            b.Prose(prose, 3);

            ParagraphWrapper figures = b.Heading(1, "List of figures", newPage: true);
            d.Bookmarks.Add("ListOfFigures", figures.Range);
            ParagraphWrapper list = b.Paragraph(null);
            d.TablesOfFigures.Add(list.Range, "Figure");

            d.TablesOfContents.Add(d.Range(contents.Range.Start, contents.Range.Start));

            //A running head that names the chapter, and "Page n of m", with nothing on the cover.
            SectionWrapper section = d.Sections[0];
            section.PageSetup.DifferentFirstPageHeaderFooter = true;
            HeaderFooter(section.Headers[HeaderFooterIndex.Primary].Range, "Header", ParagraphAlignment.Right,
                "Harbourline Logistics plc  |  ", Field("STYLEREF \"Heading 1\""));
            HeaderFooter(section.Footers[HeaderFooterIndex.Primary].Range, "Footer", ParagraphAlignment.Center,
                "Page ", Field("PAGE"), " of ", Field("NUMPAGES"));
            section.Headers[HeaderFooterIndex.FirstPage].Range.Text = string.Empty;
            section.Footers[HeaderFooterIndex.FirstPage].Range.Text = string.Empty;

            Builder.UpdateFields(d);
        }
        return stream.ToArray();
    }

    //A figure (a placeholder paragraph), bookmarked, with a caption ("Figure n" and the title) below it.
    private static void Figure(Builder b, string bookmark, string placeholder, string title)
    {
        ParagraphWrapper figure = b.Paragraph(null, placeholder);
        b.Document.Bookmarks.Add(bookmark, figure.Range);
        figure.Range.InsertCaption("Figure", title);
    }
}
