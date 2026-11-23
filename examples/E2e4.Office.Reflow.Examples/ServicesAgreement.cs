using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

using OpenXml.Wrappers.Word;

using static E2e4.Office.Reflow.Examples.Builder;

namespace E2e4.Office.Reflow.Examples;

/// <summary>
/// 03: a services agreement. Clauses numbered "1." and "1.1", a running head, footnotes with page references, page numbers written as
/// words and ordinals (\* CardText, \* OrdText), and two schedules, each a section with its own page numbers whose length is given in
/// words (SECTIONPAGES).
/// </summary>
internal static class ServicesAgreement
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
                Ooxml.BreakSectionBefore(word, "Schedule 1: The Services", SectionMarkValues.NextPage);
                Ooxml.BreakSectionBefore(word, "Schedule 2: Charges", SectionMarkValues.NextPage);
                Ooxml.NumberHeadings(word, (section, text) => section == 0 && text != "Execution",
                    ("Heading1", "%1.", NumberFormatValues.Decimal), ("Heading2", "%1.%2", NumberFormatValues.Decimal));
                Ooxml.NumberPages(word, 1, new PageNumberType { Start = 1 });
                Ooxml.NumberPages(word, 2, new PageNumberType { Start = 1 });
            }
            return stream.ToArray();
        }
    }

    private static void Write(WordprocessingDocumentWrapper d)
    {
        Builder b = new(d);
        Prose prose = Prose.Legal;

        b.Paragraph("Title", "Master Services Agreement");
        b.Paragraph("Subtitle", "Harbourline Logistics plc and Brightwater Systems Limited");
        b.Paragraph(null, "This Agreement runs to ", Field("NUMPAGES \\* CardText"), " pages, including the signature page on page ",
            Field("PAGEREF Execution \\h"), " and the two Schedules after it.");
        b.Paragraph(null, "This Agreement is made between Harbourline Logistics plc (the Customer) and Brightwater Systems Limited (the Supplier).");

        ParagraphWrapper definitions = b.Heading(1, "Definitions and interpretation");
        d.Bookmarks.Add("Definitions", definitions.Range);
        b.Heading(2, "Definitions");
        b.Prose(prose, 2);
        b.Heading(2, "Interpretation");
        b.Prose(prose, 2);

        b.Heading(1, "The Services");
        ParagraphWrapper services = b.Paragraph(null, "The Supplier shall provide the Services described in Schedule 1.");
        Append(services.Range.Footnotes.Add(services.Range, null, "Capitalised terms are defined in clause 1, on page ").Range,
            Field("PAGEREF Definitions \\h"), ".");
        b.Prose(prose, 2);

        b.Heading(1, "Service levels");
        b.Prose(prose, 3);

        ParagraphWrapper charges = b.Heading(1, "Charges and payment");
        d.Bookmarks.Add("Charges", charges.Range);
        b.Heading(2, "Charges");
        b.Prose(prose, 2);
        b.Heading(2, "Invoicing and payment");
        b.Prose(prose, 2);

        b.Heading(1, "Term and termination");
        b.Prose(prose, 3);

        b.Heading(1, "Limitation of liability");
        ParagraphWrapper cap = b.Paragraph(null, "Each party's total liability in each Contract Year is limited to the Charges paid in that year.");
        Append(cap.Range.Footnotes.Add(cap.Range, null, "The Charges are dealt with in the clause starting on page ").Range,
            Field("PAGEREF Charges \\h"), "; this note is on page ", Field("PAGE"), ".");
        b.Prose(prose, 2);

        b.Heading(1, "General");
        b.Prose(prose, 3);

        ParagraphWrapper execution = b.Heading(1, "Execution", newPage: true);
        d.Bookmarks.Add("Execution", execution.Range);
        b.Paragraph(null, "Signed for and on behalf of Harbourline Logistics plc: ______________________");
        b.Paragraph(null, "Signed for and on behalf of Brightwater Systems Limited: ______________________");
        b.Paragraph(null, "This is page ", Field("PAGE"), ", the ", Field("PAGE \\* OrdText"), " of the ", Field("NUMPAGES \\* CardText"),
            " pages of this Agreement.");

        //The Schedules: sections of their own (made after writing: see Create), each numbered from 1.
        b.Heading(1, "Schedule 1: The Services", newPage: true);
        b.Paragraph(null, "This Schedule runs to ", Field("SECTIONPAGES \\* CardText"), " pages.");
        b.Prose(prose, 9);
        b.Heading(1, "Schedule 2: Charges", newPage: true);
        b.Paragraph(null, "This Schedule runs to ", Field("SECTIONPAGES \\* CardText"), " page.");
        b.Prose(prose, 2);

        HeaderFooter(d.Sections[0].Headers[HeaderFooterIndex.Primary].Range, "Header", ParagraphAlignment.Right,
            "Master Services Agreement  |  ", Field("STYLEREF \"Heading 1\""));
        HeaderFooter(d.Sections[0].Footers[HeaderFooterIndex.Primary].Range, "Footer", ParagraphAlignment.Center,
            "Page ", Field("PAGE"), " of ", Field("SECTIONPAGES"));

        Builder.UpdateFields(d);
    }
}
