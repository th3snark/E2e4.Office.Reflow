using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

using OpenXml.Wrappers.Word;

using static E2e4.Office.Reflow.Examples.Builder;

namespace E2e4.Office.Reflow.Examples;

/// <summary>
/// 02: a product user guide. Front matter numbered i, ii, iii (its own section), then the body restarting at 1 with the chapter number in
/// page numbers ("2-5"). Chapters numbered "Chapter n" and sections "n.m", STYLEREF with those numbers, PAGEREF \p ("above", "below" or
/// "on page n"), and an index with subentries, a main (bold) reference, a "See" cross-reference, a page range and letter headings.
/// </summary>
internal static class UserGuide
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
                //The body is a section of its own, so that its page numbers restart at 1 with the chapter number in front. The index is laid
                //out as Word lays one out: its heading on a new page (section 2), the entries in two columns (section 3, continuous), and a
                //continuous break after them (section 4), which balances the columns. Those pages are numbered on, without chapter numbers.
                Ooxml.BreakSectionBefore(word, "Getting started", SectionMarkValues.NextPage);
                Ooxml.BreakSectionBefore(word, "Index", SectionMarkValues.NextPage);
                Ooxml.BreakSectionBefore(word, p => p.Descendants<FieldCode>().Any(c => c.Text.TrimStart().StartsWith("INDEX", StringComparison.Ordinal)),
                    SectionMarkValues.Continuous);
                Ooxml.BreakSectionBefore(word, "Tidewater Systems Ltd. For technical support, see the Help page in the hub's settings.", SectionMarkValues.Continuous);
                Ooxml.TitlePageInFirstSectionOnly(word);
                Ooxml.SetColumns(word, 3, 2);
                //Chapters and sections in the body (section 1) are numbered; the front matter and the index are not.
                Ooxml.NumberHeadings(word, (section, text) => section == 1 && text != "Index",
                    ("Heading1", "Chapter %1", NumberFormatValues.Decimal), ("Heading2", "%1.%2", NumberFormatValues.Decimal));
                Ooxml.NumberPages(word, 0, new PageNumberType { Format = NumberFormatValues.LowerRoman });
                Ooxml.NumberPages(word, 1, new PageNumberType { Start = 1, ChapterStyle = 1, ChapterSeparator = ChapterSeparatorValues.Hyphen });
            }
            return stream.ToArray();
        }
    }

    private static void Write(WordprocessingDocumentWrapper d)
    {
        Builder b = new(d);
        Prose prose = Prose.Product;

        //Front matter: title page, contents and preface, numbered i, ii, iii.
        b.Paragraph("Title", "Tidewater SensorHub 300");
        b.Paragraph("Subtitle", "User Guide, version 2.1");
        b.Paragraph(null, "This guide covers installation, sensors, alarms and troubleshooting. The index starts on page ",
            Field("PAGEREF IndexStart \\h"), ".");
        ParagraphWrapper contentsTitle = b.Paragraph(null, "Contents");
        contentsTitle.Range.Font.Bold = true;
        contentsTitle.Range.ParagraphFormat.PageBreakBefore = true;
        ParagraphWrapper contents = b.Paragraph(null);
        b.Heading(1, "Preface", newPage: true);
        b.Prose(prose, 2);
        b.Paragraph(null, "Safety information is in the first chapter, starting on page ", Field("PAGEREF Safety \\h"),
            ". If the hub will not connect, go straight to the troubleshooting chapter on page ", Field("PAGEREF Troubleshooting \\h"), ".");

        //The body (a section of its own, made after writing: see Create). Index entries go in the text, not in headings, so that a table
        //of contents, which copies the headings, does not copy them too.
        b.Heading(1, "Getting started", newPage: true);
        b.Paragraph(null, "This is ", Field("STYLEREF \"Heading 1\" \\n"), ": ", Field("STYLEREF \"Heading 1\""),
            ". It takes about thirty minutes.");
        ParagraphWrapper safety = b.Heading(2, "Safety");
        d.Bookmarks.Add("Safety", safety.Range);
        b.Prose(prose, 2);
        b.Heading(2, "What is in the box");
        b.Entry(b.Prose(prose, 2), "Hub:contents of the box");
        ParagraphWrapper mounting = b.Heading(2, "Mounting the hub");
        d.Bookmarks.Add("Mounting", mounting.Range);
        ParagraphWrapper mountingText = b.Prose(prose, 3);
        b.Entry(mountingText, "Hub:mounting", "\\b");
        b.Entry(mountingText, "Mounting bracket", "\\t \"See Hub\"");
        b.Heading(2, "Connecting to the network");
        b.Entry(b.Prose(prose, 3), "Network:connecting");
        b.Paragraph(null, "That completes section ", Field("STYLEREF \"Heading 2\" \\w"), ". If you skipped the mounting instructions, they are ",
            Field("PAGEREF Mounting \\p"), ".");

        b.Heading(1, "Sensors", newPage: true);
        b.Paragraph(null, "This is ", Field("STYLEREF \"Heading 1\" \\n"), ". The wiring diagram is ", Field("PAGEREF Wiring \\p"), ".");
        b.Heading(2, "Temperature sensors");
        b.Entry(b.Prose(prose, 2), "Sensors:temperature");
        b.Heading(2, "Humidity sensors");
        b.Entry(b.Prose(prose, 2), "Sensors:humidity");
        ParagraphWrapper pairing = b.Heading(2, "Pairing a sensor");
        d.Bookmarks.Add("Pairing", pairing.Range);
        b.Entry(b.Prose(prose, 3), "Sensors:pairing", "\\b");
        ParagraphWrapper wiring = b.Paragraph(null, "[Diagram: wiring the external probe to the terminal block]");
        d.Bookmarks.Add("Wiring", wiring.Range);
        wiring.Range.InsertCaption("Figure", " Wiring the external probe");
        ParagraphWrapper batteries = b.Heading(2, "Batteries");
        b.Prose(prose, 4);
        ParagraphWrapper batteriesEnd = b.Paragraph(null, "Recycle used batteries at a collection point.");
        d.Bookmarks.Add("Batteries", d.Range(batteries.Range.Start, batteriesEnd.Range.End - 1));
        b.Entry(batteriesEnd, "Batteries", "\\r Batteries");

        b.Heading(1, "Alarms and notifications", newPage: true);
        b.Paragraph(null, "This is ", Field("STYLEREF \"Heading 1\" \\n"), ". The wiring diagram for external probes is ", Field("PAGEREF Wiring \\p"), ".");
        b.Heading(2, "Setting thresholds");
        b.Entry(b.Prose(prose, 3), "Alarms:thresholds", "\\b");
        b.Heading(2, "Alarm delays");
        ParagraphWrapper delays = b.Prose(prose, 2);
        b.Entry(delays, "Alarms:delays");
        b.Entry(delays, "Notifications", "\\t \"See Alarms\"");
        b.Heading(2, "Users and permissions");
        b.Entry(b.Prose(prose, 2), "Users");

        ParagraphWrapper troubleshooting = b.Heading(1, "Troubleshooting", newPage: true);
        d.Bookmarks.Add("Troubleshooting", troubleshooting.Range);
        b.Heading(2, "The status light");
        b.Entry(b.Prose(prose, 2), "Hub:status light");
        b.Paragraph(null, "If the hub was mounted near metal, move it (see page ", Field("PAGEREF Mounting \\h"), "). Pairing is described on page ",
            Field("PAGEREF Pairing \\h"), ".");
        b.Heading(2, "Firmware updates");
        b.Entry(b.Prose(prose, 2), "Firmware updates");
        b.Heading(2, "Factory reset");
        b.Entry(b.Prose(prose, 2), "Hub:factory reset");

        ParagraphWrapper index = b.Heading(1, "Index", newPage: true);
        d.Bookmarks.Add("IndexStart", index.Range);
        b.Paragraph(null, Field("INDEX \\h \"A\" \\e \", \""));
        b.Paragraph(null, "Tidewater Systems Ltd. For technical support, see the Help page in the hub's settings.");

        d.TablesOfContents.Add(d.Range(contents.Range.Start, contents.Range.Start));
        d.Sections[0].PageSetup.DifferentFirstPageHeaderFooter = true;
        d.Sections[0].Headers[HeaderFooterIndex.FirstPage].Range.Text = string.Empty;
        d.Sections[0].Footers[HeaderFooterIndex.FirstPage].Range.Text = string.Empty;
        HeaderFooter(d.Sections[0].Footers[HeaderFooterIndex.Primary].Range, "Footer", ParagraphAlignment.Center, Field("PAGE"));
        HeaderFooter(d.Sections[0].Headers[HeaderFooterIndex.Primary].Range, "Header", ParagraphAlignment.Right,
            "SensorHub 300 User Guide  |  ", Field("STYLEREF \"Heading 1\""));

        Builder.UpdateFields(d);
    }
}
