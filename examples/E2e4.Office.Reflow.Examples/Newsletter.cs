using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

using OpenXml.Wrappers.Word;

using static E2e4.Office.Reflow.Examples.Builder;

namespace E2e4.Office.Reflow.Examples;

/// <summary>
/// 05: a community newsletter. An "Inside this issue" box and a "Continued on page n" box (fields in text boxes), a story continued from
/// an earlier page, page numbers in words and as ordinals (\* CardText, \* OrdText), and a noticeboard in a continuous section whose
/// length is given in words.
/// </summary>
internal static class Newsletter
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
                Ooxml.BreakSectionBefore(word, "Noticeboard", SectionMarkValues.Continuous);
            }
            return stream.ToArray();
        }
    }

    private static void Write(WordprocessingDocumentWrapper d)
    {
        Builder b = new(d);
        Prose prose = Prose.Community;

        b.Paragraph("Title", "Harbourline Village News");
        ParagraphWrapper issue = b.Paragraph("Subtitle", "Spring 2026, issue 41. This issue has ", Field("NUMPAGES \\* CardText"), " pages.");
        ShapeWrapper inside = d.Shapes.AddTextbox(TextOrientation.Horizontal, 360, 160, 180, 75, issue.Range);
        inside.WrapFormat.Type = WrapType.Square;
        inside.TextFrame.TextRange.Text = "Inside this issue:";
        //The paragraph's range: the wrapper (1.9.0) cannot add a field to a text box's whole range (E2e4.OpenXml.Wrappers issue #89).
        Append(inside.TextFrame.TextRange.Paragraphs[0].Range,
            " library hours, page ", Field("PAGEREF Library \\h"),
            "; football, page ", Field("PAGEREF Football \\h"),
            "; the noticeboard, page ", Field("PAGEREF Noticeboard \\h"), ".");

        ParagraphWrapper trees = b.Heading(1, "Three hundred trees for the river path");
        d.Bookmarks.Add("Trees", trees.Range);
        b.Paragraph(null, "More than three hundred native trees now line the river path between the old mill and the footbridge, after two "
            + "weekends of planting in March. Oak, hazel, rowan and wild cherry were chosen with advice from the county's woodland officer, and "
            + "the saplings were given by the parish council and two local nurseries.");
        b.Paragraph(null, "Over ninety volunteers took part, from the primary school's eco club to members of the walking group, and the "
            + "youngest planter was just four years old. Each tree has a numbered tag, and families who planted one can follow its progress on "
            + "the board by the footbridge.");
        ParagraphWrapper teaser = b.Paragraph(null, "The planting days were the best attended the group has organised.");
        ShapeWrapper continued = d.Shapes.AddTextbox(TextOrientation.Horizontal, 360, 640, 180, 40, teaser.Range);
        continued.WrapFormat.Type = WrapType.Square;
        continued.TextFrame.TextRange.Text = "Story continues";
        Append(continued.TextFrame.TextRange.Paragraphs[0].Range, " on page ", Field("PAGEREF TreesContinued \\h"), ".");

        ParagraphWrapper library = b.Heading(1, "New library opening hours", newPage: true);
        d.Bookmarks.Add("Library", library.Range);
        b.Paragraph(null, "From the first of May, the library will stay open until seven on Tuesdays and Thursdays, and open from nine until one "
            + "on Saturdays. The changes follow last autumn's survey, in which most of the 240 people who replied asked for evening opening.");
        b.Paragraph(null, "The homework club moves to Thursday evenings, and the knit-and-natter group to Tuesday afternoons. The book drop "
            + "by the door is emptied every morning, so returns can be made at any time.");
        ParagraphWrapper football = b.Heading(1, "A season to remember");
        d.Bookmarks.Add("Football", football.Range);
        b.Paragraph(null, "Harbourline Juniors had their best season since the club was founded, with all five teams finishing in the top "
            + "half of their leagues.");
        b.Paragraph(null, "The under-twelves reached the county cup final for the first time, losing 2-1 to Westbrook after extra time in "
            + "front of more than three hundred supporters.");
        b.Paragraph(null, "The club is looking for coaches and helpers for next season. No experience is needed, and training and "
            + "safeguarding checks are provided.");

        ParagraphWrapper rest = b.Heading(1, "Three hundred trees (continued)", newPage: true);
        d.Bookmarks.Add("TreesContinued", rest.Range);
        b.Paragraph(null, "Continued from page ", Field("PAGEREF Trees \\h"), ".");
        b.Paragraph(null, "The planting is the first stage of a three-year plan for a green corridor from the village to the estuary. Next "
            + "winter the group hopes to plant a hedge along the field boundary by the allotments, and to put in two benches made from timber "
            + "brought down in the storms.");
        b.Paragraph(null, "Thanks go to everyone who gave their time, to the Harbour Inn for the soup and sandwiches, and to Saltings Farm "
            + "for the loan of a tractor and trailer. The group meets on the second Sunday of each month, and new members are always welcome.");

        //The noticeboard: a continuous section (made after writing: see Create), so it starts part-way down the page.
        ParagraphWrapper noticeboard = b.Heading(1, "Noticeboard");
        d.Bookmarks.Add("Noticeboard", noticeboard.Range);
        b.Paragraph(null, "The noticeboard runs over ", Field("SECTIONPAGES \\* CardText"), " pages this time.");
        b.Prose(prose, 6);
        b.Paragraph(null, "You have reached the ", Field("PAGE \\* OrdText"), " and last page. The next issue is out in June.");

        HeaderFooter(d.Sections[0].Footers[HeaderFooterIndex.Primary].Range, "Footer", ParagraphAlignment.Center,
            "Harbourline Village News, spring 2026  ", Field("PAGE \\* ArabicDash"));

        Builder.UpdateFields(d);
    }
}
