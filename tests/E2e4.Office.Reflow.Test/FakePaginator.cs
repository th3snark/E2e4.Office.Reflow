using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

using UglyToad.PdfPig.Content;
using UglyToad.PdfPig.Core;
using UglyToad.PdfPig.Fonts.Standard14Fonts;
using UglyToad.PdfPig.Writer;

namespace E2e4.Office.Reflow.Test;

/// <summary>
/// Stands in for Graph's renderer: a new page at each page break, and body fields print their stored results (the text of
/// <c>w:t</c>, never the code). <see cref="ExtraPages"/> adds blank pages at the end, to make the layout move between conversions.
/// As Graph does, a header with a <c>STYLEREF</c> field (a running head) is recalculated on every page: it shows the text of the first
/// Heading 1 on the page, or else the last one before it, or else the first one after it. A footnote is printed on the page of its
/// reference, endnotes on the last page, and a section break starts a new page unless the next section is continuous.
/// </summary>
internal sealed class FakePaginator : IReflowService
{
    public int Conversions { get; private set; }

    public Func<int, int> ExtraPages { get; set; } = _ => 0;

    public List<byte[]> Documents { get; } = [];

    public Task<byte[]> ToPdfAsync(byte[] document, string fileName, CancellationToken cancellationToken = default)
    {
        Conversions++;
        Documents.Add(document);
        List<List<string>> pages = [[]];
        List<(int Page, string Text)> headings = [];
        bool runningHead;
        using (MemoryStream stream = new(document))
        using (WordprocessingDocument word = WordprocessingDocument.Open(stream, false))
        {
            runningHead = word.MainDocumentPart!.HeaderParts.Any(part =>
                part.Header!.Descendants<FieldCode>().Any(code => code.Text.Contains("STYLEREF", StringComparison.OrdinalIgnoreCase))
                || part.Header!.Descendants<SimpleField>().Any(field => field.Instruction?.Value?.Contains("STYLEREF", StringComparison.OrdinalIgnoreCase) == true));
            Body body = word.MainDocumentPart!.Document!.Body!;
            List<SectionProperties> sectionBreaks = [.. body.Descendants<SectionProperties>()];
            List<Paragraph> paragraphs = [.. body.Elements<Paragraph>()];
            List<string> endnotes = [];
            foreach (Paragraph paragraph in paragraphs)
            {
                if (paragraph.ParagraphProperties?.ParagraphStyleId?.Val?.Value == "Heading1")
                {
                    headings.Add((pages.Count - 1, string.Concat(paragraph.Descendants<Text>().Select(t => t.Text))));
                }
                List<string> footnotes = [];
                foreach (Run run in paragraph.Descendants<Run>())
                {
                    foreach (DocumentFormat.OpenXml.OpenXmlElement child in run.ChildElements)
                    {
                        if (child is Break pageBreak && pageBreak.Type != null && pageBreak.Type.Value == BreakValues.Page)
                        {
                            pages.Add([]);
                        }
                        else if (child is Text text)
                        {
                            pages[^1].Add(text.Text);
                        }
                        else if (child is FootnoteReference footnote)
                        {
                            footnotes.Add(NoteText(word.MainDocumentPart.FootnotesPart!.Footnotes!.Elements<Footnote>().First(n => n.Id?.Value == footnote.Id?.Value)));
                        }
                        else if (child is EndnoteReference endnote)
                        {
                            endnotes.Add(NoteText(word.MainDocumentPart.EndnotesPart!.Endnotes!.Elements<Endnote>().First(n => n.Id?.Value == endnote.Id?.Value)));
                        }
                    }
                }
                //A footnote is printed at the foot of the page its reference is on.
                pages[^1].AddRange(footnotes);

                //A paragraph with section properties ends a section. The next one starts a new page unless its own break is continuous.
                SectionProperties? ending = paragraph.ParagraphProperties?.GetFirstChild<SectionProperties>();
                if (ending != null)
                {
                    SectionProperties next = sectionBreaks[sectionBreaks.IndexOf(ending) + 1];
                    if (next.GetFirstChild<SectionType>()?.Val?.Value != SectionMarkValues.Continuous)
                    {
                        pages.Add([]);
                    }
                }
            }
            //Endnotes are printed at the end of the document.
            pages[^1].AddRange(endnotes);
        }
        for (int i = ExtraPages(Conversions); i > 0; i--)
        {
            pages.Add([]);
        }
        if (runningHead && headings.Count > 0)
        {
            for (int p = 0; p < pages.Count; p++)
            {
                (int Page, string Text) head = headings.Any(h => h.Page == p) ? headings.First(h => h.Page == p)
                    : headings.Any(h => h.Page < p) ? headings.Last(h => h.Page < p)
                    : headings[0];
                pages[p].Insert(0, head.Text);
            }
        }

        PdfDocumentBuilder builder = new();
        PdfDocumentBuilder.AddedFont font = builder.AddStandard14Font(Standard14Font.Helvetica);
        foreach (List<string> lines in pages)
        {
            PdfPageBuilder page = builder.AddPage(UglyToad.PdfPig.Content.PageSize.A4);
            double y = 800;
            foreach (string line in lines)
            {
                page.AddText(line, 10, new PdfPoint(20, y), font);
                y -= 12;
            }
        }
        return Task.FromResult(builder.Build());
    }

    private static string NoteText(DocumentFormat.OpenXml.OpenXmlElement note)
    {
        return string.Concat(note.Descendants<Text>().Select(t => t.Text));
    }
}
