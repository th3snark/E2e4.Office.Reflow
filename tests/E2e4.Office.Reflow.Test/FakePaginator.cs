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
/// Heading 1 on the page, or else the last one before it, or else the first one after it.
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
            foreach (Paragraph paragraph in word.MainDocumentPart!.Document!.Body!.Elements<Paragraph>())
            {
                if (paragraph.ParagraphProperties?.ParagraphStyleId?.Val?.Value == "Heading1")
                {
                    headings.Add((pages.Count - 1, string.Concat(paragraph.Descendants<Text>().Select(t => t.Text))));
                }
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
                    }
                }
            }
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
}
