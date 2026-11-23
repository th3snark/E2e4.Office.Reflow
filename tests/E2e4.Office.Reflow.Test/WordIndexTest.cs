using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

using E2e4.Office.Reflow.Word;

using OpenXml.Wrappers.Word;

namespace E2e4.Office.Reflow.Test;

public sealed class WordIndexTest
{
    private readonly FakePaginator _renderer = new();

    private static void Entry(WordprocessingDocumentWrapper d, string text, string code)
    {
        ParagraphWrapper p = d.Paragraphs.Add();
        p.Range.Text = text;
        d.Fields.Add(p.Range, code);
    }

    private static void PageBreak(WordprocessingDocumentWrapper d)
    {
        d.Paragraphs.Add().Range.InsertBreak(BreakType.PageBreak);
    }

    //Page 1: Apple, Banana (bold), Zebra, and an entry of another type. Page 2: Apple again (italic), Kiwi's cross-reference, and the start
    //of the Span bookmark. Page 3: the end of Span, then the index, with letter headings.
    private static byte[] CreateDocument(string indexCode = "INDEX \\h \"A\"")
    {
        using MemoryStream stream = new();
        using (WordprocessingDocumentWrapper d = WordprocessingDocumentWrapper.Create(stream, true, false))
        {
            d.Paragraphs[0].Range.Text = "Fruit and other things";
            Entry(d, "Apples.", "XE \"Fruit:Apple\"");
            Entry(d, "Bananas.", "XE \"Fruit:Banana\" \\b");
            Entry(d, "Zebras.", "XE \"Zebra\"");
            Entry(d, "Not indexed here.", "XE \"Other\" \\f \"x\"");
            PageBreak(d);
            Entry(d, "Apples again.", "XE \"Fruit:Apple\" \\i");
            Entry(d, "Kiwis.", "XE \"Kiwi\" \\t \"See Fruit\"");
            ParagraphWrapper spanStart = d.Paragraphs.Add();
            spanStart.Range.Text = "The span starts here.";
            PageBreak(d);
            ParagraphWrapper spanEnd = d.Paragraphs.Add();
            spanEnd.Range.Text = "and ends here.";
            d.Bookmarks.Add("Span", d.Range(spanStart.Range.Start, spanEnd.Range.End - 1));
            Entry(d, string.Empty, "XE \"Span\" \\r Span");
            ParagraphWrapper index = d.Paragraphs.Add();
            index.Range.Text = string.Empty;
            d.Fields.Add(index.Range, indexCode).Result.Text = "?";
        }
        return stream.ToArray();
    }

    //The paragraphs of the index: their style and text.
    private static List<(string Style, string Text)> IndexOf(byte[] document)
    {
        using MemoryStream stream = new(document);
        using WordprocessingDocument word = WordprocessingDocument.Open(stream, false);
        return [.. word.MainDocumentPart!.Document!.Body!.Elements<Paragraph>()
            .Where(p => p.ParagraphProperties?.ParagraphStyleId?.Val?.Value?.StartsWith("Index", StringComparison.Ordinal) == true)
            .Select(p => (p.ParagraphProperties!.ParagraphStyleId!.Val!.Value!,
                string.Concat(p.Descendants().Select(e => e is Text t ? t.Text
                    : e is TabChar tab && !tab.Parent!.Elements<FieldCode>().Any() ? "\t" : string.Empty))))];
    }

    [Fact]
    public async Task Reflow_BuildsTheIndexFromTheEntries()
    {
        WordReflowResult result = await new WordReflower(_renderer).ReflowAsync(CreateDocument(), "index.docx");

        Assert.Equal(
        [
            ("IndexHeading", "F"),
            ("Index1", "Fruit"),
            ("Index2", "Apple, 1, 2"),
            ("Index2", "Banana, 1"),
            ("IndexHeading", "K"),
            ("Index1", "Kiwi. See Fruit"),
            ("IndexHeading", "S"),
            ("Index1", "Span, 2–3"),
            ("IndexHeading", "Z"),
            ("Index1", "Zebra, 1"),
        ], IndexOf(result.Document));
        Assert.True(result.Stable);
        Assert.Empty(result.Warnings);
    }

    [Fact]
    public async Task Reflow_MakesPageNumbersBoldOrItalicAsTheEntriesAsk()
    {
        WordReflowResult result = await new WordReflower(_renderer).ReflowAsync(CreateDocument(), "index.docx");

        using MemoryStream stream = new(result.Document);
        using WordprocessingDocument word = WordprocessingDocument.Open(stream, false);
        List<Run> runs = [.. word.MainDocumentPart!.Document!.Body!.Descendants<Run>()];
        Run bold = runs.Single(r => r.InnerText == "1" && r.Parent!.InnerText.StartsWith("Banana", StringComparison.Ordinal));
        Run italic = runs.Single(r => r.InnerText == "2" && r.Parent!.InnerText.StartsWith("Apple", StringComparison.Ordinal));
        Assert.NotNull(bold.RunProperties?.Bold);
        Assert.NotNull(italic.RunProperties?.Italic);
    }

    [Fact]
    public async Task Reflow_UsesTheIndexSeparatorsAndEntryType()
    {
        WordReflowResult result = await new WordReflower(_renderer).ReflowAsync(CreateDocument("INDEX \\e \"\t\" \\l \"; \" \\f \"x\""), "typed.docx");

        Assert.Equal([("Index1", "Other\t1")], IndexOf(result.Document));
    }

    [Fact]
    public async Task Reflow_GivesTheSameIndexWhenRunAgain()
    {
        WordReflowResult first = await new WordReflower(_renderer).ReflowAsync(CreateDocument(), "index.docx");
        WordReflowResult second = await new WordReflower(_renderer).ReflowAsync(first.Document, "index.docx");

        Assert.Equal(IndexOf(first.Document), IndexOf(second.Document));
        Assert.Equal(1, second.Conversions);
    }

    [Fact]
    public async Task Reflow_SaysWhenThereAreNoEntries()
    {
        byte[] document;
        using (MemoryStream stream = new())
        {
            using (WordprocessingDocumentWrapper d = WordprocessingDocumentWrapper.Create(stream, true, false))
            {
                d.Paragraphs[0].Range.Text = string.Empty;
                d.Fields.Add(d.Paragraphs[0].Range, "INDEX").Result.Text = "?";
            }
            document = stream.ToArray();
        }

        WordReflowResult result = await new WordReflower(_renderer).ReflowAsync(document, "empty.docx");

        //As Word writes it: the message in bold, in the field's own paragraph, not in an index style.
        Assert.Empty(IndexOf(result.Document));
        using MemoryStream output = new(result.Document);
        using WordprocessingDocument word = WordprocessingDocument.Open(output, false);
        Assert.Contains(word.MainDocumentPart!.Document!.Body!.Descendants<Run>(),
            r => r.InnerText == "No index entries found." && r.RunProperties?.Bold != null);
    }

    [Fact]
    public async Task Reflow_DoesNotConvertForEntriesWithoutAnIndex()
    {
        byte[] document;
        using (MemoryStream stream = new())
        {
            using (WordprocessingDocumentWrapper d = WordprocessingDocumentWrapper.Create(stream, true, false))
            {
                d.Paragraphs[0].Range.Text = "Apples.";
                d.Fields.Add(d.Paragraphs[0].Range, "XE \"Apple\"");
            }
            document = stream.ToArray();
        }

        WordReflowResult result = await new WordReflower(_renderer).ReflowAsync(document, "entries.docx");

        Assert.Equal(0, result.Conversions);
        Assert.Same(document, result.Document);
    }

    //Two chapters, each a Heading 1 holding a SEQ Chapter field: chapter 1 on page 1 (Apple, Kiwi's cross-reference), chapter 2 on page
    //2 (Banana, Zebra and Apple again, inside the bookmark Second). Then the index.
    private static byte[] CreateChapters(string indexCode)
    {
        using MemoryStream stream = new();
        using (WordprocessingDocumentWrapper d = WordprocessingDocumentWrapper.Create(stream, true, false))
        {
            d.Paragraphs[0].Range.Text = "Fruit chapter ";
            d.Paragraphs[0].Style = "Heading 1";
            d.Fields.Add(d.Paragraphs[0].Range, "SEQ Chapter").Result.Text = "?";
            Entry(d, "Apples.", "XE \"Fruit:Apple\"");
            Entry(d, "Kiwis.", "XE \"Kiwi\" \\t \"See Fruit\"");
            PageBreak(d);
            ParagraphWrapper second = d.Paragraphs.Add();
            second.Range.Text = "Animal chapter ";
            second.Style = "Heading 1";
            d.Fields.Add(second.Range, "SEQ Chapter").Result.Text = "?";
            ParagraphWrapper first = d.Paragraphs.Add();
            first.Range.Text = "Bananas.";
            d.Fields.Add(first.Range, "XE \"Fruit:Banana\"");
            Entry(d, "Zebras.", "XE \"Zebra\"");
            ParagraphWrapper last = d.Paragraphs.Add();
            last.Range.Text = "Apples again.";
            d.Fields.Add(last.Range, "XE \"Fruit:Apple\"");
            d.Bookmarks.Add("Second", d.Range(first.Range.Start, last.Range.End - 1));
            ParagraphWrapper index = d.Paragraphs.Add();
            index.Range.Text = string.Empty;
            d.Fields.Add(index.Range, indexCode).Result.Text = "?";
        }
        return stream.ToArray();
    }

    [Theory]
    [InlineData("INDEX \\s Chapter \\d \".\"", "Fruit|Apple, 1.1, 2.2|Banana, 2.2|Kiwi. See Fruit|Zebra, 2.2")]
    [InlineData("INDEX \\b Second", "Fruit|Apple, 2|Banana, 2|Zebra, 2")]
    [InlineData("INDEX \\p \"a--k\"", "Fruit|Apple, 1, 2|Banana, 2|Kiwi. See Fruit")]
    [InlineData("INDEX \\r", "Fruit: Apple, 1, 2; Banana, 2|Kiwi. See Fruit|Zebra, 2")]
    [InlineData("INDEX \\k \"; \"", "Fruit|Apple, 1, 2|Banana, 2|Kiwi; See Fruit|Zebra, 2")]
    public async Task Reflow_AppliesTheIndexSwitches(string indexCode, string expected)
    {
        WordReflowResult result = await new WordReflower(_renderer).ReflowAsync(CreateChapters(indexCode), "chapters.docx");

        Assert.Equal(expected, string.Join("|", IndexOf(result.Document).Select(l => l.Text)));
        Assert.Empty(result.Warnings);
    }

    [Fact]
    public async Task Reflow_AddsTheIndexStylesTheDocumentLacks()
    {
        WordReflowResult result = await new WordReflower(_renderer).ReflowAsync(CreateDocument(), "index.docx");

        using MemoryStream stream = new(result.Document);
        using WordprocessingDocument word = WordprocessingDocument.Open(stream, false);
        Dictionary<string, Style> styles = word.MainDocumentPart!.StyleDefinitionsPart!.Styles!.Elements<Style>().ToDictionary(s => s.StyleId!.Value!);
        Assert.Equal("index heading", styles["IndexHeading"].StyleName!.Val!.Value);
        Assert.Equal("index 2", styles["Index2"].StyleName!.Val!.Value);
        Assert.Equal("480", styles["Index2"].StyleParagraphProperties!.Indentation!.Left!.Value);
    }
}
