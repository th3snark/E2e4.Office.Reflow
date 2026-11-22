using E2e4.Office.Reflow.Word;

using OpenXml.Wrappers.Word;

namespace E2e4.Office.Reflow.Test;

public sealed class WordReflowerTest
{
    private readonly FakePaginator _renderer = new();

    //Four chapters: chapter n starts after n - 1 page breaks, with chapter 3 a page later still, so the headings are on pages 1, 2, 4 and 5.
    //Before them: a table of contents, "Chapter 4 is on page {PAGEREF}", "Page {PAGE} of {NUMPAGES}", all with placeholder results.
    private static byte[] CreateDocument()
    {
        using MemoryStream stream = new();
        using (WordprocessingDocumentWrapper d = WordprocessingDocumentWrapper.Create(stream, true, false))
        {
            d.Paragraphs[0].Range.Text = "Spike";
            ParagraphWrapper reference = d.Paragraphs.Add();
            reference.Range.Text = "Chapter 4 is on page ";
            ParagraphWrapper position = d.Paragraphs.Add();
            position.Range.Text = "Page ";
            d.Fields.Add(position.Range, FieldType.Page).Result.Text = "0";
            position.Range.InsertAfter(" of ");
            d.Fields.Add(position.Range, FieldType.NumPages).Result.Text = "0";
            ParagraphWrapper contents = d.Paragraphs.Add();
            contents.Range.Text = string.Empty;

            for (int chapter = 1; chapter <= 4; chapter++)
            {
                if (chapter > 1)
                {
                    d.Paragraphs.Add().Range.InsertBreak(BreakType.PageBreak);
                }
                if (chapter == 3)
                {
                    d.Paragraphs.Add().Range.Text = "A page of introduction.";
                    d.Paragraphs.Add().Range.InsertBreak(BreakType.PageBreak);
                }
                ParagraphWrapper heading = d.Paragraphs.Add();
                heading.Range.Text = "Chapter " + chapter;
                heading.Style = "Heading 1";
                if (chapter == 4)
                {
                    d.Bookmarks.Add("ChapterFour", heading.Range);
                }
                d.Paragraphs.Add().Range.Text = "Text of chapter " + chapter + ".";
            }

            d.Range(reference.Range.End - 1, reference.Range.End - 1).InsertCrossReference("ChapterFour", CrossReferenceKind.PageNumber, false);
            d.TablesOfContents.Add(d.Range(contents.Range.Start, contents.Range.Start));
        }
        return stream.ToArray();
    }

    private static List<(string Code, string Result)> FieldsOf(byte[] document)
    {
        using MemoryStream stream = new(document);
        using WordprocessingDocumentWrapper d = WordprocessingDocumentWrapper.Open(stream, false);
        return d.Fields.Select(f => (f.Code.Text.Trim(), f.Result.Text)).ToList();
    }

    private static string TextOf(byte[] document)
    {
        using MemoryStream stream = new(document);
        using WordprocessingDocumentWrapper d = WordprocessingDocumentWrapper.Open(stream, false);
        return d.Range(0, d.Content.End).Text;
    }

    [Fact]
    public async Task Reflow_FillsInTheTocPageRefPageAndNumPages()
    {
        WordReflowResult result = await new WordReflower(_renderer).ReflowAsync(CreateDocument(), "spike.docx");

        List<(string Code, string Result)> fields = FieldsOf(result.Document);
        Assert.Equal("5", fields.Single(f => f.Code.StartsWith("PAGEREF ChapterFour", StringComparison.Ordinal)).Result);
        Assert.Equal("1", fields.Single(f => f.Code.StartsWith("PAGE ", StringComparison.Ordinal) || f.Code == "PAGE").Result);
        Assert.Equal("5", fields.Single(f => f.Code.StartsWith("NUMPAGES", StringComparison.Ordinal)).Result);
        Assert.Equal(["1", "2", "4", "5"], fields.Where(f => f.Code.StartsWith("PAGEREF _Toc", StringComparison.Ordinal)).Select(f => f.Result));
        Assert.True(result.Stable);
        Assert.Equal(2, result.Conversions);
        Assert.Empty(result.Warnings);
    }

    [Fact]
    public async Task Reflow_LeavesNoMarkersInTheResult()
    {
        WordReflowResult result = await new WordReflower(_renderer).ReflowAsync(CreateDocument(), "spike.docx");

        Assert.DoesNotContain("QZ", TextOf(result.Document), StringComparison.Ordinal);
        Assert.Contains("QZ", TextOf(_renderer.Documents[0]), StringComparison.Ordinal);
    }

    [Fact]
    public async Task Reflow_DoesNotConvertADocumentWithoutLayoutFields()
    {
        byte[] document;
        using (MemoryStream stream = new())
        {
            using (WordprocessingDocumentWrapper d = WordprocessingDocumentWrapper.Create(stream, true, false))
            {
                d.Paragraphs[0].Range.Text = "No fields here.";
            }
            document = stream.ToArray();
        }

        WordReflowResult result = await new WordReflower(_renderer).ReflowAsync(document, "plain.docx");

        Assert.Same(document, result.Document);
        Assert.Equal(0, result.Conversions);
        Assert.Equal(0, _renderer.Conversions);
    }

    [Fact]
    public async Task Reflow_ReportsAPageRefToAMissingBookmark()
    {
        byte[] document;
        using (MemoryStream stream = new())
        {
            using (WordprocessingDocumentWrapper d = WordprocessingDocumentWrapper.Create(stream, true, false))
            {
                d.Paragraphs[0].Range.Text = "See page ";
                d.Fields.Add(d.Paragraphs[0].Range, "PAGEREF Nowhere").Result.Text = "9";
            }
            document = stream.ToArray();
        }

        WordReflowResult result = await new WordReflower(_renderer).ReflowAsync(document, "missing.docx");

        Assert.Contains(result.Warnings, w => w.Contains("Nowhere", StringComparison.Ordinal));
        Assert.Equal("9", FieldsOf(result.Document).Single().Result);
    }

    [Fact]
    public async Task Reflow_RefusesAFileThatIsNotAWordDocument()
    {
        ReflowException exception = await Assert.ThrowsAsync<ReflowException>(
            () => new WordReflower(_renderer).ReflowAsync([0x50, 0x4B, 1, 2, 3, 4, 5, 6], "junk.docx"));

        Assert.StartsWith("The file could not be opened as a Word document", exception.Message, StringComparison.Ordinal);
        Assert.Null(exception.StatusCode);
        Assert.Equal(0, _renderer.Conversions);
    }

    [Fact]
    public async Task Reflow_StopsAfterTheMaximumPassesWhenTheLayoutKeepsMoving()
    {
        _renderer.ExtraPages = conversion => conversion;

        WordReflowResult result = await new WordReflower(_renderer, maximumPasses: 3).ReflowAsync(CreateDocument(), "moving.docx");

        Assert.False(result.Stable);
        Assert.Equal(3, result.Conversions);
        Assert.Equal("8", FieldsOf(result.Document).Single(f => f.Code.StartsWith("NUMPAGES", StringComparison.Ordinal)).Result);
    }

    //A title page with the table of contents, then chapter 1 on page 2 and chapter 2 on page 3, under a running head (a header with
    //STYLEREF "Heading 1"). On page 1 the running head shows chapter 1, the first heading after it.
    private static byte[] CreateDocumentWithRunningHead()
    {
        using MemoryStream stream = new();
        using (WordprocessingDocumentWrapper d = WordprocessingDocumentWrapper.Create(stream, true, false))
        {
            d.Paragraphs[0].Range.Text = "Report";
            ParagraphWrapper contents = d.Paragraphs.Add();
            contents.Range.Text = string.Empty;
            for (int chapter = 1; chapter <= 2; chapter++)
            {
                d.Paragraphs.Add().Range.InsertBreak(BreakType.PageBreak);
                ParagraphWrapper heading = d.Paragraphs.Add();
                heading.Range.Text = "Chapter " + chapter;
                heading.Style = "Heading 1";
                d.Paragraphs.Add().Range.Text = "Text of chapter " + chapter + ".";
            }
            d.TablesOfContents.Add(d.Range(contents.Range.Start, contents.Range.Start));

            RangeWrapper header = d.Sections[0].Headers[HeaderFooterIndex.Primary].Range;
            header.Text = "Running head: ";
            header.Fields.Add(header, "STYLEREF \"Heading 1\"").Result.Text = "?";
        }
        return stream.ToArray();
    }

    [Fact]
    public async Task Reflow_IsNotMisledByARunningHeadThatQuotesTheHeadings()
    {
        WordReflowResult result = await new WordReflower(_renderer).ReflowAsync(CreateDocumentWithRunningHead(), "running.docx");

        Assert.Equal(["2", "3"], FieldsOf(result.Document).Where(f => f.Code.StartsWith("PAGEREF", StringComparison.Ordinal)).Select(f => f.Result));
        Assert.Empty(result.Warnings);
    }

    [Fact]
    public async Task Reflow_KeepsTheRunningHeadAsAFieldInTheResult()
    {
        WordReflowResult result = await new WordReflower(_renderer).ReflowAsync(CreateDocumentWithRunningHead(), "running.docx");

        using MemoryStream stream = new(result.Document);
        using WordprocessingDocumentWrapper d = WordprocessingDocumentWrapper.Open(stream, false);
        FieldWrapper runningHead = Assert.Single(d.Sections[0].Headers[HeaderFooterIndex.Primary].Range.Fields);
        Assert.Equal("STYLEREF \"Heading 1\"", runningHead.Code.Text.Trim());
    }

    [Fact]
    public async Task Reflow_WritesNumbersInTheFieldsFormat()
    {
        byte[] document;
        using (MemoryStream stream = new())
        {
            using (WordprocessingDocumentWrapper d = WordprocessingDocumentWrapper.Create(stream, true, false))
            {
                string[] codes = ["PAGE \\* ROMAN", "NUMPAGES \\* roman \\* MERGEFORMAT", "PAGEREF Target \\* ALPHABETIC \\h", "NUMPAGES \\* CardText \\* FirstCap", "NUMPAGES \\* DollarText"];
                d.Paragraphs[0].Range.Text = "Formats";
                foreach (string code in codes)
                {
                    ParagraphWrapper p = d.Paragraphs.Add();
                    p.Range.Text = code + ": ";
                    d.Fields.Add(p.Range, code).Result.Text = "?";
                }
                d.Paragraphs.Add().Range.InsertBreak(BreakType.PageBreak);
                d.Paragraphs.Add().Range.InsertBreak(BreakType.PageBreak);
                ParagraphWrapper target = d.Paragraphs.Add();
                target.Range.Text = "The target";
                d.Bookmarks.Add("Target", target.Range);
            }
            document = stream.ToArray();
        }

        WordReflowResult result = await new WordReflower(_renderer).ReflowAsync(document, "formats.docx");

        Assert.Equal(["I", "iii", "C", "Three", "3"], FieldsOf(result.Document).Select(f => f.Result));
        Assert.Equal(["The \\* DollarText number format is not supported; those numbers are written in digits."], result.Warnings);
    }
}
