using System.Net;

using OpenXml.Wrappers.Word;

namespace E2e4.Office.Reflow.Test;

public sealed class OfficeReflowerTest
{
    private static readonly byte[] Workbook = [1, 2, 3];
    private static readonly byte[] Recalculated = [4, 5, 6];

    private readonly FakePaginator _renderer = new();
    private readonly List<string> _recalculated = [];

    private OfficeReflower CreateReflower()
    {
        return new OfficeReflower(_renderer, (workbook, fileName, _) =>
        {
            _recalculated.Add(fileName);
            Assert.Equal(Workbook, workbook);
            return Task.FromResult(Recalculated);
        });
    }

    //Two pages, with "Pages: {NUMPAGES}" on the first holding a placeholder result.
    private static byte[] CreateDocument()
    {
        using MemoryStream stream = new();
        using (WordprocessingDocumentWrapper d = WordprocessingDocumentWrapper.Create(stream, true, false))
        {
            ParagraphWrapper count = d.Paragraphs[0];
            count.Range.Text = "Pages: ";
            d.Fields.Add(count.Range, FieldType.NumPages).Result.Text = "0";
            d.Paragraphs.Add().Range.InsertBreak(BreakType.PageBreak);
            d.Paragraphs.Add().Range.Text = "Page two.";
        }
        return stream.ToArray();
    }

    private static string NumPagesOf(byte[] document)
    {
        using MemoryStream stream = new(document);
        using WordprocessingDocumentWrapper d = WordprocessingDocumentWrapper.Open(stream, false);
        return d.Fields.Single().Result.Text;
    }

    [Theory]
    [InlineData("report.docx", true)]
    [InlineData("Report.DOCM", true)]
    [InlineData("book.xlsx", true)]
    [InlineData("book.xlsm", true)]
    [InlineData("notes.txt", false)]
    [InlineData("old.doc", false)]
    [InlineData("noextension", false)]
    public void IsSupported_TakesWordDocumentsAndWorkbooks(string fileName, bool supported)
    {
        Assert.Equal(supported, OfficeReflower.IsSupported(fileName));
    }

    [Fact]
    public async Task Reflow_ReflowsAWordDocument()
    {
        IReadOnlyList<ReflowOutput> outputs = await CreateReflower().ReflowAsync(CreateDocument(), "report.docx");

        ReflowOutput output = Assert.Single(outputs);
        Assert.Equal("report.docx", output.FileName);
        Assert.Equal("2", NumPagesOf(output.Content));
        Assert.Equal(2, output.Conversions);
        Assert.True(output.Stable);
        Assert.Empty(_recalculated);
    }

    [Fact]
    public async Task Reflow_AlsoConvertsTheReflowedDocumentToPdfWhenAsked()
    {
        IReadOnlyList<ReflowOutput> outputs = await CreateReflower().ReflowAsync(CreateDocument(), Path.Combine("work", "report.docx"), alsoPdf: true);

        Assert.Collection(outputs,
            document => Assert.Equal("report.docx", document.FileName),
            pdf =>
            {
                Assert.Equal("report.pdf", pdf.FileName);
                Assert.StartsWith("%PDF", System.Text.Encoding.ASCII.GetString(pdf.Content, 0, 4), StringComparison.Ordinal);
            });
        Assert.Equal(3, _renderer.Conversions);
        Assert.Equal("2", NumPagesOf(_renderer.Documents[^1]));
    }

    [Fact]
    public async Task Reflow_RecalculatesAWorkbookAndIgnoresThePdfSwitch()
    {
        IReadOnlyList<ReflowOutput> outputs = await CreateReflower().ReflowAsync(Workbook, "book.xlsx", alsoPdf: true);

        ReflowOutput output = Assert.Single(outputs);
        Assert.Equal("book.xlsx", output.FileName);
        Assert.Equal(Recalculated, output.Content);
        Assert.Empty(output.Warnings);
        Assert.Equal(["book.xlsx"], _recalculated);
        Assert.Equal(0, _renderer.Conversions);
    }

    [Fact]
    public async Task Reflow_RefusesAnUnsupportedFile()
    {
        ReflowException e = await Assert.ThrowsAsync<ReflowException>(() => CreateReflower().ReflowAsync([1], "notes.txt"));

        Assert.Contains("notes.txt", e.Message, StringComparison.Ordinal);
        Assert.Equal(0, _renderer.Conversions);
    }

    [Fact]
    public async Task Reflow_RefusesAWordDocumentOverTheConversionLimitBeforeCallingGraph()
    {
        byte[] large = new byte[Graph.GraphConverter.MaximumDocumentSize + 1];

        ReflowException e = await Assert.ThrowsAsync<ReflowException>(() => CreateReflower().ReflowAsync(large, "big.docx"));

        Assert.Contains("2 MB", e.Message, StringComparison.Ordinal);
        Assert.Equal(0, _renderer.Conversions);
    }

    [Fact]
    public async Task Reflow_ThroughGraph_ReportsWhatGraphRefused()
    {
        using FakeGraphHandler graph = new();
        graph.Enqueue(HttpMethod.Put, () => new HttpResponseMessage(HttpStatusCode.Forbidden) { Content = new StringContent("accessDenied") });
        using HttpClient http = new(graph);

        ReflowException e = await Assert.ThrowsAsync<ReflowException>(
            () => new OfficeReflower(http, new FakeCredential()).ReflowAsync(Workbook, "book.xlsx"));

        Assert.Equal(HttpStatusCode.Forbidden, e.StatusCode);
        Assert.Contains("accessDenied", e.Message, StringComparison.Ordinal);
    }
}
