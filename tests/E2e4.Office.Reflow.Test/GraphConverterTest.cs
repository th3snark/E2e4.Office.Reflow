using System.Net;

using E2e4.Office.Reflow.Graph;

namespace E2e4.Office.Reflow.Test;

public sealed class GraphConverterTest : IDisposable
{
    private static readonly byte[] Document = [1, 2, 3];
    private static readonly byte[] Pdf = [0x25, 0x50, 0x44, 0x46];

    private readonly FakeGraphHandler _graph = new();
    private readonly HttpClient _http;
    private readonly List<TimeSpan> _waits = [];

    public GraphConverterTest()
    {
        _http = new HttpClient(_graph);
    }

    public void Dispose()
    {
        _http.Dispose();
        _graph.Dispose();
    }

    private GraphConverter CreateConverter(GraphOptions? options = null)
    {
        return new GraphConverter(_http, new FakeCredential(), options, (wait, _) =>
        {
            _waits.Add(wait);
            return Task.CompletedTask;
        });
    }

    private static HttpResponseMessage PdfResponse()
    {
        return new HttpResponseMessage(HttpStatusCode.OK) { Content = new ByteArrayContent(Pdf) };
    }

    [Fact]
    public async Task ToPdf_UploadsConvertsAndDeletesTheJobFolder()
    {
        _graph.Enqueue(HttpMethod.Get, PdfResponse);

        byte[] result = await CreateConverter().ToPdfAsync(Document, "Report 1.docx");

        Assert.Equal(Pdf, result);
        Assert.Collection(_graph.Requests,
            upload =>
            {
                Assert.Equal(HttpMethod.Put, upload.Method);
                Assert.Matches(@"^https://graph\.microsoft\.com/v1\.0/me/drive/root:/E2e4\.Office\.Reflow/[0-9a-f]{32}/Report%201\.docx:/content$", upload.Uri.AbsoluteUri);
                Assert.Equal(Document, upload.Body);
            },
            convert =>
            {
                Assert.Equal(HttpMethod.Get, convert.Method);
                Assert.EndsWith("/Report%201.docx:/content?format=pdf", convert.Uri.AbsoluteUri, StringComparison.Ordinal);
            },
            delete =>
            {
                Assert.Equal(HttpMethod.Post, delete.Method);
                Assert.Matches(@"/root:/E2e4\.Office\.Reflow/[0-9a-f]{32}:/permanentDelete$", delete.Uri.AbsoluteUri);
            });
        Assert.All(_graph.Requests, r => Assert.Equal("Bearer " + FakeCredential.Token, r.Authorization));
    }

    [Fact]
    public async Task ToPdf_UsesTheConfiguredDriveAndFolder()
    {
        _graph.Enqueue(HttpMethod.Get, PdfResponse);

        await CreateConverter(new GraphOptions { Drive = "drives/abc", JobFolder = "Jobs" }).ToPdfAsync(Document, "a.docx");

        Assert.StartsWith("https://graph.microsoft.com/v1.0/drives/abc/root:/Jobs/", _graph.Requests[0].Uri.AbsoluteUri, StringComparison.Ordinal);
    }

    [Fact]
    public async Task ToPdf_RefusesADocumentOverTwoMegabytes()
    {
        byte[] large = new byte[GraphConverter.MaximumDocumentSize + 1];

        await Assert.ThrowsAsync<ReflowException>(() => CreateConverter().ToPdfAsync(large, "large.docx"));
        Assert.Empty(_graph.Requests);
    }

    [Fact]
    public async Task ToPdf_DeletesTheJobFolderWhenTheConversionFails()
    {
        _graph.Enqueue(HttpMethod.Get, () => new HttpResponseMessage(HttpStatusCode.NotAcceptable) { Content = new StringContent("{\"error\":{\"code\":\"notSupported\"}}") });

        ReflowException exception = await Assert.ThrowsAsync<ReflowException>(() => CreateConverter().ToPdfAsync(Document, "a.docx"));

        Assert.Equal(HttpStatusCode.NotAcceptable, exception.StatusCode);
        Assert.Equal("notSupported", exception.GraphErrorCode);
        Assert.Contains("notSupported", exception.Message, StringComparison.Ordinal);
        Assert.EndsWith(":/permanentDelete", _graph.Requests[^1].Uri.AbsoluteUri, StringComparison.Ordinal);
    }

    //permanentDelete needs Files.ReadWrite.All or Sites.ReadWrite.All for an app; under a narrower grant the folder still goes, to the
    //recycle bin.
    [Theory]
    [InlineData(HttpStatusCode.Forbidden)]
    [InlineData(HttpStatusCode.BadRequest)]
    [InlineData(HttpStatusCode.MethodNotAllowed)]
    [InlineData(HttpStatusCode.NotImplemented)]
    public async Task ToPdf_DeletesTheFolderTheOrdinaryWayWhenPermanentDeleteIsRefused(HttpStatusCode refusal)
    {
        _graph.Enqueue(HttpMethod.Get, PdfResponse);
        _graph.EnqueueFor(":/permanentDelete", () => new HttpResponseMessage(refusal));

        await CreateConverter().ToPdfAsync(Document, "a.docx");

        Assert.EndsWith(":/permanentDelete", _graph.Requests[^2].Uri.AbsoluteUri, StringComparison.Ordinal);
        Assert.Equal(HttpMethod.Delete, _graph.Requests[^1].Method);
        Assert.Matches(@"/root:/E2e4\.Office\.Reflow/[0-9a-f]{32}$", _graph.Requests[^1].Uri.AbsoluteUri);
        Assert.Empty(_waits);
    }

    [Fact]
    public async Task ToPdf_DoesNotFallBackWhenTheFolderIsAlreadyGone()
    {
        _graph.Enqueue(HttpMethod.Get, PdfResponse);
        _graph.EnqueueFor(":/permanentDelete", () => new HttpResponseMessage(HttpStatusCode.NotFound));

        await CreateConverter().ToPdfAsync(Document, "a.docx");

        Assert.DoesNotContain(_graph.Requests, r => r.Method == HttpMethod.Delete);
    }

    [Fact]
    public async Task ToPdf_WaitsAsLongAsRetryAfterSaysWhenThrottled()
    {
        _graph.Enqueue(HttpMethod.Get, () =>
        {
            HttpResponseMessage throttled = new(HttpStatusCode.TooManyRequests);
            throttled.Headers.RetryAfter = new System.Net.Http.Headers.RetryConditionHeaderValue(TimeSpan.FromSeconds(7));
            return throttled;
        });
        _graph.Enqueue(HttpMethod.Get, PdfResponse);

        byte[] result = await CreateConverter().ToPdfAsync(Document, "a.docx");

        Assert.Equal(Pdf, result);
        Assert.Equal([TimeSpan.FromSeconds(7)], _waits);
        Assert.Equal(2, _graph.Requests.Count(r => r.Method == HttpMethod.Get));
    }

    [Fact]
    public async Task ToPdf_GivesUpAfterTheMaximumRetries()
    {
        for (int i = 0; i < 3; i++)
        {
            _graph.Enqueue(HttpMethod.Get, () => new HttpResponseMessage(HttpStatusCode.ServiceUnavailable));
        }

        ReflowException exception = await Assert.ThrowsAsync<ReflowException>(
            () => CreateConverter(new GraphOptions { MaximumRetries = 2, DefaultRetryDelay = TimeSpan.FromSeconds(1) }).ToPdfAsync(Document, "a.docx"));

        Assert.Equal(HttpStatusCode.ServiceUnavailable, exception.StatusCode);
        Assert.Null(exception.GraphErrorCode);
        Assert.Equal([TimeSpan.FromSeconds(1), TimeSpan.FromSeconds(1)], _waits);
    }
}
