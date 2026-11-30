using System.Net;
using System.Text;

using E2e4.Office.Reflow.Graph;

namespace E2e4.Office.Reflow.Test;

public sealed class ExcelRecalculatorTest : IDisposable
{
    private static readonly byte[] Workbook = [1, 2, 3];
    private static readonly byte[] Recalculated = [4, 5, 6];

    private readonly FakeGraphHandler _graph = new();
    private readonly HttpClient _http;

    public ExcelRecalculatorTest()
    {
        _http = new HttpClient(_graph);
    }

    public void Dispose()
    {
        _http.Dispose();
        _graph.Dispose();
    }

    private ExcelRecalculator CreateRecalculator()
    {
        return new ExcelRecalculator(_http, new FakeCredential(), null, (_, _) => Task.CompletedTask);
    }

    private void EnqueueSession(string id)
    {
        _graph.Enqueue(HttpMethod.Post, () => new HttpResponseMessage(HttpStatusCode.Created)
        {
            Content = new StringContent("{\"id\":\"" + id + "\",\"persistChanges\":true}", Encoding.UTF8, "application/json"),
        });
    }

    [Fact]
    public async Task Recalculate_UploadsCalculatesInASessionClosesItAndDownloads()
    {
        EnqueueSession("session-1");
        _graph.Enqueue(HttpMethod.Get, () => new HttpResponseMessage(HttpStatusCode.OK) { Content = new ByteArrayContent(Recalculated) });

        byte[] result = await CreateRecalculator().RecalculateAsync(Workbook, "Book 1.xlsx");

        Assert.Equal(Recalculated, result);
        Assert.Collection(_graph.Requests,
            upload =>
            {
                Assert.Equal(HttpMethod.Put, upload.Method);
                Assert.EndsWith("/Book%201.xlsx:/content", upload.Uri.AbsoluteUri, StringComparison.Ordinal);
                Assert.Equal(Workbook, upload.Body);
            },
            create =>
            {
                Assert.EndsWith("/Book%201.xlsx:/workbook/createSession", create.Uri.AbsoluteUri, StringComparison.Ordinal);
                Assert.Contains("\"persistChanges\":true", Encoding.UTF8.GetString(create.Body!), StringComparison.Ordinal);
                Assert.Null(create.WorkbookSession);
            },
            calculate =>
            {
                Assert.EndsWith("/workbook/application/calculate", calculate.Uri.AbsoluteUri, StringComparison.Ordinal);
                Assert.Contains("\"calculationType\":\"Full\"", Encoding.UTF8.GetString(calculate.Body!), StringComparison.Ordinal);
                Assert.Equal("session-1", calculate.WorkbookSession);
            },
            close =>
            {
                Assert.EndsWith("/workbook/closeSession", close.Uri.AbsoluteUri, StringComparison.Ordinal);
                Assert.Equal("session-1", close.WorkbookSession);
            },
            download =>
            {
                Assert.Equal(HttpMethod.Get, download.Method);
                Assert.EndsWith("/Book%201.xlsx:/content", download.Uri.AbsoluteUri, StringComparison.Ordinal);
            },
            delete =>
            {
                Assert.Equal(HttpMethod.Post, delete.Method);
                Assert.Matches(@"/root:/E2e4\.Office\.Reflow/[0-9a-f]{32}:/permanentDelete$", delete.Uri.AbsoluteUri);
            });
    }

    [Fact]
    public async Task Recalculate_ClosesTheSessionAndDeletesTheFolderWhenTheCalculationFails()
    {
        EnqueueSession("session-2");
        _graph.Enqueue(HttpMethod.Post, () => new HttpResponseMessage(HttpStatusCode.BadRequest) { Content = new StringContent("{\"error\":{\"code\":\"invalidRequest\"}}") });

        ReflowException exception = await Assert.ThrowsAsync<ReflowException>(() => CreateRecalculator().RecalculateAsync(Workbook, "a.xlsx"));

        Assert.Equal(HttpStatusCode.BadRequest, exception.StatusCode);
        Assert.Contains(_graph.Requests, r => r.Uri.AbsoluteUri.EndsWith("/workbook/closeSession", StringComparison.Ordinal) && r.WorkbookSession == "session-2");
        Assert.DoesNotContain(_graph.Requests, r => r.Method == HttpMethod.Get);
        Assert.EndsWith(":/permanentDelete", _graph.Requests[^1].Uri.AbsoluteUri, StringComparison.Ordinal);
    }

    [Fact]
    public async Task Recalculate_FailsWhenGraphReturnsNoSessionId()
    {
        _graph.Enqueue(HttpMethod.Post, () => new HttpResponseMessage(HttpStatusCode.Created) { Content = new StringContent("{}", Encoding.UTF8, "application/json") });

        await Assert.ThrowsAsync<ReflowException>(() => CreateRecalculator().RecalculateAsync(Workbook, "a.xlsx"));
        Assert.EndsWith(":/permanentDelete", _graph.Requests[^1].Uri.AbsoluteUri, StringComparison.Ordinal);
    }

    private static HttpResponseMessage Locked()
    {
        return new HttpResponseMessage(HttpStatusCode.Locked)
        {
            Content = new StringContent("{\"error\":{\"code\":\"notAllowed\",\"message\":\"The resource you are attempting to access is locked\"}}"),
        };
    }

    //Excel keeps the workbook locked for a moment after the session closes; Graph refuses the delete with 423 until it lets go.
    [Fact]
    public async Task Recalculate_DeletesTheFolderOnceExcelLetsGoOfTheWorkbook()
    {
        EnqueueSession("session-1");
        _graph.Enqueue(HttpMethod.Get, () => new HttpResponseMessage(HttpStatusCode.OK) { Content = new ByteArrayContent(Recalculated) });
        _graph.EnqueueFor(":/permanentDelete", Locked);
        _graph.EnqueueFor(":/permanentDelete", Locked);
        _graph.EnqueueFor(":/permanentDelete", () => new HttpResponseMessage(HttpStatusCode.NoContent));
        List<TimeSpan> waits = [];

        byte[] result = await new ExcelRecalculator(_http, new FakeCredential(), null, (wait, _) =>
        {
            waits.Add(wait);
            return Task.CompletedTask;
        }).RecalculateAsync(Workbook, "a.xlsx");

        Assert.Equal(Recalculated, result);
        Assert.Equal(3, _graph.Requests.Count(r => r.Uri.AbsoluteUri.EndsWith(":/permanentDelete", StringComparison.Ordinal)));
        Assert.Equal([TimeSpan.FromSeconds(1), TimeSpan.FromSeconds(2)], waits);
    }

    [Fact]
    public async Task Recalculate_GivesUpQuietlyWhenTheFolderStaysLocked()
    {
        EnqueueSession("session-1");
        _graph.Enqueue(HttpMethod.Get, () => new HttpResponseMessage(HttpStatusCode.OK) { Content = new ByteArrayContent(Recalculated) });
        for (int i = 0; i < 10; i++)
        {
            _graph.EnqueueFor(":/permanentDelete", Locked);
        }

        byte[] result = await CreateRecalculator().RecalculateAsync(Workbook, "a.xlsx");

        Assert.Equal(Recalculated, result);
        Assert.Equal(6, _graph.Requests.Count(r => r.Uri.AbsoluteUri.EndsWith(":/permanentDelete", StringComparison.Ordinal)));
    }
}
