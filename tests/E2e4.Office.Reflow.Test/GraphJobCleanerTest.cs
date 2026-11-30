using System.Globalization;
using System.Net;
using System.Text;

using E2e4.Office.Reflow.Graph;

namespace E2e4.Office.Reflow.Test;

public sealed class GraphJobCleanerTest : IDisposable
{
    private readonly FakeGraphHandler _graph = new();
    private readonly HttpClient _http;

    public GraphJobCleanerTest()
    {
        _http = new HttpClient(_graph);
    }

    public void Dispose()
    {
        _http.Dispose();
        _graph.Dispose();
    }

    private GraphJobCleaner CreateCleaner()
    {
        return new GraphJobCleaner(_http, new FakeCredential(), new GraphOptions { Drive = "drives/d1", JobFolder = "Jobs" }, (_, _) => Task.CompletedTask);
    }

    private static string Item(string name, TimeSpan age)
    {
        return string.Format(CultureInfo.InvariantCulture, "{{\"name\":\"{0}\",\"createdDateTime\":\"{1:O}\"}}", name, DateTimeOffset.UtcNow - age);
    }

    private void EnqueuePage(string? nextLink, params string[] items)
    {
        string next = nextLink == null ? string.Empty : ",\"@odata.nextLink\":\"" + nextLink + "\"";
        _graph.Enqueue(HttpMethod.Get, () => new HttpResponseMessage(HttpStatusCode.OK)
        {
            Content = new StringContent("{\"value\":[" + string.Join(",", items) + "]" + next + "}", Encoding.UTF8, "application/json"),
        });
    }

    [Fact]
    public async Task DeleteFoldersOlderThan_DeletesOnlyOldFoldersAcrossPages()
    {
        const string nextLink = "https://graph.microsoft.com/v1.0/drives/d1/items/x/children?$skiptoken=abc";
        EnqueuePage(nextLink, Item("old1", TimeSpan.FromHours(3)), Item("new1", TimeSpan.FromMinutes(5)));
        EnqueuePage(null, Item("old2", TimeSpan.FromDays(2)));

        int deleted = await CreateCleaner().DeleteFoldersOlderThanAsync(TimeSpan.FromHours(1));

        Assert.Equal(2, deleted);
        Assert.StartsWith("https://graph.microsoft.com/v1.0/drives/d1/root:/Jobs:/children?", _graph.Requests[0].Uri.AbsoluteUri, StringComparison.Ordinal);
        Assert.Equal(nextLink, _graph.Requests[1].Uri.OriginalString);
        Assert.Equal(
            ["https://graph.microsoft.com/v1.0/drives/d1/root:/Jobs/old1:/permanentDelete", "https://graph.microsoft.com/v1.0/drives/d1/root:/Jobs/old2:/permanentDelete"],
            _graph.Requests.Where(r => r.Method == HttpMethod.Post).Select(r => r.Uri.AbsoluteUri));
    }

    [Fact]
    public async Task DeleteFoldersOlderThan_ReturnsZeroWhenTheJobFolderDoesNotExist()
    {
        _graph.Enqueue(HttpMethod.Get, () => new HttpResponseMessage(HttpStatusCode.NotFound));

        Assert.Equal(0, await CreateCleaner().DeleteFoldersOlderThanAsync(TimeSpan.FromHours(1)));
        Assert.Single(_graph.Requests);
    }

    [Fact]
    public async Task DeleteFoldersOlderThan_ThrowsWhenGraphRefusesTheListing()
    {
        _graph.Enqueue(HttpMethod.Get, () => new HttpResponseMessage(HttpStatusCode.Forbidden) { Content = new StringContent("{}") });

        ReflowException exception = await Assert.ThrowsAsync<ReflowException>(() => CreateCleaner().DeleteFoldersOlderThanAsync(TimeSpan.FromHours(1)));
        Assert.Equal(HttpStatusCode.Forbidden, exception.StatusCode);
    }
}
