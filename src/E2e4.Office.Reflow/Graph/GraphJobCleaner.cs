using System.Net;
using System.Text.Json;

using Azure.Core;

namespace E2e4.Office.Reflow.Graph;

/// <summary>
/// Deletes job folders that <see cref="GraphConverter"/> and <see cref="ExcelRecalculator"/> left behind in the drive, such as after a
/// process was stopped part-way through a job. Each job deletes its own folder; this is the safety net.
/// </summary>
public sealed class GraphJobCleaner
{
    private readonly GraphDrive _drive;

    /// <summary>Creates a cleaner.</summary>
    /// <param name="http">The client to send requests with.</param>
    /// <param name="credential">Signs requests in: a managed identity in Azure, or an interactive browser sign-in.</param>
    /// <param name="options">The drive and job folder to clean, and retry settings; the defaults when null.</param>
    public GraphJobCleaner(HttpClient http, TokenCredential credential, GraphOptions? options = null)
        : this(http, credential, options, Task.Delay)
    {
    }

    internal GraphJobCleaner(HttpClient http, TokenCredential credential, GraphOptions? options, Func<TimeSpan, CancellationToken, Task> delay)
    {
        _drive = new GraphDrive(http, credential, options, delay);
    }

    /// <summary>Deletes the job folders created more than <paramref name="age"/> ago.</summary>
    /// <param name="age">How old a folder must be to be deleted. Keep it well above the longest job, or a running job loses its files.</param>
    /// <param name="cancellationToken">Cancels the work.</param>
    /// <returns>How many folders it asked Graph to delete.</returns>
    /// <exception cref="ReflowException">Graph would not list the job folder.</exception>
    public async Task<int> DeleteFoldersOlderThanAsync(TimeSpan age, CancellationToken cancellationToken = default)
    {
        DateTimeOffset cutoff = DateTimeOffset.UtcNow - age;
        List<string> stale = [];
        Uri? page = _drive.ItemUri(_drive.Options.JobFolder, ":/children?$select=name,createdDateTime&$top=200");
        while (page != null)
        {
            Uri current = page;
            using HttpResponseMessage response = await _drive.SendAsync(() => new HttpRequestMessage(HttpMethod.Get, current), cancellationToken).ConfigureAwait(false);
            if (response.StatusCode == HttpStatusCode.NotFound)
            {
                //No job has run in this drive yet.
                return 0;
            }
            await GraphDrive.EnsureSuccessAsync(response, "list the job folders", cancellationToken).ConfigureAwait(false);

            using JsonDocument json = await JsonDocument.ParseAsync(await response.Content.ReadAsStreamAsync(cancellationToken).ConfigureAwait(false), cancellationToken: cancellationToken).ConfigureAwait(false);
            if (json.RootElement.TryGetProperty("value", out JsonElement items))
            {
                foreach (JsonElement item in items.EnumerateArray())
                {
                    if (item.TryGetProperty("name", out JsonElement name) && name.GetString() is string folder
                        && item.TryGetProperty("createdDateTime", out JsonElement created) && created.TryGetDateTimeOffset(out DateTimeOffset createdAt)
                        && createdAt < cutoff)
                    {
                        stale.Add(folder);
                    }
                }
            }
            page = json.RootElement.TryGetProperty("@odata.nextLink", out JsonElement next) && next.GetString() is string link ? new Uri(link) : null;
        }

        foreach (string folder in stale)
        {
            await _drive.DeleteQuietlyAsync(_drive.Options.JobFolder + "/" + folder).ConfigureAwait(false);
        }
        return stale.Count;
    }
}
