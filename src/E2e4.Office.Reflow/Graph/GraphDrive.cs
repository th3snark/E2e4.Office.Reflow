using System.Globalization;
using System.Net;
using System.Net.Http.Headers;
using System.Text.Json;

using Azure.Core;

namespace E2e4.Office.Reflow.Graph;

/// <summary>
/// The Graph calls the clients share: signed requests with retries, per-job folders in a drive, uploads and clean-up.
/// </summary>
/// <remarks>
/// Plain REST rather than the Graph SDK: a handful of calls do not justify the SDK, and a fake <see cref="HttpMessageHandler"/> tests
/// them. Items are addressed by path (<c>root:/folder/file:/...</c>), so no item ids need to be read back.
/// </remarks>
internal sealed class GraphDrive
{
    private static readonly string[] Scopes = ["https://graph.microsoft.com/.default"];
    private static readonly Uri GraphBase = new("https://graph.microsoft.com/v1.0/");

    private readonly HttpClient _http;
    private readonly TokenCredential _credential;
    private readonly Func<TimeSpan, CancellationToken, Task> _delay;

    public GraphDrive(HttpClient http, TokenCredential credential, GraphOptions? options, Func<TimeSpan, CancellationToken, Task> delay)
    {
        ArgumentNullException.ThrowIfNull(http);
        ArgumentNullException.ThrowIfNull(credential);
        _http = http;
        _credential = credential;
        Options = options ?? new GraphOptions();
        _delay = delay;
    }

    public GraphOptions Options { get; }

    /// <summary>A new, unique folder path for one job, under <see cref="GraphOptions.JobFolder"/>.</summary>
    public string NewJobPath()
    {
        return Options.JobFolder + "/" + Guid.NewGuid().ToString("N");
    }

    /// <summary>The URI of the item at <paramref name="path"/> in the drive, followed by <paramref name="suffix"/> (such as <c>:/content</c>).</summary>
    public Uri ItemUri(string path, string suffix)
    {
        string escaped = string.Join("/", path.Split('/').Select(Uri.EscapeDataString));
        return new Uri(GraphBase, Options.Drive + "/root:/" + escaped + suffix);
    }

    public async Task UploadAsync(string path, byte[] content, CancellationToken cancellationToken)
    {
        using HttpResponseMessage response = await SendAsync(() => new HttpRequestMessage(HttpMethod.Put, ItemUri(path, ":/content"))
        {
            Content = new ByteArrayContent(content),
        }, cancellationToken).ConfigureAwait(false);
        await EnsureSuccessAsync(response, "upload the file", cancellationToken).ConfigureAwait(false);
    }

    public async Task<byte[]> DownloadAsync(string path, string query, string action, CancellationToken cancellationToken)
    {
        using HttpResponseMessage response = await SendAsync(() => new HttpRequestMessage(HttpMethod.Get, ItemUri(path, ":/content" + query)), cancellationToken).ConfigureAwait(false);
        await EnsureSuccessAsync(response, action, cancellationToken).ConfigureAwait(false);
        return await response.Content.ReadAsByteArrayAsync(cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// The waits before trying a delete again while the item is locked. Excel keeps a workbook locked for a moment after its session
    /// closes: Graph answers the delete with 423 Locked, and accepts it about two seconds later.
    /// </summary>
    internal static readonly TimeSpan[] LockedRetryDelays =
        [TimeSpan.FromSeconds(1), TimeSpan.FromSeconds(2), TimeSpan.FromSeconds(4), TimeSpan.FromSeconds(8), TimeSpan.FromSeconds(15)];

    //The clean-up must run even when the job was cancelled, so it does not take the caller's token. A failure to delete is not the
    //caller's failure, so it is not thrown: it returns false. The host's clean-up timer removes folders left in its own drive, but nothing
    //removes them from a user's OneDrive, so a locked item is tried again (see LockedRetryDelays) before giving up.
    //A plain DELETE only moves an item to the recycle bin, where a document would stay for up to 93 days, so the folder is deleted with
    //permanentDelete. Graph documents that call for Files.ReadWrite or Files.ReadWrite.All (or Sites.ReadWrite.All), so if it is
    //refused (a narrower grant, or a drive that does not support it) the folder is deleted the ordinary way rather than left behind.
    public async Task<bool> DeleteQuietlyAsync(string path)
    {
        bool permanently = true;
        for (int attempt = 0; ; attempt++)
        {
            try
            {
                using HttpResponseMessage response = await SendAsync(() => permanently
                    ? new HttpRequestMessage(HttpMethod.Post, ItemUri(path, ":/permanentDelete"))
                    : new HttpRequestMessage(HttpMethod.Delete, ItemUri(path, string.Empty)), CancellationToken.None).ConfigureAwait(false);
                if (response.IsSuccessStatusCode || response.StatusCode == HttpStatusCode.NotFound)
                {
                    return true;
                }
                if (permanently && response.StatusCode is HttpStatusCode.BadRequest or HttpStatusCode.Forbidden or HttpStatusCode.MethodNotAllowed or HttpStatusCode.NotImplemented)
                {
                    permanently = false;
                    attempt--;
                    continue;
                }
                bool locked = response.StatusCode is HttpStatusCode.Locked or HttpStatusCode.Conflict;
                if (!locked || attempt >= LockedRetryDelays.Length)
                {
                    return false;
                }
            }
            catch (HttpRequestException)
            {
                return false;
            }
            await _delay(LockedRetryDelays[attempt], CancellationToken.None).ConfigureAwait(false);
        }
    }

    /// <summary>
    /// Sends a request, retrying on 429, 503 and 504 after the wait Graph asks for. A request can be sent only once, so each attempt
    /// makes its own.
    /// </summary>
    public async Task<HttpResponseMessage> SendAsync(Func<HttpRequestMessage> createRequest, CancellationToken cancellationToken)
    {
        AccessToken token = await _credential.GetTokenAsync(new TokenRequestContext(Scopes), cancellationToken).ConfigureAwait(false);
        for (int attempt = 0; ; attempt++)
        {
            using HttpRequestMessage request = createRequest();
            request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token.Token);
            HttpResponseMessage response = await _http.SendAsync(request, cancellationToken).ConfigureAwait(false);
            bool retryable = response.StatusCode is HttpStatusCode.TooManyRequests or HttpStatusCode.ServiceUnavailable or HttpStatusCode.GatewayTimeout;
            if (!retryable || attempt >= Options.MaximumRetries)
            {
                return response;
            }

            TimeSpan wait = RetryDelay(response) ?? Options.DefaultRetryDelay;
            response.Dispose();
            await _delay(wait, cancellationToken).ConfigureAwait(false);
        }
    }

    private static TimeSpan? RetryDelay(HttpResponseMessage response)
    {
        RetryConditionHeaderValue? retryAfter = response.Headers.RetryAfter;
        if (retryAfter?.Delta is TimeSpan delta)
        {
            return delta;
        }
        if (retryAfter?.Date is DateTimeOffset date)
        {
            TimeSpan until = date - DateTimeOffset.UtcNow;
            return until > TimeSpan.Zero ? until : TimeSpan.Zero;
        }
        return null;
    }

    public static async Task EnsureSuccessAsync(HttpResponseMessage response, string action, CancellationToken cancellationToken)
    {
        if (response.IsSuccessStatusCode)
        {
            return;
        }

        string body = await response.Content.ReadAsStringAsync(cancellationToken).ConfigureAwait(false);
        string? code = ErrorCode(body);
        if (body.Length > 500)
        {
            body = body[..500];
        }
        throw new ReflowException(string.Format(CultureInfo.InvariantCulture,
            "Microsoft Graph could not {0}: {1} {2}. {3}", action, (int)response.StatusCode, response.ReasonPhrase, body), response.StatusCode, code);
    }

    /// <summary>The <c>error.code</c> of a Graph error answer, or null when the body is not one.</summary>
    internal static string? ErrorCode(string body)
    {
        try
        {
            using JsonDocument json = JsonDocument.Parse(body);
            return json.RootElement.ValueKind == JsonValueKind.Object
                && json.RootElement.TryGetProperty("error", out JsonElement error)
                && error.ValueKind == JsonValueKind.Object
                && error.TryGetProperty("code", out JsonElement code)
                && code.ValueKind == JsonValueKind.String
                ? code.GetString()
                : null;
        }
        catch (JsonException)
        {
            return null;
        }
    }
}
