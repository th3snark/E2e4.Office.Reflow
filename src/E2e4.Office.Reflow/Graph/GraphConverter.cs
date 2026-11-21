using System.Globalization;
using System.Net;
using System.Net.Http.Headers;

using Azure.Core;

namespace E2e4.Office.Reflow.Graph;

/// <summary>
/// Converts documents to PDF with Microsoft Graph: uploads the document to a job folder in a drive, downloads it with
/// <c>?format=pdf</c>, and deletes the job folder whatever happens.
/// </summary>
/// <remarks>
/// Plain REST rather than the Graph SDK: three calls do not justify the SDK, and a fake <see cref="HttpMessageHandler"/> tests them.
/// Graph answers the conversion with a redirect to a pre-authenticated URL; <see cref="HttpClient"/> follows it and drops the
/// <c>Authorization</c> header on the way, as the URL requires.
/// </remarks>
public sealed class GraphConverter : IReflowService
{
    private static readonly string[] Scopes = ["https://graph.microsoft.com/.default"];
    private static readonly Uri GraphBase = new("https://graph.microsoft.com/v1.0/");

    private readonly HttpClient _http;
    private readonly TokenCredential _credential;
    private readonly GraphConverterOptions _options;
    private readonly Func<TimeSpan, CancellationToken, Task> _delay;

    /// <summary>Creates a converter.</summary>
    /// <param name="http">The client to send requests with. It must follow redirects (the default).</param>
    /// <param name="credential">
    /// Signs requests in: a managed identity in Azure, or an interactive browser sign-in on a developer's machine.
    /// </param>
    /// <param name="options">The drive, job folder and retry settings; the defaults when null.</param>
    public GraphConverter(HttpClient http, TokenCredential credential, GraphConverterOptions? options = null)
        : this(http, credential, options, Task.Delay)
    {
    }

    internal GraphConverter(HttpClient http, TokenCredential credential, GraphConverterOptions? options, Func<TimeSpan, CancellationToken, Task> delay)
    {
        ArgumentNullException.ThrowIfNull(http);
        ArgumentNullException.ThrowIfNull(credential);
        _http = http;
        _credential = credential;
        _options = options ?? new GraphConverterOptions();
        _delay = delay;
    }

    /// <inheritdoc/>
    public async Task<byte[]> ToPdfAsync(byte[] document, string fileName, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentException.ThrowIfNullOrWhiteSpace(fileName);
        if (document.Length > GraphConverterOptions.MaximumDocumentSize)
        {
            throw new ReflowException(string.Format(CultureInfo.InvariantCulture,
                "The document is {0:N0} bytes; Microsoft Graph converts files of up to {1:N0} bytes.", document.Length, GraphConverterOptions.MaximumDocumentSize));
        }

        string jobPath = _options.JobFolder + "/" + Guid.NewGuid().ToString("N");
        string filePath = jobPath + "/" + Path.GetFileName(fileName);
        try
        {
            using (HttpResponseMessage upload = await SendAsync(() => new HttpRequestMessage(HttpMethod.Put, ItemUri(filePath, ":/content"))
            {
                Content = new ByteArrayContent(document),
            }, cancellationToken).ConfigureAwait(false))
            {
                await EnsureSuccessAsync(upload, "upload the document", cancellationToken).ConfigureAwait(false);
            }

            using HttpResponseMessage pdf = await SendAsync(() => new HttpRequestMessage(HttpMethod.Get, ItemUri(filePath, ":/content?format=pdf")), cancellationToken).ConfigureAwait(false);
            await EnsureSuccessAsync(pdf, "convert the document to PDF", cancellationToken).ConfigureAwait(false);
            return await pdf.Content.ReadAsByteArrayAsync(cancellationToken).ConfigureAwait(false);
        }
        finally
        {
            await DeleteJobFolderAsync(jobPath).ConfigureAwait(false);
        }
    }

    private Uri ItemUri(string path, string suffix)
    {
        string escaped = string.Join("/", path.Split('/').Select(Uri.EscapeDataString));
        return new Uri(GraphBase, _options.Drive + "/root:/" + escaped + suffix);
    }

    //The cleanup must run even when the job was cancelled, so it does not take the caller's token. A failure to delete is not the
    //caller's failure: the timer-triggered cleanup in the host removes folders that are left behind.
    private async Task DeleteJobFolderAsync(string jobPath)
    {
        try
        {
            using HttpResponseMessage response = await SendAsync(() => new HttpRequestMessage(HttpMethod.Delete, ItemUri(jobPath, string.Empty)), CancellationToken.None).ConfigureAwait(false);
        }
        catch (HttpRequestException)
        {
        }
    }

    //Sends a request, retrying on 429 and 503 after the wait Graph asks for. A request can be sent only once, so each attempt makes its own.
    private async Task<HttpResponseMessage> SendAsync(Func<HttpRequestMessage> createRequest, CancellationToken cancellationToken)
    {
        AccessToken token = await _credential.GetTokenAsync(new TokenRequestContext(Scopes), cancellationToken).ConfigureAwait(false);
        for (int attempt = 0; ; attempt++)
        {
            using HttpRequestMessage request = createRequest();
            request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token.Token);
            HttpResponseMessage response = await _http.SendAsync(request, cancellationToken).ConfigureAwait(false);
            bool retryable = response.StatusCode == HttpStatusCode.TooManyRequests || response.StatusCode == HttpStatusCode.ServiceUnavailable;
            if (!retryable || attempt >= _options.MaximumRetries)
            {
                return response;
            }

            TimeSpan wait = RetryDelay(response) ?? _options.DefaultRetryDelay;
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

    private static async Task EnsureSuccessAsync(HttpResponseMessage response, string action, CancellationToken cancellationToken)
    {
        if (response.IsSuccessStatusCode)
        {
            return;
        }

        string body = await response.Content.ReadAsStringAsync(cancellationToken).ConfigureAwait(false);
        if (body.Length > 500)
        {
            body = body[..500];
        }
        throw new ReflowException(string.Format(CultureInfo.InvariantCulture,
            "Microsoft Graph could not {0}: {1} {2}. {3}", action, (int)response.StatusCode, response.ReasonPhrase, body), response.StatusCode);
    }
}
