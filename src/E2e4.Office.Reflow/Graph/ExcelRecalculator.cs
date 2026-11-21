using System.Net.Http.Json;
using System.Text.Json;

using Azure.Core;

namespace E2e4.Office.Reflow.Graph;

/// <summary>
/// Recalculates Excel workbooks with the Excel service behind Microsoft Graph, so that every formula's stored (cached) value is current.
/// </summary>
/// <remarks>
/// Uploads the workbook to a job folder, opens a persistent workbook session, runs a full calculation, closes the session (which saves),
/// downloads the workbook, and deletes the job folder whatever happens. A workbook written with the Open XML SDK usually stores no
/// value, or a stale one, for each formula; after this, every reader sees the values Excel works out.
/// </remarks>
public sealed class ExcelRecalculator
{
    private const string SessionHeader = "workbook-session-id";

    private readonly GraphDrive _drive;

    /// <summary>Creates a recalculator.</summary>
    /// <param name="http">The client to send requests with.</param>
    /// <param name="credential">Signs requests in: a managed identity in Azure, or an interactive browser sign-in.</param>
    /// <param name="options">The drive, job folder and retry settings; the defaults when null.</param>
    public ExcelRecalculator(HttpClient http, TokenCredential credential, GraphOptions? options = null)
        : this(http, credential, options, Task.Delay)
    {
    }

    internal ExcelRecalculator(HttpClient http, TokenCredential credential, GraphOptions? options, Func<TimeSpan, CancellationToken, Task> delay)
    {
        _drive = new GraphDrive(http, credential, options, delay);
    }

    /// <summary>Recalculates every formula in the workbook and returns the saved workbook.</summary>
    /// <param name="workbook">The <c>.xlsx</c> bytes.</param>
    /// <param name="fileName">The file name; it must end in <c>.xlsx</c> (or <c>.xlsm</c>).</param>
    /// <param name="cancellationToken">Cancels the work.</param>
    /// <exception cref="ReflowException">Graph refused or failed a step.</exception>
    public async Task<byte[]> RecalculateAsync(byte[] workbook, string fileName, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(workbook);
        ArgumentException.ThrowIfNullOrWhiteSpace(fileName);

        string jobPath = _drive.NewJobPath();
        string filePath = jobPath + "/" + Path.GetFileName(fileName);
        try
        {
            await _drive.UploadAsync(filePath, workbook, cancellationToken).ConfigureAwait(false);
            string session = await CreateSessionAsync(filePath, cancellationToken).ConfigureAwait(false);
            try
            {
                await PostAsync(filePath, ":/workbook/application/calculate", new { calculationType = "Full" }, session, "recalculate the workbook", cancellationToken).ConfigureAwait(false);
            }
            finally
            {
                //Closing a persistent session saves the workbook. It is closed even after a failure, so that Excel lets go of the file
                //before the job folder is deleted.
                await PostAsync(filePath, ":/workbook/closeSession", null, session, "close the workbook session", CancellationToken.None).ConfigureAwait(false);
            }
            return await _drive.DownloadAsync(filePath, string.Empty, "download the recalculated workbook", cancellationToken).ConfigureAwait(false);
        }
        finally
        {
            await _drive.DeleteQuietlyAsync(jobPath).ConfigureAwait(false);
        }
    }

    private async Task<string> CreateSessionAsync(string filePath, CancellationToken cancellationToken)
    {
        using HttpResponseMessage response = await _drive.SendAsync(() => new HttpRequestMessage(HttpMethod.Post, _drive.ItemUri(filePath, ":/workbook/createSession"))
        {
            Content = JsonContent.Create(new { persistChanges = true }),
        }, cancellationToken).ConfigureAwait(false);
        await GraphDrive.EnsureSuccessAsync(response, "open a workbook session", cancellationToken).ConfigureAwait(false);

        using JsonDocument json = await JsonDocument.ParseAsync(await response.Content.ReadAsStreamAsync(cancellationToken).ConfigureAwait(false), cancellationToken: cancellationToken).ConfigureAwait(false);
        if (!json.RootElement.TryGetProperty("id", out JsonElement id) || id.GetString() is not string session || session.Length == 0)
        {
            throw new ReflowException("Microsoft Graph opened a workbook session but returned no session id.");
        }
        return session;
    }

    private async Task PostAsync(string filePath, string suffix, object? body, string session, string action, CancellationToken cancellationToken)
    {
        using HttpResponseMessage response = await _drive.SendAsync(() =>
        {
            HttpRequestMessage request = new(HttpMethod.Post, _drive.ItemUri(filePath, suffix))
            {
                Content = body == null ? new StringContent(string.Empty) : JsonContent.Create(body),
            };
            request.Headers.Add(SessionHeader, session);
            return request;
        }, cancellationToken).ConfigureAwait(false);
        await GraphDrive.EnsureSuccessAsync(response, action, cancellationToken).ConfigureAwait(false);
    }
}
