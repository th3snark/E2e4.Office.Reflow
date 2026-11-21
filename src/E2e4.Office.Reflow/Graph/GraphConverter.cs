using System.Globalization;

using Azure.Core;

namespace E2e4.Office.Reflow.Graph;

/// <summary>
/// Converts documents to PDF with Microsoft Graph: uploads the document to a job folder in a drive, downloads it with
/// <c>?format=pdf</c>, and deletes the job folder whatever happens.
/// </summary>
/// <remarks>
/// Graph answers the conversion with a redirect to a pre-authenticated URL; <see cref="HttpClient"/> follows it and drops the
/// <c>Authorization</c> header on the way, as the URL requires.
/// </remarks>
public sealed class GraphConverter : IReflowService
{
    /// <summary>The largest file Graph converts (2 MB, from the <c>driveItem: get content format</c> documentation).</summary>
    public const int MaximumDocumentSize = 2 * 1024 * 1024;

    private readonly GraphDrive _drive;

    /// <summary>Creates a converter.</summary>
    /// <param name="http">The client to send requests with. It must follow redirects (the default).</param>
    /// <param name="credential">
    /// Signs requests in: a managed identity in Azure, or an interactive browser sign-in on a developer's machine.
    /// </param>
    /// <param name="options">The drive, job folder and retry settings; the defaults when null.</param>
    public GraphConverter(HttpClient http, TokenCredential credential, GraphOptions? options = null)
        : this(http, credential, options, Task.Delay)
    {
    }

    internal GraphConverter(HttpClient http, TokenCredential credential, GraphOptions? options, Func<TimeSpan, CancellationToken, Task> delay)
    {
        _drive = new GraphDrive(http, credential, options, delay);
    }

    /// <inheritdoc/>
    public async Task<byte[]> ToPdfAsync(byte[] document, string fileName, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentException.ThrowIfNullOrWhiteSpace(fileName);
        if (document.Length > MaximumDocumentSize)
        {
            throw new ReflowException(string.Format(CultureInfo.InvariantCulture,
                "The document is {0:N0} bytes; Microsoft Graph converts files of up to {1:N0} bytes.", document.Length, MaximumDocumentSize));
        }

        string jobPath = _drive.NewJobPath();
        string filePath = jobPath + "/" + Path.GetFileName(fileName);
        try
        {
            await _drive.UploadAsync(filePath, document, cancellationToken).ConfigureAwait(false);
            return await _drive.DownloadAsync(filePath, "?format=pdf", "convert the document to PDF", cancellationToken).ConfigureAwait(false);
        }
        finally
        {
            await _drive.DeleteQuietlyAsync(jobPath).ConfigureAwait(false);
        }
    }
}
