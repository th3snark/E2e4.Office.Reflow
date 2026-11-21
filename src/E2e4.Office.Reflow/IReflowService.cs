namespace E2e4.Office.Reflow;

/// <summary>
/// The operations the service offers. The Functions host and the demo both work through this interface.
/// </summary>
public interface IReflowService
{
    /// <summary>
    /// Converts a document (for example a <c>.docx</c>) to PDF, laid out by Microsoft's own renderer.
    /// </summary>
    /// <param name="document">The document's bytes. Microsoft Graph converts files of up to 2 MB.</param>
    /// <param name="fileName">The file name, whose extension tells Graph what the document is.</param>
    /// <param name="cancellationToken">Cancels the conversion.</param>
    /// <returns>The PDF's bytes.</returns>
    /// <exception cref="ReflowException">The document is too large, or Graph refused or failed the conversion.</exception>
    Task<byte[]> ToPdfAsync(byte[] document, string fileName, CancellationToken cancellationToken = default);
}
