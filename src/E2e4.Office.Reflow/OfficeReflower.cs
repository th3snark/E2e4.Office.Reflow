using System.Globalization;

using Azure.Core;

using E2e4.Office.Reflow.Graph;
using E2e4.Office.Reflow.Word;

namespace E2e4.Office.Reflow;

/// <summary>One file that <see cref="OfficeReflower.ReflowAsync"/> produced.</summary>
/// <param name="FileName">The name to save it under: the original's name, or with <c>.pdf</c> for a PDF.</param>
/// <param name="Content">The file's bytes.</param>
/// <param name="Warnings">What could not be filled in, or may not match Word; empty for a workbook.</param>
/// <param name="Conversions">For a Word document: how many PDF conversions the reflow took.</param>
/// <param name="Stable">For a Word document: false if the page numbers were still changing after the last pass.</param>
public sealed record ReflowOutput(string FileName, byte[] Content, IReadOnlyList<string> Warnings, int? Conversions = null, bool? Stable = null);

/// <summary>
/// Does whatever a file needs, chosen by its extension: a Word document is reflowed (and optionally converted to PDF), an Excel
/// workbook is recalculated. A front end (the demo, the desktop app) hands it a file and saves what comes back.
/// </summary>
public sealed class OfficeReflower
{
    private static readonly string[] WordExtensions = [".docx", ".docm"];
    private static readonly string[] WorkbookExtensions = [".xlsx", ".xlsm"];

    private readonly IReflowService _converter;
    private readonly Func<byte[], string, CancellationToken, Task<byte[]>> _recalculate;
    private readonly int _maximumPasses;

    /// <summary>Creates a reflower that works through Microsoft Graph.</summary>
    /// <param name="http">The client to send requests with. It must follow redirects (the default).</param>
    /// <param name="credential">
    /// Signs requests in. Recalculation needs a signed-in user (the Excel API accepts delegated permissions only), so for workbooks this
    /// must be a user's credential, with <see cref="GraphOptions.Drive"/> left as <c>me/drive</c>.
    /// </param>
    /// <param name="options">The drive, job folder and retry settings; the defaults when null.</param>
    /// <param name="maximumPasses">The most PDF conversions one Word reflow may take.</param>
    public OfficeReflower(HttpClient http, TokenCredential credential, GraphOptions? options = null, int maximumPasses = 4)
    {
        ArgumentNullException.ThrowIfNull(http);
        ArgumentNullException.ThrowIfNull(credential);
        _converter = new GraphConverter(http, credential, options);
        ExcelRecalculator recalculator = new(http, credential, options);
        _recalculate = recalculator.RecalculateAsync;
        _maximumPasses = maximumPasses;
    }

    internal OfficeReflower(IReflowService converter, Func<byte[], string, CancellationToken, Task<byte[]>> recalculate, int maximumPasses = 4)
    {
        _converter = converter;
        _recalculate = recalculate;
        _maximumPasses = maximumPasses;
    }

    /// <summary>The extensions <see cref="ReflowAsync"/> takes, for a file picker or a drop target.</summary>
    public static IReadOnlyList<string> SupportedExtensions { get; } = [.. WordExtensions, .. WorkbookExtensions];

    /// <summary>True for a Word document, which is reflowed.</summary>
    public static bool IsWordDocument(string fileName)
    {
        return WordExtensions.Contains(Path.GetExtension(fileName), StringComparer.OrdinalIgnoreCase);
    }

    /// <summary>True for an Excel workbook, which is recalculated.</summary>
    public static bool IsWorkbook(string fileName)
    {
        return WorkbookExtensions.Contains(Path.GetExtension(fileName), StringComparer.OrdinalIgnoreCase);
    }

    /// <summary>True if <see cref="ReflowAsync"/> takes the file.</summary>
    public static bool IsSupported(string fileName)
    {
        return IsWordDocument(fileName) || IsWorkbook(fileName);
    }

    /// <summary>Reflows a Word document or recalculates a workbook.</summary>
    /// <param name="file">The file's bytes.</param>
    /// <param name="fileName">The file's name; its extension decides what is done.</param>
    /// <param name="alsoPdf">For a Word document: also return a PDF of the reflowed document.</param>
    /// <param name="cancellationToken">Cancels the work.</param>
    /// <returns>The reflowed document (then the PDF, when asked for), or the recalculated workbook.</returns>
    /// <exception cref="ReflowException">The file is not supported or too large, or Graph refused or failed a step.</exception>
    public async Task<IReadOnlyList<ReflowOutput>> ReflowAsync(byte[] file, string fileName, bool alsoPdf = false, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(file);
        ArgumentException.ThrowIfNullOrWhiteSpace(fileName);
        string name = Path.GetFileName(fileName);

        if (IsWorkbook(name))
        {
            byte[] workbook = await _recalculate(file, name, cancellationToken).ConfigureAwait(false);
            return [new ReflowOutput(name, workbook, [])];
        }
        if (!IsWordDocument(name))
        {
            throw new ReflowException(string.Format(CultureInfo.InvariantCulture,
                "{0} is not a Word document or an Excel workbook ({1}).", name, string.Join(", ", SupportedExtensions)));
        }
        if (file.Length > GraphConverter.MaximumDocumentSize)
        {
            throw new ReflowException(string.Format(CultureInfo.InvariantCulture,
                "{0} is {1:N1} MB; Microsoft Graph converts Word documents of up to {2:N0} MB.", name, file.Length / (1024.0 * 1024),
                GraphConverter.MaximumDocumentSize / (1024 * 1024)));
        }

        WordReflowResult reflowed = await new WordReflower(_converter, _maximumPasses).ReflowAsync(file, name, cancellationToken).ConfigureAwait(false);
        List<ReflowOutput> outputs = [new ReflowOutput(name, reflowed.Document, reflowed.Warnings, reflowed.Conversions, reflowed.Stable)];
        if (alsoPdf)
        {
            byte[] pdf = await _converter.ToPdfAsync(reflowed.Document, name, cancellationToken).ConfigureAwait(false);
            outputs.Add(new ReflowOutput(Path.ChangeExtension(name, ".pdf"), pdf, []));
        }
        return outputs;
    }
}
