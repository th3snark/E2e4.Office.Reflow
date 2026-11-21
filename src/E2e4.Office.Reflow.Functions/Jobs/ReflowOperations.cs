using Azure.Core;

using E2e4.Office.Reflow.Graph;
using E2e4.Office.Reflow.Word;

namespace E2e4.Office.Reflow.Functions.Jobs;

/// <summary>What an operation produced.</summary>
public sealed record OperationResult(byte[] Output, int? Conversions = null, bool? Stable = null, IReadOnlyList<string>? Warnings = null);

/// <summary>Runs one queued job's operation. The queue worker depends on this rather than on Graph, so that it can be tested.</summary>
public interface IReflowOperations
{
    Task<OperationResult> RunAsync(JobOperation operation, byte[] input, string fileName, CancellationToken cancellationToken);
}

/// <summary>
/// Recalculates a workbook as a signed-in user. The Excel API takes delegated permissions only, so this runs in the submit request
/// with the caller's credential rather than from the queue with the host's identity.
/// </summary>
public interface IUserRecalculator
{
    Task<byte[]> RecalculateAsync(byte[] workbook, string fileName, TokenCredential userCredential, CancellationToken cancellationToken);
}

/// <summary>Recalculates in the signed-in user's own OneDrive (<c>me/drive</c>), with <see cref="ExcelRecalculator"/>.</summary>
public sealed class GraphUserRecalculator : IUserRecalculator
{
    private readonly HttpClient _http;
    private readonly string _jobFolder;

    public GraphUserRecalculator(HttpClient http, ReflowSettings settings)
    {
        ArgumentNullException.ThrowIfNull(http);
        ArgumentNullException.ThrowIfNull(settings);
        _http = http;
        _jobFolder = settings.JobFolder;
    }

    public Task<byte[]> RecalculateAsync(byte[] workbook, string fileName, TokenCredential userCredential, CancellationToken cancellationToken)
    {
        GraphOptions options = new() { Drive = "me/drive", JobFolder = _jobFolder };
        return new ExcelRecalculator(_http, userCredential, options).RecalculateAsync(workbook, fileName, cancellationToken);
    }
}

/// <summary>Runs the queued (Word) operations with the Graph clients from the core library, as the host's identity.</summary>
public sealed class GraphReflowOperations : IReflowOperations
{
    private readonly IReflowService _converter;
    private readonly int _maximumPasses;

    public GraphReflowOperations(IReflowService converter, ReflowSettings settings)
    {
        ArgumentNullException.ThrowIfNull(converter);
        ArgumentNullException.ThrowIfNull(settings);
        _converter = converter;
        _maximumPasses = settings.MaximumPasses;
    }

    public async Task<OperationResult> RunAsync(JobOperation operation, byte[] input, string fileName, CancellationToken cancellationToken)
    {
        switch (operation)
        {
            case JobOperation.Recalc:
                //Only an older message could still ask for this: recalc now runs in the submit request (IUserRecalculator).
                throw new ReflowException("recalc runs in the submit request with the caller's sign-in, not from the queue.");
            case JobOperation.Pdf when !JobRequest.IsWordDocument(fileName):
                return new OperationResult(await _converter.ToPdfAsync(input, fileName, cancellationToken).ConfigureAwait(false));
            case JobOperation.Pdf:
            case JobOperation.Docx:
                WordReflowResult reflowed = await new WordReflower(_converter, _maximumPasses).ReflowAsync(input, fileName, cancellationToken).ConfigureAwait(false);
                byte[] output = operation == JobOperation.Docx
                    ? reflowed.Document
                    : await _converter.ToPdfAsync(reflowed.Document, fileName, cancellationToken).ConfigureAwait(false);
                return new OperationResult(output, reflowed.Conversions, reflowed.Stable, reflowed.Warnings);
            default:
                throw new ArgumentOutOfRangeException(nameof(operation), operation, "Unknown operation.");
        }
    }
}
