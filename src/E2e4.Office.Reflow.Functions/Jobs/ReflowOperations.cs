using E2e4.Office.Reflow.Graph;
using E2e4.Office.Reflow.Word;

namespace E2e4.Office.Reflow.Functions.Jobs;

/// <summary>What an operation produced.</summary>
public sealed record OperationResult(byte[] Output, int? Conversions = null, bool? Stable = null, IReadOnlyList<string>? Warnings = null);

/// <summary>Runs one job's operation. The queue worker depends on this rather than on Graph, so that it can be tested.</summary>
public interface IReflowOperations
{
    Task<OperationResult> RunAsync(JobOperation operation, byte[] input, string fileName, CancellationToken cancellationToken);
}

/// <summary>Runs operations with the Graph clients from the core library.</summary>
public sealed class GraphReflowOperations : IReflowOperations
{
    private readonly IReflowService _converter;
    private readonly ExcelRecalculator _recalculator;
    private readonly int _maximumPasses;

    public GraphReflowOperations(IReflowService converter, ExcelRecalculator recalculator, ReflowSettings settings)
    {
        ArgumentNullException.ThrowIfNull(converter);
        ArgumentNullException.ThrowIfNull(recalculator);
        ArgumentNullException.ThrowIfNull(settings);
        _converter = converter;
        _recalculator = recalculator;
        _maximumPasses = settings.MaximumPasses;
    }

    public async Task<OperationResult> RunAsync(JobOperation operation, byte[] input, string fileName, CancellationToken cancellationToken)
    {
        switch (operation)
        {
            case JobOperation.Recalc:
                return new OperationResult(await _recalculator.RecalculateAsync(input, fileName, cancellationToken).ConfigureAwait(false));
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
