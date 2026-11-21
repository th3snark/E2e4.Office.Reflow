using System.Net;

using Microsoft.Extensions.Logging;

namespace E2e4.Office.Reflow.Functions.Jobs;

/// <summary>
/// Works through one queued job: marks it running, runs its operation, stores the result, and records how it ended.
/// </summary>
/// <remarks>
/// A <see cref="ReflowException"/> that Graph will not change its mind about (a bad document, a 4xx) fails the job at once. Anything
/// else is thrown back to the queue to be tried again, until the last attempt, which fails the job instead so that it does not sit in
/// the poison queue looking as if it were still queued.
/// </remarks>
public sealed partial class JobRunner
{
    private readonly IJobStore _store;
    private readonly IReflowOperations _operations;
    private readonly TimeProvider _time;
    private readonly ILogger<JobRunner> _logger;
    private readonly int _maximumAttempts;

    public JobRunner(IJobStore store, IReflowOperations operations, TimeProvider time, ReflowSettings settings, ILogger<JobRunner> logger)
    {
        ArgumentNullException.ThrowIfNull(store);
        ArgumentNullException.ThrowIfNull(operations);
        ArgumentNullException.ThrowIfNull(time);
        ArgumentNullException.ThrowIfNull(settings);
        ArgumentNullException.ThrowIfNull(logger);
        _store = store;
        _operations = operations;
        _time = time;
        _logger = logger;
        _maximumAttempts = settings.MaximumAttempts;
    }

    /// <param name="id">The job.</param>
    /// <param name="attempt">Which attempt this is, from 1: the queue message's dequeue count.</param>
    /// <param name="cancellationToken">Cancelled when the host shuts down; the message then comes back for another attempt.</param>
    public async Task RunAsync(string id, long attempt, CancellationToken cancellationToken)
    {
        JobStatus? status = await _store.GetStatusAsync(id, cancellationToken).ConfigureAwait(false);
        if (status == null)
        {
            LogMissing(id);
            return;
        }
        if (status.State is JobState.Succeeded or JobState.Failed)
        {
            //A message that came back after the job finished (a lost delete, say) has nothing left to do.
            return;
        }

        status = status with { State = JobState.Running, Attempts = (int)Math.Min(attempt, int.MaxValue), Updated = _time.GetUtcNow() };
        await _store.SetStatusAsync(status, cancellationToken).ConfigureAwait(false);
        try
        {
            byte[] input = await _store.ReadInputAsync(id, cancellationToken).ConfigureAwait(false);
            OperationResult result = await _operations.RunAsync(status.Operation, input, status.FileName, cancellationToken).ConfigureAwait(false);
            await _store.WriteResultAsync(id, result.Output, cancellationToken).ConfigureAwait(false);
            await _store.SetStatusAsync(status with
            {
                State = JobState.Succeeded,
                Updated = _time.GetUtcNow(),
                Error = null,
                Conversions = result.Conversions,
                Stable = result.Stable,
                Warnings = result.Warnings ?? [],
            }, cancellationToken).ConfigureAwait(false);
            LogSucceeded(id, status.Operation, attempt);
        }
        catch (Exception e) when (e is not OperationCanceledException)
        {
            bool retry = attempt < _maximumAttempts && IsWorthRetrying(e);
            string error = e is ReflowException ? e.Message : "The job failed unexpectedly; the function app's logs have the details.";
            await _store.SetStatusAsync(status with { State = retry ? JobState.Queued : JobState.Failed, Updated = _time.GetUtcNow(), Error = error },
                CancellationToken.None).ConfigureAwait(false);
            LogFailed(e, id, status.Operation, attempt, retry);
            if (retry)
            {
                throw;
            }
        }
    }

    private static bool IsWorthRetrying(Exception e)
    {
        //Graph's throttling and outages were already retried inside the request; a 5xx may still pass. A 4xx, or a refusal with no
        //status (a document that is too large, a reflow that found nothing to work with), will not.
        return e is not ReflowException reflow || reflow.StatusCode is HttpStatusCode status && (int)status >= 500;
    }

    [LoggerMessage(Level = LogLevel.Warning, Message = "Job {Id} has no status; it may have been cleaned up.")]
    private partial void LogMissing(string id);

    [LoggerMessage(Level = LogLevel.Information, Message = "Job {Id} ({Operation}) succeeded on attempt {Attempt}.")]
    private partial void LogSucceeded(string id, JobOperation operation, long attempt);

    [LoggerMessage(Level = LogLevel.Warning, Message = "Job {Id} ({Operation}) failed on attempt {Attempt}; retrying: {Retry}.")]
    private partial void LogFailed(Exception exception, string id, JobOperation operation, long attempt, bool retry);
}
