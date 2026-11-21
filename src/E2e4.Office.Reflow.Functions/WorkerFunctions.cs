using System.Globalization;

using E2e4.Office.Reflow.Functions.Jobs;
using E2e4.Office.Reflow.Graph;

using Microsoft.Azure.Functions.Worker;
using Microsoft.Extensions.Logging;

namespace E2e4.Office.Reflow.Functions;

/// <summary>The functions that do the work: the queue worker and the clean-up timer.</summary>
public sealed partial class WorkerFunctions
{
    private readonly JobRunner _runner;
    private readonly IJobStore _store;
    private readonly GraphJobCleaner _cleaner;
    private readonly ReflowSettings _settings;
    private readonly TimeProvider _time;
    private readonly ILogger<WorkerFunctions> _logger;

    public WorkerFunctions(JobRunner runner, IJobStore store, GraphJobCleaner cleaner, ReflowSettings settings, TimeProvider time, ILogger<WorkerFunctions> logger)
    {
        ArgumentNullException.ThrowIfNull(runner);
        ArgumentNullException.ThrowIfNull(store);
        ArgumentNullException.ThrowIfNull(cleaner);
        ArgumentNullException.ThrowIfNull(settings);
        ArgumentNullException.ThrowIfNull(time);
        ArgumentNullException.ThrowIfNull(logger);
        _runner = runner;
        _store = store;
        _cleaner = cleaner;
        _settings = settings;
        _time = time;
        _logger = logger;
    }

    [Function("ProcessJob")]
    public Task ProcessJobAsync([QueueTrigger(JobFunctions.QueueName)] JobMessage message, FunctionContext context, CancellationToken cancellationToken)
    {
        ArgumentNullException.ThrowIfNull(message);
        ArgumentNullException.ThrowIfNull(context);
        if (!JobFunctions.IsJobId(message.Id))
        {
            LogBadMessage(message.Id);
            return Task.CompletedTask;
        }

        long attempt = context.BindingContext.BindingData.TryGetValue("DequeueCount", out object? count)
            && long.TryParse(Convert.ToString(count, CultureInfo.InvariantCulture), NumberStyles.Integer, CultureInfo.InvariantCulture, out long parsed)
            ? parsed
            : 1;
        return _runner.RunAsync(message.Id, attempt, cancellationToken);
    }

    /// <summary>Every 30 minutes: deletes jobs past their retention, and Graph job folders that a stopped job left behind.</summary>
    [Function("CleanUp")]
    public async Task CleanUpAsync([TimerTrigger("0 */30 * * * *")] TimerInfo timer, CancellationToken cancellationToken)
    {
        int jobs = await _store.DeleteOlderThanAsync(_time.GetUtcNow() - _settings.JobRetention, cancellationToken);
        int folders;
        try
        {
            folders = await _cleaner.DeleteFoldersOlderThanAsync(_settings.GraphFolderAge, cancellationToken);
        }
        catch (ReflowException e)
        {
            LogGraphCleanUpFailed(e);
            folders = 0;
        }
        LogCleanedUp(jobs, folders);
    }

    [LoggerMessage(Level = LogLevel.Error, Message = "Ignored a queue message with an id this API does not hand out: {Id}.")]
    private partial void LogBadMessage(string? id);

    [LoggerMessage(Level = LogLevel.Warning, Message = "Could not clean up the Graph job folders.")]
    private partial void LogGraphCleanUpFailed(Exception exception);

    [LoggerMessage(Level = LogLevel.Information, Message = "Clean-up deleted {Jobs} job(s) and {Folders} Graph job folder(s).")]
    private partial void LogCleanedUp(int jobs, int folders);
}
