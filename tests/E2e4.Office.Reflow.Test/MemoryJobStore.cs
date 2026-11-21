using E2e4.Office.Reflow.Functions.Jobs;

namespace E2e4.Office.Reflow.Test;

/// <summary>An <see cref="IJobStore"/> in memory, which also records every state a job's status was set to.</summary>
internal sealed class MemoryJobStore : IJobStore
{
    public Dictionary<string, JobStatus> Statuses { get; } = [];

    public Dictionary<string, byte[]> Inputs { get; } = [];

    public Dictionary<string, byte[]> Results { get; } = [];

    public List<JobState> History { get; } = [];

    public Task CreateAsync(JobStatus status, byte[] input, CancellationToken cancellationToken)
    {
        Inputs[status.Id] = input;
        return SetStatusAsync(status, cancellationToken);
    }

    public Task<JobStatus?> GetStatusAsync(string id, CancellationToken cancellationToken)
    {
        return Task.FromResult(Statuses.GetValueOrDefault(id));
    }

    public Task SetStatusAsync(JobStatus status, CancellationToken cancellationToken)
    {
        Statuses[status.Id] = status;
        History.Add(status.State);
        return Task.CompletedTask;
    }

    public Task<byte[]> ReadInputAsync(string id, CancellationToken cancellationToken)
    {
        return Task.FromResult(Inputs[id]);
    }

    public Task WriteResultAsync(string id, byte[] result, CancellationToken cancellationToken)
    {
        Results[id] = result;
        return Task.CompletedTask;
    }

    public Task<Stream?> OpenResultAsync(string id, CancellationToken cancellationToken)
    {
        return Task.FromResult<Stream?>(Results.TryGetValue(id, out byte[]? result) ? new MemoryStream(result) : null);
    }

    public Task<int> DeleteOlderThanAsync(DateTimeOffset cutoff, CancellationToken cancellationToken)
    {
        return Task.FromResult(0);
    }
}
