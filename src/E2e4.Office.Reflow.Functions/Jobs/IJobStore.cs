namespace E2e4.Office.Reflow.Functions.Jobs;

/// <summary>Where jobs keep their input, status and result between the HTTP functions and the queue worker.</summary>
public interface IJobStore
{
    /// <summary>Stores a new job's input and status.</summary>
    Task CreateAsync(JobStatus status, byte[] input, CancellationToken cancellationToken);

    /// <summary>The job's status, or null if there is no such job (or it has been cleaned up).</summary>
    Task<JobStatus?> GetStatusAsync(string id, CancellationToken cancellationToken);

    /// <summary>Replaces the job's status.</summary>
    Task SetStatusAsync(JobStatus status, CancellationToken cancellationToken);

    /// <summary>The file the job was given.</summary>
    Task<byte[]> ReadInputAsync(string id, CancellationToken cancellationToken);

    /// <summary>Stores the job's result.</summary>
    Task WriteResultAsync(string id, byte[] result, CancellationToken cancellationToken);

    /// <summary>Opens the job's result for reading, or returns null if there is none.</summary>
    Task<Stream?> OpenResultAsync(string id, CancellationToken cancellationToken);

    /// <summary>Deletes everything of the jobs last changed before <paramref name="cutoff"/>, and returns how many jobs that was.</summary>
    Task<int> DeleteOlderThanAsync(DateTimeOffset cutoff, CancellationToken cancellationToken);
}
