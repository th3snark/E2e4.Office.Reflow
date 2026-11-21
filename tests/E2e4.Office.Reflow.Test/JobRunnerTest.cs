using System.Net;

using E2e4.Office.Reflow.Functions;
using E2e4.Office.Reflow.Functions.Jobs;

using Microsoft.Extensions.Logging.Abstractions;

namespace E2e4.Office.Reflow.Test;

public sealed class JobRunnerTest
{
    private const string Id = "0123456789abcdef0123456789abcdef";
    private static readonly byte[] Input = [1, 2, 3];

    private readonly MemoryJobStore _store = new();
    private readonly FakeOperations _operations = new();

    private JobRunner CreateRunner()
    {
        return new JobRunner(_store, _operations, TimeProvider.System, new ReflowSettings { MaximumAttempts = 3 }, NullLogger<JobRunner>.Instance);
    }

    private async Task QueueJobAsync(JobOperation operation = JobOperation.Docx)
    {
        await _store.CreateAsync(new JobStatus { Id = Id, Operation = operation, FileName = "a.docx", ResultFileName = "a.docx" }, Input, CancellationToken.None);
    }

    [Fact]
    public async Task Run_StoresTheResultAndTheReflowDetails()
    {
        await QueueJobAsync();
        _operations.Result = () => new OperationResult([9, 9], 2, true, ["a warning"]);

        await CreateRunner().RunAsync(Id, 1, CancellationToken.None);

        JobStatus status = _store.Statuses[Id];
        Assert.Equal(JobState.Succeeded, status.State);
        Assert.Equal(1, status.Attempts);
        Assert.Equal(2, status.Conversions);
        Assert.True(status.Stable);
        Assert.Equal(["a warning"], status.Warnings);
        Assert.Equal([9, 9], _store.Results[Id]);
        Assert.Equal((JobOperation.Docx, "a.docx"), _operations.Calls.Single());
        Assert.Equal([JobState.Queued, JobState.Running, JobState.Succeeded], _store.History);
    }

    [Fact]
    public async Task Run_FailsAtOnceWhenGraphRefusesTheDocument()
    {
        await QueueJobAsync();
        _operations.Result = () => throw new ReflowException("Microsoft Graph could not convert the document to PDF: 400.", HttpStatusCode.BadRequest);

        await CreateRunner().RunAsync(Id, 1, CancellationToken.None);

        JobStatus status = _store.Statuses[Id];
        Assert.Equal(JobState.Failed, status.State);
        Assert.Contains("400", status.Error, StringComparison.Ordinal);
        Assert.False(_store.Results.ContainsKey(Id));
    }

    [Fact]
    public async Task Run_ThrowsBackToTheQueueForAnUnexpectedErrorBeforeTheLastAttempt()
    {
        await QueueJobAsync();
        _operations.Result = () => throw new HttpRequestException("connection reset");

        await Assert.ThrowsAsync<HttpRequestException>(() => CreateRunner().RunAsync(Id, 2, CancellationToken.None));

        JobStatus status = _store.Statuses[Id];
        Assert.Equal(JobState.Queued, status.State);
        Assert.Equal(2, status.Attempts);
        //The caller is not told what the exception said; the logs have it.
        Assert.DoesNotContain("connection reset", status.Error, StringComparison.Ordinal);
    }

    [Fact]
    public async Task Run_RetriesAGraphServerErrorButFailsOnTheLastAttempt()
    {
        await QueueJobAsync();
        _operations.Result = () => throw new ReflowException("Microsoft Graph could not open a workbook session: 500.", HttpStatusCode.InternalServerError);

        await Assert.ThrowsAsync<ReflowException>(() => CreateRunner().RunAsync(Id, 1, CancellationToken.None));
        Assert.Equal(JobState.Queued, _store.Statuses[Id].State);

        await CreateRunner().RunAsync(Id, 3, CancellationToken.None);
        Assert.Equal(JobState.Failed, _store.Statuses[Id].State);
    }

    [Fact]
    public async Task Run_DoesNothingForAFinishedOrMissingJob()
    {
        await QueueJobAsync();
        await _store.SetStatusAsync(_store.Statuses[Id] with { State = JobState.Succeeded }, CancellationToken.None);

        await CreateRunner().RunAsync(Id, 1, CancellationToken.None);
        await CreateRunner().RunAsync("ffffffffffffffffffffffffffffffff", 1, CancellationToken.None);

        Assert.Empty(_operations.Calls);
        Assert.Equal(JobState.Succeeded, _store.Statuses[Id].State);
    }

    private sealed class FakeOperations : IReflowOperations
    {
        public Func<OperationResult> Result { get; set; } = () => new OperationResult([]);

        public List<(JobOperation, string)> Calls { get; } = [];

        public Task<OperationResult> RunAsync(JobOperation operation, byte[] input, string fileName, CancellationToken cancellationToken)
        {
            Calls.Add((operation, fileName));
            return Task.FromResult(Result());
        }
    }

    private sealed class MemoryJobStore : IJobStore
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
}
