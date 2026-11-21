using E2e4.Office.Reflow.Functions.Jobs;

using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Mvc;
using Microsoft.Azure.Functions.Worker;

namespace E2e4.Office.Reflow.Functions;

/// <summary>
/// The HTTP API. Each call needs a function key (the <c>x-functions-key</c> header or the <c>code</c> query parameter).
/// </summary>
/// <remarks>
/// <list type="bullet">
/// <item><c>POST /api/jobs?operation=pdf|docx|recalc&amp;fileName=report.docx</c>, with the file as the body: 202 Accepted, the status
/// in the body and its URL in <c>Location</c>.</item>
/// <item><c>GET /api/jobs/{id}</c>: the status.</item>
/// <item><c>GET /api/jobs/{id}/result</c>: the result file once the job has succeeded; 409 Conflict before then.</item>
/// </list>
/// The work happens in <see cref="WorkerFunctions.ProcessJobAsync"/> rather than here, because an HTTP response must come within 230
/// seconds and a reflow can take longer.
/// </remarks>
public sealed class JobFunctions
{
    public const string QueueName = "reflow-jobs";

    private readonly IJobStore _store;
    private readonly TimeProvider _time;

    public JobFunctions(IJobStore store, TimeProvider time)
    {
        ArgumentNullException.ThrowIfNull(store);
        ArgumentNullException.ThrowIfNull(time);
        _store = store;
        _time = time;
    }

    [Function("SubmitJob")]
    public async Task<SubmitJobOutput> SubmitJobAsync(
        [HttpTrigger(AuthorizationLevel.Function, "post", Route = "jobs")] HttpRequest request, CancellationToken cancellationToken)
    {
        ArgumentNullException.ThrowIfNull(request);
        JobRequestError? error = JobRequest.TryCreate(request.Query["operation"], request.Query["fileName"], out JobRequest? job);
        if (error != null)
        {
            return new SubmitJobOutput { Response = Problem(error.StatusCode, error.Message) };
        }

        byte[]? body = await ReadBodyAsync(request, job!.MaximumSize, cancellationToken);
        if (body == null)
        {
            return new SubmitJobOutput { Response = Problem(StatusCodes.Status413PayloadTooLarge, job.TooLargeMessage()) };
        }
        if (body.Length == 0)
        {
            return new SubmitJobOutput { Response = Problem(StatusCodes.Status400BadRequest, "The request has no body; send the file as the body.") };
        }

        DateTimeOffset now = _time.GetUtcNow();
        JobStatus status = new()
        {
            Id = Guid.NewGuid().ToString("N"),
            Operation = job.Operation,
            FileName = job.FileName,
            ResultFileName = job.ResultFileName,
            State = JobState.Queued,
            Created = now,
            Updated = now,
        };
        await _store.CreateAsync(status, body, cancellationToken);

        request.HttpContext.Response.Headers.Location = StatusUrl(request, status.Id);
        return new SubmitJobOutput
        {
            Message = new JobMessage(status.Id),
            Response = new JsonResult(status, JobJson.Options) { StatusCode = StatusCodes.Status202Accepted },
        };
    }

    [Function("GetJob")]
    public async Task<IActionResult> GetJobAsync(
        [HttpTrigger(AuthorizationLevel.Function, "get", Route = "jobs/{id}")] HttpRequest request, string id, CancellationToken cancellationToken)
    {
        JobStatus? status = IsJobId(id) ? await _store.GetStatusAsync(id, cancellationToken) : null;
        return status == null ? NoSuchJob() : new JsonResult(status, JobJson.Options);
    }

    [Function("GetJobResult")]
    public async Task<IActionResult> GetJobResultAsync(
        [HttpTrigger(AuthorizationLevel.Function, "get", Route = "jobs/{id}/result")] HttpRequest request, string id, CancellationToken cancellationToken)
    {
        JobStatus? status = IsJobId(id) ? await _store.GetStatusAsync(id, cancellationToken) : null;
        if (status == null)
        {
            return NoSuchJob();
        }
        if (status.State != JobState.Succeeded)
        {
            return new JsonResult(status, JobJson.Options) { StatusCode = StatusCodes.Status409Conflict };
        }

        Stream? result = await _store.OpenResultAsync(id, cancellationToken);
        return result == null
            ? Problem(StatusCodes.Status410Gone, "The job's result has been cleaned up.")
            : new FileStreamResult(result, ContentType(status.ResultFileName)) { FileDownloadName = status.ResultFileName };
    }

    /// <summary>True for the ids this API hands out (32 lowercase hex digits), so that nothing else reaches blob names.</summary>
    public static bool IsJobId(string? id)
    {
        return id is { Length: 32 } && id.All(c => char.IsAsciiDigit(c) || c is >= 'a' and <= 'f');
    }

    public static string ContentType(string fileName)
    {
        return Path.GetExtension(fileName).ToLowerInvariant() switch
        {
            ".pdf" => "application/pdf",
            ".docx" => "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            ".docm" => "application/vnd.ms-word.document.macroEnabled.12",
            ".xlsx" => "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            ".xlsm" => "application/vnd.ms-excel.sheet.macroEnabled.12",
            _ => "application/octet-stream",
        };
    }

    /// <summary>Reads the body, or returns null as soon as it is longer than <paramref name="maximumSize"/>.</summary>
    private static async Task<byte[]?> ReadBodyAsync(HttpRequest request, long maximumSize, CancellationToken cancellationToken)
    {
        if (request.ContentLength > maximumSize)
        {
            return null;
        }

        using MemoryStream buffer = new();
        byte[] chunk = new byte[81920];
        int read;
        while ((read = await request.Body.ReadAsync(chunk, cancellationToken)) > 0)
        {
            if (buffer.Length + read > maximumSize)
            {
                return null;
            }
            buffer.Write(chunk, 0, read);
        }
        return buffer.ToArray();
    }

    private static string StatusUrl(HttpRequest request, string id)
    {
        //The request path is /api/jobs, whatever the route prefix is.
        return request.Scheme + "://" + request.Host + request.PathBase + request.Path.Value!.TrimEnd('/') + "/" + id;
    }

    private static ObjectResult Problem(int statusCode, string detail)
    {
        return new ObjectResult(new ProblemDetails { Status = statusCode, Detail = detail }) { StatusCode = statusCode };
    }

    private static ObjectResult NoSuchJob()
    {
        return Problem(StatusCodes.Status404NotFound, "There is no such job; finished jobs are kept for a day.");
    }
}

/// <summary>The submit function's two outputs: the HTTP response, and the queue message (only when the job was accepted).</summary>
public sealed class SubmitJobOutput
{
    [QueueOutput(JobFunctions.QueueName)]
    public JobMessage? Message { get; init; }

    [HttpResult]
    public required IActionResult Response { get; init; }
}
