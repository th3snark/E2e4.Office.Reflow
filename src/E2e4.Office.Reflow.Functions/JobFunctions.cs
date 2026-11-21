using Azure.Core;
using Azure.Identity;

using E2e4.Office.Reflow.Functions.Auth;
using E2e4.Office.Reflow.Functions.Jobs;

using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Mvc;
using Microsoft.Azure.Functions.Worker;
using Microsoft.Extensions.Logging;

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
/// Word jobs run in <see cref="WorkerFunctions.ProcessJobAsync"/> rather than here, because an HTTP response must come within 230
/// seconds and a reflow can take longer. A recalc runs here, in the request, with the caller's own sign-in
/// (<see cref="RecalcAuthentication"/>): the Excel API does not accept app identities, and running it here means the caller's token
/// is never stored. Its status is already final when the 202 comes back.
/// </remarks>
public sealed partial class JobFunctions
{
    public const string QueueName = "reflow-jobs";

    private readonly IJobStore _store;
    private readonly TimeProvider _time;
    private readonly RecalcAuthentication _recalcAuthentication;
    private readonly IUserRecalculator _recalculator;
    private readonly ILogger<JobFunctions> _logger;

    public JobFunctions(IJobStore store, TimeProvider time, RecalcAuthentication recalcAuthentication, IUserRecalculator recalculator, ILogger<JobFunctions> logger)
    {
        ArgumentNullException.ThrowIfNull(store);
        ArgumentNullException.ThrowIfNull(time);
        ArgumentNullException.ThrowIfNull(recalcAuthentication);
        ArgumentNullException.ThrowIfNull(recalculator);
        ArgumentNullException.ThrowIfNull(logger);
        _store = store;
        _time = time;
        _recalcAuthentication = recalcAuthentication;
        _recalculator = recalculator;
        _logger = logger;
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

        TokenCredential? userCredential = null;
        if (job!.Operation == JobOperation.Recalc)
        {
            (userCredential, error) = await _recalcAuthentication.AuthenticateAsync(request.Headers.Authorization.FirstOrDefault(), cancellationToken);
            if (error != null)
            {
                if (error.StatusCode == StatusCodes.Status401Unauthorized)
                {
                    request.HttpContext.Response.Headers.WWWAuthenticate = "Bearer";
                }
                return new SubmitJobOutput { Response = Problem(error.StatusCode, error.Message) };
            }
        }

        byte[]? body = await ReadBodyAsync(request, job.MaximumSize, cancellationToken);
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
            State = userCredential == null ? JobState.Queued : JobState.Running,
            Created = now,
            Updated = now,
            Attempts = userCredential == null ? 0 : 1,
        };
        await _store.CreateAsync(status, body, cancellationToken);
        if (userCredential != null)
        {
            status = await RecalculateAsync(status, body, userCredential, cancellationToken);
        }

        request.HttpContext.Response.Headers.Location = StatusUrl(request, status.Id);
        return new SubmitJobOutput
        {
            Message = userCredential == null ? new JobMessage(status.Id) : null,
            Response = new JsonResult(status, JobJson.Options) { StatusCode = StatusCodes.Status202Accepted },
        };
    }

    private async Task<JobStatus> RecalculateAsync(JobStatus status, byte[] workbook, TokenCredential userCredential, CancellationToken cancellationToken)
    {
        try
        {
            byte[] result = await _recalculator.RecalculateAsync(workbook, status.FileName, userCredential, cancellationToken);
            await _store.WriteResultAsync(status.Id, result, cancellationToken);
            status = status with { State = JobState.Succeeded, Updated = _time.GetUtcNow() };
            LogRecalculated(status.Id);
        }
        catch (Exception e) when (e is not OperationCanceledException)
        {
            //A ReflowException says what Graph refused, which the caller can act on; anything else is for the logs.
            string message = e switch
            {
                ReflowException => e.Message,
                AuthenticationFailedException => "The sign-in could not be exchanged for Microsoft Graph access on your behalf.",
                _ => "The job failed unexpectedly; the function app's logs have the details.",
            };
            status = status with { State = JobState.Failed, Updated = _time.GetUtcNow(), Error = message };
            LogRecalcFailed(e, status.Id);
        }
        await _store.SetStatusAsync(status, CancellationToken.None);
        return status;
    }

    [LoggerMessage(Level = LogLevel.Information, Message = "Job {Id} (Recalc) succeeded in the request.")]
    private partial void LogRecalculated(string id);

    [LoggerMessage(Level = LogLevel.Warning, Message = "Job {Id} (Recalc) failed in the request.")]
    private partial void LogRecalcFailed(Exception exception, string id);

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
