using Azure.Core;

using E2e4.Office.Reflow.Functions;
using E2e4.Office.Reflow.Functions.Auth;
using E2e4.Office.Reflow.Functions.Jobs;

using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Mvc;
using Microsoft.Extensions.Logging.Abstractions;

namespace E2e4.Office.Reflow.Test;

/// <summary>A recalc submitted to <see cref="JobFunctions"/>: who it signs in as, and that it runs in the request.</summary>
public sealed class RecalcSubmitTest
{
    private static readonly byte[] Workbook = [1, 2, 3];

    private readonly MemoryJobStore _store = new();
    private readonly FakeRecalculator _recalculator = new();
    private readonly List<string> _exchangedTokens = [];

    private JobFunctions CreateFunctions(RecalcAuthentication authentication)
    {
        return new JobFunctions(_store, TimeProvider.System, authentication, _recalculator, NullLogger<JobFunctions>.Instance);
    }

    private RecalcAuthentication WithApi(Func<string, Task<string?>> validate)
    {
        return new RecalcAuthentication((token, _) => validate(token),
            token =>
            {
                _exchangedTokens.Add(token);
                return new FakeCredential();
            }, null, "api");
    }

    private static HttpRequest CreateRequest(string operation, string fileName, string? authorization = null)
    {
        DefaultHttpContext context = new();
        context.Request.Method = "POST";
        context.Request.Scheme = "https";
        context.Request.Host = new HostString("reflow.example");
        context.Request.Path = "/api/jobs";
        context.Request.QueryString = new QueryString("?operation=" + operation + "&fileName=" + fileName);
        context.Request.Body = new MemoryStream(Workbook);
        context.Request.ContentLength = Workbook.Length;
        if (authorization != null)
        {
            context.Request.Headers.Authorization = authorization;
        }
        return context.Request;
    }

    private static (int StatusCode, string Body) Read(IActionResult result)
    {
        return result switch
        {
            JsonResult json => (json.StatusCode ?? 200, System.Text.Json.JsonSerializer.Serialize(json.Value, JobJson.Options)),
            ObjectResult problem => (problem.StatusCode ?? 200, System.Text.Json.JsonSerializer.Serialize(problem.Value)),
            _ => throw new InvalidOperationException(result.GetType().Name),
        };
    }

    [Fact]
    public async Task Recalc_RunsInTheRequestWithTheCallersCredentialAndQueuesNothing()
    {
        HttpRequest request = CreateRequest("recalc", "Book.xlsx", "Bearer user-token");

        SubmitJobOutput output = await CreateFunctions(WithApi(_ => Task.FromResult<string?>(null))).SubmitJobAsync(request, CancellationToken.None);

        (int statusCode, string body) = Read(output.Response);
        Assert.Equal(StatusCodes.Status202Accepted, statusCode);
        Assert.Contains("\"state\":\"succeeded\"", body, StringComparison.Ordinal);
        Assert.Null(output.Message);
        Assert.Equal(["user-token"], _exchangedTokens);
        Assert.Equal(1, _recalculator.Calls);
        JobStatus status = Assert.Single(_store.Statuses.Values);
        Assert.Equal(JobState.Succeeded, status.State);
        Assert.Equal([9, 9], _store.Results[status.Id]);
        Assert.Equal("https://reflow.example/api/jobs/" + status.Id, request.HttpContext.Response.Headers.Location.ToString());
    }

    [Fact]
    public async Task Recalc_RecordsWhatGraphRefused()
    {
        _recalculator.Failure = new ReflowException("Microsoft Graph could not open a workbook session: 400.");

        SubmitJobOutput output = await CreateFunctions(WithApi(_ => Task.FromResult<string?>(null)))
            .SubmitJobAsync(CreateRequest("recalc", "Book.xlsx", "Bearer t"), CancellationToken.None);

        Assert.Contains("\"state\":\"failed\"", Read(output.Response).Body, StringComparison.Ordinal);
        Assert.Contains("workbook session: 400", Assert.Single(_store.Statuses.Values).Error, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("Basic abc")]
    [InlineData("Bearer ")]
    public async Task Recalc_AsksForABearerToken(string? authorization)
    {
        HttpRequest request = CreateRequest("recalc", "Book.xlsx", authorization);

        SubmitJobOutput output = await CreateFunctions(WithApi(_ => Task.FromResult<string?>(null))).SubmitJobAsync(request, CancellationToken.None);

        Assert.Equal(StatusCodes.Status401Unauthorized, Read(output.Response).StatusCode);
        Assert.Equal("Bearer", request.HttpContext.Response.Headers.WWWAuthenticate.ToString());
        Assert.Empty(_store.Statuses);
        Assert.Empty(_exchangedTokens);
    }

    [Fact]
    public async Task Recalc_RefusesATokenTheValidatorRejects()
    {
        SubmitJobOutput output = await CreateFunctions(WithApi(_ => Task.FromResult<string?>("The bearer token has expired.")))
            .SubmitJobAsync(CreateRequest("recalc", "Book.xlsx", "Bearer old"), CancellationToken.None);

        (int statusCode, string body) = Read(output.Response);
        Assert.Equal(StatusCodes.Status401Unauthorized, statusCode);
        Assert.Contains("expired", body, StringComparison.Ordinal);
        Assert.Empty(_exchangedTokens);
        Assert.Equal(0, _recalculator.Calls);
    }

    [Fact]
    public async Task Recalc_IsNotOfferedWithoutAnApiAppRegistration()
    {
        RecalcAuthentication none = new(null, _ => throw new InvalidOperationException(), null, null);

        SubmitJobOutput output = await CreateFunctions(none).SubmitJobAsync(CreateRequest("recalc", "Book.xlsx", "Bearer t"), CancellationToken.None);

        Assert.Equal(StatusCodes.Status501NotImplemented, Read(output.Response).StatusCode);
    }

    [Fact]
    public async Task Recalc_UsesTheDeveloperSignInWhenRunningLocally()
    {
        FakeCredential developer = new();
        RecalcAuthentication local = new(null, _ => throw new InvalidOperationException(), developer, null);

        SubmitJobOutput output = await CreateFunctions(local).SubmitJobAsync(CreateRequest("recalc", "Book.xlsx"), CancellationToken.None);

        Assert.Contains("\"state\":\"succeeded\"", Read(output.Response).Body, StringComparison.Ordinal);
        Assert.Same(developer, _recalculator.LastCredential);
    }

    [Fact]
    public async Task WordJobs_StillGoToTheQueueWithoutAToken()
    {
        SubmitJobOutput output = await CreateFunctions(WithApi(_ => throw new InvalidOperationException("Not asked.")))
            .SubmitJobAsync(CreateRequest("docx", "a.docx"), CancellationToken.None);

        Assert.NotNull(output.Message);
        Assert.Contains("\"state\":\"queued\"", Read(output.Response).Body, StringComparison.Ordinal);
        Assert.Equal(0, _recalculator.Calls);
    }

    private sealed class FakeRecalculator : IUserRecalculator
    {
        public int Calls { get; private set; }

        public TokenCredential? LastCredential { get; private set; }

        public Exception? Failure { get; set; }

        public Task<byte[]> RecalculateAsync(byte[] workbook, string fileName, TokenCredential userCredential, CancellationToken cancellationToken)
        {
            Calls++;
            LastCredential = userCredential;
            Assert.Equal(Workbook, workbook);
            return Failure == null ? Task.FromResult<byte[]>([9, 9]) : Task.FromException<byte[]>(Failure);
        }
    }
}
