using System.Net;

using Azure.Core;

namespace E2e4.Office.Reflow.Test;

/// <summary>A credential that hands out a fixed token, so tests never sign in.</summary>
internal sealed class FakeCredential : TokenCredential
{
    public const string Token = "test-token";

    public override AccessToken GetToken(TokenRequestContext requestContext, CancellationToken cancellationToken)
    {
        return new AccessToken(Token, DateTimeOffset.UtcNow.AddHours(1));
    }

    public override ValueTask<AccessToken> GetTokenAsync(TokenRequestContext requestContext, CancellationToken cancellationToken)
    {
        return new ValueTask<AccessToken>(GetToken(requestContext, cancellationToken));
    }
}

/// <summary>A request the fake Graph received, copied before the request is disposed.</summary>
internal sealed record ReceivedRequest(HttpMethod Method, Uri Uri, string? Authorization, byte[]? Body, string? WorkbookSession);

/// <summary>
/// Stands in for Graph: records each request and answers with the next response queued for its method, or 200 with no content.
/// </summary>
internal sealed class FakeGraphHandler : HttpMessageHandler
{
    private readonly Dictionary<HttpMethod, Queue<Func<HttpResponseMessage>>> _responses = [];
    private readonly Dictionary<string, Queue<Func<HttpResponseMessage>>> _responsesByEnding = [];

    public List<ReceivedRequest> Requests { get; } = [];

    public void Enqueue(HttpMethod method, Func<HttpResponseMessage> response)
    {
        if (!_responses.TryGetValue(method, out Queue<Func<HttpResponseMessage>>? queue))
        {
            queue = new Queue<Func<HttpResponseMessage>>();
            _responses[method] = queue;
        }
        queue.Enqueue(response);
    }

    /// <summary>Queues a response for requests whose URI ends with <paramref name="uriEnding"/>, ahead of those queued by method.</summary>
    public void EnqueueFor(string uriEnding, Func<HttpResponseMessage> response)
    {
        if (!_responsesByEnding.TryGetValue(uriEnding, out Queue<Func<HttpResponseMessage>>? queue))
        {
            queue = new Queue<Func<HttpResponseMessage>>();
            _responsesByEnding[uriEnding] = queue;
        }
        queue.Enqueue(response);
    }

    protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
    {
        byte[]? body = request.Content == null ? null : await request.Content.ReadAsByteArrayAsync(cancellationToken);
        string? session = request.Headers.TryGetValues("workbook-session-id", out IEnumerable<string>? values) ? values.Single() : null;
        Requests.Add(new ReceivedRequest(request.Method, request.RequestUri!, request.Headers.Authorization?.ToString(), body, session));
        foreach (KeyValuePair<string, Queue<Func<HttpResponseMessage>>> byEnding in _responsesByEnding)
        {
            if (byEnding.Value.Count > 0 && request.RequestUri!.AbsoluteUri.EndsWith(byEnding.Key, StringComparison.Ordinal))
            {
                return byEnding.Value.Dequeue()();
            }
        }
        return _responses.TryGetValue(request.Method, out Queue<Func<HttpResponseMessage>>? queue) && queue.Count > 0
            ? queue.Dequeue()()
            : new HttpResponseMessage(HttpStatusCode.OK);
    }
}
