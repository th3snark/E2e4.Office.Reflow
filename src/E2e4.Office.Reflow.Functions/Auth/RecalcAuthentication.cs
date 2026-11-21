using Azure.Core;

using E2e4.Office.Reflow.Functions.Jobs;

using Microsoft.AspNetCore.Http;

namespace E2e4.Office.Reflow.Functions.Auth;

/// <summary>
/// Works out whose Graph credential a recalculation runs with. The Excel API accepts only delegated (signed-in user) permissions, so the
/// host's managed identity cannot be used: in Azure the caller sends a bearer token for this API, and the host exchanges it On-Behalf-Of
/// the caller. On a developer's machine the developer's own browser sign-in is used instead.
/// </summary>
public sealed class RecalcAuthentication
{
    private readonly Func<string, CancellationToken, Task<string?>>? _validate;
    private readonly Func<string, TokenCredential> _onBehalfOf;
    private readonly TokenCredential? _developerCredential;
    private readonly string? _apiClientId;

    /// <param name="validate">
    /// Checks a caller's token (<see cref="UserTokenValidator.ValidateAsync"/>), returning null or the problem; null when the host has no API
    /// app registration (no <c>Reflow__ApiClientId</c>).
    /// </param>
    /// <param name="onBehalfOf">Makes a Graph credential that acts for the caller whose (validated) token it is given.</param>
    /// <param name="developerCredential">The developer's sign-in when running locally; null in Azure.</param>
    /// <param name="apiClientId">The API app registration's client id, for the messages.</param>
    public RecalcAuthentication(Func<string, CancellationToken, Task<string?>>? validate, Func<string, TokenCredential> onBehalfOf, TokenCredential? developerCredential, string? apiClientId)
    {
        ArgumentNullException.ThrowIfNull(onBehalfOf);
        _validate = validate;
        _onBehalfOf = onBehalfOf;
        _developerCredential = developerCredential;
        _apiClientId = apiClientId;
    }

    /// <summary>The credential to recalculate with, or the error to answer with.</summary>
    /// <param name="authorization">The request's <c>Authorization</c> header.</param>
    /// <param name="cancellationToken">Cancels the token check.</param>
    public async Task<(TokenCredential? Credential, JobRequestError? Error)> AuthenticateAsync(string? authorization, CancellationToken cancellationToken)
    {
        if (_developerCredential != null)
        {
            return (_developerCredential, null);
        }
        if (_validate == null)
        {
            return (null, new JobRequestError(StatusCodes.Status501NotImplemented,
                "This host does not offer recalc: the Excel API needs a signed-in user, and no API app registration is configured (Reflow__ApiClientId)."));
        }

        const string bearer = "Bearer ";
        if (authorization == null || !authorization.StartsWith(bearer, StringComparison.OrdinalIgnoreCase) || authorization.Length == bearer.Length)
        {
            return (null, new JobRequestError(StatusCodes.Status401Unauthorized,
                "recalc needs a signed-in user: send Authorization: Bearer <token for api://" + _apiClientId + "/" + UserTokenValidator.Scope + ">."));
        }

        string token = authorization[bearer.Length..].Trim();
        string? problem = await _validate(token, cancellationToken).ConfigureAwait(false);
        return problem == null
            ? (_onBehalfOf(token), null)
            : (null, new JobRequestError(StatusCodes.Status401Unauthorized, problem));
    }
}
