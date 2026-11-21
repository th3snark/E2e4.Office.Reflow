using Microsoft.IdentityModel.JsonWebTokens;
using Microsoft.IdentityModel.Protocols;
using Microsoft.IdentityModel.Protocols.OpenIdConnect;
using Microsoft.IdentityModel.Tokens;

namespace E2e4.Office.Reflow.Functions.Auth;

/// <summary>
/// Checks a caller's bearer token: signed by the tenant, issued by its v2.0 endpoint, for this API, in date, and carrying the
/// <c>access_as_user</c> scope.
/// </summary>
public sealed class UserTokenValidator
{
    /// <summary>The scope callers ask for: <c>api://{ApiClientId}/access_as_user</c>.</summary>
    public const string Scope = "access_as_user";

    private readonly string _issuer;
    private readonly string[] _audiences;
    private readonly Func<CancellationToken, Task<OpenIdConnectConfiguration>> _getConfiguration;
    private readonly Action _refreshConfiguration;
    private readonly JsonWebTokenHandler _handler = new();

    /// <summary>Validates against the tenant's published signing keys.</summary>
    public UserTokenValidator(string tenantId, string apiClientId)
        : this(tenantId, apiClientId, CreateManager(tenantId))
    {
    }

    private UserTokenValidator(string tenantId, string apiClientId, ConfigurationManager<OpenIdConnectConfiguration> manager)
        : this(tenantId, apiClientId, manager.GetConfigurationAsync, manager.RequestRefresh)
    {
    }

    /// <summary>Validates against the signing keys <paramref name="getConfiguration"/> supplies; for tests.</summary>
    public UserTokenValidator(string tenantId, string apiClientId, Func<CancellationToken, Task<OpenIdConnectConfiguration>> getConfiguration, Action? refreshConfiguration = null)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(tenantId);
        ArgumentException.ThrowIfNullOrWhiteSpace(apiClientId);
        ArgumentNullException.ThrowIfNull(getConfiguration);
        _issuer = "https://login.microsoftonline.com/" + tenantId + "/v2.0";
        _audiences = [apiClientId, "api://" + apiClientId];
        _getConfiguration = getConfiguration;
        _refreshConfiguration = refreshConfiguration ?? (() => { });
    }

    /// <summary>Returns null if the token is acceptable, or why it is not (for the caller, so without detail an attacker could use).</summary>
    public async Task<string?> ValidateAsync(string token, CancellationToken cancellationToken)
    {
        ArgumentNullException.ThrowIfNull(token);
        TokenValidationResult result = await ValidateWithCurrentKeysAsync(token, cancellationToken).ConfigureAwait(false);
        if (result.Exception is SecurityTokenSignatureKeyNotFoundException)
        {
            //The tenant may have rolled its keys since they were fetched.
            _refreshConfiguration();
            result = await ValidateWithCurrentKeysAsync(token, cancellationToken).ConfigureAwait(false);
        }
        if (!result.IsValid)
        {
            return result.Exception switch
            {
                SecurityTokenExpiredException => "The bearer token has expired.",
                SecurityTokenInvalidAudienceException => "The bearer token is not for this API.",
                _ => "The bearer token is not valid.",
            };
        }

        string? scopes = result.Claims.TryGetValue("scp", out object? value) ? value as string : null;
        return scopes != null && scopes.Split(' ').Contains(Scope, StringComparer.Ordinal)
            ? null
            : "The bearer token does not carry the " + Scope + " scope.";
    }

    private async Task<TokenValidationResult> ValidateWithCurrentKeysAsync(string token, CancellationToken cancellationToken)
    {
        OpenIdConnectConfiguration configuration = await _getConfiguration(cancellationToken).ConfigureAwait(false);
        return await _handler.ValidateTokenAsync(token, new TokenValidationParameters
        {
            ValidIssuer = _issuer,
            ValidAudiences = _audiences,
            IssuerSigningKeys = configuration.SigningKeys,
            ValidateIssuerSigningKey = true,
            ValidateLifetime = true,
            ClockSkew = TimeSpan.FromMinutes(2),
        }).ConfigureAwait(false);
    }

    private static ConfigurationManager<OpenIdConnectConfiguration> CreateManager(string tenantId)
    {
        return new ConfigurationManager<OpenIdConnectConfiguration>(
            "https://login.microsoftonline.com/" + tenantId + "/v2.0/.well-known/openid-configuration",
            new OpenIdConnectConfigurationRetriever(),
            new HttpDocumentRetriever { RequireHttps = true });
    }
}
