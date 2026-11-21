using System.Security.Claims;
using System.Security.Cryptography;

using E2e4.Office.Reflow.Functions.Auth;

using Microsoft.IdentityModel.JsonWebTokens;
using Microsoft.IdentityModel.Protocols.OpenIdConnect;
using Microsoft.IdentityModel.Tokens;

namespace E2e4.Office.Reflow.Test;

public sealed class UserTokenValidatorTest : IDisposable
{
    private const string Tenant = "11111111-2222-3333-4444-555555555555";
    private const string ApiClientId = "66666666-7777-8888-9999-000000000000";
    private const string Issuer = "https://login.microsoftonline.com/" + Tenant + "/v2.0";

    private readonly RSA _tenantKey = RSA.Create(2048);
    private readonly RSA _otherKey = RSA.Create(2048);
    private readonly OpenIdConnectConfiguration _configuration = new();
    private int _refreshes;

    public UserTokenValidatorTest()
    {
        _configuration.SigningKeys.Add(new RsaSecurityKey(_tenantKey) { KeyId = "tenant" });
    }

    public void Dispose()
    {
        _tenantKey.Dispose();
        _otherKey.Dispose();
    }

    private UserTokenValidator CreateValidator()
    {
        return new UserTokenValidator(Tenant, ApiClientId, _ => Task.FromResult(_configuration), () => _refreshes++);
    }

    private string CreateToken(string audience = "api://" + ApiClientId, string issuer = Issuer, string? scope = UserTokenValidator.Scope,
        RSA? key = null, DateTime? expires = null)
    {
        DateTime now = DateTime.UtcNow;
        Dictionary<string, object> claims = new() { ["oid"] = "user-1" };
        if (scope != null)
        {
            claims["scp"] = scope;
        }
        return new JsonWebTokenHandler().CreateToken(new SecurityTokenDescriptor
        {
            Issuer = issuer,
            Audience = audience,
            Claims = claims,
            Subject = new ClaimsIdentity(),
            NotBefore = (expires ?? now.AddHours(1)).AddHours(-2),
            IssuedAt = (expires ?? now.AddHours(1)).AddHours(-2),
            Expires = expires ?? now.AddHours(1),
            SigningCredentials = new SigningCredentials(new RsaSecurityKey(key ?? _tenantKey) { KeyId = key == null ? "tenant" : "other" }, SecurityAlgorithms.RsaSha256),
        });
    }

    [Theory]
    [InlineData("api://" + ApiClientId)]
    [InlineData(ApiClientId)]
    public async Task Validate_AcceptsATokenForThisApiWithTheScope(string audience)
    {
        Assert.Null(await CreateValidator().ValidateAsync(CreateToken(audience: audience), CancellationToken.None));
    }

    [Fact]
    public async Task Validate_AcceptsTheScopeAmongOthers()
    {
        Assert.Null(await CreateValidator().ValidateAsync(CreateToken(scope: "User.Read access_as_user"), CancellationToken.None));
    }

    [Fact]
    public async Task Validate_RefusesATokenForAnotherAudience()
    {
        string? problem = await CreateValidator().ValidateAsync(CreateToken(audience: "api://someone-else"), CancellationToken.None);
        Assert.Equal("The bearer token is not for this API.", problem);
    }

    [Fact]
    public async Task Validate_RefusesATokenFromAnotherTenant()
    {
        Assert.NotNull(await CreateValidator().ValidateAsync(CreateToken(issuer: "https://login.microsoftonline.com/other/v2.0"), CancellationToken.None));
    }

    [Fact]
    public async Task Validate_RefusesAnExpiredToken()
    {
        string? problem = await CreateValidator().ValidateAsync(CreateToken(expires: DateTime.UtcNow.AddMinutes(-10)), CancellationToken.None);
        Assert.Equal("The bearer token has expired.", problem);
    }

    [Fact]
    public async Task Validate_RefusesATokenWithoutTheScope()
    {
        Assert.Contains("access_as_user", await CreateValidator().ValidateAsync(CreateToken(scope: "User.Read"), CancellationToken.None), StringComparison.Ordinal);
        Assert.NotNull(await CreateValidator().ValidateAsync(CreateToken(scope: null), CancellationToken.None));
    }

    [Fact]
    public async Task Validate_RefusesATokenSignedWithAnotherKeyAfterRefreshingTheKeys()
    {
        Assert.Equal("The bearer token is not valid.", await CreateValidator().ValidateAsync(CreateToken(key: _otherKey), CancellationToken.None));
        Assert.Equal(1, _refreshes);
    }

    [Fact]
    public async Task Validate_RefusesSomethingThatIsNotAToken()
    {
        Assert.NotNull(await CreateValidator().ValidateAsync("not-a-token", CancellationToken.None));
    }
}
