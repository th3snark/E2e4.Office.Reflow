using Azure.Core;
using Azure.Identity;

namespace E2e4.Office.Reflow.Desktop.Auth;

/// <summary>
/// The user's sign-in to Microsoft Graph. The first time, the browser opens; after that the account (an <see cref="AuthenticationRecord"/>
/// saved beside the settings) and the token cache (persisted, encrypted with DPAPI) give tokens silently, across restarts.
/// </summary>
internal sealed class SignIn
{
    private const string CacheName = "E2e4.Office.Reflow";
    private static readonly string[] GraphScopes = ["https://graph.microsoft.com/.default"];
    private static readonly TimeSpan BrowserTimeout = TimeSpan.FromMinutes(5);

    private readonly AppSettings _settings;
    private InteractiveBrowserCredential? _credential;
    private AuthenticationRecord? _record;

    public SignIn(AppSettings settings)
    {
        _settings = settings;
    }

    private static string RecordPath => Path.Combine(AppSettings.Folder, "account.json");

    /// <summary>True when an account is saved, so getting a credential will not normally open the browser.</summary>
    public bool IsSignedIn => _record != null || File.Exists(RecordPath);

    /// <summary>The signed-in account's name, once known.</summary>
    public string? UserName => _record?.Username;

    /// <summary>Loads the saved account, if there is one, so its name can be shown before anything is signed in.</summary>
    public async Task LoadAsync()
    {
        if (_record == null && File.Exists(RecordPath))
        {
            try
            {
                using FileStream stream = File.OpenRead(RecordPath);
                _record = await AuthenticationRecord.DeserializeAsync(stream);
            }
            catch (Exception e) when (e is IOException or System.Text.Json.JsonException or ArgumentException)
            {
                File.Delete(RecordPath);
            }
        }
    }

    /// <summary>A credential for Graph, signing in through the browser first when no account is saved.</summary>
    /// <exception cref="AuthenticationFailedException">The sign-in failed.</exception>
    /// <exception cref="OperationCanceledException">The browser sign-in was not finished in time.</exception>
    public async Task<TokenCredential> GetCredentialAsync()
    {
        await LoadAsync();
        if (_credential != null)
        {
            return _credential;
        }

        InteractiveBrowserCredentialOptions options = new()
        {
            ClientId = _settings.ClientId,
            TenantId = _settings.TenantId,
            RedirectUri = new Uri("http://localhost"),
            TokenCachePersistenceOptions = new TokenCachePersistenceOptions { Name = CacheName },
            AuthenticationRecord = _record,
        };
        InteractiveBrowserCredential credential = new(options);
        if (_record == null)
        {
            using CancellationTokenSource timeout = new(BrowserTimeout);
            _record = await credential.AuthenticateAsync(new TokenRequestContext(GraphScopes), timeout.Token);
            Directory.CreateDirectory(AppSettings.Folder);
            using FileStream stream = File.Create(RecordPath);
            await _record.SerializeAsync(stream);
        }
        _credential = credential;
        return credential;
    }

    /// <summary>Forgets the account and the cached tokens, so the next file signs in through the browser again.</summary>
    public void SignOut()
    {
        _credential = null;
        _record = null;
        File.Delete(RecordPath);

        //Azure.Identity keeps the persisted cache in %LOCALAPPDATA%\.IdentityService, in files named after the cache.
        string cacheFolder = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), ".IdentityService");
        if (Directory.Exists(cacheFolder))
        {
            foreach (string file in Directory.EnumerateFiles(cacheFolder, CacheName + "*"))
            {
                try
                {
                    File.Delete(file);
                }
                catch (IOException)
                {
                    //In use by another instance; its tokens expire on their own.
                }
            }
        }
    }
}
