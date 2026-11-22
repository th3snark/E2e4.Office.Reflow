using System.Text.Json;

namespace E2e4.Office.Reflow.Desktop;

/// <summary>
/// The app registration the app signs in with. The ids are tenant-specific, so they are kept on the machine
/// (<c>%LOCALAPPDATA%\E2e4.Office.Reflow\settings.json</c>), never in the repository; the demo's <c>REFLOW_CLIENT_ID</c> and
/// <c>REFLOW_TENANT_ID</c> environment variables are the fallback.
/// </summary>
internal sealed record AppSettings(string ClientId, string? TenantId)
{
    private static readonly JsonSerializerOptions Json = new(JsonSerializerDefaults.Web) { WriteIndented = true };

    /// <summary>Where the app keeps its settings, the saved sign-in and the results.</summary>
    public static string Folder { get; } = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "E2e4.Office.Reflow");

    private static string FilePath => Path.Combine(Folder, "settings.json");

    /// <summary>The saved settings, or the environment variables, or null when neither gives a client id.</summary>
    public static AppSettings? Load()
    {
        try
        {
            if (File.Exists(FilePath) && JsonSerializer.Deserialize<AppSettings>(File.ReadAllText(FilePath), Json) is { ClientId.Length: > 0 } saved)
            {
                return saved;
            }
        }
        catch (JsonException)
        {
            //A damaged file is treated as missing; the settings dialog writes a new one.
        }

        string? clientId = Environment.GetEnvironmentVariable("REFLOW_CLIENT_ID");
        return string.IsNullOrWhiteSpace(clientId) ? null : new AppSettings(clientId.Trim(), Blank(Environment.GetEnvironmentVariable("REFLOW_TENANT_ID")));
    }

    public void Save()
    {
        Directory.CreateDirectory(Folder);
        File.WriteAllText(FilePath, JsonSerializer.Serialize(this, Json));
    }

    public static string? Blank(string? value)
    {
        return string.IsNullOrWhiteSpace(value) ? null : value.Trim();
    }
}
