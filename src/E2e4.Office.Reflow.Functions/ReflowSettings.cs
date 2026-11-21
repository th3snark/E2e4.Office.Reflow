namespace E2e4.Office.Reflow.Functions;

/// <summary>
/// The host's settings, from the <c>Reflow</c> configuration section (app settings named <c>Reflow__Drive</c> and so on).
/// </summary>
public sealed class ReflowSettings
{
    /// <summary>
    /// The drive Graph works in. In Azure it must be <c>drives/{drive-id}</c>, the document library of the one site the managed identity
    /// is granted with <c>Sites.Selected</c>: an app identity has no <c>me/drive</c>.
    /// </summary>
    public string Drive { get; set; } = "me/drive";

    /// <summary>The folder at the root of the drive that holds one subfolder per Graph job.</summary>
    public string JobFolder { get; set; } = "E2e4.Office.Reflow";

    /// <summary>The most PDF conversions one Word reflow may take.</summary>
    public int MaximumPasses { get; set; } = 4;

    /// <summary>How many times a job is tried. Keep it equal to <c>maxDequeueCount</c> in <c>host.json</c>.</summary>
    public int MaximumAttempts { get; set; } = 3;

    /// <summary>How long a job's input, status and result are kept after its last change.</summary>
    public TimeSpan JobRetention { get; set; } = TimeSpan.FromDays(1);

    /// <summary>How old a Graph job folder must be before the clean-up deletes it. Well above the longest job.</summary>
    public TimeSpan GraphFolderAge { get; set; } = TimeSpan.FromHours(1);

    /// <summary>The Entra tenant: the issuer of callers' tokens, and where the On-Behalf-Of exchange happens.</summary>
    public string? TenantId { get; set; }

    /// <summary>
    /// The client id of the API app registration that callers get tokens for (scope <c>api://{id}/access_as_user</c>). The host
    /// validates those tokens and exchanges them On-Behalf-Of the caller for Graph, which the Excel API needs: it does not accept app
    /// identities. Null when recalculation is not offered by this host.
    /// </summary>
    public string? ApiClientId { get; set; }

    /// <summary>The client id of a user-assigned managed identity for Graph; null for the app's system-assigned identity.</summary>
    public string? ManagedIdentityClientId { get; set; }

    /// <summary>
    /// For running the host on a developer's machine only: the client id of an app registration with delegated <c>Files.ReadWrite</c>.
    /// When it is set, Graph calls sign in through the browser instead of with a managed identity.
    /// </summary>
    public string? DeveloperClientId { get; set; }

    /// <summary>The tenant for <see cref="DeveloperClientId"/>.</summary>
    public string? DeveloperTenantId { get; set; }
}
