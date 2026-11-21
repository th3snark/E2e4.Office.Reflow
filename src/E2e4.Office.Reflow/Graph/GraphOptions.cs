namespace E2e4.Office.Reflow.Graph;

/// <summary>
/// Where the Graph clients (<see cref="GraphConverter"/>, <see cref="ExcelRecalculator"/>) put files while Graph works on them, and how
/// they retry.
/// </summary>
public sealed class GraphOptions
{
    /// <summary>
    /// The drive to work in, as a Graph path: <c>me/drive</c> (the default, for a signed-in user) or <c>drives/{drive-id}</c> (for an app
    /// identity limited to one site with <c>Sites.Selected</c>).
    /// </summary>
    public string Drive { get; set; } = "me/drive";

    /// <summary>The folder at the root of the drive that holds one subfolder per job. Each job deletes its own subfolder.</summary>
    public string JobFolder { get; set; } = "E2e4.Office.Reflow";

    /// <summary>How many times a request is retried after Graph answers 429 (throttled), 503 (unavailable) or 504 (gateway timeout).</summary>
    public int MaximumRetries { get; set; } = 4;

    /// <summary>The wait before a retry when Graph sends no <c>Retry-After</c> header.</summary>
    public TimeSpan DefaultRetryDelay { get; set; } = TimeSpan.FromSeconds(5);
}
