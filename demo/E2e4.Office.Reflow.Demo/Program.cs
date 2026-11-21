using System.Globalization;

using Azure.Identity;

using E2e4.Office.Reflow;
using E2e4.Office.Reflow.Graph;

//reflow <input> --pdf <output> --client-id <id> [--tenant <id>] [--drive <graph path>]
//The client and tenant ids can also come from REFLOW_CLIENT_ID and REFLOW_TENANT_ID.

Dictionary<string, string> options = new(StringComparer.OrdinalIgnoreCase);
string? input = null;
for (int i = 0; i < args.Length; i++)
{
    if (args[i].StartsWith("--", StringComparison.Ordinal) && i + 1 < args.Length)
    {
        options[args[i][2..]] = args[++i];
    }
    else if (input == null)
    {
        input = args[i];
    }
    else
    {
        return Usage("Unexpected argument: " + args[i]);
    }
}

if (input == null || !options.TryGetValue("pdf", out string? output))
{
    return Usage(null);
}

string? clientId = options.GetValueOrDefault("client-id") ?? Environment.GetEnvironmentVariable("REFLOW_CLIENT_ID");
string? tenantId = options.GetValueOrDefault("tenant") ?? Environment.GetEnvironmentVariable("REFLOW_TENANT_ID");
if (string.IsNullOrWhiteSpace(clientId))
{
    return Usage("A client id is needed: the Application (client) ID of an Entra app registration with the delegated Files.ReadWrite permission.");
}

InteractiveBrowserCredential credential = new(new InteractiveBrowserCredentialOptions
{
    ClientId = clientId,
    TenantId = tenantId,
    RedirectUri = new Uri("http://localhost"),
});

GraphConverterOptions converterOptions = new();
if (options.TryGetValue("drive", out string? drive))
{
    converterOptions.Drive = drive;
}

using HttpClient http = new();
IReflowService service = new GraphConverter(http, credential, converterOptions);
try
{
    byte[] pdf = await service.ToPdfAsync(await File.ReadAllBytesAsync(input), Path.GetFileName(input));
    await File.WriteAllBytesAsync(output, pdf);
    Console.WriteLine(string.Format(CultureInfo.InvariantCulture, "Wrote {0} ({1:N0} bytes).", output, pdf.Length));
    return 0;
}
catch (ReflowException e)
{
    Console.Error.WriteLine(e.Message);
    return 1;
}

static int Usage(string? error)
{
    if (error != null)
    {
        Console.Error.WriteLine(error);
    }
    Console.Error.WriteLine("Usage: reflow <input.docx> --pdf <output.pdf> --client-id <id> [--tenant <id>] [--drive me/drive|drives/<id>]");
    return 2;
}
