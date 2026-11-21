using System.Globalization;

using Azure.Identity;

using E2e4.Office.Reflow;
using E2e4.Office.Reflow.Graph;
using E2e4.Office.Reflow.Word;

//reflow <input.docx> [--docx <output.docx>] [--pdf <output.pdf>] --client-id <id> [--tenant <id>] [--drive <graph path>]
//reflow <input.xlsx> --recalc <output.xlsx> --client-id <id> [--tenant <id>] [--drive <graph path>]
//--docx fills in the TOC, PAGEREF and body PAGE/NUMPAGES results; --pdf converts (the reflowed document, when --docx is given too).
//The client and tenant ids can also come from REFLOW_CLIENT_ID and REFLOW_TENANT_ID.
//--service <base url> [--key <function key>] sends each output as a job to the deployed (or locally running) Functions host instead, and
//needs no client id; the URL and key can also come from REFLOW_SERVICE_URL and REFLOW_FUNCTION_KEY. A --recalc job sent to a host in
//Azure must carry your sign-in: add --api-scope api://<API app id>/access_as_user (or REFLOW_API_SCOPE) with --client-id.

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

string? docxOutput = options.GetValueOrDefault("docx");
string? pdfOutput = options.GetValueOrDefault("pdf");
string? recalcOutput = options.GetValueOrDefault("recalc");
if (input == null || (docxOutput == null && pdfOutput == null && recalcOutput == null))
{
    return Usage(null);
}

string? serviceUrl = options.GetValueOrDefault("service") ?? Environment.GetEnvironmentVariable("REFLOW_SERVICE_URL");
if (!string.IsNullOrWhiteSpace(serviceUrl))
{
    string? key = options.GetValueOrDefault("key") ?? Environment.GetEnvironmentVariable("REFLOW_FUNCTION_KEY");
    string? apiScope = options.GetValueOrDefault("api-scope") ?? Environment.GetEnvironmentVariable("REFLOW_API_SCOPE");
    InteractiveBrowserCredential? signIn = null;
    if (recalcOutput != null && !string.IsNullOrWhiteSpace(apiScope))
    {
        string? signInClientId = options.GetValueOrDefault("client-id") ?? Environment.GetEnvironmentVariable("REFLOW_CLIENT_ID");
        if (string.IsNullOrWhiteSpace(signInClientId))
        {
            return Usage("--api-scope needs --client-id: the app registration you sign in with.");
        }
        signIn = new InteractiveBrowserCredential(new InteractiveBrowserCredentialOptions
        {
            ClientId = signInClientId,
            TenantId = options.GetValueOrDefault("tenant") ?? Environment.GetEnvironmentVariable("REFLOW_TENANT_ID"),
            RedirectUri = new Uri("http://localhost"),
        });
    }
    Func<CancellationToken, Task<string>>? userToken = signIn == null
        ? null
        : async cancellationToken => (await signIn.GetTokenAsync(new Azure.Core.TokenRequestContext([apiScope!]), cancellationToken)).Token;
    return await ServiceClient.RunAsync(new Uri(serviceUrl.TrimEnd('/') + "/"), key, userToken, input, docxOutput, pdfOutput, recalcOutput);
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

GraphOptions converterOptions = new();
if (options.TryGetValue("drive", out string? drive))
{
    converterOptions.Drive = drive;
}

using HttpClient http = new();
IReflowService service = new GraphConverter(http, credential, converterOptions);
try
{
    byte[] document = await File.ReadAllBytesAsync(input);
    string fileName = Path.GetFileName(input);
    if (recalcOutput != null)
    {
        byte[] recalculated = await new ExcelRecalculator(http, credential, converterOptions).RecalculateAsync(document, fileName);
        await File.WriteAllBytesAsync(recalcOutput, recalculated);
        Console.WriteLine(string.Format(CultureInfo.InvariantCulture, "Wrote {0} ({1:N0} bytes).", recalcOutput, recalculated.Length));
    }
    if (docxOutput != null)
    {
        WordReflowResult result = await new WordReflower(service).ReflowAsync(document, fileName);
        document = result.Document;
        await File.WriteAllBytesAsync(docxOutput, document);
        Console.WriteLine(string.Format(CultureInfo.InvariantCulture, "Wrote {0} after {1} conversion(s){2}.", docxOutput, result.Conversions,
            result.Stable ? string.Empty : "; the results were still changing"));
        foreach (string warning in result.Warnings)
        {
            Console.WriteLine("  Warning: " + warning);
        }
    }
    if (pdfOutput != null)
    {
        byte[] pdf = await service.ToPdfAsync(document, fileName);
        await File.WriteAllBytesAsync(pdfOutput, pdf);
        Console.WriteLine(string.Format(CultureInfo.InvariantCulture, "Wrote {0} ({1:N0} bytes).", pdfOutput, pdf.Length));
    }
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
    Console.Error.WriteLine("Usage: reflow <input.docx> [--docx <output.docx>] [--pdf <output.pdf>] --client-id <id> [--tenant <id>] [--drive me/drive|drives/<id>]");
    Console.Error.WriteLine("       reflow <input.xlsx> --recalc <output.xlsx> --client-id <id> [--tenant <id>] [--drive me/drive|drives/<id>]");
    Console.Error.WriteLine("       reflow <input> [--docx|--pdf|--recalc <output>] --service <url, e.g. http://localhost:7071/api> [--key <function key>]");
    Console.Error.WriteLine("              [--api-scope api://<API app id>/access_as_user --client-id <id> [--tenant <id>]]   (recalc in Azure)");
    return 2;
}
