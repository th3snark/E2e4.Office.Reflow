# Getting started

This guide takes you from nothing to a reflowed document: an app registration in Entra, the library in your own code, and the example
documents to try it on. Hosting the service in Azure is optional and comes last.

## What you need

- A **Microsoft 365 work or school account with OneDrive**. Each document is uploaded briefly to a folder in your OneDrive
  (`E2e4.Office.Reflow/{guid}/`), converted there by Graph, and deleted permanently afterwards. Personal Microsoft accounts have not
  been tried.
- Permission to **register an app** in your organisation's Entra ID (or an administrator who will do it for you).
- The **.NET SDK**: 8, 10 or 11 for the library; 11 to build the repository (the demo, the desktop app and the service).

## 1. Register an app in Entra

The library signs in as you, with a delegated permission, so the app registration needs no secret.

1. In the [Microsoft Entra admin center](https://entra.microsoft.com), go to **App registrations**, **New registration**.
2. Name it (for example "Reflow"), choose **Accounts in this organizational directory only** (single tenant), and under
   **Redirect URI** choose **Public client/native (mobile & desktop)** with `http://localhost`. Register.
3. Under **API permissions**, **Add a permission**, **Microsoft Graph**, **Delegated permissions**, add **Files.ReadWrite**.
   `User.Read` is there already. Users can consent to these themselves, unless your organisation requires an administrator.
4. Copy the **Application (client) ID** and the **Directory (tenant) ID** from the **Overview** page.

The demo and the desktop app ask for the same two ids. The demo also reads them from `REFLOW_CLIENT_ID` and `REFLOW_TENANT_ID`.

## 2. Use the library

```bash
dotnet add package E2e4.Office.Reflow
```

`OfficeReflower` does whatever a file needs, chosen by its extension: a Word document (`.docx`, `.docm`, up to 2 MB) is reflowed and
optionally converted to PDF, and a workbook (`.xlsx`, `.xlsm`) is recalculated.

```csharp
using Azure.Identity;
using E2e4.Office.Reflow;

InteractiveBrowserCredential credential = new(new InteractiveBrowserCredentialOptions
{
    ClientId = "<application (client) id>",
    TenantId = "<directory (tenant) id>",
    RedirectUri = new Uri("http://localhost"),
});

using HttpClient http = new();
OfficeReflower reflower = new(http, credential);

byte[] document = await File.ReadAllBytesAsync("report.docx");
IReadOnlyList<ReflowOutput> outputs = await reflower.ReflowAsync(document, "report.docx", alsoPdf: true);

ReflowOutput reflowed = outputs[0];    // report.docx, with its fields filled in
ReflowOutput pdf = outputs[1];         // report.pdf
Console.WriteLine($"{reflowed.Conversions} conversions, stable: {reflowed.Stable}");
foreach (string warning in reflowed.Warnings)
{
    Console.WriteLine(warning);        // what could not be filled in, or may not match Word
}
```

The first call opens the browser for you to sign in. Any `Azure.Core.TokenCredential` that signs in as a user works, such as a
`DeviceCodeCredential` on a machine without a browser, or an `OnBehalfOfCredential` in a web API.

- **What a reflow does.** Graph's PDF conversion recalculates header and footer fields but prints the body's stored results, so
  `WordReflower` converts a marked copy, reads the page each marker landed on from the PDF, writes the page numbers into the
  document, and repeats until nothing changes (usually two conversions). `Stable` is false if the numbers were still moving after
  the last pass (`maximumPasses`, 4 by default). The README's table lists which fields are filled in and which are left alone.
- **Errors.** A file that is not supported or is too large, or a step Graph refuses, throws `ReflowException`. Its `StatusCode` and
  `GraphErrorCode` say what Graph answered. Throttling (`429`, `503`, `504`) is retried for you, honouring `Retry-After`.
- **Where the files go.** `GraphOptions.Drive` is `me/drive` (your OneDrive) by default. It can name another drive
  (`drives/{id}`), but recalculation needs a user's own OneDrive: the Excel API takes delegated permissions only.
- **The parts on their own.** `GraphConverter` (`IReflowService`) converts to PDF as Graph does, `WordReflower` fills in a document
  through any `IReflowService`, `ExcelRecalculator` recalculates a workbook, and `GraphJobCleaner` deletes job folders older than a
  given age, if a process stopped before it could tidy up.

## 3. Try it on the examples

[`examples/`](../examples) has five Word documents with placeholder field results and a workbook with stale values, and says what each
should show after a reflow. With the repository cloned:

```
dotnet run --project demo/E2e4.Office.Reflow.Demo -- examples/02-user-guide.docx --docx out.docx --pdf out.pdf --client-id <app-id> --tenant <tenant-id>
dotnet run --project demo/E2e4.Office.Reflow.Demo -- examples/06-sales-workbook.xlsx --recalc out.xlsx --client-id <app-id> --tenant <tenant-id>
```

On Windows, the desktop app does the same with drag and drop: `dotnet run --project desktop/E2e4.Office.Reflow.Desktop`.

Open the PDF rather than the `.docx` in Word, which may update fields as it opens the document.

## 4. Optional: host the service

The Azure Functions host runs the same operations as jobs over HTTP, for callers that cannot sign in to Graph themselves. It signs in
with a managed identity (no secrets) and works in one SharePoint site that only it can reach. Deploying it creates Azure resources
and changes Entra permissions, so read [the architecture](architecture.md) first, then follow the README's
[Deploying to Azure](../README.md#deploying-to-azure) in order:

1. `infra/main.bicep` creates the resource group's contents (Flex Consumption, storage, Application Insights).
2. `infra/Grant-GraphSite.ps1` grants the managed identity one SharePoint site.
3. `infra/Register-ReflowApi.ps1` registers the API app that recalculation needs (On-Behalf-Of the caller).
4. `infra/main.parameters.json` (from the example file) keeps the drive, the API's client id and your resource names for every
   later deployment.
5. `func azure functionapp publish` publishes the code.

At low volume it costs pennies a month.
