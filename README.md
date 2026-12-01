# E2e4.Office.Reflow

[![NuGet](https://img.shields.io/nuget/v/E2e4.Office.Reflow.svg)](https://www.nuget.org/packages/E2e4.Office.Reflow) [![CI](https://github.com/th3snark/E2e4.Office.Reflow/actions/workflows/ci.yml/badge.svg)](https://github.com/th3snark/E2e4.Office.Reflow/actions/workflows/ci.yml) [![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)

<img src="assets/icon.png" alt="E2e4.Office.Reflow icon" width="96" align="right" />

Fills in the parts of Office documents that need a layout engine, using Microsoft's own renderer through Microsoft Graph, with no Office
installed anywhere.

Documents written with the Open XML SDK (for example by [E2e4.OpenXml.Wrappers](https://github.com/th3snark/E2e4.OpenXml.Wrappers))
leave layout-dependent field results (`PAGE`, `NUMPAGES`, `PAGEREF`, table-of-contents and index page numbers) for Word to work out
when the document is opened, and workbooks keep stale cached formula values until Excel recalculates them. Server-side automation of
desktop Office is unsupported and does not scale, so this project uses Graph instead:

- **Word**: fills in TOC, `PAGEREF`, body `PAGE`/`NUMPAGES`/`SECTIONPAGES`, `STYLEREF` and `INDEX` page numbers, in each section's
  numbering format, and writes them back into the `.docx`.
- **PDF**: converts a document (reflowed first) with Microsoft's renderer.
- **Excel**: recalculates every formula in a workbook and saves the values.

It comes as a .NET library, a command-line demo, a small Windows app, and an Azure Functions service you can host yourself.

## Install

```bash
dotnet add package E2e4.Office.Reflow
```

Runs on .NET 8, 10 and 11. You need a Microsoft 365 work or school account with OneDrive, and an Entra app registration with the
delegated `Files.ReadWrite` permission: [`docs/getting-started.md`](docs/getting-started.md) walks through it.

## Quick start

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

// A Word document: the reflowed .docx, then (alsoPdf) its PDF.
byte[] report = await File.ReadAllBytesAsync("report.docx");
foreach (ReflowOutput output in await reflower.ReflowAsync(report, "report.docx", alsoPdf: true))
{
    await File.WriteAllBytesAsync(Path.Combine("out", output.FileName), output.Content);
    foreach (string warning in output.Warnings)
    {
        Console.WriteLine(warning);
    }
}

// A workbook: recalculated, with its cached values saved.
byte[] book = await File.ReadAllBytesAsync("book.xlsx");
ReflowOutput recalculated = (await reflower.ReflowAsync(book, "book.xlsx"))[0];
```

Each file passes briefly through a folder in your own OneDrive (`E2e4.Office.Reflow/{guid}/`), which is deleted permanently afterwards.
`GraphConverter`, `WordReflower` and `ExcelRecalculator` are there to use on their own, and `GraphOptions` chooses another drive.

## Documentation

- [Getting started](docs/getting-started.md): the app registration, using the library, and trying it on the examples.
- [Architecture](docs/architecture.md): how the parts fit together, and a document's path through each operation.
- [`examples/`](examples): six documents to try it on (an annual report, a user guide with an index, an agreement with schedules, a
  technical report, a newsletter and a sales workbook), with what each one shows and what to look for after a reflow.
- [The Graph spike](docs/spike-graph-pdf-fields.md): what Graph's own conversion does and does not update, which is why Reflow exists.

## Status

Early (0.x): it works and is tested, and the API may still change.

| Part | State |
|---|---|
| PDF conversion through Graph (`GraphConverter`) | Done, unit-tested against a fake Graph |
| Spike: does Graph's conversion update dirty TOC and `PAGEREF` fields? | Done: **no**, only `PAGE` is recalculated (`docs/spike-graph-pdf-fields.md`) |
| Two-pass write-back of body fields (`WordReflower`, PdfPig): TOC, `PAGEREF`, body `PAGE`/`NUMPAGES`/`SECTIONPAGES` | Done: unit-tested, and checked against Graph (TOC 1, 3, 8, 10 after 2 conversions) |
| Excel recalculation (`ExcelRecalculator`): persistent workbook session, full calculation, saved cached values | Done: unit-tested, and checked against Graph (stale `0`s became 6, 11 and 60, across sheets) |
| Azure Functions host (`src/E2e4.Office.Reflow.Functions`): jobs over HTTP, a queue worker, clean-up timer | Done: unit-tested, and run locally (Core Tools 4.17, Azurite) against Graph: docx, pdf (TOC 1, 3, 8, 10) and recalc jobs, error answers and the clean-up |
| Bicep (`infra/main.bicep`) and the Graph grant (`infra/Grant-GraphSite.ps1`) | Done: deployed to a test resource group; identity granted `Sites.Selected` and one site |
| Running in Azure | `docx` and `pdf` jobs work (about 6 seconds each; job folders deleted; logs reach Application Insights) |
| `recalc` in Azure, On-Behalf-Of the caller (`Auth/`, `infra/Register-ReflowApi.ps1`) | Done: run in Azure as a signed-in user (stale `0`s became 6, 11 and 60); no token or a bad one gets `401`. The system-assigned identity works as the federated credential |
| Desktop app (`desktop/E2e4.Office.Reflow.Desktop`, WinUI 3) | Done: run against Graph (TOC 1, 3, 8, 10; stale `0`s became 11 and 110), the sign-in remembered across restarts. Drag and drop, Save as, Open and the PDF switch checked by hand only |

## Limits

- Graph converts files of up to **2 MB** to PDF. Workbooks for recalculation are uploaded in one request (up to 250 MB).
- **The Excel API needs a signed-in user.** `workbook: createSession` supports delegated permissions only ("Application: Not
  supported"), so the hosted service, which signs in as its managed identity, gets `403 AccessDenied: Could not obtain a WAC access
  token`. So the host runs recalc as the caller: callers send a bearer token for the API app registration, and the host exchanges
  it On-Behalf-Of them (see Service). The workbook passes through the caller's own OneDrive, which they must have.
- The document is stored briefly in a OneDrive or SharePoint drive while it is converted. Each job uses its own folder, which is deleted
  permanently afterwards, skipping the recycle bin (see `docs/architecture.md`, "Where a document is, and for how long").

## Demo

```
dotnet run --project demo/E2e4.Office.Reflow.Demo -- report.docx --docx reflowed.docx --pdf reflowed.pdf --client-id <app-id> --tenant <tenant-id>
```

```
dotnet run --project demo/E2e4.Office.Reflow.Demo -- book.xlsx --recalc recalculated.xlsx --client-id <app-id> --tenant <tenant-id>
```

`--recalc` recalculates every formula and saves the values. `--docx` fills in the layout-dependent body fields; `--pdf` converts (the reflowed document when both are given). Page numbers
follow each section's numbering, as Word's do: a section that restarts its numbering counts from there, and one numbered i, ii, iii
(or A, B, C, and so on) writes its page numbers that way. A section that includes chapter numbers puts the number of the nearest
numbered heading of its chapter level first ("2-3", with a hyphen, period, colon or dash). A field's own `\*` format wins
(`PAGE \* ROMAN` gives `IV`, and `ALPHABETIC`, `Ordinal`, `CardText`, `OrdText`, `ArabicDash` and `Hex` work too).

What a reflow fills in, and what it leaves as it was, was tested field by field against Graph:

| Fields | After a reflow |
|---|---|
| `PAGE`, `NUMPAGES`, `SECTIONPAGES`, `PAGEREF` (including `\p`: "above", "below" or "on page n"), TOC and table-of-figures page numbers, in the body, footnotes, endnotes and text boxes | Filled in by Reflow |
| `STYLEREF` in the body | Filled in by Reflow: the nearest paragraph in the style before the field, else after it. Its text, or its list number as displayed (`\n`), in full context (`\w`, such as "Chapter 1(a)") or relative to the field's paragraph (`\r`), without literal words (`\t`), and "above" or "below" (`\p`) |
| `PAGE`, `NUMPAGES`, `PAGEREF`, `STYLEREF`, `SECTION`, `SECTIONPAGES` in headers and footers | Right when rendered (Graph recalculates them; the `.docx` keeps the stored results). One exception: Graph's renderer leaves out chapter numbers, so in a PDF a footer shows `3` where Word shows `2-3` |
| `REF`, `SEQ`, `DATE`, `AUTHOR`, `DOCPROPERTY`, `NUMWORDS`, `IF` in the body | Right only if whoever wrote the document worked them out (E2e4.OpenXml.Wrappers: `Fields.Update()`) |
| `INDEX` | Built from the document's `XE` entries (by E2e4.OpenXml.Wrappers, with the pages Reflow finds), as Word builds it: subentries (`Main:Sub`), bold and italic page numbers (`\b`, `\i`), cross-references (`\t`), page ranges from a bookmark (`\r`), and the index's separators (`\e`, `\l`, `\g`, `\k`), letter headings (`\h`), entry type (`\f`), a bookmark's entries only (`\b`), a letter range (`\p`), run-in subentries (`\r`) and chapter-page numbers from a `SEQ` field (`\s`, `\d`), in Word's index styles |
| Chapter numbers in page numbers ("2-3") | Filled in by Reflow in `PAGE`, `PAGEREF` and index page numbers (with a warning for a page number before the first numbered chapter heading, which gets none) |
| `DATE`, `AUTHOR`, `FILENAME` in headers and footers | Left as they were (Graph does not recalculate them) |

The client id is an Entra app registration (single tenant, public client with the `http://localhost` redirect URI) with the delegated
`Files.ReadWrite` permission ([`docs/getting-started.md`](docs/getting-started.md) has the steps). You sign in through the browser,
and the document passes through your own OneDrive.

## Desktop app

`Reflow` is a small Windows app (WinUI 3) for doing the same without a command line:

1. Drop Word documents (`.docx`, `.docm`, up to 2 MB) or Excel workbooks (`.xlsx`, `.xlsm`) on the upload area, or use
   **Choose files…**. You can also drop files on `Reflow.exe` or a shortcut to it, or put a shortcut in your Send to folder.
2. Each file gets a row under **Results** at once, and is worked on in turn: Word documents are reflowed (and, with **Also make a PDF**
   ticked, converted to PDF as well), workbooks are recalculated.
3. Drag a finished row out to a folder or the desktop, or use **Save as…** or **Open**. Right-click for **Show in folder**. A ⚠
   button on a row shows its warnings.

```
dotnet run --project desktop/E2e4.Office.Reflow.Desktop
```

The first time you add a file, it asks for the same app registration as the demo (client id, and tenant), and then opens the browser to
sign you in. After that the sign-in is remembered (an encrypted token cache) until **Sign out**. The ids live in
`%LOCALAPPDATA%\E2e4.Office.Reflow\settings.json`, or come from `REFLOW_CLIENT_ID` and `REFLOW_TENANT_ID`. Finished files wait in
`%LOCALAPPDATA%\E2e4.Office.Reflow\Results` until you **Clear** them or restart the app.

It works in-process, like the demo: your documents pass through your own OneDrive, and no service is involved. It builds on Windows
only, so CI (Linux) builds `E2e4.Office.Reflow.Ci.slnf`, which leaves it out. Run the app unelevated: Windows blocks drag and drop
from Explorer into an elevated window.

## Service

The Functions host takes the same three operations as jobs, because an HTTP response must come within 230 seconds and a reflow can take
longer. Every call needs a function key (`x-functions-key` header).

| Call | Answer |
|---|---|
| `POST /api/jobs?operation=pdf\|docx\|recalc&fileName=report.docx`, the file as the body | `202 Accepted`, the job's status, and its URL in `Location` |
| `GET /api/jobs/{id}` | The status: `queued`, `running`, `succeeded` or `failed`, with `error`, and for a reflow `conversions`, `stable` and `warnings` |
| `GET /api/jobs/{id}/result` | The result file once the job has succeeded; `409` before then |

`pdf` reflows a Word document before converting it, so its body fields are right in the PDF; other formats Graph converts are converted
as they are.

`recalc` also needs `Authorization: Bearer <token>`, a token for `api://<apiClientId>/access_as_user`. The Excel API accepts only
delegated permissions, so the host checks the token (tenant, audience, scope, signature, expiry) and exchanges it On-Behalf-Of the
caller for Graph. The exchange proves the API app's identity with the function app's managed identity (a federated identity
credential), so there is still no secret. It runs in the request rather than from the queue, so the caller's token is never stored;
the 202's status is already final. Without an API app registration configured, the host answers `501`. A queue-triggered function does the work (3 attempts; Graph's 4xx answers fail a job at once), and a timer deletes jobs after a
day and any Graph job folder left behind after an hour. Jobs live in the function app's own storage account (container `reflow-jobs`).
A failed job's `error` gives Graph's status and error code, not Graph's whole answer; the function app's logs have that.

In Azure the app signs in to Graph with its managed identity, and `Reflow__Drive` must name the one site's drive it is granted
(`drives/{id}`). To run it locally, copy `local.settings.example.json` to `local.settings.json`, start Azurite, set
`Reflow__DeveloperClientId` and `Reflow__DeveloperTenantId` (Graph calls then sign in through the browser), and run `func start` in the
project folder. The demo talks to it with `--service http://localhost:7071/api`. The host's first Graph call after it starts opens the
browser sign-in, and waits until you finish it.

## Deploying to Azure

`infra/main.bicep` describes everything, in one resource group:

- a storage account with shared keys turned off. It holds the host's own state, the `reflow-jobs` container and queue, and the deployment
  package. Job blobs are deleted after two days even if the clean-up timer stops.
- Log Analytics with a daily cap (0.1 GB by default), and Application Insights on it.
- a Flex Consumption plan and function app: .NET 11 isolated, 512 MB instances, at most 2 instances per function group (so Graph
  does not throttle), HTTPS only.
- the app's system-assigned managed identity, given Storage Blob Data Owner and Storage Queue Data Contributor on the storage account,
  and Monitoring Metrics Publisher on Application Insights.

The function app and storage account names must be unique across Azure, so by default they end in a hash of the resource group's id
(`func-reflow-…`, `streflow…`); pass `functionAppName` and `storageAccountName` to choose your own. Graph access is not an Azure
resource. `infra/Grant-GraphSite.ps1` gives the identity Graph's `Sites.Selected` permission and write access to one SharePoint site,
which holds the job folders and nothing else. Steps, in PowerShell from the repository root (the region must offer Flex Consumption):

```
az group create --name <resource-group> --location <region>
az deployment group what-if --resource-group <resource-group> --template-file infra/main.bicep
az deployment group create --resource-group <resource-group> --template-file infra/main.bicep --query properties.outputs
```

1. Create an empty SharePoint site for the jobs, such as "Reflow Jobs", in the SharePoint admin centre (Sites, Active sites,
   Create; the "Standard team" template is enough). Graph's beta `POST /sites` answered 500 for every template when this was tried.
2. Grant the identity that site, using the `principalId` the deployment printed (needs `Install-Module Microsoft.Graph.Authentication`,
   and an administrator's consent the first time):
   ```
   ./infra/Grant-GraphSite.ps1 -SiteUrl https://<tenant>.sharepoint.com/sites/<site> -PrincipalId <principalId>
   ```
   It reuses an existing `Connect-MgGraph` session. Where the Windows sign-in broker cannot open a window (a background shell),
   connect first with a device code and those scopes, then run it.
3. For recalc, register the API app (single tenant, `access_as_user` scope, the demo's client pre-authorised, admin consent for
   Graph `Files.ReadWrite` only, and a federated credential trusting the managed identity):
   ```
   ./infra/Register-ReflowApi.ps1 -PrincipalId <principalId> -ClientAppId <the demo's client id>
   ```
   Then copy `infra/main.parameters.example.json` to `infra/main.parameters.json` (gitignored), fill in the drive and the API's
   client id, and deploy again. Every later deployment must pass the file, or those settings are blanked:
   ```
   az deployment group create --resource-group <resource-group> --template-file infra/main.bicep --parameters infra/main.parameters.json
   ```
4. Publish the code, then get the function key (`functionAppName` is one of the deployment's outputs):
   ```
   cd src/E2e4.Office.Reflow.Functions
   func azure functionapp publish <functionAppName>
   az functionapp keys list --resource-group <resource-group> --name <functionAppName> --query functionKeys.default
   ```
5. Try it: `reflow report.docx --pdf report.pdf --service <serviceUrl> --key <key>`, and for a workbook
   `reflow book.xlsx --recalc out.xlsx --service <serviceUrl> --key <key> --api-scope api://<apiClientId>/access_as_user --client-id <client id> --tenant <tenant id>`.

At low volume the cost should be pennies a month. Flex Consumption bills per execution, with a monthly free grant on on-demand
instances. Storage is a few MB, and Log Analytics is capped. `az group delete --name <resource-group>` removes all of it (the
SharePoint site and the Graph grant are separate).

## Build and test

```
dotnet build E2e4.Office.Reflow.slnx
dotnet test E2e4.Office.Reflow.slnx
dotnet format whitespace E2e4.Office.Reflow.slnx --verify-no-changes
```

The `.slnx` includes the desktop app, so it builds only on Windows. Elsewhere, use `E2e4.Office.Reflow.Ci.slnf` (as CI does). The
tests run on .NET 8, 10 and 11 and never touch the network: Graph is faked. See [CONTRIBUTING.md](CONTRIBUTING.md).

## Related projects

- [E2e4.OpenXml.Wrappers](https://github.com/th3snark/E2e4.OpenXml.Wrappers) ([NuGet](https://www.nuget.org/packages/E2e4.OpenXml.Wrappers))
  is a Word-object-model-like API over the Open XML SDK. It writes documents, works out the fields that need no layout
  (`Fields.Update()`), and builds tables of contents and indexes; Reflow uses it to read fields and write their results, and gives
  its `IndexWrapper.Update` the page numbers Graph's layout puts each entry on. Together, one writes a document and the other fills in
  what only a renderer knows.

## Support

The library is free to use. If it is useful to you, you can [sponsor its development on GitHub](https://github.com/sponsors/th3snark) or [buy me a coffee](https://buymeacoffee.com/th3snark); it is a voluntary tip and nothing is given in return.

## License

[MIT](LICENSE). Copyright © 2026 GitHub: th3snark (E2e4).

Microsoft, Microsoft 365, Office, Word, Excel, OneDrive, SharePoint and Microsoft Graph are trademarks of the Microsoft group of
companies. This project is not affiliated with or endorsed by Microsoft.
