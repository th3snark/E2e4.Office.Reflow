# E2e4.Office.Reflow

Fills in the parts of Office documents that need a layout engine, using Microsoft's own renderer through Microsoft Graph, with no Office
installed anywhere.

Documents written with the Open XML SDK (for example by [E2e4.OpenXml.Wrappers](https://github.com/th3snark/E2e4.OpenXml.Wrappers))
leave layout-dependent field results (`PAGE`, `NUMPAGES`, `PAGEREF`, table-of-contents page numbers) for Word to work out when the
document is opened. Server-side automation of desktop Word is unsupported and does not scale, so this project uses Graph instead.

## Status

An experiment. Nothing is published or deployed.

| Part | State |
|---|---|
| PDF conversion through Graph (`GraphConverter`) | Done, unit-tested against a fake Graph |
| Spike: does Graph's conversion update dirty TOC and `PAGEREF` fields? | Done: **no**, only `PAGE` is recalculated (`docs/spike-graph-pdf-fields.md`) |
| Two-pass write-back of body fields (`WordReflower`, PdfPig): TOC, `PAGEREF`, body `PAGE`/`NUMPAGES`/`SECTIONPAGES` | Done: unit-tested, and checked against Graph (TOC 1, 3, 8, 10 after 2 conversions) |
| Excel recalculation (`ExcelRecalculator`): persistent workbook session, full calculation, saved cached values | Done: unit-tested, and checked against Graph (stale `0`s became 6, 11 and 60, across sheets) |
| Azure Functions host (`src/E2e4.Office.Reflow.Functions`): jobs over HTTP, a queue worker, clean-up timer | Done: unit-tested, and run locally (Core Tools 4.17, Azurite) against Graph: docx, pdf (TOC 1, 3, 8, 10) and recalc jobs, error answers and the clean-up. Not deployed |
| Bicep (Flex Consumption, storage, Application Insights, managed identity with `Sites.Selected`) | Planned |

## Limits

- Graph converts files of up to **2 MB** to PDF. Workbooks for recalculation are uploaded in one request (up to 250 MB).
- The document is stored briefly in a OneDrive or SharePoint drive while it is converted. Each job uses its own folder, which is deleted
  afterwards.

## Demo

```
dotnet run --project demo/E2e4.Office.Reflow.Demo -- report.docx --docx reflowed.docx --pdf reflowed.pdf --client-id <app-id> --tenant <tenant-id>
```

```
dotnet run --project demo/E2e4.Office.Reflow.Demo -- book.xlsx --recalc recalculated.xlsx --client-id <app-id> --tenant <tenant-id>
```

`--recalc` recalculates every formula and saves the values. `--docx` fills in the layout-dependent body fields; `--pdf` converts (the reflowed document when both are given). Page numbers are
physical page positions: a section that restarts or reformats its numbering gets a warning.

The client id is an Entra app registration (single tenant, public client with the `http://localhost` redirect URI) with the delegated
`Files.ReadWrite` permission. You sign in through the browser, and the document passes through your own OneDrive.

## Service

The Functions host takes the same three operations as jobs, because an HTTP response must come within 230 seconds and a reflow can take
longer. Every call needs a function key (`x-functions-key` header).

| Call | Answer |
|---|---|
| `POST /api/jobs?operation=pdf\|docx\|recalc&fileName=report.docx`, the file as the body | `202 Accepted`, the job's status, and its URL in `Location` |
| `GET /api/jobs/{id}` | The status: `queued`, `running`, `succeeded` or `failed`, with `error`, and for a reflow `conversions`, `stable` and `warnings` |
| `GET /api/jobs/{id}/result` | The result file once the job has succeeded; `409` before then |

`pdf` reflows a Word document before converting it, so its body fields are right in the PDF; other formats Graph converts are converted
as they are. A queue-triggered function does the work (3 attempts; Graph's 4xx answers fail a job at once), and a timer deletes jobs after a
day and any Graph job folder left behind after an hour. Jobs live in the function app's own storage account (container `reflow-jobs`).

In Azure the app signs in to Graph with its managed identity, and `Reflow__Drive` must name the one site's drive it is granted
(`drives/{id}`). To run it locally, copy `local.settings.example.json` to `local.settings.json`, start Azurite, set
`Reflow__DeveloperClientId` and `Reflow__DeveloperTenantId` (Graph calls then sign in through the browser), and run `func start` in the
project folder. The demo talks to it with `--service http://localhost:7071/api`. The host's first Graph call after it starts opens the
browser sign-in, and waits until you finish it.

## Build and test

```
dotnet build E2e4.Office.Reflow.slnx
dotnet test E2e4.Office.Reflow.slnx
dotnet format whitespace E2e4.Office.Reflow.slnx --verify-no-changes
```
