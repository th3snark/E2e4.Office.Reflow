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
| Two-pass TOC/`PAGEREF`/`NUMPAGES` write-back (`WordReflower`, PdfPig) | Next: the spike showed it is needed |
| Excel recalculation (`ExcelRecalculator`) | Planned |
| Azure Functions host (Flex Consumption, managed identity) and Bicep | Planned |

## Limits

- Graph converts files of up to **2 MB**.
- The document is stored briefly in a OneDrive or SharePoint drive while it is converted. Each job uses its own folder, which is deleted
  afterwards.

## Demo

```
dotnet run --project demo/E2e4.Office.Reflow.Demo -- report.docx --pdf report.pdf --client-id <app-id> --tenant <tenant-id>
```

The client id is an Entra app registration (single tenant, public client with the `http://localhost` redirect URI) with the delegated
`Files.ReadWrite` permission. You sign in through the browser, and the document passes through your own OneDrive.

## Build and test

```
dotnet build E2e4.Office.Reflow.slnx
dotnet test E2e4.Office.Reflow.slnx
dotnet format whitespace E2e4.Office.Reflow.slnx --verify-no-changes
```
