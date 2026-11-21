# CLAUDE.md

Guidance for Claude Code in this repository. See `README.md` for what the project does and its status.

## Overview

`E2e4.Office.Reflow` works out the layout-dependent parts of Office documents (PDF output, TOC and `PAGEREF` page numbers, Excel
recalculation) through Microsoft Graph. It is a private experiment: nothing is published to NuGet or deployed.

## Layout

- `src/E2e4.Office.Reflow/` is the core library, with no hosting code. `IReflowService` is the one interface the host and the demo use.
  `Graph/GraphDrive` (internal) holds what the Graph clients share: signed requests with retries, per-job folders, upload, download and
  quiet deletion. `Graph/GraphConverter` uploads, downloads with `?format=pdf`, and always deletes the folder. `Graph/ExcelRecalculator`
  uploads a workbook, opens a persistent session, runs `application/calculate` (Full), closes the session (which saves) and downloads it.
  `Word/WordReflower` fills in body fields. Graph recalculates header and footer fields but prints body fields' stored results
  (`docs/spike-graph-pdf-fields.md`), so each pass converts a copy with 1-point markers (at `PAGEREF` bookmarks, and as body `PAGE`
  results), finds them with PdfPig (`Word/PdfPages`), and writes the pages into the clean document until a pass changes nothing.
- `tests/E2e4.Office.Reflow.Test/` holds the xUnit tests. Graph is faked with `FakeGraphHandler` and job storage with an in-memory
  store, so tests never touch the network.
  `FakePaginator` stands in for the renderer: a page per page break, and body fields print their stored results.
  `Graph/GraphJobCleaner` deletes job folders older than a given age.
- `src/E2e4.Office.Reflow.Functions/` is the Azure Functions host (isolated worker, `net11.0`, project SDK `Azure.Functions.Sdk`, pinned
  in `global.json`). `JobFunctions` is the HTTP API (submit, status, result); `WorkerFunctions` has the queue worker and the clean-up
  timer. The logic is in `Jobs/`, kept testable: `JobRequest` (validation), `JobRunner` (one attempt, retry or fail),
  `IJobStore`/`BlobJobStore` (input, status and result blobs), `IReflowOperations`/`GraphReflowOperations` (Word, queued) and
  `IUserRecalculator`/`GraphUserRecalculator` (Excel, in the request). The Excel API takes delegated permissions only, so recalc runs
  as the caller: `Auth/UserTokenValidator` checks their bearer token and `Auth/RecalcAuthentication` picks the credential (On-Behalf-Of
  the caller, with the managed identity as the app's federated credential; the developer's sign-in locally). `Program.cs` wires them up:
  managed identity for Graph and storage in Azure, a browser sign-in for Graph when `Reflow__DeveloperClientId` is set.
  `Directory.Solution.targets` makes a solution restore run the SDK's post-restore hook (AZFW0108).
- `demo/E2e4.Office.Reflow.Demo/` is the `reflow` console app. It signs in through the browser (`InteractiveBrowserCredential`) and
  calls the core library in-process, or with `--service` sends jobs to the host (`ServiceClient`).
- `infra/main.bicep` deploys the host (Flex Consumption, storage with shared keys off, Application Insights with a capped workspace,
  managed identity and its role assignments). `infra/Grant-GraphSite.ps1` grants the identity Graph `Sites.Selected` and one site, and
  prints the `graphDrive` parameter. `infra/Register-ReflowApi.ps1` creates the API app registration recalc needs and prints
  `apiClientId`. Names that the code also uses (the `reflow-jobs` container and queue) must stay in step. Check
  with `az bicep build --file infra/main.bicep` and `az bicep lint`.
- Still to come: an integration-test project that only runs when a test tenant is configured.

## Rules

- Commit and push straight to `master`. There are no PRs, no branch protection and no release workflow until the project is judged
  worth keeping.
- Never create, change or delete Azure or Entra resources, grant consent, or deploy without the user's explicit go-ahead for that action.
- Never commit secrets, tenant-specific ids, tokens or documents with real content. `local.settings.json` is ignored;
  `local.settings.example.json` is its template. The demo takes ids from arguments or the
  `REFLOW_CLIENT_ID`/`REFLOW_TENANT_ID` environment variables.
- Use plain REST through `HttpClient` for Graph unless a feature really needs the Graph SDK. Keep every Graph call testable through
  `FakeGraphHandler`.
- Graph throttles: honour `Retry-After` on 429 and 503 (done in `GraphDrive.SendAsync`, which also retries 504 as the Excel API asks). Respect the 2 MB conversion limit.
- Nullable is on and warnings are errors, so the build must have 0 warnings. Use explicit types rather than `var`, predefined type keywords
  (IDE0049, checked in CI), `string.Format(CultureInfo.InvariantCulture, ...)` for messages, and file-scoped namespaces.
- `.editorconfig` and `.gitattributes` are the shared E2e4 copies: CRLF in the working tree, LF in the repo. Editor tools may write LF,
  so `dotnet format whitespace` must pass before committing.
- CI runs on `ubuntu-latest` only, to save private-repo minutes.

## Build and test

```
dotnet build E2e4.Office.Reflow.slnx
dotnet test E2e4.Office.Reflow.slnx
dotnet format whitespace E2e4.Office.Reflow.slnx --verify-no-changes
```
