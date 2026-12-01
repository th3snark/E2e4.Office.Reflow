# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository. See `README.md` for what the
project does and its status.

## Overview

`E2e4.Office.Reflow` works out the layout-dependent parts of Office documents (PDF output, TOC and `PAGEREF` page numbers, Excel
recalculation) through Microsoft Graph. The core library is published to nuget.org as `E2e4.Office.Reflow` (MIT, targets net8.0,
net10.0 and net11.0); the host, demo, desktop app and examples are not packaged. The repository is meant to be public: never name the
owner's Azure resources, tenant, site or drive in anything committed (the real names live only in the gitignored
`infra/main.parameters.json`).

## Layout

- `src/E2e4.Office.Reflow/` is the core library, with no hosting code. `IReflowService` is the one interface the host and the demo use.
  `Graph/GraphDrive` (internal) holds what the Graph clients share: signed requests with retries, per-job folders, upload, download and
  quiet deletion. `Graph/GraphConverter` uploads, downloads with `?format=pdf`, and always deletes the folder. `Graph/ExcelRecalculator`
  uploads a workbook, opens a persistent session, runs `application/calculate` (Full), closes the session (which saves) and downloads it.
  `Word/WordReflower` fills in body fields. Graph recalculates header and footer fields but prints body fields' stored results
  (`docs/spike-graph-pdf-fields.md`), so each pass converts a copy with 1-point markers (at `PAGEREF` bookmarks, and as body `PAGE`
  results), finds them with PdfPig (`Word/PdfPages`), and writes the pages into the clean document until a pass changes nothing.
  In the marked copy, header and footer `STYLEREF`/`REF` fields are unlinked: the renderer recalculates them, and a running head would
  otherwise copy a heading's marker onto other pages. `Word/PageNumberFormat` writes results in the field's `\*` format (ROMAN, roman,
  ALPHABETIC, Ordinal, CardText and so on); an unsupported one gives digits and a warning. Fields are listed body (with text boxes,
  but not their legacy VML fallback copy) first, then each footnote and endnote (`FieldsOf`, the same order in the marking and
  write-back passes). When sections matter, a marker at the start of each section gives its first page: for
  `SECTIONPAGES` (a continuous section shares its first page with the one before) and for per-section numbering (`w:pgNumType` start
  and format, which `PAGE` and `PAGEREF` follow unless the field has its own `\*`). `PAGEREF \p` also marks the field itself.
  Chapter numbers (`w:chapStyle`, `w:chapSep`) are structural: each target's `Chapter` is the number (without words) of the nearest
  numbered heading of that level before it, worked out when marking. Graph's renderer leaves chapter numbers out of header and footer
  page numbers, so those differ in a PDF from Graph (not in the `.docx`, which Word renders).
  `STYLEREF` in the body is worked out from the document (a `Fixed` target); a pass with only those makes no conversion. Its
  numbering switches use `Word/ParagraphNumbers` (built on the wrapper's `ListFormat`). `Mark` reads every position before it
  changes anything (the edits are queued and made after the field loop), because markers would shift later positions.
  An `INDEX` is built by the wrapper (`IndexWrapper.Update(pageNumber)`, from E2e4.OpenXml.Wrappers 1.10.0), which does its sorting,
  letter groups, every switch (`\b` and `\s` included) and Word's markup; Reflow gives it the page number found at each `XE` field and
  at each end of an `XE \r` bookmark, by position in the clean document.
  `FakePaginator` emulates running heads, footnotes (on the page of their reference), endnotes (last page) and section breaks; tests
  set `w:pgNumType` in the XML directly. Wrapper limits found along the way are filed in its repository (issues #88 to #100).
  The page of each `XE` comes from a 1-point marker run inserted beside it (raw XML, as an `XE` shows nothing; `\r` uses bookmark
  start and end markers); `Word/WordIndex` keeps only what that marking needs. `XE` fields are marked only when the document has an
  `INDEX`, and an index whose text does not change does not count as a change, so a second run is stable.
  `Graph/GraphJobCleaner` deletes job folders older than a given age. `OfficeReflower` is the front-end entry point: by extension it
  reflows a Word document (optionally plus a PDF) or recalculates a workbook, refusing anything else or a Word file over 2 MB.
- `tests/E2e4.Office.Reflow.Test/` holds the xUnit tests for both the library and the host. Graph is faked with `FakeGraphHandler`
  (`FakeGraph.cs`) and job storage with `MemoryJobStore`, so tests never touch the network. `FakePaginator` stands in for the
  renderer: a page per page break, and body fields print their stored results.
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
- `examples/` holds six example documents (five `.docx` with placeholder field results, one `.xlsx` with stale formula values) and
  `examples/README.md`, which lists what each shows and the values a reflow gave. They are written by
  `examples/E2e4.Office.Reflow.Examples` (`dotnet run --project examples/E2e4.Office.Reflow.Examples -- examples`); commit the
  regenerated files with any change to it, and update the README's values after reflowing them. `Ooxml` there edits the XML for what
  the wrapper cannot do. A section's `w:type` says how that section starts and sits in its own properties at its end, so a break before
  a heading sets the type on the properties that follow the heading (`BreakSectionBefore`).
- `desktop/E2e4.Office.Reflow.Desktop/` is the `Reflow` WinUI 3 app (`net11.0-windows10.0.19041.0`, unpackaged, Windows App SDK
  self-contained; Windows only). It has one window, with code-behind and no MVVM framework. Files dropped, chosen or passed on the
  command line become `ResultItem` rows and are processed one at a time through `OfficeReflower`, in-process, as the user.
  `Auth/SignIn` keeps the account (`AuthenticationRecord`) and a persistent token cache, so the browser opens only the first time.
  `AppSettings` keeps the ids in `%LOCALAPPDATA%\E2e4.Office.Reflow\settings.json`. `ResultStore` holds the outputs until Clear or
  the next start. The XAML compiler's CsWinRT analyzers reject collection expressions aimed at read-only interfaces (CsWinRT1032).
  Check UI changes by running the exe and capturing its window with `PrintWindow`.
- `assets/icon.svg` is the icon: the E2e4.OpenXml.Wrappers page on indigo, with a reflow-arrows badge. Reflow is not an E2e4.Chess
  package, so it does not come from that family's `Branding/`. After changing the SVG, run `powershell -STA -File assets\Build-Icon.ps1`,
  which writes `assets/icon.png` (README) and `desktop/.../Assets/Reflow.ico` (the exe and window icon); commit all three.
- `infra/main.bicep` deploys the host (Flex Consumption, storage with shared keys off, Application Insights with a capped workspace,
  managed identity and its role assignments). `infra/Grant-GraphSite.ps1` grants the identity Graph `Sites.Selected` and one site, and
  prints the `graphDrive` parameter. `infra/Register-ReflowApi.ps1` creates the API app registration recalc needs and prints
  `apiClientId`. Those values go in `infra/main.parameters.json` (gitignored; template `main.parameters.example.json`), which every
  redeployment must pass, or the drive and API settings are blanked. Names that the code also uses (the `reflow-jobs` container and
  queue) must stay in step. Check with `az bicep build --file infra/main.bicep` and `az bicep lint --file infra/main.bicep`.
- `docs/getting-started.md` is the user guide (app registration, library use, examples, hosting). `README.md` is also the package page
  on nuget.org. `LICENSE` (MIT), `SECURITY.md`, `CONTRIBUTING.md`, `CHANGELOG.md`, `.github/FUNDING.yml` and the issue and PR
  templates follow E2e4.OpenXml.Wrappers, as do `.github/workflows/publish.yml`, `codeql.yml` and `eng/Check-Version.ps1`.
- `docs/architecture.md` describes the components and each operation's end-to-end flow (Mermaid diagrams). Keep it in step when
  the flow, limits, retention or identities change.
- Still to come: an integration-test project that only runs when a test tenant is configured.

## Rules

- Commit and push straight to `master`; there are no PRs.
- Releases follow the standard E2e4 library release process in `CONTRIBUTING.md`: a pull request sets `<Version>` in
  `src/E2e4.Office.Reflow/E2e4.Office.Reflow.csproj` and the `CHANGELOG.md` section (the one exception to committing straight to
  `master`), then a `vX.Y.Z` tag on the merge commit runs `.github/workflows/publish.yml` (CodeQL, tests, pack, Trusted Publishing
  behind the `nuget` environment). Never create or push a release tag without the user's go-ahead for that version: nuget.org cannot
  delete a version, only unlist it. The README is also the package
  page on nuget.org (the `PackReadme` target makes its links absolute), so keep it an overview.
- Error messages a hosted caller sees go through `Jobs/JobError`: Reflow's own messages pass, a Graph refusal gives only its status
  and `error.code` (`ReflowException.GraphErrorCode`), never Graph's answer.
- Never create, change or delete Azure or Entra resources, grant consent, or deploy without the user's explicit go-ahead for that action.
- Never commit secrets, tenant-specific ids, tokens or documents with real content. `local.settings.json` is ignored;
  `local.settings.example.json` is its template. The demo takes ids from arguments or the
  `REFLOW_CLIENT_ID`/`REFLOW_TENANT_ID` environment variables.
- Use plain REST through `HttpClient` for Graph unless a feature really needs the Graph SDK. Keep every Graph call testable through
  `FakeGraphHandler`.
- Graph throttles: honour `Retry-After` on 429 and 503 (done in `GraphDrive.SendAsync`, which also retries 504 as the Excel API asks). Respect the 2 MB conversion limit.
- Job folders must not be left behind: nothing cleans a user's OneDrive (the host's timer covers only its own drive). Excel keeps a
  workbook locked for about two seconds after `closeSession`, so `GraphDrive.DeleteQuietlyAsync` retries 423 and 409 with waits of
  1, 2, 4, 8 and 15 seconds. Check a change to the Graph clients by listing `E2e4.Office.Reflow` in the drive afterwards. It deletes
  with `permanentDelete` (a plain `DELETE` leaves the document in the recycle bin for up to 93 days), and falls back to `DELETE` only
  when Graph refuses that with 400, 403, 405 or 501.
- Nullable is on and warnings are errors, so the build must have 0 warnings. Use explicit types rather than `var`, predefined type keywords
  (IDE0049, checked in CI), `string.Format(CultureInfo.InvariantCulture, ...)` for messages, and file-scoped namespaces.
- `.editorconfig` and `.gitattributes` are the shared E2e4 copies: CRLF in the working tree, LF in the repo. Editor tools may write LF,
  so `dotnet format whitespace` must pass before committing.
- The library multi-targets net11.0, net10.0 and net8.0 (it clears the `TargetFramework` that `Directory.Build.props` sets), and so
  does the test project; the host's tests compile on net11.0 only (a conditional `Compile Remove` in the test csproj). Use no API newer
  than .NET 8 in the library without an `#if`.
- CI runs on `ubuntu-latest`. The desktop app cannot build there, so CI uses
  `E2e4.Office.Reflow.Ci.slnf` (every project but the desktop app). Add any new non-Windows project to that filter as well as the `.slnx`.

## Build and test

```
dotnet build E2e4.Office.Reflow.slnx
dotnet test E2e4.Office.Reflow.slnx
dotnet test E2e4.Office.Reflow.slnx --filter "FullyQualifiedName~WordReflowerTest"   # one class or test
dotnet format whitespace E2e4.Office.Reflow.slnx --verify-no-changes
dotnet format style E2e4.Office.Reflow.slnx --verify-no-changes --diagnostics IDE0049 --severity warn
```

CI (`.github/workflows/ci.yml`) runs these against `E2e4.Office.Reflow.Ci.slnf` (tests in Release), then the Bicep build and lint, and
fails on any vulnerable package (`dotnet list ... package --vulnerable --include-transitive`). Run the desktop app with
`dotnet run --project desktop/E2e4.Office.Reflow.Desktop`, and add file paths after `--` to queue them at start-up.

To run the host locally: copy `local.settings.example.json` to `local.settings.json`, start Azurite, set
`Reflow__DeveloperClientId`/`Reflow__DeveloperTenantId`, and run `func start` in `src/E2e4.Office.Reflow.Functions`. The first Graph
call opens a browser sign-in and blocks until it is done. The demo reaches it with `--service http://localhost:7071/api`.
