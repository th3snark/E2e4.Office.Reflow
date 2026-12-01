# Architecture

How E2e4.Office.Reflow is put together, what each part is for, and what happens to a document from the moment it leaves the client
machine until the finished file comes back. [`getting-started.md`](getting-started.md) covers using the library, and `README.md`
covers running and deploying the service.

## The problem it solves

A document written with the Open XML SDK has no layout. Fields whose results depend on where text falls on the page (a table of
contents, `PAGEREF`, `PAGE` and `NUMPAGES` in the body) hold placeholders. In a workbook, formulas hold stale or empty cached values.
Word and Excel would fill these in when the file is opened, but running desktop Office on a server is unsupported.

Microsoft does run Office's renderer and calculation engine as a service: they sit behind **Microsoft Graph**, and work on files that
are stored in a **OneDrive or SharePoint drive**. The project's job is to get each document into a drive, have Graph lay it out or
calculate it, read back the result, and leave nothing behind.

## The parts at a glance

```mermaid
flowchart LR
    subgraph Client["Client machine"]
        Demo["reflow demo<br/>(console app)"]
        Desktop["Reflow desktop app<br/>(WinUI 3)"]
    end

    subgraph Azure["Azure: one resource group"]
        direction TB
        Func["Function app<br/>(Flex Consumption)<br/>SubmitJob · GetJob · GetJobResult<br/>ProcessJob · CleanUp"]
        subgraph Storage["Storage account (shared keys off)"]
            Blobs[("reflow-jobs container<br/>{id}/input · status.json · result")]
            Queue[["reflow-jobs queue<br/>(+ reflow-jobs-poison)"]]
            Deploy[("deployment package")]
        end
        MI(["System-assigned<br/>managed identity"])
        Insights["Application Insights<br/>+ Log Analytics (capped)"]
    end

    subgraph Entra["Microsoft Entra ID (the tenant)"]
        ClientApp["Client app registration<br/>(public client, delegated Files.ReadWrite)"]
        ApiApp["API app registration<br/>scope access_as_user<br/>federated credential → managed identity"]
    end

    subgraph M365["Microsoft 365"]
        Graph{{"Microsoft Graph"}}
        SP[("SharePoint site<br/>'E2e4 Reflow Jobs'<br/>document library")]
        OD[("Caller's OneDrive")]
        Render["Office renderer<br/>(PDF conversion)"]
        Excel["Excel service<br/>(workbook sessions)"]
    end

    Demo -- "HTTPS + function key" --> Func
    Demo -. "browser sign-in" .-> ClientApp
    Desktop -. "browser sign-in" .-> ClientApp
    Desktop -- "in-process, as the user" --> Graph
    Func --> Blobs
    Func --> Queue
    Queue --> Func
    Func -. "logs" .-> Insights
    Func -- "as the managed identity" --> Graph
    Func -- "On-Behalf-Of the caller" --> Graph
    MI -. "proves identity for" .-> ApiApp
    Graph --> SP
    Graph --> OD
    SP --> Render
    OD --> Excel
```

| Part | Where it lives | Role |
|---|---|---|
| `reflow` demo (`demo/`) | Client machine | Reads the local file, signs the user in, and either calls the core library directly (in-process) or sends jobs to the service and polls for the result (`--service`). |
| `Reflow` desktop app (`desktop/`) | Client machine | A WinUI 3 window: drop Word or Excel files on it, take the finished copies out. Calls the core library in-process (through `OfficeReflower`) with the user's own sign-in; never uses the service. |
| Core library (`src/E2e4.Office.Reflow/`) | Inside the demo, the desktop app or the function app | Talks to Graph over plain REST: upload to a job folder, convert, recalculate, download, delete. Contains the Word reflow algorithm. Knows nothing about hosting. |
| Function app (`src/E2e4.Office.Reflow.Functions/`) | Azure | The service: an HTTP API for jobs, a queue worker for the long-running Word jobs, and a clean-up timer. |
| Storage account | Azure | The function app's own account. Holds each job's input, status and result as blobs, the queue that hands Word jobs to the worker, the host's own state, and the deployment package. Shared keys are off; the app reaches it with its managed identity. |
| Application Insights and Log Analytics | Azure | Logs and telemetry from the function app. The workspace has a daily cap (0.1 GB by default) so cost stays bounded. |
| Managed identity | Azure (an Entra service principal) | The function app's identity. Used for storage, for Graph on Word jobs, and as the "password" of the API app registration. No secret or certificate exists anywhere. |
| Client app registration | Entra | What the demo signs in as: a public client with the `http://localhost` redirect, delegated `Files.ReadWrite`. |
| API app registration | Entra | Represents the service as an API (`api://{id}/access_as_user`) so callers can send it a token for recalc. It has delegated `Files.ReadWrite` on Graph with admin consent, and a federated credential that trusts the managed identity. |
| Microsoft Graph | Microsoft 365 | The single front door to drives, the PDF converter and the Excel service. |
| SharePoint site | Microsoft 365 | A dedicated, otherwise empty site whose document library is the scratch drive for **Word jobs** run by the service. |
| Caller's OneDrive | Microsoft 365 | The scratch drive for **recalc** jobs, and for every job when the demo or the desktop app runs in-process. |

SharePoint and OneDrive are Microsoft 365 services, not Azure resources: Bicep does not create them, and deleting the resource group
does not remove the site or the Graph grant. They appear in the design only because Graph will convert or calculate a file only once it
is stored in a drive.

## Why two different drives

The choice of drive follows from **who is signed in to Graph**, and that follows from what each Graph feature accepts.

| | Word jobs (`pdf`, `docx`) | Excel jobs (`recalc`) |
|---|---|---|
| Graph feature | `GET /drives/{id}/root:/{path}:/content?format=pdf` | `workbook: createSession`, `application/calculate`, `closeSession` |
| Accepts app identities? | Yes | **No**: delegated permissions only. As an app it answers `403 AccessDenied: Could not obtain a WAC access token`. |
| Who calls Graph | The function app's managed identity | The caller, through an On-Behalf-Of exchange |
| Drive | The SharePoint site's library (`Reflow__Drive = drives/{id}`) | The caller's own OneDrive (`me/drive`) |
| Why that drive | An app identity has no `me/drive`. `Sites.Selected` limits it to one site with write access, the least privilege Graph offers for files. | It is the only drive a signed-in user is sure to have. |
| Where it runs | The queue worker | In the submit request itself |

`infra/Grant-GraphSite.ps1` gives the managed identity Graph's `Sites.Selected` application permission, grants it write access to
the one site, and prints the drive id. The identity can read and write that site and nothing else in the tenant.

## Processing a Word document through the service

This is the path for `reflow report.docx --pdf report.pdf --service <url> --key <key>` (and the same for `--docx`).

```mermaid
sequenceDiagram
    autonumber
    participant C as Client (reflow)
    participant API as SubmitJob / GetJob<br/>(HTTP functions)
    participant B as Blob container<br/>reflow-jobs
    participant Q as Queue<br/>reflow-jobs
    participant W as ProcessJob<br/>(queue worker)
    participant G as Microsoft Graph
    participant SP as SharePoint drive

    C->>API: POST /api/jobs?operation=pdf&fileName=report.docx<br/>body = file, x-functions-key
    API->>API: validate operation, name, size (≤ 2 MB)
    API->>B: {id}/input, {id}/status.json (queued)
    API->>Q: message { id }
    API-->>C: 202 Accepted, status, Location: /api/jobs/{id}

    loop every 2 s
        C->>API: GET /api/jobs/{id}
        API->>B: read status.json
        API-->>C: queued / running / succeeded / failed
    end

    Q->>W: deliver { id }
    W->>B: status = running, then read input
    loop each reflow pass (usually 2, at most 4)
        W->>G: PUT E2e4.Office.Reflow/{guid}/report.docx (marked copy)
        G->>SP: store file
        W->>G: GET …/report.docx:/content?format=pdf
        G-->>W: 302 to pre-authenticated URL → PDF bytes
        W->>G: DELETE E2e4.Office.Reflow/{guid}
        W->>W: find markers in PDF (PdfPig), write page numbers into clean document
    end
    W->>G: upload, convert, delete (final PDF of the reflowed document)
    W->>B: {id}/result, then status = succeeded (+ conversions, stable, warnings)

    C->>API: GET /api/jobs/{id}/result
    API->>B: open {id}/result
    API-->>C: report.pdf
```

Step by step:

1. **Submit.** The client posts the raw file as the request body, with the operation and file name in the query and the function
   key in `x-functions-key`. `JobRequest` checks the operation, rejects file names OneDrive or SharePoint would refuse, matches the
   extension to the operation (`415` otherwise) and enforces the size limit (`413`): 2 MB for anything Graph converts.
2. **Store and queue.** `SubmitJob` gives the job a random 32-hex id, writes `{id}/input` and `{id}/status.json` (state `queued`) to
   the `reflow-jobs` blob container, and puts a message holding only the id on the `reflow-jobs` queue. The document itself never
   goes on the queue. It answers `202 Accepted` at once with the status and its URL in `Location`. Word jobs are queued because an
   HTTP response must come within 230 seconds and a reflow can take longer.
3. **Poll.** The client polls `GET /api/jobs/{id}` every 2 seconds (for up to 15 minutes), which just reads `status.json`.
4. **Pick up.** The Functions runtime delivers the message to `ProcessJob`. `JobRunner` skips jobs that are already finished, marks the
   job `running` with the attempt number, and reads the input blob.
5. **Reflow** (`docx`, and `pdf` of a Word document). `WordReflower` runs passes, each of which is one Graph conversion:
   - It makes a **marked copy**: a tiny 1-point marker such as `QZ0001ZQ` at the start of each bookmark a `PAGEREF` points to (the
     table of contents points to hidden `_Toc` bookmarks), and a marker as the result of each body `PAGE` field.
   - `GraphConverter` uploads the copy to a fresh folder `E2e4.Office.Reflow/{guid}/` in the SharePoint drive, downloads it with
     `?format=pdf`, and deletes the folder whatever happens. Graph answers with a redirect to a pre-authenticated download URL; the
     HTTP client follows it and drops the `Authorization` header, as that URL requires.
   - `PdfPages` (PdfPig) reads the text of each page. The page each marker lands on is the answer for the fields that refer to it, and
     the page count answers `NUMPAGES`. When sections matter, a marker at the start of each section gives each section's pages, for
     `SECTIONPAGES` and for numbering that restarts or is formatted (i, ii, iii) per section. Chapter numbers in page numbers
     ("2-3") come from the nearest numbered heading before the field, bookmark or entry, so they need no marker. A `PAGEREF \p` gets a marker of its own,
     to tell "above" or "below" (same page) from "on page n". Fields in footnotes, endnotes and text boxes are marked in the same way.
     `STYLEREF` in the body needs no layout: it is the nearest paragraph in the style, so it is worked out from the document. An
     `INDEX` is built: each `XE` field gets a marker beside it (or at both ends of its `\r` bookmark), and the pages found make the
     entries: the wrapper (`IndexWrapper.Update`) builds the index from those pages, as Word writes one, in place of the field's old result.
   - The answers are written into the **clean** document, not the marked copy. Writing "10" where "1" stood can push text onto
     another page, so the loop runs again until a pass changes nothing (usually two conversions, at most `MaximumPasses`, 4).
   - Fields in headers and footers are left alone: the renderer already recalculates those (`docs/spike-graph-pdf-fields.md`).
6. **Convert** (`pdf` only). The reflowed document goes through `GraphConverter` once more to give the final PDF. Other formats Graph
   can convert (`.pptx`, `.xlsx`, `.rtf` and so on) skip step 5 and are just converted.
7. **Record.** The worker writes `{id}/result` and sets the status to `succeeded`, with how many conversions it took, whether the
   numbers had settled (`stable`), and any warnings (a missing bookmark, a section that restarts its numbering).
8. **Download.** On `succeeded` the client calls `GET /api/jobs/{id}/result` and saves the file. Before then that call answers `409`;
   after the clean-up it answers `410`.

## Recalculating a workbook through the service

This is the path for
`reflow book.xlsx --recalc out.xlsx --service <url> --key <key> --api-scope api://<apiClientId>/access_as_user --client-id <id>`.

```mermaid
sequenceDiagram
    autonumber
    participant U as Client (reflow)
    participant E as Entra ID
    participant API as SubmitJob
    participant MI as Managed identity
    participant B as Blob container
    participant G as Microsoft Graph
    participant OD as Caller's OneDrive<br/>+ Excel service

    U->>E: browser sign-in (client app)
    E-->>U: token for api://{api}/access_as_user
    U->>API: POST /api/jobs?operation=recalc&fileName=book.xlsx<br/>Authorization: Bearer (user token), x-functions-key
    API->>API: validate token: tenant, audience, scope, signature, expiry
    API->>B: {id}/input, status = running
    API->>MI: token for api://AzureADTokenExchange
    MI-->>API: assertion
    API->>E: On-Behalf-Of: user token + assertion (as the API app)
    E-->>API: Graph token for the caller (Files.ReadWrite)
    API->>G: PUT me/drive/root:/E2e4.Office.Reflow/{guid}/book.xlsx
    API->>G: POST …/workbook/createSession (persistChanges)
    API->>G: POST …/workbook/application/calculate (Full)
    API->>G: POST …/workbook/closeSession (saves)
    API->>G: GET …/book.xlsx:/content
    API->>G: DELETE E2e4.Office.Reflow/{guid}
    API->>B: {id}/result, status = succeeded
    API-->>U: 202 Accepted, final status
    U->>API: GET /api/jobs/{id}/result
    API-->>U: out.xlsx
```

What is different from a Word job:

- **The caller must be signed in.** The demo gets a token for the API app's `access_as_user` scope through the browser and sends it as
  `Authorization: Bearer`. With no token, or a bad one, the host answers `401`; if no API app registration is configured, `501`.
- **The token is checked locally.** `UserTokenValidator` checks the tenant, audience, scope, signature (against the tenant's
  published keys) and expiry before anything else happens.
- **On-Behalf-Of without a secret.** To call Graph as the caller, the host exchanges their token at Entra. The exchange must prove
  it is the API app; instead of a client secret it presents a token from the function app's managed identity, which the API app's
  federated identity credential trusts. Entra returns a Graph token for the caller, limited to `Files.ReadWrite`.
- **It runs in the request.** Recalc happens inside `SubmitJob`, not on the queue, so the caller's token is never written down
  anywhere. The `202` comes back with the status already `succeeded` or `failed`; the client still fetches the result the same way.
- **The caller's OneDrive is the scratch drive.** `ExcelRecalculator` uploads the workbook to `me/drive`, opens a persistent workbook
  session, runs a full calculation, closes the session (closing it saves the workbook, and it is closed even after a failure so that
  Excel releases the file), downloads the saved workbook and deletes the job folder. Excel keeps the workbook locked for about two
  seconds after the session closes (Graph answers `423 Locked`), so the delete is tried again, for up to half a minute, until it goes.
- **Bigger files.** Workbooks of up to 100 MB are accepted (the Functions request-body limit); the 2 MB limit applies only to PDF
  conversion.

## Running in-process: the demo and the desktop app

Two clients need no Azure at all: the `reflow` demo without `--service`, and the `Reflow` desktop app
(`desktop/E2e4.Office.Reflow.Desktop`). Each signs the user in through the browser with the client app registration and calls the
core library directly, with the user's own OneDrive as the scratch drive. The Graph steps are the same as in the two diagrams above;
only the blob store, the queue and the token exchange are missing.

```mermaid
flowchart LR
    F["report.docx / book.xlsx<br/>on disk"] --> D["reflow demo or Reflow desktop app<br/>(core library in-process)"]
    D -- "delegated token" --> G{{"Microsoft Graph"}}
    G --> OD[("Your OneDrive<br/>E2e4.Office.Reflow/{guid}/")]
    D --> O["reflowed .docx / .pdf / recalculated .xlsx<br/>on disk"]
```

The desktop app goes through `OfficeReflower` (core library), which chooses by extension: a Word document is reflowed with
`WordReflower` (and converted once more if a PDF is wanted), a workbook is recalculated with `ExcelRecalculator`. It is a WinUI 3
window with two areas:

1. **Upload.** A file dropped on the window (or chosen, or passed on the command line) gets a row in the results list at once, and
   waits its turn: files are processed one at a time, so Graph is not asked to do several things at once.
2. **Sign-in.** On the first file the app asks for the app registration's ids if it has none, then opens the browser. The account
   (an `AuthenticationRecord` in `%LOCALAPPDATA%\E2e4.Office.Reflow\account.json`) and a persistent token cache, encrypted with DPAPI,
   mean later files and later runs get tokens silently.
3. **Reflow.** `OfficeReflower` refuses a Word document over 2 MB before calling Graph, then uploads, converts or recalculates, downloads
   and deletes the OneDrive job folder, as above.
4. **Download.** Each output is saved to `%LOCALAPPDATA%\E2e4.Office.Reflow\Results\{guid}\{name}`, and the row offers it: drag it out,
   Save as, or Open. Clear, or the next start of the app, deletes those copies.

The function app can also run on a developer's machine (`func start` with Azurite). With `Reflow__DeveloperClientId` set it signs in
to Graph through the browser as the developer, so every operation, recalc included, uses the developer's OneDrive.

## A job's life

```mermaid
stateDiagram-v2
    [*] --> queued: SubmitJob (pdf, docx)
    [*] --> running: SubmitJob (recalc, in the request)
    queued --> running: ProcessJob picks it up
    running --> succeeded: result stored
    running --> queued: 5xx or unexpected error,<br/>attempts left (message comes back)
    running --> failed: Graph 4xx, bad document,<br/>or last attempt (3)
    succeeded --> [*]: clean-up after 1 day
    failed --> [*]: clean-up after 1 day
```

Failures are handled at two levels:

- **Inside each Graph call.** `GraphDrive.SendAsync` retries `429`, `503` and `504` up to 4 times, waiting as long as Graph's
  `Retry-After` asks (5 seconds when it gives none).
- **Per job.** A job gets 3 attempts (`maxDequeueCount` in `host.json`, `MaximumAttempts` in settings). A Graph `4xx`, a file too large
  or a file that is not a Word document fails the job at once, because trying again would not help. A `5xx` or an unexpected error
  throws the message back to the queue. On the last attempt the job is marked `failed`, so it never sits in the poison queue looking
  as if it were still waiting. Recalc is not retried: it runs once in the request.
- **What the caller is told.** A failed job's `error` passes on Reflow's own messages (a file too large, say), but for a Graph refusal
  gives only the status and Graph's error code (`JobError`), as Graph's answer holds request ids and can name paths in the host's
  drive. The full message is logged with the exception.

The service is capped at 2 instances (and each takes up to 4 messages at a time) so that Graph does not throttle it.

## Where a document is, and for how long

| Place | What is there | How long |
|---|---|---|
| Client machine | The original file and the downloaded result | Up to the user |
| `%LOCALAPPDATA%\E2e4.Office.Reflow\Results` (desktop app) | Each finished file, until it is taken out | Until **Clear**, or the next start of the app |
| Blob container `reflow-jobs` | `{id}/input`, `{id}/status.json`, `{id}/result` | Deleted by the `CleanUp` timer (every 30 minutes) a day after the job last changed. A storage lifecycle rule deletes any blob after 2 days even if the timer stops. |
| Queue `reflow-jobs` | Only the job id | Until the worker finishes with it |
| SharePoint drive, `E2e4.Office.Reflow/{guid}/` | One copy per conversion (Word jobs) | Seconds: deleted in a `finally` after each conversion. `CleanUp` deletes any folder left behind (a stopped process, say) once it is an hour old. |
| Caller's OneDrive, `E2e4.Office.Reflow/{guid}/` | The workbook during a recalc (and every file in in-process runs of the demo or the desktop app) | Deleted when the job ends. The timer only cleans the SharePoint drive, which is the only drive the host can see as itself, so a folder left in a user's OneDrive by a crash stays until the user deletes it. |
| Application Insights | Job ids, operations, outcomes and errors (the host logs no document content) | The workspace's retention |

Job folders are deleted with Graph's `permanentDelete`, so they skip the recycle bin; an ordinary `DELETE` moves an item there, and
it would stay for up to 93 days. Graph documents `permanentDelete` as needing `Files.ReadWrite` (delegated) or `Files.ReadWrite.All` or
`Sites.ReadWrite.All` (application). If it is refused (403, 400, 405 or 501), the folder is deleted the ordinary way instead, and goes
to the drive's recycle bin.

Everything is in one tenant and, for the Azure parts, one region (the resource group's): the storage account, the function app and
the logs.

## Security model in brief

- **Callers** need the function key for every call, and for recalc also a valid user token for the API.
- **No secrets.** Storage, Graph on Word jobs, Application Insights and the On-Behalf-Of exchange all use the managed identity.
  Storage shared keys are off; the identity has Storage Blob Data Owner, Storage Queue Data Contributor and Monitoring Metrics
  Publisher.
- **Least privilege on Graph.** As itself, the service can reach one SharePoint site (`Sites.Selected`). As a caller, it can reach that
  caller's files (`Files.ReadWrite`, nothing else), and only for the length of the request.
- **Inputs are constrained.** Job ids must be 32 lowercase hex digits before they become blob names; file names are plain names with
  no path characters; body sizes are capped while the body is read.

## What each piece of infrastructure is created by

| Piece | Created by |
|---|---|
| Storage account, containers, queues, lifecycle rule; Log Analytics; Application Insights; Flex Consumption plan; function app; managed identity; role assignments | `infra/main.bicep` |
| SharePoint site | By hand, in the SharePoint admin centre |
| `Sites.Selected` grant to the managed identity and write access to the site | `infra/Grant-GraphSite.ps1` |
| API app registration, its scope, admin consent, federated credential | `infra/Register-ReflowApi.ps1` |
| Client app registration for the demo | By hand, in Entra |
| The code | `func azure functionapp publish` |
