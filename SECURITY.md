# Security policy

Please report vulnerabilities privately through GitHub's "Report a vulnerability" button on the Security tab of this repository, not in a public issue. Include the document or code that shows the problem. The latest release is the supported version.

What to know about the data Reflow handles:

- **Documents leave the machine.** To be laid out or recalculated, each document is uploaded to a OneDrive or SharePoint drive (the signed-in user's own OneDrive by default, or the drive a hosted service is granted), converted there by Microsoft Graph, and its job folder is deleted permanently afterwards, skipping the recycle bin. A process that is stopped part-way can leave a folder behind; `GraphJobCleaner` deletes old ones. Do not reflow documents that must not be stored in Microsoft 365.
- **Documents are input.** Reflow reads and rewrites the documents it is given; treat documents from untrusted sources as untrusted input, as with the Open XML SDK and PdfPig it is built on.
- **Sign-in.** The library uses whatever `TokenCredential` you give it and asks Graph for delegated `Files.ReadWrite` (or what the credential carries). The desktop app keeps its token cache encrypted in the user's profile.
- **If you host the service**, you are responsible for its deployment: the function keys, the API app registration and its token audience, and who may call it. `infra/main.bicep` uses a managed identity, no shared keys and no secrets; `docs/architecture.md` describes the security model. A failed job's status gives callers Graph's status and error code, not Graph's whole answer.
