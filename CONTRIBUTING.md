# Contributing

Thanks for helping.

## Building and testing

Building this repository needs the .NET 11 SDK, and running all its tests needs the .NET 10 and .NET 8 runtimes as well. The desktop
app builds only on Windows; elsewhere, use `E2e4.Office.Reflow.Ci.slnf` in place of the `.slnx`. Before opening a pull request:

```bash
dotnet build E2e4.Office.Reflow.slnx
dotnet test E2e4.Office.Reflow.slnx
dotnet format whitespace E2e4.Office.Reflow.slnx --verify-no-changes
dotnet format style E2e4.Office.Reflow.slnx --verify-no-changes --diagnostics IDE0049 --severity warn
```

- The build must have zero warnings (warnings are errors).
- Follow `.editorconfig` and the conventions in [CLAUDE.md](CLAUDE.md): explicit types rather than `var`, file-scoped namespaces,
  `string.Format(CultureInfo.InvariantCulture, ...)` for messages.
- Tests never touch the network. Graph is faked with `FakeGraphHandler` (`tests/E2e4.Office.Reflow.Test/FakeGraph.cs`), the renderer
  with `FakePaginator`, and job storage with `MemoryJobStore`. Keep every Graph call testable that way.
- The library targets .NET 8, 10 and 11, so use no API newer than .NET 8 there without an `#if`.
- Never commit tenant ids, client ids, drive ids, tokens, resource names of a real deployment, or documents with real content.
- If you change the example generator (`examples/E2e4.Office.Reflow.Examples`), regenerate the documents and commit them with it.
- Keep [`docs/architecture.md`](docs/architecture.md) in step when the flow, limits, retention or identities change, and update
  `CHANGELOG.md` for any change to the library's behaviour or public API.

## Layout

| Path | Contents |
| --- | --- |
| `src/E2e4.Office.Reflow` | The library (the NuGet package): Graph clients in `Graph/`, the Word reflow in `Word/`, `OfficeReflower` |
| `src/E2e4.Office.Reflow.Functions` | The Azure Functions host |
| `tests/E2e4.Office.Reflow.Test` | xUnit tests for the library and the host |
| `demo/E2e4.Office.Reflow.Demo` | The `reflow` command-line demo |
| `desktop/E2e4.Office.Reflow.Desktop` | The `Reflow` WinUI 3 app (Windows only) |
| `examples` | Six example documents and their generator |
| `infra` | Bicep and the Graph and Entra set-up scripts for the host |
| `docs` | Getting started, the architecture, and the Graph spike |

## Releasing (maintainer only)

The version has one source: `<Version>` in `src/E2e4.Office.Reflow/E2e4.Office.Reflow.csproj`. The package version,
`AssemblyVersion`, `FileVersion` and the release tag all follow it, and `eng/Check-Version.ps1` fails CI or the publish run when they
disagree.

This is the standard E2e4 library release process, the same in every E2e4 library on nuget.org.

1. In a pull request, set `<Version>` (a prerelease is written `0.2.0-preview.1`) and turn `## [Unreleased]` in `CHANGELOG.md` into
   `## [<Version>] - <date>`, with an empty `## [Unreleased]` above it. Run `pwsh eng/Check-Version.ps1` locally if you like.
2. After it is merged, and only with the maintainer's go-ahead for that version, tag the merge commit `v<Version>` and push the tag.
   `publish.yml` runs CodeQL on the tagged code, and stops if it finds anything. Then, after the maintainer's approval in the `nuget`
   environment, it checks the tag against `<Version>`, checks the version is not on nuget.org yet, tests, packs and pushes.

CodeQL runs there, and by hand (`gh workflow run codeql.yml --ref <branch>`) to check a branch before a release.

nuget.org cannot delete a version, only unlist it, so a release tag is pushed only by the maintainer or on the maintainer's go-ahead.
