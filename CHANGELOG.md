# Changelog

All notable changes are listed here. The format follows [Keep a Changelog](https://keepachangelog.com/) and the project uses [Semantic Versioning](https://semver.org/).

## [Unreleased]

## [0.1.1] - 2026-12-18

### Changed
- Depends on E2e4.OpenXml.Wrappers 1.10.2 (was 1.10.0).

### Security
- On .NET 8 the package now depends on System.Text.Json 10.0.16 or later, which fixes two high-severity denial-of-service advisories
  (GHSA-jhxf-6qff-p2jg, GHSA-mr7c-36pq-2g89) in the version Azure.Core brought in.

## [0.1.0] - 2026-12-01

The first release on nuget.org.

### Added
- `OfficeReflower`: reflows a Word document (optionally with a PDF of it) or recalculates an Excel workbook, chosen by the file's
  extension.
- `WordReflower`: fills in TOC, table-of-figures, `PAGEREF` (with `\p`), body `PAGE`, `NUMPAGES` and `SECTIONPAGES`, `STYLEREF` in the
  body, and `INDEX` page numbers, in the body, footnotes, endnotes and text boxes, by converting a marked copy through Graph and
  reading the pages back from the PDF until nothing changes. Page numbers follow each section's numbering and format, chapter
  numbers, and a field's own `\*` format.
- `GraphConverter` (`IReflowService`): PDF conversion through Microsoft Graph, up to 2 MB.
- `ExcelRecalculator`: full recalculation of a workbook in a persistent Graph workbook session, with the values saved.
- `GraphJobCleaner`: deletes job folders older than a given age.
- `ReflowException`, with Graph's `StatusCode` and `GraphErrorCode`.
- Graph calls honour `Retry-After` on 429 and 503, retry 504, and delete each job folder permanently (skipping the recycle bin).
- Targets .NET 8, 10 and 11.
