# Examples

Six documents to try Reflow on. Five Word documents were written with E2e4.OpenXml.Wrappers the way a generator writes them: every
layout-dependent field holds a placeholder (`?`), and nothing has been laid out. The sixth is a workbook whose formulas hold stale values
(0, or empty text). Every organisation, person and number in them is made up.

Drop them on the [desktop app](../README.md#desktop-app), or use the demo:

```
dotnet run --project demo/E2e4.Office.Reflow.Demo -- examples/02-user-guide.docx --docx out.docx --pdf out.pdf --client-id <app-id> --tenant <tenant-id>
dotnet run --project demo/E2e4.Office.Reflow.Demo -- examples/06-sales-workbook.xlsx --recalc out.xlsx --client-id <app-id> --tenant <tenant-id>
```

Open the PDF, which shows exactly what is stored in each field, rather than the `.docx` in Word, which may update fields as it opens
the document. The values below are what Graph's renderer gave on 22 November 2026. Each Word document took two conversions and gave no
warnings. Page numbers depend on Graph's layout, so they could move a little if Microsoft changes its renderer.

| File | What it shows | What to look for after a reflow |
|---|---|---|
| [`01-annual-report.docx`](01-annual-report.docx) | A table of contents; a running head (`STYLEREF "Heading 1"` in the header); "Page n of m"; page references and the page count in the text; figure captions and a list of figures | "This report runs to 11 pages. The financial review starts on page 7". Contents and list of figures filled in (figures on pages 4, 5 and 8); the header names each chapter |
| [`02-user-guide.docx`](02-user-guide.docx) | Front matter numbered i, ii, iii; the body restarting at 1 with chapter numbers in page numbers; chapters numbered "Chapter n" and sections "n.m"; `STYLEREF` with numbers (`\n`, `\w`); `PAGEREF \p`; an index in two columns with subentries, bold main references (`\b`), "See" cross-references (`\t`), a page range (`\r`) and letter headings | Contents with iv, 1-1 … 4-9 and 11. "This is Chapter 2", "That completes section 1.4", "the wiring diagram is on page 2-5". Index: "Batteries, 2-5–2-6", "mounting, **1-2**", "Notifications, See Alarms". The footer shows plain page numbers in the PDF (Graph leaves chapter numbers out of headers and footers; Word shows "2-5") |
| [`03-services-agreement.docx`](03-services-agreement.docx) | Clauses numbered "1." and "1.1"; a running head; footnotes with page references; page numbers in words and as ordinals (`\* CardText`, `\* OrdText`); two schedules, each a section numbered from 1, with `SECTIONPAGES` | "This Agreement runs to nine pages, including the signature page on page 6". On the signature page: "This is page 6, the sixth of the nine pages". "This Schedule runs to two pages" and "… one page"; footnotes "defined in clause 1, on page 1" and "starting on page 3; this note is on page 4" |
| [`04-technical-report.docx`](04-technical-report.docx) | Numbered sections with `STYLEREF` in the text; endnotes with page references; a sidebar in a text box with fields in it; tables captioned above, with a list of tables; `PAGEREF \p`; an index with chapter-page numbers (`\s Chapter`, from a hidden `SEQ` field in each chapter) and run-in subentries (`\r`) | "This report has 10 pages. The key findings are summarised in the box on page 6". The box: "Details from page 7; this box is on page 6". "Table 1 (below)". Index: "Beach: sediment, 3-7; volumes, **3-7**", "Storms, See Beach". Endnotes: "mapped in the figure on page 4" |
| [`05-newsletter.docx`](05-newsletter.docx) | "Inside this issue" and "Story continues on page n" in text boxes; a story continued later; page numbers in words and as ordinals; a noticeboard in a continuous section, starting part-way down a page | "This issue has four pages". The box: "library hours, page 2; football, page 2; the noticeboard, page 3". "Story continues on page 3" and "Continued from page 1". "The noticeboard runs over two pages". "You have reached the fourth and last page" |
| [`06-sales-workbook.xlsx`](06-sales-workbook.xlsx) | Formulas within and across three sheets: `SUM`, `AVERAGE`, `ROUND`, `SUMPRODUCT`, `INDEX`/`MATCH`, `IF`, `COUNTIF` | Sales: North 2,645 units, average 440.8, revenue 111,090; total revenue 485,560. Summary: Q1 231,172 and Q2 254,388, growth 10, best region West. Targets: South "Missed", total "4 of 5 met" |

## Making them again

The documents are written by [`E2e4.Office.Reflow.Examples`](E2e4.Office.Reflow.Examples) (one class per document, sharing
`Builder` and `Prose`):

```
dotnet run --project examples/E2e4.Office.Reflow.Examples -- examples
```

The generator writes what the wrapper has members for, then adjusts the XML directly for the rest: list numbering of headings,
section breaks (the wrapper's `Sections.Add` leaves an empty heading paragraph behind), section page numbering and columns. It calls the
wrapper's `Fields.Update()` before saving, as a careful generator would, so fields that need no layout (`SEQ`, `REF`, `DATE` and so on)
are already right; Reflow fills in the rest.
