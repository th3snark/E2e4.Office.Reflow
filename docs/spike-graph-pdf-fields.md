# Spike: does Graph's PDF conversion update layout-dependent fields?

Run on 21 November 2026 with the `reflow` demo (delegated sign-in, `me/drive`, app registration `E2e4.Office.Reflow (dev)`).

## Test document

Generated with E2e4.OpenXml.Wrappers: ten pages, four `Heading 1` chapters starting on pages 1, 3, 8 and 10. The library marks every
field `w:dirty` and stores placeholder results.

| Field | Where | Stored result |
|---|---|---|
| `TOC \o "1-9" \h \z \u` | page 1 | every entry `1` |
| `PAGEREF ChapterFour` | body, page 1 | `1` |
| `NUMPAGES` | body, page 1 | `0` |
| `PAGE` | primary footer | empty |

There were two variants: one without `w:updateFields`, and one with it set through the new
`WordprocessingDocumentWrapper.UpdateFieldsOnOpen`.

## Result

| Field | Correct value | In Graph's PDF |
|---|---|---|
| `PAGE` (footer) | 1–10 | **1–10, correct** |
| `TOC` entries | 1, 3, 8, 10 | **1, 1, 1, 1: stored results** |
| `PAGEREF` | 10 | **1: stored result** |
| `NUMPAGES` (body) | 10 | **0: stored result** |

- Both variants produced the same PDF, byte count included (48,667 bytes), so **Graph's conversion ignores `w:updateFields` and
  `w:dirty`**.
- Only `PAGE` is recalculated, and only because the renderer lays out the footer on every page. Every other field prints its stored
  result, including `NUMPAGES` in the body.

## Conclusion

A single Graph conversion is not enough. The two-pass approach is needed:
1. Convert to PDF.
2. Read the page of each heading and bookmark, and the page count, from the PDF.
3. Write the results into the TOC, `PAGEREF` and `NUMPAGES` fields with E2e4.OpenXml.Wrappers.
4. Convert again, repeating until the numbers stop changing.

The PDF itself gives the true values. Text extraction found the headings on pages 1, 3, 8 and 10 and counted 10 pages. No Word desktop
reference is needed for this document.

## Follow-up: "Page n of N" in a footer

A second document had seven pages and a footer of `Page {PAGE} of {NUMPAGES} (section {SECTIONPAGES})`, every field stored with the
result `0`. Graph's PDF showed `Page 1 of 7 (section 7)` through `Page 7 of 7 (section 7)`, so **all three fields are recalculated in
headers and footers.** A footer reading "Page n of N" therefore comes out right with a single conversion.

So the rule is not about the field type. **Fields in headers and footers are recalculated, because the renderer lays them out on every
page; fields in the body keep their stored results.** That explains why `NUMPAGES` was right in the footer and `0` in the body.

The second pass therefore only needs to fix body fields: TOC, `PAGEREF`, and `NUMPAGES`/`SECTIONPAGES`/`PAGE` when they sit in the
body.

Checked afterwards (30-Nov-2026): each job folder was deleted. A listing of the OneDrive showed the `E2e4.Office.Reflow` folder empty.
The spike's deletes were ordinary `DELETE`s, though, which move an item to the recycle bin rather than erase it, so the spike
documents stayed there. Job folders are now deleted with `permanentDelete` (see `docs/architecture.md`, "Where a document is, and for
how long").
