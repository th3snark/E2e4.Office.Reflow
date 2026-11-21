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

Not checked: whether `NUMPAGES` in a footer is recalculated (only `PAGE` was tested there), and whether each job folder was really
deleted from OneDrive (the delete call returned without error, but the drive was not listed afterwards).
