# Round 1 (plan) - decisions

- Reviewer: Gemini through agy, `gemini-4-neon-high`, conversation `34ba65ff-00b4-4dbf-9a58-949e14191a18`
- Wall time 317 s, one run
- Tokens: input 229,195 (plus 1,352,902 cached), output 36,834; cost not priced by the tool
- Covers CHORE-002 (DevExpress 26.2.3, commit `e279880`) and the plan of PDF-002 (`pdf_ocr_text`)

Result: BLOCKING 1, SHOULD-FIX 6, ACCEPTED-RISK 1. No earlier rounds. The upgrade itself drew no finding to fix.

| Finding | Decision | Reasoning | Where |
|---|---|---|---|
| 1 Rotated pages and Y flip | TAKEN-DIFFERENTLY | Real for the plan as written. The build renders the page to a bitmap first (`/Rotate` applied, top-left origin) and maps sideways boxes back. | `OcrGeometry.Upright`; `OcrText_keeps_table_rows_together_however_the_page_was_scanned` (90, 180, 270) |
| 2 Skewed scans mis-pair table rows | TAKEN | Median line slope, applied before the words are grouped. | `OcrGeometry.EstimateSkew` / `Deskew`; same test at +1.5 and -1.5 degrees |
| 3 `imageOnlyPages` misses scans with a stamped footer | TAKEN | Now `scannedPages`: at most 200 characters of text and images over half the page. | `ReadText_reports_a_scan_that_carries_a_stamped_footer` |
| 4 Layout rendering scrambles multi-column prose | TAKEN | `preserveLayout`, default true; false gives the library's block order. | `OcrText_without_layout_returns_unpadded_text` |
| 5 Large pages, output cap, confidence edge cases | TAKEN, except `maxChars` | Longest side capped at 4,096 pixels; `minConfidence` null on a blank page; least certain words first. `maxPages` defaults to 5, which bounds the payload. | `PdfDocumentService.OcrText`; `OcrText_of_a_blank_page_is_empty_not_an_error` |
| 6 Unguarded static provider | TAKEN, except the DI singleton | One lock covers load (retried after a failure), telemetry switch and recognition; `OnDemand` memory. Disposal at process exit gains nothing: the process ends. | `OcrReader`; `OcrText_handles_concurrent_calls` |
| 7 Password exception and licensing of the new package | Password: REJECTED. Licensing: TAKEN | The file is opened by `PdfDocumentProcessor` in the shared `Read`, which already maps the password error; `DevExpress.Docs.Pdf` never opens it. Licensing: a published build ran OCR with an empty `APPDATA`, no banner in the output. | `PdfDocumentService.Read` |
| 8 Upgrade spot checks | Encoding: TAKEN. Rest: ACCEPTED-RISK | `.txt` export is pinned to UTF-8 without BOM. The `.xlsm` round trip was in the before/after run and came out identical. SVG limits and tracked list changes: no such file in the corpus, not tested. | `Convert_to_txt_is_utf8_without_bom` |

The answer to question 6 (missing features) ranks `excel_find` first; `pdf_ocr_text` second.
