# pdf_ocr_text - OCR for scanned PDFs (PDF-002)

**Date:** 2026-12-26
**Card:** PDF-002 (1382)

## Problem

`pdf_read_text` returns an empty string for a page that is only an image, without saying why. The
workaround is `pdf_render_page` plus the agent's own vision, which costs a tool call and a lot of
context per page. The card parked real OCR on the dependency question (Tesseract or similar).

DevExpress 26.2 answers that question: `DevExpress.Docs.Ocr` runs docTR models locally through ONNX
Runtime. No cloud call, no separate install.

## Tool

`pdf_ocr_text(path, pageRange?, preserveLayout=true, maxPages=5)` returns

```
{ pageCount, pages: [{ pageNumber, text, charCount, minConfidence, lowConfidenceWords[] }], truncated }
```

- **Separate tool, not a fallback inside `pdf_read_text`.** OCR output is a guess. The caller has to
  know it is reading one, and `pdf_read_text` stays exact and cheap.
- **`pdf_read_text` points at it:** `scannedPages[]` lists the returned pages with at most 200
  characters of text and images over more than half the page, so an empty answer explains itself. A
  stamped footer or page number does not hide the scan.
- **Text is laid out like `preserveLayout=true`**: OCR words go through the existing `LineGrouper`
  and `LayoutTextRenderer`. DevExpress returns text by fragment, which pulls a results table apart
  column by column and loses which value belongs to which parameter. `preserveLayout=false` gives that
  block order instead, for multi-column prose.
- **The page is rendered by `PdfDocumentProcessor` and recognised as a bitmap**, not loaded a second
  time through `DevExpress.Docs.Pdf`: same password handling, `/Rotate` already applied, top-left
  origin. 150 dpi, less for a page whose longest side would pass 4,096 pixels.
- **Turned and skewed scans** are straightened (`OcrGeometry`) before the words are grouped into lines.
  The tilt is the slope at which the most pairs of words share a line, measured from word positions:
  the library's own lines split table rows and sometimes mix two of them. 40 real pages at four tilts
  all came out right. A skewed page with nothing but a regular table of two or three columns and more
  than about 10 rows is ambiguous (one row of drift fits all rows but one) and can end up a row off; a
  level one stays level. That is why the tool description asks to check row pairing.
- **`lowConfidenceWords`**: words under 0.8, least certain first, capped at 50 a page. `minConfidence` is the lowest word
  on the page.
- **`maxPages`** caps the work and the payload (the client rejects results around 59 KB); extra pages
  are dropped and `truncated` is set.

## Known limits (measured 2026-12-26, stated in the tool description)

- The model's alphabet is ASCII plus the French accents, the degree sign and currency signs. It has
  no `≤`, `≥`, `²`, `³`, `×`, `µ`, `±`, `ö`, `ó` or `á`: `0,53 ± 0,02 µg/l` came back as
  `0,53 t 0,02 ug/l`, `10³ kve/l` as `103kve/l` and `≤ 0,5` as `S0,5`. Detection limits, exponents,
  units and uncertainties need a look at the rendered page.
- 90.6 % of 924 words on three Dutch report pages came back exact. Most misses are two words glued
  together. 200 and 300 dpi scored no better (89.6 %, 87.4 %); cutting the page in two scored 92.2 %
  for 60 % more time, not worth the seam.
- About 0.4 s a page plus 0.3 s model load; peak memory around 1 GB.
- Printed text only.

## Dependencies

- `DevExpress.Docs.Ocr` 26.2.3 and `Microsoft.ML.OnnxRuntime` 1.31.0. The DevExpress package ships
  no native ONNX library, and Windows' own copy in System32 is too old to use.
- ONNX Runtime can send telemetry. It is switched off before the first model loads, because these
  are lab documents.
- The model is loaded once, on first use, and kept for the life of the process. Pages are recognised
  one at a time: the server runs tool calls concurrently and each recognition already uses all cores.

## Not doing

Searchable-PDF output (PDF tools are read-only by decision), OCR on loose image files, custom models.
