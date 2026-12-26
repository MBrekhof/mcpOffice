### 1. Prior Review Rounds

There are no earlier review rounds.

---

### 2. Part A — Removal of `MaterializeWorksheets`

All four callers in [ExcelWorkbookService.cs](file:///C:/Projects/mcpOffice/src/mcpOffice/Services/Excel/ExcelWorkbookService.cs) (`CreateWorkbook` [L48](file:///C:/Projects/mcpOffice/src/mcpOffice/Services/Excel/ExcelWorkbookService.cs#L48-L55), `ListSheets` [L175](file:///C:/Projects/mcpOffice/src/mcpOffice/Services/Excel/ExcelWorkbookService.cs#L175-L194), `GetStructure` [L724](file:///C:/Projects/mcpOffice/src/mcpOffice/Services/Excel/ExcelWorkbookService.cs#L724-L769), `ResolveWorksheet` [L839](file:///C:/Projects/mcpOffice/src/mcpOffice/Services/Excel/ExcelWorkbookService.cs#L839-L846)) behave identically on any consistent workbook:

- **Live collection vs snapshot:** Safe. `ListSheets`, `GetStructure`, and `ResolveWorksheet` are read-only on a method-local `Workbook`. In `CreateWorkbook`, all `workbook.Worksheets.Add` calls finish on [L45](file:///C:/Projects/mcpOffice/src/mcpOffice/Services/Excel/ExcelWorkbookService.cs#L45) before the write loop; `WorkbookWriter.WriteSheet` ([WorkbookWriter.cs](file:///C:/Projects/mcpOffice/src/mcpOffice/Services/Excel/Write/WorkbookWriter.cs#L117-L160)) only mutates cells/formatting on the passed `Worksheet` and never alters `workbook.Worksheets`. (`OperationApplier.Apply` runs after the loop.) **VERIFIED.**
- **Index order:** Unchanged. `WorksheetCollection` enumerates in `0..Count-1` tab order, matching `worksheets[i]`. **VERIFIED.**
- **Hidden / very-hidden sheets:** Unchanged. Both enumeration and indexing include hidden and very-hidden worksheets (`worksheet.Visible` can be `false`). **VERIFIED.**
- **Chart sheets:** Unchanged. `workbook.Worksheets` excludes `ChartSheet`s (which live in `workbook.ChartSheets`; all sheets live in `workbook.Sheets`). `MaterializeWorksheets` also iterated `workbook.Worksheets`, so chart sheets remain invisible and `sheetIndex` remains a worksheet-only index. **VERIFIED.**
- **Count (one behavioral difference on malformed files):** If another malformed workbook triggers a `NativeWorksheetCollection` Count/indexer mismatch like the 25.2/26.1 `RingOnderzoek.xlsm` bug, `ListSheets`/`GetStructure` previously degraded to returning 0 sheets (`SheetCount = 0`) and `ResolveWorksheet` threw `[index_out_of_range]`. Now `worksheets[0]` throws `ArgumentOutOfRangeException`, wrapped as `[parse_error]`. Failing loudly is preferable to returning an empty workbook; no defect to fix. **VERIFIED.**

---

### 3. Part A — DevExpress 26.2 Risks Not Caught by the Evidence

The 23-workbook + 1-ODT + 1-MD before/after run did not exercise Word `.docx` edits/revisions, complex SVGs, `.xlsm` round-trip saves, or non-ASCII `.txt` export contracts. Concrete 26.2 changes to spot-check (see Finding 8):

1. **New default `SvgImageLimits` on DOCX/XLSX load (26.2):** DevExpress 26.2 enforces `MaxElementDepth = 64` and `MaxElementCount = 65_536` (counting `<use>`/clip-path/pattern expansions) and throws `SvgImageLimitsExceededException` (surfaced as `[parse_error]` or `[io_error]`). **Input to try:** a `.docx` or `.xlsx` containing a complex exported SVG diagram/map (>65,536 expanded elements or nesting depth >64) through `word_read_markdown`, `word_convert` (to PDF), and `excel_get_structure`.
2. **Unpinned `.txt` export encoding:** [WordDocumentService.cs](file:///C:/Projects/mcpOffice/src/mcpOffice/Services/Word/WordDocumentService.cs#L294-L295) relies on DevExpress's default `PlainText.Encoding` (which flipped Windows-1252 → UTF-8 in 26.2). **Input to try:** a `.docx` with `µg/l`, `±`, `coördinatie`, `€` via `word_convert(..., format="txt")` to confirm UTF-8 byte sequence and whether a BOM is emitted.
3. **Track Changes in numbered lists (26.2):** 26.2 added numbered-list revision tracking in `RichEditDocumentServer`. **Input to try:** a `.docx` with unaccepted tracked changes on numbered headings and numbered lists via `word_list_revisions` (check `MapRevisionType` at [WordDocumentService.cs](file:///C:/Projects/mcpOffice/src/mcpOffice/Services/Word/WordDocumentService.cs#L596-L609)), `word_get_outline`, and `word_read_markdown` (`StripHeadingNumberLabel`).
4. **Floating-point Word layout engine (26.2):** Moved PDF line breaks also affect `server.DocumentLayout.GetPageCount()` in `word_get_metadata` ([WordDocumentService.cs](file:///C:/Projects/mcpOffice/src/mcpOffice/Services/Word/WordDocumentService.cs#L544)). **Input to try:** a tightly paginated multi-page `.docx`/`.odt` report with wide tables via `word_get_metadata` and `word_convert` (to PDF).
5. **`.xlsm` write round-trip part preservation:** The before/after run tested Excel reads, not `excel_update_workbook` saves. **Input to try:** `excel_update_workbook` on `RingOnderzoek.xlsm` and `ScreeningDB-V2.xlsm`, diffing `warnings[]` from `PackagePartInventory.Compare`.
6. **Stricter 26.2 license diagnostics:** [CLAUDE.md](file:///C:/Projects/mcpOffice/CLAUDE.md#L29) notes tests run in trial mode without `licenses.licx`, and 26.2 added diagnostic license banners on exports. **Input to try:** inspect a PDF from `word_convert` and an `.xlsx` from `excel_create_workbook` on a machine without the installer's `%AppData%\DevExpress` license cache.

---

### 4. Part B — Tool Shape & Real-Scan Failure Modes

**Tool shape:** Keeping `pdf_ocr_text` separate from `pdf_read_text` is the right call — OCR is lossy (dropping `µ`, `±`, `²`, `ö`, `ó`, `á` in lab documents) and expensive (~0.6 s/page, ~1 GB RAM), so callers must opt in knowingly rather than silently receiving guesses from `pdf_read_text`. However:
- **`imageOnlyPages` alone is too narrow:** any scanned page with a digital header, footer, page number, or Bates stamp has non-empty text and is missed (Finding 3).
- **`pdf_ocr_text` needs `preserveLayout` (default `true`) and `maxChars`:** forcing `LayoutTextRenderer` breaks multi-column prose (Finding 4), and capping only `maxPages = 20` leaves response size unbounded on dense/wide pages (Finding 5).

**Real-scan failure modes:**
- **Rotated pages:** Broken (Finding 1, **BLOCKING**). `DevExpress.Docs.Ocr` returns `PdfTextElement.Bounds` in the *unrotated* page's bottom-left space even when `page.Rotation != 0` or `DetectPageOrientation = true` straightens 90°/180°/270° scans. Feeding those boxes into `LineGrouper` + `LayoutTextRenderer` prints 180° pages upside-down and backwards, and scrambles 90°/270° pages completely.
- **Skewed scans:** Silent data corruption on wide tables (Finding 2, **SHOULD-FIX**). `DocTrOcrProvider` does not deskew small angles; a 2° tilt across an A4 lab table shifts vertical Y by ~17 pt across the row, causing `LineGrouper` to pair row *N*'s value with row *N+1*'s parameter at high OCR confidence.
- **Mixed text-and-image pages:** Missed by `imageOnlyPages`, and `PdfDocumentRecognitionMode` (`RenderedPage` vs `EmbeddedImages`) is unspecified in the plan (Finding 3, **SHOULD-FIX**).
- **Multi-column pages:** `LineGrouper` + `LayoutTextRenderer` merges columns onto the same line, throwing away `DevExpress.Docs.Ocr`'s reading-order `PdfTextFragment` segmentation (Finding 4, **SHOULD-FIX**).
- **Very large pages:** `DefaultResolution = 300F` renders an A0 sheet to ~9,930×14,040 px (~558 MB raw bitmap before ONNX tensors), risks OOM, produces huge whitespace-padded lines, and docTR's fixed-size detector shrinks small text below recognition threshold (Finding 5, **SHOULD-FIX**).

---

### 5. Part B — Process-Lifetime Static `DocTrOcrProvider` Under Concurrency

`DocTrOcrProvider` and `OcrEngine` are documented by DevExpress as thread-safe for concurrent recognition calls, so sharing one instance is **not** a data-race bug in the provider itself. However, using an unguarded static with default options is **not sound** for a concurrent long-lived stdio MCP server (Finding 6, **SHOULD-FIX**):

1. **Unbounded concurrency → CPU thrashing + multi-GB RAM:** `OcrEngine` does not synchronize calls; `DocTrOcrProviderOptions.ThreadCount = 0` uses all CPU cores per call; `MemoryAllocationMode` defaults to `Pooled`, retaining peak ONNX memory arenas for the rest of the process lifetime. Four parallel `pdf_ocr_text` calls multiply peak memory (~3–4 GB) and thrash threads.
2. **Telemetry init race & `Lazy<T>` poisoning:** `OrtEnv.Instance().DisableTelemetryEvents()` must execute inside a single-execution lock *before* `new DocTrOcrProvider()`, and a `lock`-guarded initializer should be used instead of default `Lazy<T>` so a transient load failure does not poison OCR for the rest of the session.
3. **Graceful shutdown:** Holding the provider in a `static` field (never calling `Dispose()`) skips `DocTrOcrProvider.Dispose()`'s wait for in-flight native ONNX calls on process exit; registering it as a DI singleton in [Program.cs](file:///C:/Projects/mcpOffice/src/mcpOffice/Program.cs#L15-L21) handles shutdown cleanly.

---

### 6. Second Opinion — Top 5 Missing Capabilities & Where `pdf_ocr_text` Ranks

Looking across all 40 tools in [WordTools.cs](file:///C:/Projects/mcpOffice/src/mcpOffice/Tools/WordTools.cs), [ExcelTools.cs](file:///C:/Projects/mcpOffice/src/mcpOffice/Tools/ExcelTools.cs), and [PdfTools.cs](file:///C:/Projects/mcpOffice/src/mcpOffice/Tools/PdfTools.cs) (respecting read-only PDF, no PowerPoint, no locked VBA):

1. **Workbook-wide Excel search (`excel_find`)** — `excel_read_sheet` reads one sheet/range at a time under `maxCells` and `excel_list_formulas` ignores literal values, so locating an ID, label, or `#REF!` across a multi-sheet workbook requires reading every sheet sequentially; **supported** in classic 26.2 `Workbook` via `Worksheet.Search` / `CellRange.Search`.
2. **Targeted editing of existing Word documents (edit/delete paragraphs or sections, edit existing table cells/rows, add comments, accept/reject tracked changes)** — current Word write tools only insert, append Markdown, or run blind document-wide `word_find_replace`, so an agent cannot delete a section, update a specific cell in an existing table, leave a review comment, or resolve tracked changes; **supported** in classic 26.2 `RichEditDocumentServer` via `Document.Delete`, `Table.Rows`/`TableCell.ContentRange`, `Document.Comments.Create`, and `Document.Revisions.AcceptAll`/`RejectAll`.
3. **Word headers, footers, footnotes, and text boxes (read, find/replace, mail merge)** — `word_read_markdown`, `word_read_structured`, `word_find_replace`, and `word_mail_merge` operate only on `server.Document` (main body), leaving document IDs, version numbers, dates, and `{{tokens}}` in headers/footers invisible and unmodifiable; **supported** in classic 26.2 `RichEditDocumentServer` via `Section.BeginUpdateHeader`/`BeginUpdateFooter`, `Document.Footnotes`, and `Shape.TextBox.Document`.
4. **Read PDF interactive form fields (AcroForms) and annotations/comments** — none of the seven `pdf_*` tools expose AcroForm field names/values/checkbox states or PDF sticky-notes/markup comments, which `pdf_read_text` omits or flattens without field identity; **supported** in classic 26.2 `PdfDocumentProcessor` via `GetFormData()` / `DocumentFacade.AcroForm.GetFields()` and `PdfPage.Annotations`.
5. **Export Excel workbook/sheet to PDF (`excel_export_pdf`)** — unlike Word (`word_convert` to PDF), Excel has no PDF export, so an agent cannot deliver a printable workbook report or visually inspect formatting/page breaks via `pdf_render_page`; **supported** in classic 26.2 `Workbook` via `Workbook.ExportToPdf`.

**Where `pdf_ocr_text` ranks:** **#2 overall** (right behind `excel_find`, or **#1** for workflows that regularly receive scanned lab reports/certificates), because multi-page scanned PDFs currently hit a hard usability wall (`pdf_render_page` + vision per page). Note on API support: **classic `PdfDocumentProcessor` does not include OCR** — `DevExpress.Docs.Ocr` targets the new `DevExpress.Docs.Pdf.PdfDocument` API (or `DXImage` bitmaps rendered manually via `PdfDocumentProcessor.CreateDXBitmap`, still requiring `DevExpress.Docs.Ocr` + `Microsoft.ML.OnnxRuntime`).

---

### 7. Assumptions in the Design & Test Coverage

| # | Assumption the design depends on | Proving test |
|---|---|---|
| 1 | `DevExpress.Docs.Ocr` word `Bounds` map directly into `PdfWordBox` → `LineGrouper` → `LayoutTextRenderer` (upright, top-left origin, unskewed). | **None exists** (disproved for rotated/skewed scans; [LineGrouperTests.cs](file:///C:/Projects/mcpOffice/tests/mcpOffice.Tests/Pdf/LineGrouperTests.cs) and [LayoutTextRendererTests.cs](file:///C:/Projects/mcpOffice/tests/mcpOffice.Tests/Pdf/LayoutTextRendererTests.cs) test synthetic upright boxes only). |
| 2 | Pages needing OCR have strictly zero extracted text (`imageOnlyPages`). | **None exists** ([PdfDocumentServiceTests.cs](file:///C:/Projects/mcpOffice/tests/mcpOffice.Tests/Pdf/PdfDocumentServiceTests.cs) has no image-only or mixed-page PDF fixture). |
| 3 | `OrtEnv.Instance().DisableTelemetryEvents()` runs before the first model loads and suppresses ONNX telemetry without env vars. | **None exists.** |
| 4 | A process-lifetime static `DocTrOcrProvider` stays bounded in CPU/RAM and safe under concurrent MCP calls. | **None exists** (no concurrent tool execution tests in unit or integration suites). |
| 5 | Default 300 DPI `RenderedPage` recognition does not OOM on large-format pages and handles mixed pages as expected. | **None exists.** |
| 6 | Native `onnxruntime.dll` (1.31.0) loads from the app output rather than `System32\onnxruntime.dll` in both `dotnet test` and the spawned stdio server exe. | **None exists.** |
| 7 | `DevExpress.Docs.Ocr` + `DevExpress.Docs.Pdf` run cleanly under the repo's runtime license without trial banners/limits. | **None exists.** |
| 8 | Missing-alphabet substitutions (`µ`→`u`, `±`→`t`, `ö`→`o`) will be caught by `lowConfidenceWords` (<0.8, capped at 50/page) or the tool description; blank pages handle `minConfidence` safely. | **None exists.** |

---

### Findings

#### 1. **BLOCKING** — Rotated pages & `RectangleF` Y-flip break `LineGrouper` / `LayoutTextRenderer` on OCR words
- **File:** [2026-12-26-mcpoffice-pdf-ocr-design.md](file:///C:/Projects/mcpOffice/docs/plans/2026-12-26-mcpoffice-pdf-ocr-design.md#L25-L27), [LineGrouper.cs](file:///C:/Projects/mcpOffice/src/mcpOffice/Services/Pdf/LineGrouper.cs#L29-L65), [LayoutTextRenderer.cs](file:///C:/Projects/mcpOffice/src/mcpOffice/Services/Pdf/LayoutTextRenderer.cs#L58-L98)
- **Concrete input:** Any scanned PDF with `/Rotate = 90` or `270` (landscape lab results table) or an upside-down scan (`180°`, straightened internally by `DocTrOcrProvider`). DevExpress returns `PdfTextElement.Bounds` in the **unrotated** page's bottom-left coordinate space (`RectangleF`, where `.Y`/`.Top` is the *bottom* edge in PDF user space, unlike `PdfOrientedRectangle.Top` in [PdfDocumentService.cs](file:///C:/Projects/mcpOffice/src/mcpOffice/Services/Pdf/PdfDocumentService.cs#L376-L377)). On 180°, `LineGrouper` outputs lines bottom-to-top and words right-to-left; on 90°/270°, `word.Height` is word length and `word.Width` is line height, merging lines along the wrong axis and blowing up `EstimateCharWidth`. Copying `FlipY` also shifts every box by `Height` and breaks when `CropBox.Y != 0`.
- **Fix:** Normalize each `PdfTextWord.Bounds` from bottom-left unrotated `CropBox` space (`topY = cropBox.Y + cropBox.Height - (bounds.Y + bounds.Height)`) and apply the inverse of the effective rotation (`page.Rotation` / `fragment.TextRotationAngle`, swapping `Width` and `Height` for 90°/270°) into upright top-left reading coordinates before passing `PdfWordBox[]` to `LineGrouper` and `LayoutTextRenderer`. Report detected rotation in the page result.
- **Basis:** VERIFIED

#### 2. **SHOULD-FIX** — Skewed scans silently mis-pair table values across rows
- **File:** [2026-12-26-mcpoffice-pdf-ocr-design.md](file:///C:/Projects/mcpOffice/docs/plans/2026-12-26-mcpoffice-pdf-ocr-design.md#L25-L27), [LineGrouper.cs](file:///C:/Projects/mcpOffice/src/mcpOffice/Services/Pdf/LineGrouper.cs#L29-L53)
- **Concrete input:** An A4 scanned lab results table (500 pt wide, 10 pt font, 12–14 pt row spacing) tilted by 2° in an ADF feeder (`500 * sin(2°) ≈ 17.4 pt` vertical drop left-to-right). `DocTrOcrProvider` does not deskew small angles. `LineGrouper` sorts all words globally by `Y` and clusters with a running centre, merging row *N*'s right-column value onto row *N+1*'s parameter line with high OCR confidence and no warning.
- **Fix:** Estimate the page skew angle from the median slope of multi-word `PdfTextLine`s inside `PdfTextFragment.Lines` (for small angles, e.g. `|angle| <= 10°`) and counter-rotate word coordinates around the page centre before `LineGrouper`.
- **Basis:** VERIFIED

#### 3. **SHOULD-FIX** — `imageOnlyPages` misses mixed text-and-image pages and `PdfDocumentRecognitionMode` is unspecified
- **File:** [2026-12-26-mcpoffice-pdf-ocr-design.md](file:///C:/Projects/mcpOffice/docs/plans/2026-12-26-mcpoffice-pdf-ocr-design.md#L23-L24), [PdfDocumentService.cs](file:///C:/Projects/mcpOffice/src/mcpOffice/Services/Pdf/PdfDocumentService.cs#L58-L85)
- **Concrete input:** A scanned report with a digital footer (`"Page 1 of 4"`), watermark, or Bates stamp, or a digital page containing an embedded scanned table image. `pdf_read_text` returns `"Page 1 of 4"` and excludes the page from `imageOnlyPages[]`, hiding the scan from the agent. Additionally, the plan does not specify `RenderedPage` vs `EmbeddedImages`: `RenderedPage` re-OCRs (and corrupts symbols in) native text, while `EmbeddedImages` misses vector headers and fragments strip-encoded scans.
- **Fix:** In `pdf_read_text`, detect pages with large embedded images even when minimal text exists (e.g., report `suspectedScanPages` or per-page `imageCount` without decoding bitmaps on text-heavy pages). In `pdf_ocr_text`, explicitly specify `PdfDocumentRecognitionMode.RenderedPage` as default (or expose a `mode` parameter) and document mixed-page behavior.
- **Basis:** VERIFIED

#### 4. **SHOULD-FIX** — Unconditional `LayoutTextRenderer` scrambles multi-column scanned prose
- **File:** [2026-12-26-mcpoffice-pdf-ocr-design.md](file:///C:/Projects/mcpOffice/docs/plans/2026-12-26-mcpoffice-pdf-ocr-design.md#L25-L27), [LayoutTextRenderer.cs](file:///C:/Projects/mcpOffice/src/mcpOffice/Services/Pdf/LayoutTextRenderer.cs#L46-L70)
- **Concrete input:** Any 2-column scanned document (datasheet, article, side-by-side form). Flattening all `PdfTextFragment`s into `LineGrouper` + `LayoutTextRenderer` interleaves left and right columns onto the same horizontal lines, discarding DevExpress's block-level reading order.
- **Fix:** Add `bool preserveLayout = true` to `pdf_ocr_text` (matching `pdf_read_text`): `true` runs `LineGrouper` + `LayoutTextRenderer` for tables; `false` returns DevExpress's `PdfTextFragment` text in reading order for multi-column prose.
- **Basis:** VERIFIED

#### 5. **SHOULD-FIX** — Large pages risk OOM at 300 DPI, output lacks `maxChars`, and `lowConfidenceWords`/`minConfidence` edge cases are unspecified
- **File:** [2026-12-26-mcpoffice-pdf-ocr-design.md](file:///C:/Projects/mcpOffice/docs/plans/2026-12-26-mcpoffice-pdf-ocr-design.md#L16-L31)
- **Concrete input:** (a) An A0/A1 drawing PDF (33×47 in): `DefaultResolution = 300F` renders a ~9,930×14,040 px (~558 MB) RGBA bitmap per page before ONNX tensors and produces 1,000+ char padded lines with no `maxChars` cap. (b) A blank/diagram-only page with 0 words: `minConfidence` has no defined value (`null` vs `0` vs `.Min()` throw). (c) A noisy page with >50 low-confidence words: capping the first 50 in page order hides low-confidence numbers in the bottom half of the page without indicating truncation.
- **Fix:** Clamp `PdfDocumentRecognitionOptions.Resolution` per page so rendered dimensions stay within a pixel budget (e.g., max 4096 px long edge); add `maxChars = 200_000` (setting `truncated = true`); make `minConfidence` nullable (`null` on 0 words); sort `lowConfidenceWords` by ascending confidence and include `lowConfidenceWordCount`.
- **Basis:** VERIFIED

#### 6. **SHOULD-FIX** — Unguarded static `DocTrOcrProvider` risks concurrent RAM/CPU exhaustion, poisoned init, telemetry race, and unclean shutdown
- **File:** [2026-12-26-mcpoffice-pdf-ocr-design.md](file:///C:/Projects/mcpOffice/docs/plans/2026-12-26-mcpoffice-pdf-ocr-design.md#L44-L47), [Program.cs](file:///C:/Projects/mcpOffice/src/mcpOffice/Program.cs#L15-L21)
- **Concrete input:** Four concurrent `pdf_ocr_text` tool calls against a long-lived stdio server. `OcrEngine` does not synchronize calls; `ThreadCount = 0` spawns full-core ONNX thread pools per call; `MemoryAllocationMode = Pooled` (default) retains peak multi-GB ONNX arenas for the process lifetime. Default `Lazy<T>` permanently caches any transient startup error, and calling `DisableTelemetryEvents()` outside the init lock risks a first-call race.
- **Fix:** Initialize under a `lock` (retryable on failure, calling `OrtEnv.Instance().DisableTelemetryEvents()` inside the lock before `new DocTrOcrProvider`), set `MemoryAllocationMode = DocTrMemoryAllocationMode.OnDemand`, gate OCR execution with a `SemaphoreSlim(1, 1)` (or bounded concurrency with matching `ThreadCount`), and manage the provider lifetime via DI singleton in `Program.cs` so `Dispose()` drains in-flight inference on shutdown.
- **Basis:** VERIFIED

#### 7. **SHOULD-FIX** — `DevExpress.Docs.Ocr` introduces `DevExpress.Docs.Pdf` without mapping its password exception or verifying non-trial licensing
- **File:** [2026-12-26-mcpoffice-pdf-ocr-design.md](file:///C:/Projects/mcpOffice/docs/plans/2026-12-26-mcpoffice-pdf-ocr-design.md#L10-L43), [PdfDocumentService.cs](file:///C:/Projects/mcpOffice/src/mcpOffice/Services/Pdf/PdfDocumentService.cs#L437-L452)
- **Concrete input:** A password-protected scanned PDF passed to `pdf_ocr_text` (loads via `DevExpress.Docs.Pdf.PdfDocument`, which does not throw `DevExpress.Pdf.PdfIncorrectPasswordException`, turning `[password_required]` into `[parse_error]`), or running `pdf_ocr_text` without runtime licensing baked in ([CLAUDE.md](file:///C:/Projects/mcpOffice/CLAUDE.md#L29)).
- **Fix:** Catch `DevExpress.Docs.Pdf`'s password exception and throw `ToolError.PasswordRequired(path)` to match the other `pdf_*` tools, and verify `DevExpress.Docs.Ocr` + `DevExpress.Docs.Pdf` behavior under the repo's runtime license before merging.
- **Basis:** VERIFIED

#### 8. **ACCEPTED-RISK** — DevExpress 26.2 behavior shifts outside the upgrade test corpus
- **File:** [mcpOffice.csproj](file:///C:/Projects/mcpOffice/src/mcpOffice/mcpOffice.csproj#L15-L16), [WordDocumentService.cs](file:///C:/Projects/mcpOffice/src/mcpOffice/Services/Word/WordDocumentService.cs#L294-L295)
- **Concrete input:** (a) A `.docx`/`.xlsx` embedding an SVG exceeding 26.2's new default `SvgImageLimits` (`MaxElementDepth = 64`, `MaxElementCount = 65_536`) fails with `SvgImageLimitsExceededException` (`[parse_error]`/`[io_error]`). (b) A `.docx` with non-ASCII chars converted via `word_convert` to `.txt` depends on DevExpress's unpinned default encoding. (c) A `.docx` with tracked changes on numbered lists/headings via `word_list_revisions` / `word_get_outline`. (d) `excel_update_workbook` round-tripping a macro `.xlsm` (untested in the read-only before/after run).
- **Fix:** Spot-check those four inputs on 26.2; optionally pin `server.Options.Export.PlainText.Encoding = new UTF8Encoding(false)` in `WordDocumentService.Convert` so `.txt` encoding is contract-controlled rather than release-dependent.
- **Basis:** VERIFIED

BLOCKING: 1, SHOULD-FIX: 6, ACCEPTED-RISK: 1
