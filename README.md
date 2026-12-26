# mcpOffice

An MCP (Model Context Protocol) server for Microsoft Office documents, written in C# (.NET 10) and backed by DevExpress Office File API packages. It lets AI agents read, write, and convert Office documents through tool calls instead of one-off scripts.

**Status:** Word (.docx and .odt), Excel (.xlsx / .xlsm) and PDF are shipped — 42 tools. Excel writes workbooks (`excel_create_workbook`, `excel_update_workbook`) and includes `excel_analyze_vba` v3 (procedures, event handlers, call graph, object-model references, external dependencies, conversion hints) and the v4 migration-planning tools (entry points and dead code, sheet-access map, cross-workbook procedure dedup, UserForm control inventory). PDF covers metadata, text with layout preservation, local OCR for scans, positioned words/lines, search, page rendering, embedded images and bookmarks.

## Architecture

![mcpOffice architecture](docs/img/architecture.svg)

Source: [`docs/img/architecture.excalidraw`](docs/img/architecture.excalidraw) (open in [Excalidraw](https://excalidraw.com)). See [ARCHITECTURE.md](ARCHITECTURE.md) for the full layer map.

## Documents

- [Architecture](ARCHITECTURE.md) — layer map, domains, tool-adding pattern, error model, VBA pipeline and PDF text-positioning diagrams.
- [Usage](docs/usage.md) — build, run, MCP client config, sample calls, troubleshooting.
- [Word design](docs/plans/2026-04-30-mcpoffice-word-poc-design.md) — Word tool surface, error model.
- [Word implementation plan](docs/plans/2026-04-30-mcpoffice-word-poc-plan.md) — task-by-task TDD plan.
- [Markdown-to-docx design](docs/plans/2026-05-07-mcpoffice-markdown-to-docx-markdig-design.md) — Markdig-based converter behind `word_create_from_markdown` / `word_append_markdown`.
- [Excel design](docs/plans/2026-05-01-mcpoffice-excel-poc-design.md) — Excel tool surface and rationale.
- [VBA extraction plan](docs/plans/2026-05-01-mcpoffice-excel-vba-extraction-plan.md) — MS-OVBA decompression, OpenMcdf walking.
- [VBA analysis design](docs/plans/2026-05-03-mcpoffice-excel-analyze-vba-design.md) and [v3 conversion hints](docs/plans/2026-05-07-mcpoffice-excel-analyze-vba-v3-design.md).
- [CSV export design](docs/plans/2026-05-07-mcpoffice-excel-export-csv-design.md) — streaming `excel_export_csv`.
- [VBA v4 migration-planning design](docs/plans/2026-09-01-mcpoffice-excel-vba-v4-migration-planning-design.md) — entry points / dead code, sheet-access map, corpus dedup, form controls; why the drawing parts are read raw.
- [PDF tools design](docs/plans/2026-08-20-pdf-tools-design.md) — `pdf_` surface, top-left coordinate convention, layout reconstruction.
- [PDF OCR design](docs/plans/2026-12-26-mcpoffice-pdf-ocr-design.md) — `pdf_ocr_text`: why a separate tool, measured accuracy, limits, dependencies.
- [Excel write design](docs/plans/2026-11-04-mcpoffice-excel-write-design.md) — `excel_create_workbook` / `excel_update_workbook`: cell-value rules, the closed operation vocabulary, new-version-new-name, lost-part warnings.

## Current Tools

42 tools shipped: 1 ping + 15 Word + 18 Excel + 8 PDF.

### Word

Every `word_` tool accepts `.docx` and `.odt` (OpenDocument, e.g. as exported by Word); the format is chosen by extension, and in-place edits save back in the format the file was read as.

- `word_get_outline(path)` — heading tree; detects `Heading 1` and `Heading1` style names and falls back to the paragraph outline level, so renamed or localised heading styles still count.
- `word_get_metadata(path)`
- `word_read_markdown(path, heading?, offset?, maxChars?)` — one section or the whole text, in parts that fit a tool result
- `word_read_structured(path, heading?, offset?, maxChars?)` — blocks as a typed list: each carries `type` (`heading` | `paragraph`) so a caller can branch on it.
- `word_list_comments(path)`
- `word_list_revisions(path)`
- `word_create_blank(path, overwrite=false)`
- `word_create_from_markdown(path, markdown, overwrite=false, templatePath?)` — optional `.dotx`/`.docx` template supplies styles, headers/footers and page setup; the Markdown supplies the body. Local images are embedded, inside table cells too (relative paths resolve against the output's directory).
- `word_append_markdown(path, markdown)`
- `word_find_replace(path, find, replace, useRegex=false, matchCase=false)`
- `word_insert_paragraph(path, atIndex, text, style?)`
- `word_insert_table(path, atIndex, headers[], rows[][])`
- `word_set_metadata(path, properties)`
- `word_mail_merge(templatePath, outputPath, dataJson, overwrite=false)`
- `word_convert(inputPath, outputPath, format?, overwrite=false)` — input is `.docx`, `.odt` or `.md`/`.markdown`, output adds `odt` to the format list; an existing Markdown file becomes a PDF or `.docx` in one call, relative image paths resolving against the `.md`'s directory.

### Excel

- `excel_list_sheets(path)` — sheets in order with visibility, used range, dimensions.
- `excel_read_sheet(path, sheetName?, sheetIndex?, range?, includeFormulas=true, includeFormats=false, maxCells=50000)` — cell data with formulas + formats.
- `excel_get_metadata(path)` — author, title, created/modified, sheet count, document properties.
- `excel_list_defined_names(path)` — workbook + sheet-scoped names with refersTo / scope / hidden flag.
- `excel_list_formulas(path, sheetName?, includeValues=false, maxFormulas=10000)` — formula cells with optional cached values.
- `excel_find(path, query, sheetName?, includeFormulas=true, matchCase=false, wholeCell=false, maxResults=100)` — every cell whose value, displayed text or formula contains the query, across all sheets, with the total count.
- `excel_get_structure(path, includeSheets=true, includeFormulas=true, includeDefinedNames=true)` — workbook rollup sized for huge workbooks.
- `excel_extract_vba(path)` — static VBA module source via in-process MS-OVBA decompression (no Excel install required).
- `excel_analyze_vba(path, includeProcedures=true, includeCallGraph=false, includeReferences=false, moduleName?)` — structural analysis on top of the extracted source: procedures with signatures, event handlers, call graph (with intra-workbook resolution), Excel object-model references, and external dependencies (filesystem/database/network/automation/shell). Pass `moduleName` to scope the heavy arrays to a single module on large workbooks; the summary stays whole-workbook.
- `excel_export_csv(path, outputPath, sheetName?, sheetIndex?, range?, overwrite=false, maxRows=1048576, trimTrailingEmptyRows=false)` — streams a sheet to RFC 4180 CSV for pandas/polars.
- `excel_render_vba_callgraph(path, format="mermaid", moduleName?, procedureName?, depth=2, direction="both", layout="clustered", maxNodes=300)` — call graph as Mermaid or DOT.
- `excel_suggest_vba_conversion(path, moduleName?, targetParadigm?)` — per-procedure conversion hints plus module coupling.
- `excel_list_vba_entry_points(path, includeUnreachable=true, moduleName?)` — what actually runs: event handlers, Auto_* macros, macros wired to shapes and form controls (read from the drawing parts), worksheet functions used in formulas, dynamic dispatch — and `unreachable[]`, the procedures nothing can reach.
- `excel_map_vba_sheet_access(path, moduleName?, sheetName?, includeUnresolved=true, includeRecords=true, maxRecords=100)` — per procedure, which sheet and range / defined name it reads and writes; `ActiveSheet` and unqualified access are reported as unresolved, never guessed. On a big workbook call with `includeRecords=false` first (summary + per-sheet rollup only), then scope the records with `moduleName` / `sheetName`.
- `excel_compare_vba_corpus(paths[]? | directory, minOccurrences=2, maxProcedures=200, includeNearDuplicates=true)` — procedures shared across workbooks (identical bodies, renamed copies, ≥ 90 % near-duplicates) so they are migrated once.
- `excel_list_vba_form_controls(path, formName?)` — each UserForm's controls inferred from its code-behind (handler names, `Me.` references, Hungarian prefixes or VBE default names, `As MSForms.X` declarations) with type, confidence, events and referenced properties.
- `excel_create_workbook(path, sheets[], operations[]?, overwrite=false)` — a formatted `.xlsx` from tabular data in one call: the JSON type decides the cell type (numbers stay numbers, ISO dates become dates, `=` strings are formulas in invariant English), row 1 is bold, filled, frozen and filtered, columns auto-fit (capped at 60). Formulas are recalculated before saving.
- `excel_update_workbook(inputPath, outputPath, operations[], overwrite=false)` — a new version of an existing `.xlsx`/`.xlsm` under a different name; the original is never written. One flat list of operations (`writeRange`, `formatRange`, `addSheet`, `insertRows`, `freezePanes`, `autoFilter`, …) applied atomically. `.xlsm` → `.xlsm` keeps the VBA project; VBA → `.xlsx` is refused. Existing formulas keep their cached values and Excel recalculates on open; package parts DevExpress cannot carry over (ActiveX, slicers, connections, some charts and pivots) come back in `warnings[]`; form-control macro buttons survived the corpus `.xlsm` round trip (2026-11-08).

### PDF

- `pdf_get_metadata(path)` — title/author/subject/keywords/creator/producer, dates, PDF version, permission flags, bookmark count, and per-page width/height/rotation in points.
- `pdf_read_text(path, pageRange?, preserveLayout=false, maxChars=200000)` — text per page. `preserveLayout=true` rebuilds the fixed-width grid (like `pdftotext -layout`) so column reports stay aligned and sliceable by character position. `scannedPages[]` names the pages that are really pictures.
- `pdf_ocr_text(path, pageRange?, preserveLayout=true, maxPages=5)` — text of scanned pages, recognised locally (no cloud call), rows and columns kept, sideways or skewed pages straightened. A guess, not a read: about 90 % of words come back exact, and `≤`, `³`, `µ`, `±`, `ö` are not in the model's alphabet: `10³` reads as `103`.
- `pdf_read_layout(path, pageRange?, granularity="line", includeFontInfo=false, maxWords=50000)` — positioned text: every word or visual line with x/y/width/height, **origin top-left** so sorting by y ascending is reading order.
- `pdf_find_text(path, query, caseSensitive=false, wholeWords=false, maxResults=500)` — every match with its page and bounding box.
- `pdf_render_page(path, pageNumber, outputPath, dpi=150, format?, overwrite=false)` — render a page to png/jpg/bmp/gif/tiff, for scanned PDFs or when extracted text is ambiguous.
- `pdf_extract_images(path, outputDirectory, pageRange?, minPixelSize=16, maxImages=200, overwrite=false)` — embedded raster images to PNG, with their placement on the page.
- `pdf_get_outline(path)` — bookmark tree as nested `{title, level, pageNumber, children}`.

`pageRange` accepts `"1"`, `"2-5"`, `"1,3,7-9"` and `"5-"` (to the end); omit it for every page.

### Other

- `Ping` — health check, returns `pong`.

All file paths passed to tools must be absolute.

## Example

Create a Word document from Markdown, then convert it to PDF:

```json
{
  "path": "C:\\Temp\\proposal.docx",
  "markdown": "# Proposal\n\nHello **Word**.",
  "overwrite": false
}
```

```json
{
  "inputPath": "C:\\Temp\\proposal.docx",
  "outputPath": "C:\\Temp\\proposal.pdf"
}
```

Extract VBA modules from a macro-enabled workbook:

```json
{
  "path": "C:\\Workbooks\\AnalysisTool.xlsm"
}
```

Read a column-based report out of a PDF with its layout intact:

```json
{
  "path": "C:\\Reports\\overzichtsrapport.pdf",
  "pageRange": "1-3",
  "preserveLayout": true
}
```

## Roadmap

1. **Word POC** — read / write / convert .docx ✓
2. **Excel POC** — read sheets, list formulas/structure/defined names, extract VBA ✓
3. **`excel_analyze_vba` v1** — call graph, event handlers, Excel object-model refs, external dependencies ✓
4. **`excel_analyze_vba` v2 + v3** — `excel_render_vba_callgraph` (DOT/Mermaid call-graph rendering) and `excel_suggest_vba_conversion` (procedure role classification, suggested C# equivalents, cross-module coupling score) ✓
5. **PDF** — metadata, text (with layout preservation), positioned words/lines, search, page rendering, embedded images, bookmarks ✓
6. **VBA v4 — migration planning** — `excel_list_vba_entry_points` (entry points + dead code), `excel_map_vba_sheet_access` (the workbook's data schema), `excel_compare_vba_corpus` (shared code across workbooks), `excel_list_vba_form_controls` (UserForm UI spec) ✓
7. **OpenDocument** — read and write `.odt` across the Word tools, `word_convert` to/from `odt` ✓
8. **Excel write** — `excel_create_workbook` (formatted `.xlsx` from data in one call) and `excel_update_workbook` (a new version of an existing workbook, VBA preserved) ✓

Open work lives on ContextBoard (project `mcpOffice`). PowerPoint was dropped from the roadmap on 2026-09-02: no consumer asked for it.

## Built With

- [`ModelContextProtocol`](https://github.com/modelcontextprotocol/csharp-sdk) — C# MCP SDK.
- DevExpress `Document.Processor` 26.2 — server-side RichEdit / Spreadsheet / PDF APIs.
- [`Markdig`](https://github.com/xoofx/markdig) — Markdown parser behind the Markdown-to-DOCX converter.
- [`OpenMcdf`](https://www.nuget.org/packages/OpenMcdf) — OLE compound file reader for VBA project extraction.

DevExpress is a commercial product: building or running mcpOffice needs your own DevExpress license (see [Usage](docs/usage.md)).

## License

[MIT](LICENSE) — covers this repository's code only, not the DevExpress components it depends on.
