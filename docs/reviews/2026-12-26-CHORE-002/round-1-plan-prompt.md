REVIEW ONLY. Do not change any file, do not run state-changing git, do not start processes or builds. Never open appsettings.Development.json, appsettings.Local.json or DevExpress_License.txt.

WHAT IS REVIEWED (two things, one review):
A. A dependency upgrade: DevExpress 26.1.6 to 26.2.3. Diff: docs/reviews/2026-12-26-CHORE-002/upgrade.diff. Key files: src/mcpOffice/Services/Excel/ExcelWorkbookService.cs, tests/mcpOffice.Tests/Excel/RingOnderzoekStructureTests.cs.
B. A plan for a new tool, pdf_ocr_text: docs/plans/2026-12-26-mcpoffice-pdf-ocr-design.md. Existing code it reuses: src/mcpOffice/Services/Pdf/ (PdfDocumentService, LineGrouper, LayoutTextRenderer, PageRange), src/mcpOffice/Models/PdfWordBox.cs.

CONTEXT. This repo is a stdio MCP server that gives AI agents tools for Word, Excel and PDF files (see ARCHITECTURE.md). It runs locally as the user.
Evidence for A: build 0 warnings, 705 unit and 24 integration tests pass. A before/after run of the 26.1.6 and 26.2.3 servers over 23 real workbooks, one 1.8 MB ODT and one Markdown document gave identical Excel, VBA and PDF-read output, except: one workbook that 26.1 loaded as empty now loads, .txt export went from Windows-1252 to UTF-8, and PDF export line breaks moved slightly.
The working tree may contain unfinished code for B while you read; review the plan, not that code.

ACCEPTED FOR NOW, do not report: PDF tools never write or edit PDFs (a decision); no CI; no locked-VBA support; no environment variables for configuration (a policy).

SCOPE. Not wanted: style, naming, praise. An empty findings list is the right answer when the change is sound; do not pad.

QUESTIONS
1. There are no earlier review rounds. Say so and go on.
2. A: MaterializeWorksheets was removed and its four callers now use workbook.Worksheets directly. Can a caller behave differently now (live collection instead of a snapshot, index order, hidden sheets, chart sheets, count)?
3. A: is anything in the DevExpress 26.2 behaviour likely to break this server that the evidence above would not have caught? Name the concrete file or input to try.
4. B: is a separate tool plus an imageOnlyPages hint the right shape for an AI agent, or would you choose otherwise? What in the design gives a wrong or misleading result on a real scan (rotated pages, skewed scans, mixed text-and-image pages, multi-column pages, very large pages)?
5. B: is keeping one model provider alive in a static for the life of the process sound with a server that handles requests concurrently?
6. SECOND OPINION: the owner asked which features are missing. Look at the whole tool surface (src/mcpOffice/Tools/) as an agent that has to do office work with it. Give at most five missing capabilities, ranked by how often an agent would hit the gap, each with one sentence on why the current tools cannot do it and whether DevExpress 26.2 (classic API: RichEditDocumentServer, Workbook, PdfDocumentProcessor) supports it. Say where you would put pdf_ocr_text in that ranking.
7. Every ASSUMPTION the design depends on: name the test that proves it, or say none exists.

FINDING FORMAT: severity (BLOCKING, SHOULD-FIX or ACCEPTED-RISK), file and line, the concrete input that goes wrong, a fix, and VERIFIED or ASSUMPTION.

Write findings as soon as you have them; be economical with tool calls.

The last line must be exactly: BLOCKING: n, SHOULD-FIX: n, ACCEPTED-RISK: n
