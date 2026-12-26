REVIEW ONLY. Do not change any file, do not run state-changing git, do not start processes or builds. Never open appsettings.Development.json, appsettings.Local.json or DevExpress_License.txt.

WHAT IS REVIEWED: two small changes to a stdio MCP server for Office files, one diff: docs/reviews/2026-12-26-EXCEL-003/implementation.diff, which equals the working tree of the current directory.
A. EXCEL-003: a new read-only tool excel_find. Key files: src/mcpOffice/Services/Excel/ExcelWorkbookService.cs (Find), src/mcpOffice/Tools/ExcelTools.cs, tests/mcpOffice.Tests/Excel/FindTests.cs.
B. WORD-006: word_mail_merge and word_find_replace now also cover headers, footers, foot- and endnotes and text boxes. Before, a {{token}} in a header came out raw with no error. Key files: src/mcpOffice/Services/Word/WordDocumentService.cs (ForEachPart, MailMerge, FindReplace), tests/mcpOffice.Tests/Word/HeaderFooterTests.cs.

DESIGN: no separate plan; the intent is the text above and the tool descriptions. There are no earlier review rounds.

MEASURED: 724 unit and 24 integration tests pass. excel_find counts agree with a count straight from the workbook XML on Offerte 2026.xlsm (218 hits). A 26 MB workbook with 1.3 million hits takes 31 s, most of it loading.

ACCEPTED FOR NOW, do not report: word_read_markdown and word_read_structured still show the body only (stays open on card WORD-006); excel_find has no wildcards; no recalculation before searching (stated in the description).

SCOPE. Not wanted: style, naming, praise, features deferred to later cards. An empty findings list is the right answer when the change is sound; do not pad.

QUESTIONS
1. There are no earlier findings. Say so and go on.
2. A: which cell does excel_find miss or wrongly report, given its description (dates, percentages, error values, booleans, merged cells, hidden rows, very long text, formulas in shared or array form)?
3. A: can a result exceed the client's limit of about 59 KB at the default maxResults?
4. B: can ForEachPart damage a document or change its appearance (create an empty header, unlink sections, renumber notes), visit a part twice, or miss one (grouped shapes, nested text boxes, .odt files)?
5. B: does any existing caller get a different result for a document whose tokens or text are only in the body?
6. Every ASSUMPTION the change depends on: name the test that proves it, or say none exists.

FINDING FORMAT: severity (BLOCKING, SHOULD-FIX or ACCEPTED-RISK), file and line, the concrete input that goes wrong, a fix, and VERIFIED or ASSUMPTION.

Write findings as soon as you have them; be economical with tool calls.

The last line must be exactly: BLOCKING: n, SHOULD-FIX: n, ACCEPTED-RISK: n
