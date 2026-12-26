REVIEW ONLY. Do not change any file, do not run state-changing git, do not start processes or builds. Never open appsettings.Development.json, appsettings.Local.json or DevExpress_License.txt.

WHAT IS REVIEWED: the implementation of the MCP tool pdf_ocr_text (card PDF-002). Diff: docs/reviews/2026-12-26-CHORE-002/implementation.diff, which equals the working tree. Key files: src/mcpOffice/Services/Pdf/OcrReader.cs, OcrGeometry.cs, PdfDocumentService.cs (OcrText, ReadText, LooksScanned), src/mcpOffice/Tools/PdfTools.cs, Directory.Build.props, tests/mcpOffice.Tests/Pdf/OcrTests.cs.

DESIGN: docs/plans/2026-12-26-mcpoffice-pdf-ocr-design.md.

EARLIER ROUND: docs/reviews/2026-12-26-CHORE-002/round-1-plan-out.md and round-1-plan-decisions.md.

MEASURED: 90.6 % of 924 words exact on three Dutch report pages; 200 and 300 dpi no better. The scan check in pdf_read_text costs about 40 ms per 300 dpi page, and a corrupt JPEG is skipped by DevExpress without an exception. A self-contained published exe runs OCR over stdio with no license cache present. Build 0 warnings, 724 unit and 25 integration tests pass.

ACCEPTED FOR NOW, do not report (unless this change makes one worse; then say how): words glued together by the model; the missing characters of its alphabet (stated in the tool description); one page at a time; no disposal at process exit; PDF tools never write PDFs; no CI; Windows x64 only; no environment variables for configuration.

SCOPE. Not wanted: style, naming, praise, features deferred to later cards. An empty findings list is the right answer when the change is sound; do not pad.

QUESTIONS
1. For each finding of round 1: FIXED / NOT FIXED / OBSOLETE, with evidence (file:line or the test that proves it). Is that test real and does it exercise that path?
2. Is there an input for which pdf_read_text, which worked before this change, now fails, hangs or gives a worse answer?
3. Can OcrGeometry put a value on the wrong table row, or mirror or misplace words: mixed orientations on one page, a page where the orientation is misdetected, a skew estimate from few lines, a table with sloping content?
4. Can the lock in OcrReader deadlock, or leave the provider in a bad state after an exception?
5. Does Directory.Build.props change anything for building, testing, publishing or running the server that is not intended?
6. Does the tool description tell an AI agent anything untrue or leave out something it needs to avoid a wrong lab value?
7. Every ASSUMPTION the design depends on: name the test that proves it, or say none exists.

FINDING FORMAT: severity (BLOCKING, SHOULD-FIX or ACCEPTED-RISK), file and line, the concrete input that goes wrong, a fix, and VERIFIED or ASSUMPTION.

Write findings as soon as you have them; be economical with tool calls.

The last line must be exactly: BLOCKING: n, SHOULD-FIX: n, ACCEPTED-RISK: n
