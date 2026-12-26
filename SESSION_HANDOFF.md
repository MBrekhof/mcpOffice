# Session Handoff — 2026-12-26 — DevExpress 26.2.3, OCR, excel_find, Word headers and long documents

## Where Things Stand

Everything is merged to `main` (PRs #31 to #36, 2026-12-26) and the feature branches are deleted.

- **DevExpress 26.2.3** (CHORE-002). `main` no longer restores from the 26.1 installation, so 26.1 may go as far as this repo is concerned.
- **`pdf_ocr_text`** (PDF-002) and `scannedPages` in `pdf_read_text`; **`excel_find`** (EXCEL-003).
- **`word_mail_merge` / `word_find_replace`** reach headers, footers, notes and text boxes (WORD-006).
- **`word_read_markdown` / `word_read_structured`** read by section or in parts (WORD-004). A call with only `path` on a long document returns the first 30,000 characters.

**Tool surface:** 42 tools. **Tests:** 782 unit + 25 integration, 0 warnings.

## Waiting for Martin

- **Live acceptance of WORD-004 and WORD-006:** `main` is built; run `/mcp`, then Claude checks both through the `office` server. The upgrade, `pdf_ocr_text` and `excel_find` were accepted live on 2026-12-26; OCR ran on a page image tilted by hand, not on a paper scan.
- **Share redeploy**, approved on 2026-12-26 for after that check. The share still runs 26.1.6 with 40 tools. `dev-san-001` did not resolve from this machine that day, so it needs the WLN network. A 26.2.3 build is about 305 MB; `libSkiaSharp.pdb` (99 MB) can be left out.

## What the Upgrade Changed

- `RingOnderzoek.xlsm`, which 26.1 loaded as an empty workbook, now loads. The `MaterializeWorksheets` workaround is gone.
- `.txt` export is UTF-8 without BOM (was Windows-1252 with characters lost to `?`).
- PDF export breaks some lines and pages slightly differently.
- Compared over 23 corpus workbooks, one ODT and one Markdown file; everything else was identical. HTML and RTF output were not compared.

## Known Limits of the New Tools

- **OCR:** about 90 % of words exact. `10³` reads as `103`, `≤ 0,5` as `S0,5`, `µg/l` as `ug/l`. A tilted page with only a long, regular two- or three-column table can end up a row off. See the design doc.
- **`excel_find`:** 31 s on the 26 MB workbook, most of it loading. No wildcards.
- **Word:** text boxes in `.odt` are not covered; text boxes inside a group are, but without a test.

## Next Up

- **WORD-008**: headers and notes are still missing from `word_read_markdown`.
- **WORD-007**: targeted editing of an existing Word document. Needs a design.
- **EXCEL-004**: Excel to PDF. **PDF-007**: read PDF form fields and annotations.
- Older: WORD-005, VBA-009, VBA-010, CHORE-001, PDF-001.

## The Tool-Result Cap

- Claude Code caps MCP results **client-side at 25,000 tokens**, with a warning at 10,000. It *reports characters but enforces tokens*.
- The full result always crosses stdio, so unit tests can't see an overflow.
- 30,000 characters of Dutch text arrive (measured 2026-12-26). That is the default of both Word readers.
- **Do not propose `MAX_MCP_OUTPUT_TOKENS`.** It was rejected on policy on 2026-09-02.

## How To Deploy to the Share

`\\dev-san-001\applicatiedata\WLN\Labware\Claude\tools\mcpOffice`, only on Martin's go:

1. `dotnet publish src\mcpOffice -c Release -r win-x64 --self-contained true -o <scratch>`. Not `-c Debug`: that writes into the folder `.mcp.json` runs from.
2. Smoke-test the exe, back up the share, `robocopy <scratch> <share> /E` (exit codes 1–3 mean success).
3. Remove `*EXTRA` version-named files (the DevExpress DLLs change from `v26.1` to `v26.2`), then verify the hashes.

## Operational Notes

- **The machine culture is nl-NL.** Format any number in a message or test string invariant.
- **Build in a separate `git worktree`** to keep the live server running; its output folder is its own.
- **The server holds a lock on `bin\Debug\net10.0\mcpOffice.dll` (MSB3027).** Kill it and build in the *same* command:
  `$p = Get-CimInstance Win32_Process | Where-Object { $_.Name -eq 'dotnet.exe' -and $_.CommandLine -like '*mcpOffice.dll*' }; if ($p) { $p | ForEach-Object { taskkill /PID $_.ProcessId /F /T | Out-Null } }; dotnet build --nologo`.
  Then run `/mcp`. The session that builds can't bring the server back itself.
- **Known flaky test:** `AirSampleConversionHintsTests.Suggests_conversion_for_air_workbook_within_budget` asserts under 600 ms and fails when the integration suite runs beside it. Rerun the unit suite alone.
- **Smoke-testing over stdio by hand:** the server handles requests concurrently. Read each reply before sending the next request, and keep stdin open until the replies have arrived.
- **`Footnotes.Insert(position, string)` sets the note's *mark*, not its text.** Write the text through `note.BeginUpdate()`.
- **docTR's own lines are unreliable:** it splits table rows at every column and sometimes mixes two rows. Work from word positions.
- **DevExpress feed:** if restore fails with `NU1301`, repoint `nuget.config` and the `DevExpress.*` versions together (CLAUDE.md).
- **`gh` account:** `MBrekhof` is needed for PRs on this repo (`gh auth status`).
- **The ODT benchmark** is `C:\Projects\WLNCentral\rewab\20221220 Handleiding Risicogestuurd monitoren.odt`.
