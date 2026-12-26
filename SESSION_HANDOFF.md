# Session Handoff — 2026-12-26 — DevExpress 26.2.3, OCR, excel_find, Word headers and long documents

## Where Things Stand

Six PRs are open, none merged. `main` is still on DevExpress 26.1.6. Keep the 26.1 installation until #32 is merged; `main` restores from it.

| PR | Branch | What | Merge |
|----|--------|------|-------|
| #32 | `chore/devexpress-26.2.3` | DevExpress 26.1.6 → 26.2.3; `.txt` export pinned to UTF-8 | first |
| #33 | `fix/word-headers` | `word_mail_merge` / `word_find_replace` reach headers, footers, notes and text boxes | after #32 |
| #34 | `feat/pdf-ocr` | `pdf_ocr_text`, and `scannedPages` in `pdf_read_text` | after #32 |
| #35 | `feat/excel-find` | `excel_find`, and this handoff | after #34 |
| #36 | `feat/word-read-scope` | `word_read_markdown` / `word_read_structured` read by section or in parts (WORD-004) | after #33 |
| #31 | `docs/readme-buttons-survive` | README only | any time |

After a squash merge, retarget the next PR to `main` and rebase its branch: `git rebase --onto origin/main <old base> <branch>`.

**Tool surface:** 42 tools once everything is merged. **Build:** 0 warnings.

## Waiting for Martin

- **Merge the PRs** in the order above.
- **Live acceptance of #33 and #36** through the `office` MCP server: merge, build, then `/mcp`. The upgrade, `pdf_ocr_text` and `excel_find` were accepted live on 2026-12-26; OCR ran on a page image tilted by hand, not on a paper scan.
- **Share redeploy.** The share still runs 26.1.6 with 40 tools. A 26.2.3 build is about 306 MB; `libSkiaSharp.pdb` (99 MB) can be left out.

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
- After #36 is merged: add the WORD-004 row to `docs/reviews/summary.md`. That file is only on #34 and #35.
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
