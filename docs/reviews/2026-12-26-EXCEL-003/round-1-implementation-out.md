### 1. Earlier Findings

There are no earlier findings. Proceeding directly to the review of EXCEL-003 and WORD-006.

---

### Findings

1. **SHOULD-FIX** — [ExcelWorkbookService.cs](file:///C:/Users/marti/AppData/Local/Temp/claude/s/121604048014/scratchpad/wt/src/mcpOffice/Services/Excel/ExcelWorkbookService.cs#L768-L774), [ExcelTools.cs](file:///C:/Users/marti/AppData/Local/Temp/claude/s/121604048014/scratchpad/wt/src/mcpOffice/Tools/ExcelTools.cs#L80) — **VERIFIED**
   - **Concrete input:** Any workbook returning 100 hits (default `maxResults = 100`) where either (a) cells have formulas of ~500+ chars (Excel allows up to 8,192 chars; `formula` is never truncated), or (b) text values hit the 500-char cap with sheet names ≥ 20 chars, any non-null formula, or non-ASCII / JSON-escaped characters (`é`, `€`, `"`, `<`, `>`, `&`, `\n` — default `System.Text.Json` `JavaScriptEncoder` escapes non-ASCII and HTML chars as 6-byte `\uXXXX`, including `"…"` -> `\u2026`). Even plain ASCII 500-char text values with `formula: null` already total ~57.5–59.5 KB for 100 hits; adding 15% escaped chars or 200-char formulas pushes the payload to ~77–115+ KB (worst-case 100 × 8 KB formulas > 825 KB), exceeding the ~59 KB client limit.
   - **Fix:** Truncate `formula` as well (e.g. 200–300 chars + `"…"`) and enforce a serialized UTF-8 byte budget (e.g. ~45 KB) on `matches` (still counting all hits in `TotalMatches` and setting `Truncated = true`), or reduce `MaxFindValueLength` and/or default `maxResults`.

2. **SHOULD-FIX** — [ExcelWorkbookService.cs](file:///C:/Users/marti/AppData/Local/Temp/claude/s/121604048014/scratchpad/wt/src/mcpOffice/Services/Excel/ExcelWorkbookService.cs#L760-L762), [ExcelTools.cs](file:///C:/Users/marti/AppData/Local/Temp/claude/s/121604048014/scratchpad/wt/src/mcpOffice/Tools/ExcelTools.cs#L72) — **VERIFIED**
   - **Concrete input:** A date-only cell `2026-12-26` formatted as `dd/mm/yyyy` (`DisplayText = "26/12/2026"`). Because `stored` is always formatted as `"yyyy-MM-ddTHH:mm:ss"` (`"2026-12-26T00:00:00"`):
     - `excel_find(path, "2026-12-26", wholeCell: true)` **misses** the cell despite the description promising `"dates as yyyy-MM-dd"`.
     - `excel_find(path, "00:00")` or `excel_find(path, "T")` **wrongly reports** every date-only cell in the workbook.
   - **Fix:** Format `DateTime` as `"yyyy-MM-dd"` when `date.TimeOfDay == TimeSpan.Zero`, and `"yyyy-MM-ddTHH:mm:ss"` (or `"yyyy-MM-dd HH:mm:ss"`) only when a time component is present.

3. **SHOULD-FIX** — [ExcelWorkbookService.cs](file:///C:/Users/marti/AppData/Local/Temp/claude/s/121604048014/scratchpad/wt/src/mcpOffice/Services/Excel/ExcelWorkbookService.cs#L752) — **ASSUMPTION**
   - **Concrete input:** A workbook containing a legacy CSE array formula (`worksheet.Range["D2:D11"].ArrayFormula = "=C2:C11*2"` or single-cell `ArrayFormula`) or a dynamic array (spill) formula (`worksheet.DynamicArrayFormulas.Add(worksheet["A2"], "=LEN(A1:D1)")`), searched by formula text (`"LEN("` or `"C2:C11"`). `Find` only checks `cell.HasFormula ? cell.Formula : null` and ignores `HasArrayFormula` / `ArrayFormula` / `IsTopLeftCellInArrayFormulaRange` and `HasDynamicArrayFormula` / `DynamicArrayFormula` / `IsTopLeftCellInDynamicArrayFormulaRange`. DevExpress docs conflict on whether `Cell.Formula` is empty or duplicated on non-top-left array cells, and no test covers shared, CSE array, or dynamic array formulas.
   - **Fix:** Explicitly read `cell.HasArrayFormula` / `cell.HasDynamicArrayFormula` (reporting formula text on the anchor cell only, or clearly defining multi-cell array behavior) and add unit tests in [FindTests.cs](file:///C:/Users/marti/AppData/Local/Temp/claude/s/121604048014/scratchpad/wt/tests/mcpOffice.Tests/Excel/FindTests.cs) for shared, CSE array, and dynamic array formulas.

4. **SHOULD-FIX** — [WordDocumentService.cs](file:///C:/Users/marti/AppData/Local/Temp/claude/s/121604048014/scratchpad/wt/src/mcpOffice/Services/Word/WordDocumentService.cs#L488-L498) — **VERIFIED**
   - **Concrete input:** A `.docx` containing a text box (or shape with text) inside a **grouped shape** (common in Word letterhead headers) or a **drawing canvas**, or a text box nested inside another text box, containing `{{token}}` or search text. Per DevExpress 26.2 docs for `ShapeCollection.Flatten()` and `DrawingObject.ShapeFormat`, `part.Shapes` stores each group/canvas as a single `Shape` whose `ShapeFormat` is `null` and does not enumerate its `GroupItems` or `CanvasItems`; and `Visit` calls `action(textBox.Document)` instead of recursing `Visit(textBox.Document)`. Both `word_mail_merge` (leaves raw `{{token}}` with no error) and `word_find_replace` silently miss these parts.
   - **Fix:** Iterate `part.Shapes.Flatten()` (which recursively expands groups and canvases to `DrawingObject`, where `ShapeFormat?.TextBox` is available) and recurse `Visit(textBox.Document)` (with a visited `SubDocument` set to guard against cycles).

5. **SHOULD-FIX** — [WordDocumentService.cs](file:///C:/Users/marti/AppData/Local/Temp/claude/s/121604048014/scratchpad/wt/src/mcpOffice/Services/Word/WordDocumentService.cs#L525-L530), [WordDocumentService.cs](file:///C:/Users/marti/AppData/Local/Temp/claude/s/121604048014/scratchpad/wt/src/mcpOffice/Services/Word/WordDocumentService.cs#L460-L471) — **ASSUMPTION**
   - **Concrete input:** A `.docx` with footnotes or endnotes where `word_find_replace` searches for `"1"`, `"i"`, a custom note mark like `"*"`, or a regex such as `"\d+"` or `".*"`. Per DevExpress 26.2 docs (`Note.BeginUpdate()`), a note's `SubDocument.Range` starts with the footnote/endnote reference mark at offset 0 (followed by a space at offset 1). Calling `part.ReplaceAll(...)` across the whole note `SubDocument` risks matching/deleting the reference mark and inflating `Replacements`; no test checks this.
   - **Fix:** Restrict `FindReplace` (or `ReplaceAll`) on footnote/endnote `SubDocument`s to the range after the leading reference mark, and add a test replacing `"1"`, `"*"`, and `"\d+"` asserting the note mark survives and isn't counted.

6. **SHOULD-FIX** — [WordTools.cs](file:///C:/Users/marti/AppData/Local/Temp/claude/s/121604048014/scratchpad/wt/src/mcpOffice/Tools/WordTools.cs#L71-L74), [WordTools.cs](file:///C:/Users/marti/AppData/Local/Temp/claude/s/121604048014/scratchpad/wt/src/mcpOffice/Tools/WordTools.cs#L106-L109) — **VERIFIED**
   - **Concrete input:** An `.odt` document containing a text box (`<draw:frame><draw:text-box>`) with `{{token}}` or search text passed to `word_mail_merge` or `word_find_replace`. Both tools advertise `.odt` support plus `"text boxes included"`, but DevExpress 26.2 explicitly documents that the Word Processing Document API does not support shapes in `.odt` documents (`OfficeFileAPI/15315`). Text boxes in `.odt` are silently missed and risk being dropped on `SaveDocument(..., RichEditFormat.Odt)`.
   - **Fix:** State in the tool descriptions and `docs/usage.md` that `.odt` text boxes/shapes are not supported, and add `.odt` tests covering headers, footers, footnotes, and endnotes.

7. **ACCEPTED-RISK** — [ExcelWorkbookService.cs](file:///C:/Users/marti/AppData/Local/Temp/claude/s/121604048014/scratchpad/wt/src/mcpOffice/Services/Excel/ExcelWorkbookService.cs#L763) — **VERIFIED**
   - **Concrete input:** A text cell `"42"` with a 4th-section custom text `NumberFormat` such as `"ID: "@` (`DisplayText = "ID: 42"`), searched with `query: "ID: 42"`. The `value is string ||` short-circuit skips `cell.DisplayText`, missing the cell.
   - **Fix:** Drop the `value is string ||` short-circuit (or only short-circuit when `cell.NumberFormat` is empty/`"General"`/`"@"`).

8. **ACCEPTED-RISK** — [ExcelWorkbookService.cs](file:///C:/Users/marti/AppData/Local/Temp/claude/s/121604048014/scratchpad/wt/src/mcpOffice/Services/Excel/ExcelWorkbookService.cs#L737) — **VERIFIED**
   - **Concrete input:** A cell containing `" foo "` (or `" "`) searched with `query: " foo "` (or `" "`) and `wholeCell: true`. `text.Trim().Equals(query, comparison)` trims `text` but not `query`, so a query with leading/trailing whitespace can never match any cell, even its exact value.
   - **Fix:** Match when `text.Equals(query, comparison) || text.Trim().Equals(query.Trim(), comparison)` (or only trim when `query` has no leading/trailing whitespace).

9. **ACCEPTED-RISK** — [ExcelWorkbookService.cs](file:///C:/Users/marti/AppData/Local/Temp/claude/s/121604048014/scratchpad/wt/src/mcpOffice/Services/Excel/ExcelWorkbookService.cs#L760-L763) — **VERIFIED**
   - **Concrete input:** A boolean cell (`true`) searched with `query: "true", matchCase: true`. `stored` is `"True"` (`Convert.ToString(bool)`) and `DisplayText` is `"TRUE"`, so lowercase `"true"` (which is what JSON returns in `value`) misses.
   - **Fix:** Format booleans consistently (or document `TRUE`/`FALSE`), or compare `bool` against `"true"`/`"false"` as well.

10. **ACCEPTED-RISK** — [ExcelWorkbookService.cs](file:///C:/Users/marti/AppData/Local/Temp/claude/s/121604048014/scratchpad/wt/src/mcpOffice/Services/Excel/ExcelWorkbookService.cs#L773) — **VERIFIED**
    - **Concrete input:** A text cell > 500 chars with a non-BMP character (emoji, e.g. `😀`) spanning UTF-16 indices 499–500. `text[..MaxFindValueLength]` splits the surrogate pair, emitting an unpaired high surrogate before `"…"`.
    - **Fix:** If `char.IsHighSurrogate(text[MaxFindValueLength - 1])`, slice to `MaxFindValueLength - 1`.

11. **ACCEPTED-RISK** — [WordDocumentService.cs](file:///C:/Users/marti/AppData/Local/Temp/claude/s/121604048014/scratchpad/wt/src/mcpOffice/Services/Word/WordDocumentService.cs#L507-L520) — **ASSUMPTION**
    - **Concrete input:** A Word template where `DifferentFirstPage` or `DifferentOddAndEvenPages` was previously enabled, populated with `{{old_token}}` or text, and later unchecked (Word keeps the inactive header/footer XML part, so `HasHeader(First)` / `HasHeader(Even)` stays `true`). `MailMerge` will throw `merge_field_missing` for an invisible token and `FindReplace` will count invisible replacements.
    - **Fix:** Decide whether inactive headers/footers should be skipped (`type == HeaderFooterType.First && !section.DifferentFirstPage`, `type == HeaderFooterType.Even && !document.DifferentOddAndEvenPages`) or intentionally included and documented.

---

### Answers to Questions 2–6

#### 2. Which cells `excel_find` misses or wrongly reports
- **Dates:** Misses `"yyyy-MM-dd"` when `wholeCell: true` (if `DisplayText` isn't ISO) and falsely matches `"T"` / `"00:00"` on date-only cells because `stored` is always `yyyy-MM-ddTHH:mm:ss` (**Finding 2**). Negative/out-of-range Excel serial dates with a date format display `"#####"` in `DisplayText`, which would match `"#"` queries.
- **Percentages / formatted numbers:** `LoadWorkbook` pins `workbook.Options.Culture = CultureInfo.InvariantCulture`, so `DisplayText` uses `.` decimal and `,` thousands separators (e.g. `"12.50%"`, `"1,250.00"`) and English month names. Searching for a non-English locale display string (e.g. Dutch `"12,50%"`) misses. Invariant-culture percentages (`"12.50%"` and `"0.125"`) work.
- **Error values:** `GetCellValue` returns `value.ToString()` (a `string`), so `cell.DisplayText` is skipped (`value is string`). `#DIV/0!` is proven to work by `FindTests.cs`; other errors (`#REF!`, `#N/A`, `#NAME?`, `#SPILL!`, `#CALC!`, and literal non-formula error cells) rely on `CellValue.ToString()` returning the exact Excel error token (untested).
- **Booleans:** Work when `matchCase: false`; with `matchCase: true`, lowercase `"true"`/`"false"` misses (**Finding 9**). With `wholeCell: false`, substrings like `"als"` match every `FALSE` cell.
- **Merged cells:** Per DevExpress docs for `GetExistingCells()`, the top-left cell of a merged range is included and carries the value (reported at its top-left address, e.g. `"A1"`, not `"A1:C3"`). Non-top-left cells in the merged range have empty `Value` and no formula so they are skipped (untested in `FindTests.cs`).
- **Hidden rows / columns / sheets:** `GetExistingCells()` visits all cells regardless of row/column/sheet visibility (including `VeryHidden` sheets). None are missed; matches don't indicate whether a row/column/sheet is hidden.
- **Very long text:** Searched in full before truncation, so a match past char 500 is found (returned `value` only shows the first 500 chars + `"…"`). Custom text `NumberFormat` (`"ID: "@`) is missed (**Finding 7**); cutting at 500 can split a surrogate pair (**Finding 10**).
- **Formulas (shared / array):** Shared formulas are expanded by DevExpress into per-cell `Formula` (untested). Legacy CSE array formulas and dynamic array (spill) formulas are NOT queried via `HasArrayFormula`/`ArrayFormula`/`HasDynamicArrayFormula`/`DynamicArrayFormula` (**Finding 3**).

#### 3. Can a result exceed ~59 KB at default `maxResults = 100`?
**Yes — VERIFIED (Finding 1).**
- `formula` is completely uncapped (up to 8,192 chars/cell -> up to > 825 KB for 100 hits; even 100 hits with 500-char formulas + values exceed 110 KB).
- Even with `formula: null`, 100 × 500-char text values plus `{"sheet":"...","address":"...","value":"...\u2026","formula":null},` is already ~57.5–59.5 KB for plain ASCII, and immediately exceeds 59 KB with 20+ char sheet names, newlines/quotes, or non-ASCII characters escaped as `\uXXXX` (up to ~307 KB worst-case).

#### 4. Can `ForEachPart` damage a document, change appearance, double-visit, or miss a part?
- **Create empty header/footer:** No — guarded by `section.HasHeader(type)` / `section.HasFooter(type)` before `BeginUpdateHeader`/`BeginUpdateFooter`.
- **Unlink sections:** Does not call `Unlink*` and skips linked sections (`i == 0 || !section.IsHeaderLinkedToPrevious(type)`), so it only updates the owning section (note: link preservation after save/reload is not asserted in tests).
- **Renumber / corrupt notes:** `FindReplace` runs `ReplaceAll` across the full note `SubDocument`, which begins with the note reference mark at offset 0 (**Finding 5**).
- **Visit a part twice:** `HeaderFooterType.Primary` is an alias for `Odd`, so `[Primary, First, Even]` has no duplicates, and linked sections are skipped via `IsHeaderLinkedToPrevious`/`IsFooterLinkedToPrevious`. No double-visit for standard headers/footers/notes/shapes.
- **Miss a part:**
  - **Grouped shapes & drawing canvases:** **YES, missed** — `part.Shapes` does not descend into `GroupItems` or `CanvasItems` (**Finding 4**).
  - **Nested text boxes:** **YES, missed** — `Visit` calls `action(textBox.Document)` instead of recursing `Visit(textBox.Document)` (**Finding 4**).
  - **`.odt` files:** **YES, text boxes/shapes missed (and at risk of being stripped on save)** because DevExpress 26.2 does not support shapes in `.odt` (**Finding 6**). Footnotes/endnotes are supported by DevExpress in `.odt`, though untested here.
  - **Note:** Inactive headers/footers (`HasHeader(First)` when `DifferentFirstPage == false`, etc.) are *included* rather than skipped (**Finding 11**).

#### 5. Does any existing caller get a different result for a document whose tokens or text are only in the body?
- **Document with body only (no headers/footers/notes/shapes):** No. `ForEachPart` executes `action(document)` once; `HashSet<string>` without deletions preserves insertion order identically to `Distinct().ToList()`.
- **Document that has headers/footers/notes/shapes, while the caller's tokens/text are only in the body:**
  - `MailMerge`: Identical unless the template has an inactive/hidden header or footer still containing an unused `{{token}}` (**Finding 11**), or unless `BeginUpdate*`/`EndUpdate*` mutates something on untouched parts (untested for `.odt` and linked sections).
  - `FindReplace`: Identical for literal strings absent from non-body parts, **except**:
    - Searches matching a footnote/endnote's leading reference mark (e.g. `"1"`, `"i"`, `"*"`, `"\d+"`) may now also match/corrupt the note mark (**Finding 5**).
    - Anchored/wildcard regexes (`^`, `$`, `.*`, `\s+`) now also match in headers, footers, notes, and text boxes (inherent to WORD-006's expanded scope).
    - Saving an `.odt` containing shapes/text boxes via DevExpress can drop them (same as before WORD-006, since `Load`/`SaveDocument` didn't change).

#### 6. Every ASSUMPTION the change depends on, and whether a test proves it
- **EXCEL-003 (`excel_find`):**
  1. `GetExistingCells()` covers hidden rows/columns and merged cells (without duplicating merged values) -> **none exists** (hidden sheet is tested in `FindTests.Find_matches_value_display_text_and_formula`; XML cross-check on `Offerte 2026.xlsm` is empirical only).
  2. `cell.HasFormula` / `cell.Formula` accurately covers shared formulas, CSE array formulas, and dynamic array formulas without missing or overcounting -> **none exists**.
  3. `CellValue.ToString()` returns Excel error text for all error types (`#REF!`, `#N/A`, `#NAME?`, `#SPILL!`, literal error cells) -> only `#DIV/0!` via formula is tested (`FindTests.Find_matches_value_display_text_and_formula`); **none exists** for the rest.
  4. `LoadWorkbook` preserves last-saved cached values without recalculating -> **none exists** (`FindTests.WithWorkbook` calls `CalculateFull()` before saving, so stale/UDF cached values aren't tested).
  5. Skipping `DisplayText` for `value is string` never misses visible text -> **none exists** (disproved for custom text `NumberFormat`, **Finding 7**).
  6. `yyyy-MM-ddTHH:mm:ss` satisfies `"dates as yyyy-MM-dd"` and `wholeCell: true` -> **none exists** (disproved, **Finding 2**).
  7. Booleans match under `matchCase: false` and `true` -> **none exists** (disproved for lowercase + `matchCase: true`, **Finding 9**).
  8. 500-char value cap keeps default `maxResults = 100` under ~59 KB -> **none exists** (disproved, **Finding 1**).
  9. `text[..500]` produces valid UTF-16 -> **none exists** (`Find_cuts_a_very_long_text` uses ASCII `'x'` only).
- **WORD-006 (`ForEachPart` / `MailMerge` / `FindReplace`):**
  1. `HasHeader`/`HasFooter` prevents creating empty headers/footers on `BeginUpdate*` -> partially proved for `Primary` on single-section `.docx` by `HeaderFooterTests.FindReplace_leaves_a_document_without_headers_without_headers`; **none exists** for `First`/`Even`, `MailMerge`, multi-section docs, or `.odt`.
  2. Skipping `IsHeaderLinkedToPrevious`/`IsFooterLinkedToPrevious` avoids double-visiting and preserves links after save -> no-double-visit proved for 2-section linked `Primary` header by `HeaderFooterTests.FindReplace_reaches_every_part_once`; **none exists** for link preservation after reload, linked footers, `Even` headers/footers, or 3+ section chains.
  3. `part.Shapes` covers all text boxes (no groups, canvases, or nested text boxes) -> **none exists** (disproved for groups & canvases, **Finding 4**).
  4. `SubDocument.ReplaceAll` on footnotes/endnotes does not corrupt or count the leading reference mark -> **none exists** (**Finding 5**).
  5. `.odt` works for headers, footers, notes, and text boxes -> **none exists** (disproved for text boxes/shapes, **Finding 6**).
  6. `MailMerge` reaches footnotes, endnotes, and text boxes -> **none exists** (`HeaderFooterTests.MailMerge_*` only tests body, Primary header, and Primary footer).
  7. Inactive `First`/`Even` headers/footers should be visited when `DifferentFirstPage`/`DifferentOddAndEvenPages` is `false` -> **none exists**.

BLOCKING: 0, SHOULD-FIX: 6, ACCEPTED-RISK: 5
