**WORD-004 implementation review, round 1**

By reading only; nothing was built or run. DevExpress behaviour was checked in the installed 26.2 RichEdit source.

## Findings

**1. SHOULD-FIX: the truncation note drops the heading, so following it can return the wrong text without an error. VERIFIED (by reading)**
- **Where:** `src/mcpOffice/Services/Word/WordDocumentService.cs:676-677`. The tool descriptions in `src/mcpOffice/Tools/WordTools.cs` for `word_read_markdown` and `word_read_structured` have the same gap.
- **Input:** `word_read_markdown(path, heading="Part 2")`, where the section is 45,000 characters and starts well into the document. The result ends with something like `Continue with offset=29990, or read one section with heading.`
- **What goes wrong:** the offset counts within the section, but the note doesn't say so. It also presents `heading` as an alternative to `offset`. A caller that follows it literally sends `offset=29990` without `heading` and gets characters 29,990 onward of the whole document. That offset is normally valid there, so nothing fails: the rest of the section is lost and unrelated text takes its place.
- The only correct statement is in the `offset` parameter description ("within the section when heading is given"). `nextOffset` in `word_read_structured` has the same trap.
- **Fix:** when `heading` is set, write `Continue with the same heading and offset={end}.` Keep the current wording for whole-document reads. Say "with the same heading" in both tool descriptions.
- **Test to add:** read a section in parts with `heading` and `offset`, and compare the joined parts with the whole section. No current test combines `heading` with a non-zero `offset`.

**2. ACCEPTED-RISK: a heading whose own text starts with "> " can't be selected by the text the outline gives. VERIFIED (by reading)**
- **Where:** `src/mcpOffice/Services/Word/WordReadScope.cs:35-36`.
- **Input:** a level-1 heading `> 10 mg/l`, queried as `> 10 mg/l`. The query is taken as anchored and compared as ` > 10 mg/l`, while the path is ` > > 10 mg/l`. The result is `heading_not_found`, and the error points back to the outline that supplied the text.
- If a top-level heading `10 mg/l` also exists, that section is returned silently instead.
- `> > 10 mg/l` does work, but nothing tells the caller.
- **Fix:** before reading a leading `> ` as an anchor, look for headings whose normalized text equals the whole query. Use them if there are any, and refuse if there is more than one.

**3. ACCEPTED-RISK: with headings inside a table, structured sections return the whole table each time. VERIFIED (by reading)**
- **Where:** `src/mcpOffice/Services/Word/WordDocumentService.cs:116-124`.
- **Input:** a layout table with heading A in row 1 and heading B in row 5. `heading="A"` and `heading="B"` both return the full table, as does the section before A. Rows of other sections come along unmarked, and joined sections repeat the table.
- Nothing is lost, and the code comment shows the overlap is deliberate. `word_read_markdown` does cut at the heading, so the two readers disagree about the same section.
- **Fix:** state it in the `heading` description of `word_read_structured`, or build only the rows that overlap the section.

**4. ACCEPTED-RISK: a single paragraph can also exceed `maxChars` in the structured reader. VERIFIED (by reading)**
- **Where:** `src/mcpOffice/Services/Word/WordDocumentService.cs:136-144`. The comment names only tables.
- **Input:** one paragraph holding a long pasted SQL script or log with Shift+Enter line breaks, or one with many hundreds of bold/italic switches. Each run repeats its property names, and quotes are escaped to six characters. It is returned whole, whatever its size.
- `word_read_markdown` cuts such a paragraph, so the text stays reachable.
- **Fix:** none needed now. Widen the comment to "one huge table or paragraph".

## Answers to the questions

1. **Earlier findings:** there are none.

2. **Lost, repeated or reordered content:** findings 1 and 3. The other cases hold:
   - **Paragraph right after a table:** kept. `NativeTable.Range` ends exactly where the next paragraph starts.
   - **Nested tables:** they appear in the outer cell's text and as their own item. That was already so.
   - **Empty headings:** both the outline and the sections skip them, so they never end a section.
   - **Text before the first heading:** reachable only without `heading`.
   - **Skipped levels:** `BuildPaths` and the section end handle them correctly.
   - **Line breaks inside a paragraph:** a double break can become a cut point, but nothing is lost.
   - **Cut inside a long paragraph:** `TrimEnd` can drop the space at the cut, so two words may join. I did not file this.

3. **Wrong or unselectable heading:** finding 2 covers both.
   - Headings with identical paths (the same text twice under one parent, or twice at level 1) can't be selected either. They are refused with an explanation, as designed.
   - A query `Open` also matches a heading literally named `File > Open`, because its text contains the separator.
   - Cell marks are not a problem: `GetText` ends a cell paragraph with `\r\n`.

4. **`CutPoint`:** sound for every offset from 0 to the length and every `maxChars` of at least 1.
   - `offset + maxChars` is only computed when it is below the text length, so it can't overflow.
   - The `LastIndexOf` window is exactly `[offset, end-1]`, so a break found there ends at or before `end`.
   - A break exactly at `offset` is ignored, and the hard cut then moves at least one character.
   - The surrogate step either stays above `offset` or moves one character forward, still within the text.

5. **Existing callers, short documents:**
   - **Markdown:** identical.
   - **Structured:** three fields are added. The limit applies to JSON, so a document of roughly 12,000 characters in many short paragraphs can now be truncated. It is flagged with `truncated` and `nextOffset`.
   - **Table order:** tables are now sorted by position instead of collection index. I did not check whether these can differ for nested tables; `index` is still returned.
   - **`word_convert` to `.md`:** still writes everything.

6. **Far above 30,000 characters:** only through finding 4. The note and the document properties add a few hundred characters. The handoff says the client enforces 25,000 tokens rather than characters, so 30,000 characters of Chinese or Japanese Markdown could still be refused. Dutch or English text should not be.

7. **Assumptions and their tests:**

| Assumption | Test |
|---|---|
| Paragraph positions follow document order | `Heading_returns_the_section_...`; the real `.odt` test (passes without checking if the sample is missing) |
| Parts join up to the whole, without a heading | `Markdown_parts_join_up_...`, `Structured_parts_join_up_...` |
| Offsets count within a section | None (finding 1) |
| A paragraph directly after a table is kept | None that asserts it; confirmed in the DevExpress source |
| A heading inside a table, or a nested table, works in both readers | None |
| The SDK serializes with `McpJsonUtilities.DefaultOptions`, so the measured size is the sent size | None. The size test uses the same options, and the integration test doesn't check length |
| 30,000 characters reach Claude Code | None; manual measurement only |
| The new parameters are optional over stdio | The existing integration calls that pass only `path` |
| Conversion to Markdown stays complete | `Convert_to_markdown_still_writes_the_whole_document` |
| The file doesn't change between two part reads | None; follows from the stateless design |

BLOCKING: 0, SHOULD-FIX: 1, ACCEPTED-RISK: 3
