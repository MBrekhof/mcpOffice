REVIEW ONLY. Do not change any file, do not run state-changing git, do not start processes or builds. Never open appsettings.Development.json, appsettings.Local.json or DevExpress_License.txt.

WHAT IS REVIEWED: one change to a stdio MCP server for Office files, WORD-004. The diff is docs/reviews/2026-12-26-WORD-004/diff.txt; it equals the working tree of the repository this prompt sits in. Key files: src/mcpOffice/Services/Word/WordReadScope.cs, src/mcpOffice/Services/Word/WordDocumentService.cs (ReadHeadings, ReadAsMarkdown, ReadStructured, RenderMarkdown), src/mcpOffice/Tools/WordTools.cs, tests/mcpOffice.Tests/Word/ReadScopeTests.cs.

DESIGN: word_read_markdown and word_read_structured returned a whole document, which Claude Code refuses above roughly 59 KB (30 KB is known to arrive). Both now take heading, offset and maxChars (default 30,000).
- heading selects a section with its subsections. It matches a heading's text, or the end of its path (Part 2 > Results); a leading "> " anchors the path at the top level. More than one match is refused with the paths listed, never guessed.
- word_read_markdown stays a bare string. A part that does not reach the end closes with a [truncated: ...] line naming the next offset, in characters. It is cut after a paragraph when one fits.
- word_read_structured counts blocks and tables together as items in document order. offset and nextOffset count those. maxChars is measured as serialized JSON. One item is always returned, so a call always makes progress.
- word_convert to .md must still write the whole document.
There are no earlier review rounds.

MEASURED: 736 unit and 24 integration tests pass. On a real 40-page .odt (76,541 characters of Markdown), the level-1 sections joined together equal the whole text.

ACCEPTED FOR NOW, do not report: headers, footers and notes are not in either reader (WORD-008); list items lose their marker (WORD-005); a single table larger than maxChars is returned whole (stated in a comment); every call loads the document again (the server is stateless by design).

SCOPE. Not wanted: style, naming, praise, features deferred to later cards. An empty findings list is the right answer when the change is sound; do not pad.

QUESTIONS
1. There are no earlier findings. Say so and go on.
2. Which document or argument makes a part lose, repeat or reorder content (headings inside tables, nested tables, empty headings, text before the first heading, heading levels that skip, line breaks inside paragraphs)?
3. Can heading silently return the wrong section, or be impossible to select, for a heading that word_get_outline lists?
4. Can CutPoint throw, loop without progress, or return a value outside the text, for any offset between 0 and the text length and any maxChars of at least 1?
5. Does any existing caller get a different result for a document shorter than the default maxChars?
6. Can a result at the default maxChars still be far larger than 30,000 characters, other than through one huge table?
7. Every ASSUMPTION the change depends on: name the test that proves it, or say none exists.

FINDING FORMAT: severity (BLOCKING, SHOULD-FIX or ACCEPTED-RISK), file and line, the concrete input that goes wrong, a fix, and VERIFIED or ASSUMPTION.

Write findings as soon as you have them; be economical with tool calls.

The last line must be exactly: BLOCKING: n, SHOULD-FIX: n, ACCEPTED-RISK: n
