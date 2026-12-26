# WORD-004, round 1 (implementation): decisions

- **Reviewer:** in-session Anthropic subagent on the session model (Claude Opus 5.6), fresh context. Vibe's allowance is used up until 2027-01-01.
- **Wall time:** 184 s, 15 tool calls. **Tokens:** 164,135 in total; the tool gives no split and no price.
- **Counts:** 0/1/3 (blocking / should-fix / accepted-risk). No earlier rounds.

| Finding | Decision | Reasoning | Where |
|---|---|---|---|
| 1. The truncation note names `offset` but not that `heading` must be repeated | TAKEN | Confirmed: following the note literally returns text from elsewhere in the document, without an error. The note and both tool descriptions now say "the same heading". | `Section_parts_join_up_and_the_note_says_to_repeat_the_heading` (failed before the fix) |
| 2. A heading whose own text starts with `> ` is read as an anchored path | TAKEN | One extra condition: a heading with exactly that text wins. | `Heading_that_itself_starts_with_the_anchor_is_found_by_its_text` (failed before the fix) |
| 3. With headings inside a table, a structured section returns the whole table | ACCEPTED-RISK | Deliberate: nothing is lost, and `index` identifies the repeated table. | Comment in `ReadStructured` |
| 4. One huge paragraph can also exceed `maxChars` in the structured reader | ACCEPTED-RISK | Markdown does cut such a paragraph, so its text stays reachable. The comment now names paragraphs too. | Comment in `ReadStructured` |

## Assumptions

- **Offsets count within a section:** had no test, now covered by the test for finding 1.
- **A paragraph right after a table is kept:** had no assertion, now in `Structured_parts_join_up_to_the_whole_document_with_tables_in_their_own_section`.
- **30,000 characters reach Claude Code:** measured on 2026-12-26 with `pdf_read_text maxChars=30000` on a Dutch report, which arrived whole. No test can cover this. Chinese or Japanese text uses more tokens per character and was not measured.

## Fixed after the last review

Findings 1 and 2, in the same commit as the feature. A caller sees two differences: the wording of the `[truncated: ...]` line when `heading` was given, and that a heading beginning with `> ` can be selected by its text.
