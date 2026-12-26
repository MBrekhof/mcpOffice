# Round 1 (implementation, EXCEL-003 and WORD-006) - decisions

- Reviewer: Gemini through agy, `gemini-4-neon-high`, conversation `29fc1b3e-23e3-456c-b683-97e0e7535cb4`
- Wall time 331 s, one run
- Tokens: input 230,349 (plus 1,557,639 cached), output 38,532; cost not priced by the tool

Result: BLOCKING 0, SHOULD-FIX 6, ACCEPTED-RISK 5. No earlier rounds.

| Finding | Decision | Reasoning | Where |
|---|---|---|---|
| 1 100 matches can exceed the client's 59 KB | TAKEN-DIFFERENTLY | Texts and formulas are both cut at 200 characters. No byte budget: only 100 maximal hits full of escaped characters would still pass the limit, and `maxResults` is there. | `Find_cuts_long_texts_and_formulas` |
| 2 A date matches "T" and "00:00", and not as a whole cell | TAKEN | Reproduced. | `Find_options_narrow_the_search` |
| 3 Array formulas may be missed | REJECTED | Tested: a legacy array formula is found on each of its cells. Dynamic arrays not tested. | `Find_matches_array_formulas_and_custom_text_formats` |
| 4 Grouped and nested text boxes are missed | TAKEN | `Shapes.Flatten()` and recursion. No test: a group cannot be built simply in a fixture. | `WordDocumentService.ForEachPart` |
| 5 A replace can destroy the number of a note | TAKEN | Reproduced for wildcard patterns; digits do not match an automatic number. The number is now outside the range. | `FindReplace_keeps_the_number_of_a_footnote` |
| 6 Text boxes in `.odt` are not supported | TAKEN | Said in both descriptions. Headers and footers in `.odt` do work. | `MailMerge_fills_a_header_in_an_odt` |
| 7 Custom text format is missed | TAKEN | The display text is now always compared. | `Find_matches_array_formulas_and_custom_text_formats` |
| 8 Whole-cell query with spaces around it | REJECTED | Contrived. | - |
| 9 `true` with matchCase | REJECTED | Contrived; works without `matchCase`, the default. | - |
| 10 Cut in the middle of an emoji | ACCEPTED-RISK | One wrong character at the cut. | - |
| 11 A switched-off first-page header fails a merge | TAKEN | It would have broken templates that merge today. | `MailMerge_ignores_a_first_page_header_that_is_switched_off` |

## Fixed after the last review (not reviewed)

`ForEachPart` got the note range, `Flatten`, and the switched-off and linked header rules
(`FindReplace_reaches_a_first_page_header_that_only_a_later_linked_section_shows`); `Find` got the new date text and the 200 character cut.
