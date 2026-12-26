# Round 3 (implementation, PDF-002, the skew rewrite) - decisions

- Reviewer: Gemini through agy, `gemini-4-neon-high`, conversation `ec17a5d4-b2c7-4b24-ae9a-a1746fe1d72a`
- Wall time 364 s, one run
- Tokens: input 61,209 (plus 81,112 cached), output 55,681; cost not priced by the tool

Result: BLOCKING 0, SHOULD-FIX 2, ACCEPTED-RISK 0. Round 2: 1, 2, 3 FIXED; 4, 5 OBSOLETE.

| Finding | Decision | Reasoning | Where |
|---|---|---|---|
| 1 The tie rule picks a wrong small slope on evenly spaced columns, and panels half a row apart look skewed | TAKEN | Only "level" wins a tie now, and a slope whose mirror image fits as well is ignored. Both layouts are tests. | `EstimateSkew_is_not_fooled_by_evenly_spaced_columns`, `EstimateSkew_leaves_a_level_page_with_panels_half_a_row_apart_alone` |
| 2 Quadratic cost on dense pages, inside the lock | TAKEN | At most 800 words, a random sample with a fixed seed (a stride would drop whole columns); the geometry runs outside the lock. | `EstimateSkew_samples_a_very_dense_page` |

Measured after the fixes: 40 real pages at slopes 0, 0.01, 0.026 and -0.05: 160 of 160 within 0.005, slowest 52 ms
(debug build). Random bare tables: four columns always right; two columns, level, 1 of 200 wrong; two columns, skewed, 25
or 45 rows, 15 to 43 % wrong. That last case is stated in the design and the tool asks to check row pairing.

## Fixed after the last review (not reviewed)

The two fixes above, in `OcrGeometry.EstimateSkew` and `OcrReader.Read`.
