# Round 2 (implementation, PDF-002) - decisions

- Reviewer: Gemini through agy, `gemini-4-neon-high`, conversation `cbcfea90-3691-40b4-9f6c-f76fe904723a`
- Wall time 315 s, one run
- Tokens: input 115,671 (plus 750,856 cached), output 41,157; cost not priced by the tool

Result: BLOCKING 1, SHOULD-FIX 3, ACCEPTED-RISK 1. Round 1: 1-6 FIXED (2 partially), 7 OBSOLETE / FIXED, 8 reported NOT FIXED (see finding 4).

| Finding | Decision | Reasoning | Where |
|---|---|---|---|
| 1 Skew estimate from a few short lines moves values to another row; the 1.5 degree test proves nothing | TAKEN-DIFFERENTLY | Reproduced: with deskewing off, the old test still passed, and a wide table paired `Lood` with `12,4`. The proposed thresholds were built and failed at +1.5 degrees, because the library's lines split rows at every column and mix two of them. Replaced by a fit over word positions. | `OcrGeometry.EstimateSkew`; `OcrText_levels_a_skewed_wide_table` (fails without `Deskew`), `EstimateSkew_measures_a_wide_table_without_any_prose` |
| 2 `LooksScanned`: decode cost, no error isolation, lists a page that is not returned | TAKEN, except the low-resolution decode | Check moved behind the `maxChars` break; a decode failure now means "not a scan". Cost measured: about 40 ms per 300 dpi page, only for pages with little text. | `PdfDocumentService.ReadText`, `LooksScanned` |
| 3 Description omits missing characters and overstates | TAKEN | Reproduced: `10³` came back as `103`, `≤ 0,5` as `S0,5`, `m³` as `m3`. | `PdfTools.PdfOcrText`, usage.md, design doc |
| 4 `.txt` encoding pin is missing | REJECTED | It is on the upgrade branch this one stacks on, commit `3a52c6e`; the reviewer read a tree from before the rebase. | `Convert_to_txt_is_utf8_without_bom` |
| 5 A Debug self-contained publish writes into `bin\Debug` | ACCEPTED-RISK | The deploy recipe publishes Release; a rebuild repairs it. | - |

Assumptions without a test, accepted: strip-encoded scans, `/Rotate` metadata, the 4,096 pixel cap, telemetry switch, recovery after a failed recognition.
