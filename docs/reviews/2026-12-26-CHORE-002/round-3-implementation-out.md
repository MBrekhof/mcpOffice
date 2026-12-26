### 1. Round 2 Findings Status

| Round 2 Finding | Status | Evidence & Test Reality Check |
|---|---|---|
| 1. `EstimateSkew` hallucinates skew from 1–2 short lines; `±1.5°` test proves nothing | **FIXED** *(for the Round 2 defect; new failure modes below)* | Replaced line-endpoint median with pairwise word-centre scoring in [OcrGeometry.cs](file:///C:/Projects/mcpOffice/src/mcpOffice/Services/Pdf/OcrGeometry.cs#L37-L84), called from [OcrReader.cs](file:///C:/Projects/mcpOffice/src/mcpOffice/Services/Pdf/OcrReader.cs#L61-L63). `OcrText_levels_a_skewed_wide_table` ([OcrTests.cs](file:///C:/Projects/mcpOffice/tests/mcpOffice.Tests/Pdf/OcrTests.cs#L80-L99)) is **real and exercises `Deskew`**: 11 RichEdit tabs (~396 pt span) drift ~10.4 pt at `±1.5°`, exceeding `LineGrouper`'s `0.6 * h` (~6.6 pt) tolerance so it genuinely fails without `Deskew`. `EstimateSkew_measures_a_wide_table_without_any_prose` ([L202-L217](file:///C:/Projects/mcpOffice/tests/mcpOffice.Tests/Pdf/OcrTests.cs#L202-L217)) and `EstimateSkew_leaves_a_page_with_little_text_alone` ([L219-L227](file:///C:/Projects/mcpOffice/tests/mcpOffice.Tests/Pdf/OcrTests.cs#L219-L227)) are **real** unit tests (note: the 3-column cases use unequal spacing `[0, 400, 700]`, so they do not exercise equal-spacing aliasing, and the 6-word level case asserts `±0.03` because `EstimateSkew` returns `+0.005`, not `0`). |
| 2. `LooksScanned` decodes full-res without error isolation and leaks truncated pages into `scannedPages` | **FIXED** *(low-res decode declined & accepted in Round 2 decisions)* | [PdfDocumentService.cs](file:///C:/Projects/mcpOffice/src/mcpOffice/Services/Pdf/PdfDocumentService.cs#L84-L103) moves the `LooksScanned` check after the `maxChars` break, so an unreturned page (`remaining == 0`) is neither decoded nor listed. [L464-L479](file:///C:/Projects/mcpOffice/src/mcpOffice/Services/Pdf/PdfDocumentService.cs#L464-L479) wraps `GetImagesInfo` in `try/catch (Exception) { return false; }`. **Test check:** existing `LooksScanned` tests ([OcrTests.cs](file:///C:/Projects/mcpOffice/tests/mcpOffice.Tests/Pdf/OcrTests.cs#L29-L54), [L101-L112](file:///C:/Projects/mcpOffice/tests/mcpOffice.Tests/Pdf/OcrTests.cs#L101-L112)) are real, but **no test** exercises the `maxChars` truncation boundary or the `catch` path. *(Minor edge case: if a scanned page with a stamped footer straddles `maxChars` with `remaining > 0`, it is returned partially and skipped by `LooksScanned`.)* |
| 3. `pdf_ocr_text` description omits `≤`/`≥`/exponents and overstates guarantees | **FIXED** | [PdfTools.cs](file:///C:/Projects/mcpOffice/src/mcpOffice/Tools/PdfTools.cs#L27-L36), [usage.md](file:///C:/Projects/mcpOffice/docs/usage.md#L140), and [2026-12-26-mcpoffice-pdf-ocr-design.md](file:///C:/Projects/mcpOffice/docs/plans/2026-12-26-mcpoffice-pdf-ocr-design.md#L44-L53) now list `≤, ≥, ², ³, ×, µ, ±, ö, ó, á, ñ` with examples (`10³ -> 103`, `≤ 0,5 -> S0,5`), warn to verify row pairing via `pdf_render_page`, allow mixed text+image-table pages, and state the ~5° tilt and single-direction limits. (Documentation-only change; no test expected.) |
| 4. `.txt` UTF-8 encoding pin missing | **OBSOLETE** | Lives in commit `3a52c6e` on the base branch; accepted/excluded from this review. |
| 5. `Directory.Build.props` disables RID folder on Debug self-contained publish | **OBSOLETE** | Accepted in Round 2 decisions; unchanged and excluded from this review. |

---

### 2. Realistic Lab Report Pages Where `EstimateSkew` Moves a Value to Another Row

Both concrete layouts below are **not** bare 2-column tables (one has 3 columns, the other has 4+3 columns on a level `0°` page) and fail on exact arithmetic:

1. **Multi-sample / multi-point 3-column table with equal column spacing, skewed `2.0°` (`+0.035`) or `3.4°` (`+0.060`):**
   - **Positions (150 dpi A4):** 45 rows (`r = 0..44`), row pitch `R = 21 px`, word height `h = 14 px` (`tolerance = 7 px`). Three equally spaced columns (e.g., `Parameter | Monster 1 | Monster 2`) at `CentreX = 120, 470, 820` (`ΔX = 350 px`, so `R / ΔX = 0.060`), `CentreY(r, c) = 100 + 21r + 0.035 * CentreX(c)`.
   - **What `EstimateSkew` computes:** `Fit(+0.035) = 135 * 7 = 945.0`. At the opposite-sign alias `s = -0.025` (where `0.035 - (-0.025) = 0.060 = R / ΔX`), `Δc = 1` pairs match `Δr = -1` (`2 * 44 = 88` pairs, `miss = 0`) and `Δc = 2` pairs match `Δr = -2` (`43` pairs, `miss = 0`), giving `Fit(-0.025) = 131 * 7 = 917.0 >= 945.0 * 0.97 (916.65)`. Because `|-0.025| < |+0.035|`, `MinBy(Math.Abs)` returns **`-0.025`**, flipping the sign of the skew.
   - **Row corruption:** After `Deskew(box, -0.025)`, residual slope is `+0.060`: column 1 (`470`) shifts by `+21 px` (1 full row) and column 2 (`820`) shifts by `+42 px` (2 full rows), so `LineGrouper` pairs `(Col0[r+2], Col1[r+1], Col2[r])` on one line. (At true skew `+0.060`, `Fit(0) = 917.0 >= 916.65`, so it returns `0` with the same 1-row and 2-row shift.)

2. **Level (`0°`) page with two side-by-side panels/subtables vertically offset by half a row above a full-width 3-column results table:**
   - **Positions (150 dpi A4):** All words `h = 16 px` (`tolerance = 8 px`; `LineGrouper` tolerance `0.6 * 16 = 9.6 px`), true slope `0`.
     - Top side-by-side panels (20 rows, `R = 24 px`): Left subtable at `CentreX = 120, 270`, `CentreY = 200 + 24r`; Right subtable at `CentreX = 670, 820`, `CentreY = 212 + 24r` (12 px lower, e.g., extra header line or padding in the right box).
     - Bottom full-width 3-column results table (8 rows, `R = 24 px`): `Parameter` at `CentreX = 120`, `Resultaat` at `720`, `Eenheid` at `900`, `CentreY = 850 + 24r`.
   - **What `EstimateSkew` computes:** At true slope `0`, cross-panel pairs have `|dy| >= 12 > 8` (`0` fit), so `Fit(0) = (20 + 20 + 24) * 8 = 512.0`. At `s = +0.022`, cross-panel pairs (`dx = 400, 550, 700`) align with `dy = +12`: `Fit(+0.022) = 188.0 + 316.0 + 96.0 + 92.0 + 32.32 + 8.12 = 732.44` (`best * 0.97 = 710.47`). `Fit(+0.020) = 715.20 >= 710.47` while `Fit(+0.019) = 706.64 < 710.47`, so `EstimateSkew` returns **`+0.020`** on a level page.
   - **Row corruption:** After `Deskew(box, +0.020)` on the bottom table, `Parameter(r)` moves to `847.6 + 24r`, `Eenheid(r+1)` to `856.0 + 24r` (diff `8.4 <= 9.6`), and `Resultaat(r+1)` to `859.6 + 24r` (diff from running average `851.8` is `7.8 <= 9.6`). `LineGrouper` merges **`Parameter(r) Resultaat(r+1) Eenheid(r+1)`** for every row `r = 0..6`. (A similar level-page corruption occurs when vertically-centered 2-line wrapped rows outvote single-line rows on the same page.)

---

### 3. Edge Cases in `EstimateSkew` and `Deskew`

- **Zero-height boxes:** Safe. If at least half the boxes have `Height <= 0`, `tolerance <= 0`, so `miss < tolerance` in [OcrGeometry.cs](file:///C:/Projects/mcpOffice/src/mcpOffice/Services/Pdf/OcrGeometry.cs#L65) is always false, `Fit` returns `0.0` for all 201 slopes, `best = 0.0`, and `MinBy(Math.Abs)` returns `0.0`. `Deskew` does not read `Height`. (No crash or `NaN`; degrades to no deskewing.)
- **One word (or zero words):** Safe. `words.Count < 2` returns `0` immediately ([L37-L40](file:///C:/Projects/mcpOffice/src/mcpOffice/Services/Pdf/OcrGeometry.cs#L37-L40)); `Deskew(box, 0)` is identity.
- **Identical positions:**
  - All boxes at identical positions: every pair has `dx = 0, dy = 0`, adds a constant `tolerance` to every slope, all 201 slopes tie at `best`, and `MinBy(Math.Abs)` returns `0`.
  - Partial identical/coincident boxes alongside skewed text: `dx = 0` pairs are not filtered out, so they add a constant pedestal to every slope, diluting `Fit(0) / best` toward `Tie = 0.97` and biasing skewed pages toward `0` (minor in normal OCR, but unnecessary work).
- **A page with thousands of words:** **Misbehaves (quadratic CPU & memory cliff — Finding 2).** [OcrGeometry.cs](file:///C:/Projects/mcpOffice/src/mcpOffice/Services/Pdf/OcrGeometry.cs#L43-L78) checks all `N*(N-1)/2` pairs, stores surviving pairs in `List<(double, double)>`, and scans all surviving pairs 201 times — inside `OcrReader.Gate` ([OcrReader.cs](file:///C:/Projects/mcpOffice/src/mcpOffice/Services/Pdf/OcrReader.cs#L30-L35)). At `N = 5,000` (landscape/A3 datasheet allowed by `OcrMaxPixels = 4096`), ~12% survive (`~1.5M` pairs, ~24–32 MB, `301M` loop iterations -> multi-second stall per page). At `N = 10,000`, `~6M` pairs (~128 MB, `1.2B` iterations); in the worst case (narrow band or identical positions), `50M` pairs (~1 GB list on top of ONNX's ~1 GB).
- **A page turned 90 degrees:**
  - Through `OcrReader.Arrange` when `DetectPageOrientation` detects `90°`/`270°`: `Upright` rotates boxes upright before `EstimateSkew` and `Deskew` run, so they behave identically to a `0°` page (including `90° ± skew`).
  - If `EstimateSkew` is called directly on non-uprighted 90°-turned boxes (or if `DetectPageOrientation` misdetects a 90° page as `0°`): `w.Height` is the word's character-length (~60–120 px) instead of font height, inflating `tolerance` to ~30–60 px so unrelated words across vertical columns pass the pair filter and `EstimateSkew` returns an arbitrary slope in `[-0.1, +0.1]`. (However, `LineGrouper` already cannot read un-uprighted 90° text.)
  - `Deskew` can produce negative `Y` for top-right boxes when `slope > 0`; verified safe in [LineGrouper.cs](file:///C:/Projects/mcpOffice/src/mcpOffice/Services/Pdf/LineGrouper.cs#L29-L63) and [LayoutTextRenderer.cs](file:///C:/Projects/mcpOffice/src/mcpOffice/Services/Pdf/LayoutTextRenderer.cs#L76-L86) because both sort/difference relative `Y`.

---

### 4. Assumptions This Change Depends On

| # | Assumption | Proving Test |
|---|---|---|
| 1 | Pairwise word-centre voting recovers skew within `±0.004` on wide 2-column and unequally-spaced 3-column tables without prose | `EstimateSkew_measures_a_wide_table_without_any_prose` ([OcrTests.cs](file:///C:/Projects/mcpOffice/tests/mcpOffice.Tests/Pdf/OcrTests.cs#L202-L217)) |
| 2 | Full `OcrReader` + `EstimateSkew` + `Deskew` + `LineGrouper` pipeline levels a wide `±1.5°` skewed table that fails without `Deskew` | `OcrText_levels_a_skewed_wide_table` ([OcrTests.cs](file:///C:/Projects/mcpOffice/tests/mcpOffice.Tests/Pdf/OcrTests.cs#L80-L99)) |
| 3 | `EstimateSkew` returns `0` for `< 2` words and stays within `±0.03` on 6 jittered level words | `EstimateSkew_leaves_a_page_with_little_text_alone` ([OcrTests.cs](file:///C:/Projects/mcpOffice/tests/mcpOffice.Tests/Pdf/OcrTests.cs#L219-L227)) |
| 4 | Equally-spaced 3+ column tables, offset side-by-side panels, and mixed vertically-centered wrapped/single-line tables do not produce a wrong slope that shifts rows | **None exists** *(disproven — see Finding 1)* |
| 5 | Zero-height boxes and identical-position boxes do not crash or return `NaN` from `EstimateSkew` / `Deskew` | **None exists** |
| 6 | Pages with thousands of words do not cause excessive CPU time, memory growth, or lock contention on `OcrReader.Gate` | **None exists** *(see Finding 2)* |
| 7 | Combined 90°/180°/270° rotation plus small skew (e.g., `91.5°`) is straightened by `Upright` followed by `EstimateSkew` + `Deskew` | **None exists** (`OcrTests` tests exact `90`/`180`/`270` separately from `±1.5`) |
| 8 | Negative deskewed `Y` values (top-right words at positive slope) and uncorrected `X` shear do not break `LineGrouper` or `LayoutTextRenderer` | **None exists** explicitly (partially exercised at `1.5°` by `OcrText_levels_a_skewed_wide_table`) |
| 9 | `ReadText` does not call `LooksScanned` or populate `scannedPages` for pages omitted by `maxChars` truncation | **None exists** |
| 10 | `LooksScanned` returns `false` instead of failing `ReadText` when `GetImagesInfo` throws on an undecodable image | **None exists** |

---

### Findings

#### 1. **SHOULD-FIX** — `OcrGeometry.EstimateSkew` can flip the sign on evenly-spaced 3+ column skewed tables and invent skew on level pages with vertically offset side-by-side panels
- **File:** [OcrGeometry.cs](file:///C:/Projects/mcpOffice/src/mcpOffice/Services/Pdf/OcrGeometry.cs#L37-L80)
- **Concrete input:**
  1. *Evenly-spaced 3-column skewed table:* 45 rows, `R = 21 px`, `h = 14 px`, `CentreX = 120, 470, 820`, `CentreY = 100 + 21r + 0.035 * CentreX` (`2.0°` skew). `Fit(+0.035) = 945.0`, `Fit(-0.025) = 917.0 >= 945.0 * 0.97 (916.65)`. Because `Tie` selects the smallest `|Slope|` across all slopes rather than only preferring `0`, `EstimateSkew` returns `-0.025` instead of `+0.035`, doubling residual skew to `+0.060` and shifting column 1 by 1 row and column 2 by 2 rows.
  2. *Level (`0°`) page with offset side-by-side panels + results table:* Top 20 rows (`R = 24 px`, `h = 16 px`) at `CentreX = 120, 270` (`y = 200 + 24r`) and `CentreX = 670, 820` (`y = 212 + 24r`); bottom 8-row 3-column results table at `CentreX = 120, 720, 900` (`y = 850 + 24r`). `Fit(0) = 512.0`, `Fit(+0.022) = 732.44`, `Fit(+0.020) = 715.20 >= 710.47` -> `EstimateSkew` returns `+0.020`, shifting every bottom-table row so `LineGrouper` pairs `Parameter(r)` with `Resultaat(r+1)` and `Eenheid(r+1)`.
- **Fix:** (a) Change the level tie-break so it only returns `0` when `Fit(0) >= best * Tie` (or picks the smallest `|Slope|` only within the contiguous plateau around `bestSlope`), so a smaller-magnitude opposite-sign alias cannot steal the peak from `+0.035`. (b) Detect symmetric/bimodal ambiguity (e.g., if `Fit(-bestSlope) >= 0.90 * best` for `|bestSlope| >= 0.008`, as occurs for half-row offset panels and vertically-centered wrapped cells) and return `0`. Add regression tests for both layouts.
- **Basis:** VERIFIED

#### 2. **SHOULD-FIX** — `OcrGeometry.EstimateSkew` scales as `O(N^2)` pairs × 201 slopes with no word cap, inside `OcrReader.Gate`
- **File:** [OcrGeometry.cs](file:///C:/Projects/mcpOffice/src/mcpOffice/Services/Pdf/OcrGeometry.cs#L43-L78), [OcrReader.cs](file:///C:/Projects/mcpOffice/src/mcpOffice/Services/Pdf/OcrReader.cs#L30-L35)
- **Concrete input:** A dense scanned datasheet or A3/landscape multi-column table (permitted up to `OcrMaxPixels = 4096`) yielding `5,000–10,000` OCR words: checks `12.5M–50M` pairs, stores `~1.5M–6M` surviving pairs (~24–128 MB; up to `50M` / ~1 GB if words cluster in a narrow horizontal band), and runs `300M–1.2B` `Fit` iterations — stalling for several to tens of seconds per page while holding `OcrReader.Gate` and blocking concurrent OCR calls.
- **Fix:** Deterministically cap the words fed to the pair loop (e.g., stride-sample `words` down to at most `~500` words, bounding total pairs to `<= 125,000` and runtime to a few milliseconds), skip uninformative `|dx| < tolerance` pairs, and run `EstimateSkew`/`Deskew` outside `lock (Gate)` once `TextFragments` is extracted.
- **Basis:** VERIFIED

BLOCKING: 0, SHOULD-FIX: 2, ACCEPTED-RISK: 0
