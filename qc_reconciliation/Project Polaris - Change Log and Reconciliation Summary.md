# Project Polaris: Change Log and Reconciliation Summary

Files reviewed (from GitHub issue #3 on OmPanda19/Byju-s-M-A-Deal, not the older copies on the repo branches):
- Word: `Byjus_WhiteHatJr_M&A_Research_Report.docx` (26 pages)
- Excel: `Byju's_WhiteHatJr_M&A_Model.xlsx` (20 tabs plus hidden ENGINE, 1,975 formulas)

Deliverable: `Project Polaris - Corrected Pages.docx` (16 pages: the pages below, in the original order).

How the Excel was checked: every formula was read, and cached values were not trusted on their own. I rebuilt the three DCF scenarios, the synergy bridges and the sensitivity grids outside Excel from the input cells, and they tie to the cached values except where an Excel error is listed in Part C.

Page numbers are the original Word pagination. A LibreOffice render of your original also gives 26 pages with the same section start pages, so the numbers are reliable.

Basis used throughout: transaction EV = $300m consideration − $15m net cash = **$285m** (`02_Transaction!C12`). Consideration multiples (÷$300m) are shown separately from EV multiples.

---

## Part A. Change log

Each entry lists: original page, section, original, corrected, reason, Excel reference, and what to change manually. Where a figure is replaced by a chart, you must replace the picture as well. The new pictures are in the corrected docx.

### Page 1: Cover
**A1. Figure 1 (KPI strip picture)**
- Original: cards showed "Synergy NPV $221m" and "Base IRR ~25% > 18% WACC"; "Target age at exit".
- Corrected: "Synergy NPV $137m (UFCF basis)" and "Headroom $105m vs $285m entry EV"; "Target age at sale".
- Reason: $221m matches no calculation in the workbook. The UFCF-based Base synergy NPV is $137.49m. The IRR is not reportable (see A11). "At sale" follows `01_Cover!B17`.
- Excel: `14_Synergy Model!C84` (137.486); `15_Return Analysis!C15` (104.52).
- Manual: replace the picture with the one in the corrected file.

### Page 3: 1. Executive Summary
**A2. Recommendation box, second paragraph**
- Original: "...value-accretive once revenue cross-sell and marketing-efficiency synergies are captured."
- Corrected: "...once cross-sell, geographic, technology and shared-services synergies are captured."
- Reason: the model sets marketing-efficiency capture to 0% in every year, so no marketing synergy is in any value.
- Excel: `14_Synergy Model!C16:L16` (all 0), `C17:L17` (all 0).
- Manual: replace the phrase.

**A3. Figure 2 (picture and caption)**
- Original: bars 2x, 4.6x, 136x labelled "EV /"; caption "At $300m, the implied multiple is 2.0x ... ~4.6x".
- Corrected: bars 1.9x, 4.4x, ~130x; caption "At the $285m transaction EV ($300m consideration less ~$15m net cash), the implied multiple is 1.9x the claimed run-rate but ~4.4x FY21A recognised revenue".
- Reason: the old bars divided the $300m consideration, but were labelled EV. EV multiples use $285m: 285/150 = 1.9x, 285/64.7 = 4.40x, 285/2.2 = 129.5x.
- Excel: `02_Transaction!E15`, `E17`, `E16`.
- Manual: replace the caption text and the picture.

### Page 4: 1.3 Valuation summary and 1.4 Key findings
**A4. Table 1, DCF standalone Low:** `-$302.4m` → `-$302.5m`.
- Reason: Bear EV changes after fixing the terminal discounting error in `ENGINE!O7` (Part C, E5).
- Excel: recomputed Bear blended EV = −302.53 (cached −302.44).

**A5. Table 1, DCF standalone High:** `$1829.1m` → `$1,762.2m`.
- Reason: `ENGINE!P59` discounts the Bull exit-multiple terminal value with the FY30 mid-year factor (L78, 9.15 years) instead of the terminal period (`11_DCF!C34`, 9.65 years) used in every other scenario. Corrected Bull exit EV is 2,155.3 (cached 2,289.0). Bull blended = (1,369.1 + 2,155.3)/2 = 1,762.2.
- Excel: `ENGINE!O59`, `P59`, `O60`.

**A6. Table 1, sensitivity Mid:** `$389.9` → `$389.9m` (missing "m" only; figure matches `16_Sensitivity Analysis!C24`).

**A7. Table 1, Blended central value:** `$392.04m` → `$392.6m`.
- Reason: the old figure averaged five mid-points, which counts the DCF twice (standalone DCF and the sensitivity grid). The model averages four methods (`18_Valuation Summary!D11`): DCF standalone 252.03, comps 417.96, precedents 510.84 and synergy-adjusted 389.52, giving 392.59. The model's own D10 uses 75% of the synergy NPV, which conflicts with Base DCF EV plus Base synergy NPV (Part C, E2); I used the full Base figure.
- Excel: `ENGINE!O34`, `12_Public Comp!D21`, `13_Precedent Transaction!D21`, `14_Synergy Model!C84`.

**A8. Table 1, last row:** "Purchase price | $300m" → "Transaction EV (net of ~$15m cash) | $285m".
- Reason: every other row in the table is EV, so the comparison line must be EV.
- Excel: `02_Transaction!C12`.

**A9. Table 1 caption:** "The $300m price sits ~26% below the blended central value" → "The $285m transaction EV sits ~27% below...".
- Reason: 285 / 392.59 − 1 = −27.4% (on EV basis). The old 26% used $300m against an EV-based central value.

**A10. Figure 3 (football field picture):** DCF standalone bar changed to −302.5 to 1,762.2; the other bars, the $285m line and the 389.5 synergy-adjusted point already matched the model. The caption is unchanged.

**A11. 1.4 "Returns" bullet**
- Original: "Base IRR ~25% (>18% WACC), MOIC ~6.5x; Bull ~40% / ~19x; Bear ~−0.4% / ~0.97x (value-destructive)."
- Corrected: "IRR and MOIC are not reported (the model's return cash flows omit the FY2030 exit value). Base strategic value of ~$390m is ~$105m above the $285m entry EV; Bear standalone EV is negative."
- Reason: the workbook's IRR and MOIC ranges stop at column M and exclude the exit value in column N. Base IRR as built is 6.8% and MOIC 1.55x; neither matches the report. See Part C, E4 and the open decision U1.
- Excel: `15_Return Analysis!P6:Q8`, `N6:N8`.

**A12. 1.4 "Risk" bullet:** "works in Base/Bull" → "works in the Base case".
- Reason: no supportable Bull synergy-adjusted figure exists (U2).

### Page 5: 2.2 Deal structure
**A13. Table 2, "Net cash / debt at target"**
- Original: "~$15m net cash (estimated; EV ≈ equity)". Corrected: "~$15m net cash (estimated); implied EV ≈ $285m".
- Reason: the model's EV is $285m, not equal to the equity price.
- Excel: `02_Transaction!C11:C12`.

### Page 6: 2.3 Implied multiples box
**A14.**
- Original: "at the $300m price: EV / run-rate 2.0x; EV / FY21A 4.6x; EV / FY20A ~136x".
- Corrected: "at the $285m transaction EV: 1.9x (consideration / run-rate: 2.0x); 4.4x (consideration / revenue: 4.6x); ~130x (consideration / revenue: ~136x)".
- Reason: separates EV from consideration multiples.
- Excel: `02_Transaction!E15:E17`.

### Page 11: 5.2 Unit economics
**A15. Table 7, "LTV / CAC at maturity"**: ">1.0x" → "~5.0x".
- Reason: the model gives 450 / 90 = 5.0x. ">1.0x" is true but understates the model result.
- Excel: `08_Operating Drivers!C27`.

### Pages 12 and 13: 6. Strategic Rationale
**A16. Figure 8 (picture and caption)**
- Original: donut with Cross-sell $85m, Geographic $64m, Marketing $53m, Technology $37m, Shared $25m, centre $221m; caption "Marketing-efficiency and revenue cross-sell dominate".
- Corrected: Cross-sell $90m, Geographic $68m, Technology $39m, Shared $27m (pre-tax EBITDA basis, PV at 18%), centre $137m (UFCF NPV); caption "Marketing efficiency is not modelled".
- Reason: marketing capture is 0% in the model. Source split is the PV of rows 12, 13, 18, 19 weighted by the row 26 discount factors.
- Excel: `14_Synergy Model!C12:L13`, `C18:L19`, `C26:L26`; centre `C84`.

**A17. Page 13, "Brand synergies" bullet:** "...lower WhiteHat's CAC — the single largest value lever." → "...CAC (not included in the modelled synergies)."
- Reason: the model assigns no value to this lever, so it cannot be the largest.

### Page 17: 9.1 DCF
**A18. Figure 11 (picture and caption)**
- Caption: "the price sits above the Base blended midpoint of ~$265m" → "the $285m EV sits above the Base blended midpoint (~$252m)". Chart now shows $285m line and corrected values.

**A19. Table 10 (all scenarios)**

| | Original | Corrected | Excel / reason |
|---|---|---|---|
| Bear perpetuity | ($288m) | ($308m) | −307.57 after fixing `ENGINE!O7` (discount at C34, not L26) |
| Bear exit | ($277m) | ($297m) | `ENGINE!P7` = −297.49 |
| Bear blended | ($283m) → floored to $0 | ($303m) | −302.53; the model has no floor, and Table 1 already shows a negative |
| Base perpetuity | $130m | $120m | `11_DCF!C42` 120.31 |
| Base exit | $400m | $384m | `11_DCF!C43` 383.75 |
| Base blended | $265m | $252m | `11_DCF!C44` 252.03 (Table 1 already said $252m) |
| Bull perpetuity | $1,377m | $1,369m | `ENGINE!O59` 1,369.14 |
| Bull exit | $2,180m | $2,155m | `ENGINE!P59` corrected 2,155.32 |
| Bull blended | $1,779m | $1,762m | 1,762.23 |

**A20. Figure 12 (picture and caption)**
- Both heat maps replaced with the live grids (for example 18% / 5.5% = 120; 18% / 14x = 384; 22% / 4% = −2). The old maps showed 130 / 400 / 8 and similar.
- Caption "~$8m–$800m" → "approximately −$2m to $781m".
- Excel: `16_Sensitivity Analysis!C7:G11`, `C15:G19`, `C22:C23`.

### Page 18: 9.2 Trading comparables
**A21. Table 11, Pluralsight "Why included":** "Dec-20 take-private" → adds "post-dates the Aug-20 announcement, excluded from the statistics".
- Reason: a December 2020 deal cannot inform an August 2020 transaction. The model already excludes it from the median and mean (`12_Public Comp!G13:G16` use rows 6–11).

**A22. Text below Table 11:** "The $300m price sits at the lower end..." → "The $285m transaction EV sits at the lower end...".
- Reason: the implied values are EV, so compare with EV. Comps low $278.6m vs EV $285m is still the lower end.
- Excel: `12_Public Comp!C21:E22`.

### Page 19: 9.3 Precedent transactions
**A23. Table 12, Pluralsight Note:** same post-announcement note as A21 (`13_Precedent Transaction!G13:G16` exclude row 12).

**A24. Text below Table 12:** "the $300m price equals just 2.0x" → "the $285m transaction EV equals just 1.9x".

### Page 20: 10. Synergy Valuation
**A25. Section intro:** "quantified on an EBITDA basis... discounted at the model WACC" → "quantified as incremental EBITDA ... converted to free cash flow after tax, capex and working capital, discounted at the model WACC, with no terminal value".
- Reason: the Base value uses the UFCF bridge, not EBITDA. The EBITDA-basis NPV ($178.5m, `C30`) would treat EBITDA as cash.

**A26. Figure 14 (waterfall picture and caption)**
- Original: +85, +64, +53, +37, +25, −42, net $221m; "marketing-efficiency is the largest".
- Corrected: Cross-sell +90, Geographic +68, Marketing 0, Technology +39, Shared +27, Integration −45, Tax/capex/NWC −41, Net **$137m**.
- Reason: the bars are PVs of the EBITDA-basis rows (sum 178.5). The extra bar bridges to the UFCF NPV: tax −41.1, capex −5.0, NWC +5.1 = −41.0, giving 137.49.
- Excel: `14_Synergy Model!C27:L27`, rows 73, 76, 78 × row 82 discount factors, `C84`.

**A27. 10.2 "Marketing efficiency" bullet:** "capture 5%→12% of WhiteHat S&M ... largest, most defensible lever" → "not modelled; capture is set at 0% of WhiteHat S&M; any CAC savings ... would be upside".
- Excel: `14_Synergy Model!C16:L16`.

**A28. Table 13**

| Row | Original | Corrected | Excel |
|---|---|---|---|
| NPV of net synergies | ~$221m | ~$137m (free-cash-flow basis) | `C84` 137.486 |
| Peak run-rate synergy | ~$100m+ | ~$108m (EBITDA basis) | `C31` 107.5 |
| Maximum EV justified | ~$486m "consideration" | ~$390m | `15_Return Analysis!C14` 389.52. The old term "consideration" was wrong; this is an EV |
| Headroom | ~$186m vs $300m | ~$105m vs $285m entry EV | `15_Return Analysis!C15` 104.52 |

### Page 21: 11. Returns Analysis
**A29. Section intro:** now states entry at $285m EV, defines value created, and says IRR and MOIC are not reported because the model's return cash flows exclude the FY2030 exit value.

**A30. Figure 15 and caption:** IRR / MOIC bars (24.7%, 40%, 6.5x, 19.1x) replaced with the Base value bridge: 252.0 + 137.5 = 389.5 vs entry EV 285.0, headroom 104.5.

**A31. Table 14 and caption**
- IRR and MOIC cells → "Not reported" (all three scenarios). Bear value created (−$361m) and Bull (+$1,700m) → "Not reported". Base +$186m → +$105m. Column heading "− price" → "− entry EV". Caption now says value created is reported for Base only.
- Reason: IRR and MOIC are mis-built (Part C, E4). Bear and Bull synergy-adjusted values would need scenario-specific synergies that do not exist, and the Bear synergy bridge is broken (E6).

**A32. 11.1 "Purchase price" bullet:** "Higher purchase prices compress IRR/MOIC... Base IRR comfortably exceeds the hurdle" → "Each additional $1m of entry EV reduces the Base-case headroom by $1m; at $285m the Base headroom is ~$105m".

**A33. Returns verdict box:** removes "IRR ~25% > 18% WACC" and "and Bull". Now: Base value-accretive only through synergies, because Base standalone EV (~$252m) is below the $285m entry EV.

### Page 22: 12. Football Field
**A34. Intro, Figure 16 caption, Table 15 caption:** "$300m price" → "$285m transaction EV".

**A35. Figure 16 (picture):** regenerated with corrected ranges, the $285m line, and the synergy-adjusted value as a single point (389.5).

**A36. Table 15**

| Row | Original (Low / Mid / High) | Corrected |
|---|---|---|
| DCF standalone | ~$0 / $265m / $1,779m | −$303m / $252m / $1,762m |
| DCF WACC/terminal | $8m / $404m / $800m | −$2m / $390m / $781m |
| Synergy-adjusted | $375m / $431m / $486m | n/a / $390m / n/a |

- Reason: DCF rows as A5, A19, A20. The synergy-adjusted range 341/386/431 in `17_Football Field!C10:E10` is built from arbitrary 50%, 75% and 100% weights on the EBITDA-basis NPV; the range 375–486 had no source at all. The supportable figure is the single point Base EV + Base synergy NPV = 389.52.
- Last column header "Price vs range" → "EV vs range"; "Below range (attractive)" → "Below point estimate (attractive)".

**A37. Verdict box:** "vs blended central value (~$406m): price is ~26% below" → "(~$393m): the $285m transaction EV is ~27% below".
- Reason: 392.59 central value on four methods; 285 / 392.59 − 1 = −27.4%.

### Page 24: 14. IC Recommendation
**A38. 14.1 thesis:** "bracket the price; synergy capture (especially marketing-efficiency) makes the deal value-accretive (Base IRR ~25%, value created ~$186m)" → "imply values at or above the price; synergy capture makes the deal value-accretive in the Base case (value created ~$105m over the $285m entry EV)".
- Reason: precedents ($372–650m) sit wholly above the $285m EV, so they do not "bracket" it. IRR is removed (A11). Value created uses the UFCF NPV.

**A39. 14.2:** "~26% below blended central value" → "~27%".
**A40. 14.2:** "Synergy NPV ~$221m; maximum justified consideration ~$486m — ~$186m of headroom over price" → "Synergy NPV ~$137m; maximum justified enterprise value ~$390m — ~$105m of headroom over the $285m entry EV".
**A41. 14.3:** "Bear ... (IRR ~−0.4%, MOIC ~0.97x)" → "(standalone EV ~−$303m, below the $285m entry EV)".
**A42. 14.4 condition 5:** "the marketing-efficiency lever" → "the modelled synergies".

### Page 25: 15. Supporting Excel Workbook
**A43. Intro:** deletes "The model was independently re-calculated cell-by-cell (3,161 formulas, zero errors)".
- Reason: the workbook contains 1,975 formulas, not 3,161, and it has formula errors (Part C). A zero-error claim is not supportable.

**A44. Table 17, tab 14:** "NPV ~$221m" → "NPV ~$137m".

**A45. "Model integrity" box**
- Deletes "no pasted values in calculation cells" (hard-coded 64.7 and 2.2 in `02_Transaction!C16:C17`, and hard-coded 300 in several formulas).
- Deletes "stay consistent with the headline DCF" (ENGINE discounting differs by scenario).
- Deletes "3,161 formulas evaluated with zero errors". The remaining audit checks (`11_DCF!C57:C59`) are kept.

---

## Part B. Second reconciliation of the corrected document

| Word figure | Value | Excel source | Ties? |
|---|---|---|---|
| Deal EV | $285m | `02_Transaction!C12` | Yes |
| EV / run-rate, FY21A, FY20A | 1.9x, 4.4x, ~130x | `02_Transaction!E15:E17` (1.90, 4.40, 129.5) | Yes |
| Consideration multiples | 2.0x, 4.6x, ~136x | 300/150, 300/64.7, 300/2.2 | Yes |
| Base DCF perpetuity / exit / blended | $120m / $384m / $252m | `11_DCF!C42:C44` | Yes |
| Bear DCF | ($308m) / ($297m) / ($303m) | recomputed with `11_DCF!C34` discounting | Yes after fix |
| Bull DCF | $1,369m / $2,155m / $1,762m | recomputed with `11_DCF!C34` discounting | Yes after fix |
| Sensitivity range | −$1.6m to $781.3m, mid $389.9m | `16_Sensitivity Analysis!C22:C24` | Yes |
| Trading comps | $278.6m / $418.0m / $557.3m | `12_Public Comp!C21:E21` | Yes |
| Precedents | $371.5m / $510.8m / $650.2m | `13_Precedent Transaction!C21:E21` | Yes |
| Synergy NPV | $137m (137.49) | `14_Synergy Model!C84` | Yes |
| Synergy by source (PV, EBITDA basis) | 90 / 68 / 0 / 39 / 27 / −45 | rows 12, 13, 17, 18, 19, 22 × row 26 | Yes |
| Bridge to UFCF NPV | −41 | rows 73, 76, 78 × row 82 (−41.12 − 4.98 + 5.09) | Yes (sums to 137.486) |
| Strategic value | $389.5m | `15_Return Analysis!C14` | Yes |
| Headroom vs EV | $104.5m | `15_Return Analysis!C15` | Yes |
| Central value | $392.6m | average of 252.03, 417.96, 510.84, 389.52 | Yes |
| EV vs central | −27.4% | 285 / 392.59 − 1 | Yes |

Other checks:
- A text scan of the new file finds no remaining $221m, $486m, $186m, $265m, 26%, 3,161, IRR 24.7% or MOIC 6.5x. The only "~136x" left is labelled as a consideration multiple.
- The file opens and renders (LibreOffice, 16 pages). Original content outside the changed items is untouched, confirmed by a paragraph-level diff.
- I cannot test in Microsoft Word itself. Please open the file in Word and check pagination.

---

## Part C. Excel errors that affect the Word report

I do not consider the workbook error-free. Fix these before relying on the workbook outputs. I did not edit your Excel file.

- **E1. Synergy NPV on the wrong basis.** `14_Synergy Model!C30` is the EBITDA-basis NPV (178.5), yet `C32`, `C33`, `15_Return Analysis!R6:R8`, `17_Football Field!C10:E10` and `18_Valuation Summary!C10, E10` use it. The preferred value is the UFCF NPV `C84` = 137.49.
- **E2. Mixed synergy values.** `18_Valuation Summary!D10` = Base EV + 0.75 × `C84`, while C10 and E10 use `C30`. The central value `D11` (383.99) and `D13` (uses 300, not EV 285) follow from this. Correct: D10 = `ENGINE!O34 + C84`, D11 = 392.59.
- **E3. Football field basis and links.** `17_Football Field!C33:C34` hard-code 300 against EV-based values; `D33` tests `'02_Transaction'!C10` (the text "100%") instead of the price, so the "FAIRLY VALUED" label comes from a broken comparison. With a correct link the model's own ±10% rule would return "UNDERVALUED vs central" (see U6). `D12` labels the $285m line as "$300m".
- **E4. IRR and MOIC.** `15_Return Analysis!P6:P8` and `Q6:Q8` use C:M and omit the exit EV in N. MOIC uses a hard-coded 300 in the denominator while IRR uses −285 at t0 (C6:C8). N7 = (FY30 standalone EBITDA + synergy EBITDA) × 14x capitalises synergy EBITDA at the exit multiple, although the synergy NPV is built with no terminal value. Built as is, Base gives IRR 6.8% and MOIC 1.55x. Neither the report's figures nor these should be used until the cash flows are fixed.
- **E5. Terminal discounting inconsistent across scenarios.** `ENGINE!O7` (Bear perpetuity) uses factor L26 (9.15 years) and `ENGINE!P59` (Bull exit) uses L78 (9.15 years). Base and the other terminal values use `11_DCF!C34` (9.65 years). Effect: Bear blended −302.44 → −302.53; Bull exit 2,289.0 → 2,155.3; Bull blended 1,829.1 → 1,762.2. Affects `17_Football Field!C6, E6`, `18_Valuation Summary!C7, E7, C17, C19`.
- **E6. Bear synergy bridge.** `14_Synergy Model!C38:L38` sums `C13+C14+C18+C19+C20`: rows 14 and 20 are blank and rows 12 and 17 are omitted. `C47:L47` and `C57:L57` link to an external workbook (`'[1]10_DCF Assumptions'`). `C59` (71.75), `18_Valuation Summary!D17` and `15_Return Analysis` row 6 depend on them. The Bull bridge reuses the Base synergy EBITDA, so scenario-specific synergies do not exist.
- **E7. Currency conversion.** `07_Historical Financials!C12:E12` divide Rs crore by 74.85 and omit ×10 (1 crore = 10m), so FY21 shows 6.47 instead of 64.7. `02_Transaction!C16:C17` are hard-coded.
- **E8. Notes that contradict the model's own EV.** `02_Transaction!B37` ("treat $300m as ≈ EV"), `10_DCF Assumptions!D13`, `12_Public Comp!B24`, `13_Precedent Transaction!B23`, `07_Historical Financials!B17`, `19_IC Memo!B18` state 2.0x / 4.6x / 136x as EV multiples, while `02_Transaction!C12` and `E15:E17` use $285m.
- **E9. Stale narrative.** `14_Synergy Model!B35` and `19_IC Memo!B27` call marketing efficiency the largest lever while it is 0%. `19_IC Memo!B18` and `01_Cover!B23` quote $130–400m, ~$265m and synergy NPV ~$150–250m.
- **E10. Check-only points (no Word change).** FY2021E (`11_DCF!C9`, full year from Apr-2020) is discounted from 5-Aug-2020, so cash flows before the valuation date are included. The Gordon TV is built on a FY30 UFCF that includes an NWC inflow and D&A above capex.
- **E11. Paid students at deal date.** `08_Operating Drivers!E9` computes 95k (950k registered × 10%), but the sheet text, `04_Data Availability` row 10 and Word Table 8 say ~150–180k. The ~180k used for FY21 revenue and ARPU (Table 7) is a back-solve.

---

## Part D. Word statements unsupported by the model (changed)

1. Synergy NPV $221m, max consideration $486m, headroom $186m (A1, A16, A26, A28, A40, A44).
2. Marketing efficiency captured at 5–12%, "largest, most defensible lever" (A2, A16, A17, A27, A38, A42).
3. Base IRR ~25%, MOIC ~6.5x; Bull ~40% / ~19x; Bear −0.4% / 0.97x (A1, A11, A30, A31, A32, A33, A38, A41).
4. Bear value created −$361m; Bull +$1,700m (A31).
5. Bear EV "floored to $0" (A19).
6. Synergy-adjusted range $375–486m / mid $431m (A36).
7. "Independently re-calculated, 3,161 formulas, zero errors" (A43, A45).
8. EV multiples computed on consideration (A3, A14, A22, A24).
9. Precedents "bracket" the price (A38).

## Part E. Open items that need your decision

- **U1. IRR and MOIC.** Decide whether to include the exit EV, whether to capitalise synergy EBITDA at the exit multiple, and whether the investment base is $285m or $300m. I removed the figures rather than invent a method.
- **U2. Bear and Bull synergy-adjusted values.** Not shown. They need scenario-specific synergy assumptions and a repaired Bear bridge (E6).
- **U3. Marketing-efficiency synergy.** The workbook has 0%. If you want it, you need a sourced capture assumption. I did not add one.
- **U4. Comps and precedents timing.** Comps use full-year CY/FY2020 revenue and EV "mid/late-2020" (`12_Public Comp!C6:F12`, source 12 on Word page 26). These post-date 5-Aug-2020. I only flagged Pluralsight in the tables. Decide whether to restate comps with data available at August 2020.
- **U5. Deal-date paid students and the 180k / $360 ARPU back-solve (E11).** Word Tables 5, 7, 8 and 9 are unchanged.
- **U6. Verdict wording.** Word says "fairly valued, tilting to attractive". The model's own rule, once the link in E3 is fixed, says "undervalued vs central". I kept your wording.
- **U7. Bear EV is negative.** The model does not floor it; Word now shows the negative value.
- **U8. Equity-basis comparisons.** Standalone equity value is EV + $15m (Base 267.0, `11_DCF!C47`) against $300m consideration. The report is on an EV basis throughout; no equity-basis table was added.
- **U9. Post-transaction facts.** The $590m Aug-2021 mark (page 5, page 24 post-script) and the FY21 loss are labelled as hindsight in the report. Left unchanged.

## Part F. Pages and sections left unchanged

- Page 2 (Contents; page numbers are not updated and no text changed), pages 7–10 (3. Industry, 4. Company), 14–16 (7. Data availability, 8. Assumption book, including the 180k / $360 inputs), 23 (13. Risks) and 26 (16. Source repository).
- Within changed pages, all other text, tables and figures are untouched. Examples: Tables 3–6, 8, 9 and 16; Figures 4–7, 9, 10, 13, 17.
- Values checked and found consistent: Table 9 drivers vs `10_DCF Assumptions`, Table 11 multiples vs `12_Public Comp!G6:G12`, Table 12 multiples vs `13_Precedent Transaction!G6:G12`, Table 5 FY20/FY21 revenue vs `07_Historical Financials`, 7. DAM counts (11 / 7 / 8 of 26).

## Formatting differences

- Nine pictures were regenerated: Figures 1, 2, 3, 8, 11, 12, 14, 15 and 16. Colours and layout follow the originals, but fonts and spacing are not pixel-identical, and the original Figure 3 had a different raster style.
- Page structure is kept, but I could not test in Word. A page-break-before was set on the first paragraph of each kept page group, with heading space-before set to 0 on those headings, so the kept pages break where the originals did.
- Edited table cells in Tables 1, 2, 7, 10, 11, 12, 13, 14, 15 and 17 changed text only; fonts, shading and borders are preserved.
