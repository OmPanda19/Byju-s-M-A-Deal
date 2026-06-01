# Project Polaris — Byju's / WhiteHat Jr. M&A Deal Analysis (Aug 2020)

Research-driven M&A analysis of **Byju's US$300m all-cash acquisition of WhiteHat Jr.**, delivered as (1) a board-level **DOCX research report** and (2) a fully-live **Excel valuation model**.

## Contents

| File | Description |
|---|---|
| **`Byjus_WhiteHatJr_MA_Research_Report.docx`** | **Primary deliverable** — a presentation-quality, 16-section M&A research & Investment Committee report with 16 embedded chart exhibits (timeline, market sizing, competitive matrix, revenue build, margin path, DCF scenarios, synergy wheel & waterfall, returns, football field, risk heat map, sensitivity grids, etc.), callout boxes and figure/table numbering. |
| **`Byjus_WhiteHatJr_MA_Model.xlsx`** | Fully-live 20-tab institutional workbook (DCF, trading comps, precedent transactions, synergy model, returns, sensitivity, football field, IC memo, source log) plus a hidden 3-scenario engine. Validated cell-by-cell (3,161 formulas, zero errors). |
| `00_DELIVERABLE_Byjus_WhiteHatJr.md` | 13-section narrative companion to the workbook. |
| `make_report.py` | Generator for the DOCX report (python-docx). |
| `make_charts.py` | Generator for the chart exhibits (matplotlib). |
| `report_assets/` | The 16 chart/infographic PNGs embedded in the report. |
| `build_workbook.py` | Generator for the Excel model (openpyxl). |

## The central insight
The headline "$150m revenue run-rate" was **one month's billings annualised**. GAAP-recognised revenue was only ~$2.2m (FY20) and ~$65m (FY21). So at **$300m** the deal is **2.0x run-rate** but **~4.6x FY21A recognised revenue** — the report underwrites to recognised, normalised revenue.

## Headline conclusion
- **DCF (Base, blended):** ~$265m; **Trading comps (3.0–6.0x NTM):** $279–557m; **Precedents (4.0–7.0x):** $372–650m; **Synergy NPV:** ~$221m; **blended central value ~$406m** (price ~26% below).
- **Returns:** Base IRR ~25% / MOIC ~6.5x; Bull ~40% / ~19x; Bear ~−0.4% / ~0.97x (value-destructive).
- **Recommendation: PROCEED** as a strategic acquirer — full intrinsically, fair relatively, attractive on a synergy-adjusted basis — conditioned on revenue-recognition diligence, founder/teacher retention and marketing-spend (CAC/LTV) discipline.

## How to use
- Open the **DOCX** in Word / Google Docs for the full board-level report.
- Open the **XLSX** and set **`10_DCF_ASSUMPTIONS!C6`** to `1`/`2`/`3` (Bear/Base/Bull) to flip the whole model.

> Illustrative banker work-product built from public evidence + clearly-labelled defensible estimates. Not investment advice. All third-party marks belong to their owners.
