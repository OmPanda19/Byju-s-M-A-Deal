# Project Polaris — Byju's / WhiteHat Jr. M&A Deal Analysis (Aug 2020)

Research-driven M&A valuation & transaction model for **Byju's US$300m all-cash acquisition of WhiteHat Jr.**

## Contents

| File | Description |
|---|---|
| **`Byjus_WhiteHatJr_MA_Model.xlsx`** | The main deliverable — a fully-live 20-tab institutional workbook (DCF, trading comps, precedent transactions, synergy model, returns, sensitivity, football field, IC memo, source log) plus a hidden 3-scenario engine. Validated cell-by-cell (3,161 formulas, zero errors). |
| **`00_DELIVERABLE_Byjus_WhiteHatJr.md`** | 13-section narrative write-up: Executive Summary, Research Repository, Data Availability Matrix, Assumption Book, Workbook Architecture, DCF, Comps, Precedents, Synergies, Returns, Football Field, IC Recommendation, Source Log. |
| **`build_workbook.py`** | Python/openpyxl generator that builds the workbook (full audit trail of every formula). |

## How to use the model
1. Download and open `Byjus_WhiteHatJr_MA_Model.xlsx` in Excel / Google Sheets / LibreOffice.
2. **Switch scenario** by typing `1` (Bear), `2` (Base) or `3` (Bull) in cell **`10_DCF_ASSUMPTIONS!C6`** — the entire workbook recalculates.
3. Edit any blue (input) cell in tab `10_DCF_ASSUMPTIONS` to drive the model.

## Headline conclusion
At **$300m** the price is **2.0x the claimed $150m run-rate** but **~4.6x FY21A recognised revenue**. It is **full on standalone DCF** (Base blended ~$265m), **fair on forward-revenue comps/precedents** (~$279-650m), and **attractive on a synergy-adjusted basis** (synergy NPV ~$221m; value created to Byju's ~$186m; Base IRR ~25%). **Recommendation: PROCEED** as a strategic acquirer, conditioned on revenue-recognition diligence, founder/teacher retention and marketing-spend discipline.

> Built from public evidence + clearly-labelled defensible estimates. Illustrative banker work-product; not investment advice. All third-party marks belong to their owners.
