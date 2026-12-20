# Brookfield India REIT (NSE: BIRET) — Independent Valuation Model

[![Refresh market data](../../actions/workflows/refresh.yml/badge.svg)](../../actions/workflows/refresh.yml)

An Excel valuation of India's only fully institutionally managed office REIT. It uses **NAV (direct cap), asset-level DCF, FFO/AFFO, DDM and trading comps**. A **daily Python + GitHub Actions pipeline** refreshes the market inputs and rebuilds the model, memo and charts.

<!-- AUTO:START -->
> **Base case:** blended value **₹341 / unit** vs CMP ₹317.84 (18-Dec-2026) → **+7.3%** (neutral); FY28E distribution yield 7.7%; P/NAV 0.81x; implied cap rate at CMP 7.62%.  
> Market data auto-refreshed 2026-12-20 15:54 UTC (1 feed(s) not refreshed — see Market_Data sheet). Fundamentals as at 30-Sep-2026 (Q2 FY27). Educational project, not investment advice.

| Method | Low | Base | High | Weight |
|---|---:|---:|---:|---:|
| NAV — direct cap (±25 bps cap) | 322 | 338 | 355 | 30% |
| DCF — asset level (±50 bps discount) | 295 | 309 | 325 | 40% |
| DDM — distributions (±50 bps Ke) | 362 | 386 | 414 | 30% |
| Peer P/NAV (office peers, min–max) | 315 | 347 | 352 | — |
| Peer distribution yield (min–max) | 365 | 397 | 464 | — |
| 52-week trading range | 300 | 318 | 376 | — |
| **Blended target** | | **341** | | 100% |
<!-- AUTO:END -->

![Dashboard](images/dashboard.png)

## Files

| Path | What it is |
|---|---|
| [`model/BIRET_Valuation_Model.xlsx`](model/BIRET_Valuation_Model.xlsx) | 12-tab model with about 1,600 live formulas and a Bear/Base/Bull switch. It recalculates when opened in Excel |
| [`memo/BIRET_Investment_Memo.pdf`](memo/BIRET_Investment_Memo.pdf) | 2-page tear-sheet covering thesis, valuation, forecasts, sensitivity, risks. Regenerated daily |
| [`data/market_data.json`](data/market_data.json) | Latest market inputs, each with source, as-of date and status |
| [`data/price_history.csv`](data/price_history.csv) | Audit trail: one block of rows per refresh run |
| `scripts/` | The pipeline (see below) |
| `.github/workflows/refresh.yml` | Weekday schedule after NSE close, plus a manual "Run workflow" button |

![Football field](images/football_field.png)

## Live data pipeline

```
GitHub Actions (Mon–Fri, after NSE close)
  └─ run_pipeline.py
       1. data_refresh.py  Yahoo Finance (.NS → .BO) ─┐ fallback: Google Finance
                           FRED/OECD 10Y G-sec ────────┤ fallback: last good value
                           → data/market_data.json + price_history.csv
       2. build_model.py   JSON → Market_Data sheet → Inputs / Comps (formula links)
       3. recalc.py        headless LibreOffice recalculation; fails on any #REF!/#DIV/0!/…
       4. build_memo.py    memo PDF, charts, dashboard image, README numbers
  └─ commit only if something changed (a failed step commits nothing)
```

**What is live and what is not**

| Refreshed daily | Updated by hand each quarter |
|---|---|
| BIRET price, 52-week high/low, valuation date | NAV, GAV, NOI by asset, occupancy, rents, WALE |
| Embassy, Mindspace, Knowledge Realty and Nexus prices (so P/NAV, yields and market caps update) | Debt, DPU, peer NAVs and DPUs |
| India 10Y G-sec (drives the cost of equity) | Cap rates and scenario levers (analyst judgement) |

**Safety rules for bad data:**
- A failed fetch keeps the last good value and is marked `kept`.
- A price moving more than 25% in one run is rejected.
- Old source dates are marked `stale`.
- The run fails without committing if BIRET's own price is more than 10 days old.
- The Dashboard shows "All live" or "Check Market_Data".

**G-sec note:** FRED/OECD publishes the India 10-year yield monthly, with a lag. For an up-to-date rate, use **Actions → Refresh market data → Run workflow** and enter `gsec_override` (e.g. `0.0725`).

## Model architecture

```
Market_Data ─┐
Inputs ──────┴► Portfolio (13 assets + platform) ──► NOI_Build (FY27E–FY38E)
                                                       │
                     ┌─────────────────────────────────┼──────────────────────────┐
                     ▼                                 ▼                          ▼
                NAV (direct cap)                DCF (at share)             FFO → AFFO → DPU → DDM
                     └──────────────┬──────────────────┴──────────────┬───────────┘
                                    ▼                                 ▼
                               Sensitivity                          Comps
                                    └────────────► Dashboard ◄────────┘
```

**NOI build, by asset:** NOI_t = Q2 FY27 run-rate × (occupancy_t ÷ current occupancy) × rent index_t.
- Occupancy rises linearly to the stabilised level.
- The rent index compounds contractual escalation plus mark-to-market capture of the in-place vs market rent gap, spread over each asset's WALE.

## Key assumptions (Base)

| Lever | Base | Source / rationale |
|---|---|---|
| Stabilised occupancy | 96% in 3 yrs | Management guides ~96% by FY27-end |
| Rent escalation | 4.5% p.a. | 15% every 3 years is standard in Indian office leases |
| Cap rates | 6.5% (BKC) to 9.0% (mall) | Analyst view by micro-market |
| DCF discount rate / exit cap | 11.75% / going-in + 50 bps | Registered-valuer convention |
| Cost of equity | live 10Y G-sec + 0.65β × 6.5% ERP | CAPM |
| At-share net debt | ₹90 B at 7.3% | Calibrated so FY27E DPU matches the H1 FY27 run-rate |

## Design choices worth noting

- **Liabilities calibrated to reported NAV.** At-share valuer GAV minus reported NAV backs out net debt and other claims. This keeps every method on the same capital structure even though partner stakes (50% in G1 and Downtown Powai IT, 13% in Ecoworld, 28% in G2, 50% in NCP) are held through CCDs/NCDs.
- **Implied cap rate at CMP vs valuer marks.** This gap explains the discount to NAV.
- **Sensitivity grids are plain formulas, not Excel Data Tables.** They recalculate anywhere (Google Sheets, LibreOffice) and each one ties to its source sheet through a check cell.
- **Model checks:** NOI ties to the Portfolio sheet, weights sum to 100%, grid centres equal the sheet values, GAV reconciles to the reported ₹604 B, and the pipeline fails on any formula error.

## Limitations

- The Downtown Powai NOI split, the North Commercial Portfolio NOI allocation and the GBKC run-rate are derived, not disclosed. They are flagged in cell notes.
- The development pipeline (~4.5 MSF across K1/N1/N2, Baytown and Ecoworld) is excluded. This is upside.
- Net debt and cost of debt are held flat. 87% of debt is floating-rate.
- Yahoo Finance is an unofficial source. The pipeline treats it as best-effort and checks it against the last good value.

## Run locally

```bash
pip install -r requirements.txt          # also needs LibreOffice (+ poppler for the dashboard image)
python scripts/run_pipeline.py           # live fetch + full rebuild
python scripts/run_pipeline.py --offline # rebuild from data/market_data.json, no network
```

## Quarterly update checklist (after BIRET results)

1. Update **Portfolio**: interest, area, occupancy, WALE, rents, Q-NOI and valuer GAV per asset (`scripts/build_model.py`, `assets` list).
2. Update **Inputs**: reported NAV, GAV, LTV, occupancy, WALE, DPU, units and the at-share debt calibration.
3. Update **Comps**: peer NAV and DPU.
4. Run the pipeline and check that the `FFO_DDM` calibration variance stays within ±3%.

*Sources: BIRET Q2 FY27 investor presentation and results, FY26 Annual Report, peer Q2 FY27 results, Yahoo Finance, FRED/OECD. The full list is on the `Sources` tab.*
