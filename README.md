# Project Invest Factor

Factor investing research on Thai SET100 stocks (2005–2025).

## What it does

Reads `Project Invest Factor.xlsx`, computes performance metrics for 1,323 factor portfolios (21 years × 63 ports), and writes results back to the same file.

## Quick start

```bash
# Install dependencies (one-time)
pip install openpyxl numpy

# Generate output sheets
python create_performance_update.py
```

Runtime: ~3–5 minutes. Output is written directly into the Excel file.

## Research design

- **Universe:** SET100 stocks, ranked annually by 6 factors — Size (S), Value (V), Cash flow (C), Momentum (R), Volatility (W), Liquidity (L)
- **Portfolios:** All combinations of 1–6 factors → C(6,1)+…+C(6,6) = **63 ports per year**
- **Construction:** Equal-weight top-30 stocks per factor combination
- **Holding period:** March Y – February Y+1 (12 months)

## Excel sheets

| Sheet | Role |
|---|---|
| `2005`–`2025` | Factor rankings — 63 ports × 30 tickers per year |
| `returnprice` | Monthly stock ROI (all years, ~278 tickers) |
| `Return SET100SET` | Monthly SET, SET100, Rf (1-M T-bill) |
| `Performance` | Template showing target output layout |
| **`Performance update`** | **Script output** — full monthly detail + metrics, 29,107 rows |
| **`Out put ที่ต้องการ`** | **Script output** — summary table, 1 row per port-year, 7 metrics |

## Output columns (`Out put ที่ต้องการ`)

`ปี | ชื่อ Port | Mean | Var | Stdev | Sharpe Ratio | MDD | Beta | Alpha`

All return values are in **percentage points** (%). Rf is annual %; converted to monthly (÷12) for metric calculations.

## Files

```
Project Invest Factor.xlsx     — source + output workbook
create_performance_update.py   — main script
PROJECT_DOCUMENTATION.md       — full technical reference
README.md                      — this file
```

## Metrics formulas

```
rf_monthly = rf_annual / 12
Mean       = avg(port monthly returns)
Var        = sample variance (ddof=1)
Stdev      = sqrt(Var)
Sharpe     = (Mean − avg_rf_monthly) / Stdev
MDD        = min( (NAV − peak) / peak )   where NAV[t] = NAV[t-1] × (1 + r/100)
Beta       = Cov(port_excess, mkt_excess) / Var(mkt_excess)
Alpha      = Mean − avg_rf − Beta × (avg_mkt − avg_rf)
```

See [PROJECT_DOCUMENTATION.md](PROJECT_DOCUMENTATION.md) for full sheet layouts and script walkthrough.
