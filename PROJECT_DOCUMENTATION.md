# Project Invest Factor — Complete Documentation

> **File:** `Project Invest Factor.xlsx`  
> **Script:** `create_performance_update.py`  
> **Python:** 3.12 | **Libraries:** `openpyxl`, `numpy`

---

## Table of Contents

1. [Project Overview](#1-project-overview)
2. [Excel File — Sheet Inventory](#2-excel-file--sheet-inventory)
3. [Source Sheet Structures (detail)](#3-source-sheet-structures-detail)
   - 3.1 Year Sheets (2005–2025)
   - 3.2 returnprice
   - 3.3 Return SET100SET
   - 3.4 Performance (template)
4. [Output Sheet Structures](#4-output-sheet-structures)
   - 4.1 Performance update
   - 4.2 Out put ที่ต้องการ
5. [Portfolio Construction Logic](#5-portfolio-construction-logic)
6. [Metrics — Formulas & Definitions](#6-metrics--formulas--definitions)
7. [Python Script Walkthrough](#7-python-script-walkthrough)
8. [Important Conventions & Gotchas](#8-important-conventions--gotchas)
9. [How to Re-run](#9-how-to-re-run)

---

## 1. Project Overview

This is a **factor investing research project** on Thai stocks (SET100 universe, 2005–2025).

### Research Design

1. **Factor ranking** — At the end of each year, 100 stocks in SET100 are ranked by individual factors (S, V, C, R, W, L) and their combinations.
2. **Portfolio formation** — The top-30 stocks per factor combination form one "port". There are **63 ports per year** (all combinations of 6 factors taken 1–6 at a time: C(6,1)+C(6,2)+…+C(6,6) = 6+15+20+15+6+1 = 63).
3. **Performance measurement** — Each portfolio's monthly returns are tracked over the following 12-month period. Performance metrics (Mean, Var, Stdev, Sharpe, MDD, Beta, Alpha) are computed against SET as market benchmark and 1-Month T-bill as risk-free rate.

### The 6 Factors

| Code | Meaning |
|------|---------|
| S    | Size (market cap) |
| V    | Value |
| C    | Cash flow / Capital |
| R    | Return momentum |
| W    | Volatility / Weight |
| L    | Liquidity |

### Portfolio Naming Convention

| Factors used | Example names | Count |
|---|---|---|
| 1 factor | S, V, C, R, W, L | 6 |
| 2 factors | SV, SC, SR, SW, SL, VC, VR, VW, VL, CR, CW, CL, RW, RL, WL | 15 |
| 3 factors | SVC, SVR, SVW, SVL, SCR, SCW, SCL, SRW, SRL, SWL, VCR, VCW, VCL, VRW, VRL, VWL, CRW, CRL, CWL, RWL | 20 |
| 4 factors | SVCR, SVCW, SVCL, SVRW, SVRL, SVWL, SCRW, SCRL, SCWL, SRWL, VCRW, VCRL, VCWL, VRWL, CRWL | 15 |
| 5 factors | SVCRW, SVCRL, SVCWL, SVRWL, SCRWL, VCRWL | 6 |
| 6 factors | SVCRWL | 1 |
| **Total** | | **63** |

---

## 2. Excel File — Sheet Inventory

| Sheet name | Purpose | Modified by script |
|---|---|---|
| `2005` – `2025` | Factor rankings per year, 63 ports with rank-1-to-30 tickers | Read only |
| `returnprice` | Monthly % ROI for each stock, all years | Read only |
| `Return SET100SET` | Monthly SET, SET100, Rf (T-bill) by year | Read only |
| `Performance` | Template / example of calculation layout | Read only |
| **`Performance update`** | **Full monthly detail + metrics for all 1,323 port-years** | **Written by script** |
| **`Out put ที่ต้องการ`** | **Summary table: 1 row per port-year with 7 metrics** | **Written by script** |
| `SET100 (2004-2025)` | Historical SET100 index constituents | Reference |
| `ALL DATA` | Raw data dump | Reference |
| `ตัวอย่าง` / `SAVE` / etc. | Working notes | Not touched |

---

## 3. Source Sheet Structures (detail)

### 3.1 Year Sheets (`2005`, `2006`, … `2025`)

Each year sheet contains the factor-ranked portfolios for that year.

```
Row 1  : Title   "Factor Rankings · 2005 · …"
Row 2  : Legend  (financial sector color codes)
Row 3  : PORT NAMES  ← port name appears at col 1 of each port group
Row 4  : Column headers per port: Rank | Ticker | Factor1 [| Factor2 …] | TOTAL | (blank)
Row 5  : Rank 1 data
Row 6  : Rank 2 data
…
Row 34 : Rank 30 data
Row 35+: Ranks 31–79 (lower-ranked stocks, not used in this project)
```

**Port group column widths** depend on how many factors are combined:

| # Factors | Columns per port | Layout |
|---|---|---|
| 1F | 5 | Rank, Ticker, F1, TOTAL, blank |
| 2F | 6 | Rank, Ticker, F1, F2, TOTAL, blank |
| 3F | 7 | Rank, Ticker, F1, F2, F3, TOTAL, blank |
| 4F | 8 | Rank, Ticker, F1, F2, F3, F4, TOTAL, blank |
| 5F | 9 | Rank, Ticker, F1…F5, TOTAL, blank |
| 6F | 10 | Rank, Ticker, F1…F6, TOTAL, blank |

**Key rule:** The **Ticker** is always at `port_start_col + 1`.

**Starting columns of each port group (1-indexed, consistent across all year sheets):**

```
1F : 1, 6, 11, 16, 21, 26
2F : 31, 37, 43, 49, 55, 61, 67, 73, 79, 85, 91, 97, 103, 109, 115
3F : 121, 128, 135, … (step 7, 20 ports, ends ~260)
4F : 261, 269, 277, … (step 8, 15 ports, ends ~380)
5F : 381, 390, 399, … (step 9, 6 ports, ends ~434)
6F : 435
```

---

### 3.2 `returnprice`

Contains monthly % ROI for every stock, all years.

**Dimensions:** 1,431 rows × 447 columns  
**~278 unique stock tickers** (one 5-row block per stock)

#### Left section — "availability map" (cols B–V = cols 2–22)

Row 1: year labels `2005, 2006, …, 2025`  
Each stock's Date row: has the **ticker name** in the columns for years it was in SET100.  
e.g., `CPF` appears in all 21 year columns; `STGT` only from 2020 onwards.  
These cells do **not** contain numeric ROI — they are lookup markers only.

#### Right section — monthly ROI data (col 24 onwards)

```
Row 1       : Year group label (all cols in a 12-col block share the same year)
Each block  : 5 rows  (always)
  row +0    : Date row   — col 23 = "Date",  cols 24+ = Python datetime objects
  row +1    : ROI row    — col 23 = "ROI",   cols 24+ = monthly return in %
  row +2    : Momentum row
  row +3    : Real Momentum row
  row +4    : SD Monthly RT row
```

**Year block column mapping (1-indexed):**

```python
start_col = 24 + (2025 - year) * 12
end_col   = start_col + 11
```

| Year | start_col | end_col | Actual dates covered |
|------|-----------|---------|----------------------|
| 2025 | 24 | 35 | Feb 2026 → Mar 2025 |
| 2024 | 36 | 47 | Feb 2025 → Mar 2024 |
| 2023 | 48 | 59 | Feb 2024 → Mar 2023 |
| … | … | … | … |
| 2005 | 264 | 275 | Feb 2006 → Mar 2005 |

> **Important:** Within each year block, values are stored **newest-first** (descending date order).  
> The script **reverses** them to get chronological order (oldest = month 1, newest = month 12).

**Resulting portfolio year period:**  
"Portfolio year Y" = 12 months from **March Y to February Y+1**.

---

### 3.3 `Return SET100SET`

Monthly benchmark data for all years.

**Dimensions:** 44 rows × 23 columns

```
Row 1        : "SET" label
Row 2        : Month-column headers  (col 2="2005", col 3="2006", …, col 22=2025, col 23=2026)
Rows 3–14    : SET monthly returns   (months 01–12 = January–December)

Row 15       : blank
Row 16       : "SET100" label
Row 17       : Month-column headers  (same year order)
Rows 18–29   : SET100 monthly returns

Row 30       : blank
Row 31       : "1 Mth T-Bill" label
Row 32       : Month-column headers  (same year order)
Rows 33–44   : Rf (1-month T-bill, annual % rate)
```

**Column mapping:** Year Y is in column `Y - 2003` (1-indexed).

| Year | Column | Excel letter |
|------|--------|---|
| 2005 | 2 | B |
| 2006 | 3 | C |
| … | … | … |
| 2025 | 22 | V |
| 2026 | 23 | W |

**Coverage note:** SET100 data for 2005 is incomplete (only from May 2005 onward); earlier months are `None`.

---

### 3.4 `Performance` (template)

Read-only reference. Shows one worked example with mostly `0.01` placeholder values.

Column layout (mirrors `Performance update` output):

```
Col A  : Year (first monthly row) or Port Name or metric label
Col B  : Month label 01–12
Col C  : Notes / instruction text
Cols D–AG (4–33) : 30 stock ROI values
Col AH (34) : blank
Col AI (35) : Port Return (weighted avg)
Col AJ (36) : NAV
Col AK (37) : Peak (running max of NAV)
Col AL (38) : Drawdown = (NAV – Peak) / Peak
Col AM (39) : SET100 return
Col AN (40) : SET return
Col AO–AT   : rf detail, sources
Col AU+     : Excess returns, beta/alpha regression columns
```

After 12 monthly rows:
- Row "WT" — equal weights (1/30 each)
- Rows with `mean`, `var`, `stdev`, `sharpe`, `treynor`, `MDD`, `beta`, `alpha` labels

---

## 4. Output Sheet Structures

### 4.1 `Performance update`

**Size:** ~29,107 rows × 42 columns  
**Content:** Full monthly detail for all 1,323 port-year combinations.

Each port-year occupies **22 rows** (1 header + 12 months + 1 WT + 7 metrics + 1 blank separator):

```
Row 0  [header]  : Year | Port Name | "" | Ticker×30 | "" | "Port Return (%)" | "NAV" | "Peak" | "Drawdown" | "SET100 (%)" | "SET (%)" | "Rf (Annual %)"
Row 1  [month 1] : ""   | ""        | "03/YYYY"  | roi×30  | "" | port_ret | nav | peak | dd | set100 | set | rf
…
Row 12 [month 12]: ""   | ""        | "02/YYYY+1"| roi×30  | "" | …
Row 13 [WT]      : ""   | ""        | "WT"       | 1/30×30
Row 14           : ""   | ""        | "mean"     | value
Row 15           : ""   | ""        | "var"      | value
Row 16           : ""   | ""        | "stdev"    | value
Row 17           : ""   | ""        | "sharpe"   | value
Row 18           : ""   | ""        | "MDD"      | value
Row 19           : ""   | ""        | "beta"     | value
Row 20           : ""   | ""        | "alpha"    | value
Row 21 [blank]
```

**Column constants (1-indexed):**

```
A(1)  : Year / label
B(2)  : Port Name / month label
C(3)  : Note
D–AG (4–33) : 30 stock ROI values (%)
AH(34): blank
AI(35): Portfolio monthly return (%)
AJ(36): NAV (cumulative, starts at 1.0)
AK(37): Peak (running maximum of NAV)
AL(38): Drawdown = (NAV − Peak) / Peak
AM(39): SET100 monthly return (%)
AN(40): SET monthly return (%)
AO(41): Rf annual rate (%)
```

---

### 4.2 `Out put ที่ต้องการ`

**Size:** 1,325 rows × 9 columns (row 2 = header, rows 3–1325 = 1,323 data rows)

```
Row 2  : ปี | ชื่อ Port | Mean | Var | Stdev | Sharpe Ratio | MDD | Beta | Alpha
Row 3  : 2005 | S (1F)     | … metrics …
Row 4  : (blank) | V (1F)  | … metrics …
…
Row 65 : (blank) | SVCRWL (6F) | …
Row 66 : 2006 | S (1F)     | …
…
Row 1325: (blank) | SVCRWL (6F) | …  ← last port of 2025
```

The **year value** (col A) appears only in the **first port row of each year** (port_idx == 0); all 62 other ports of that year have `None` in col A.

---

## 5. Portfolio Construction Logic

### Year-port structure

- 21 years × 63 ports = **1,323 unique port-year combinations**
- Each port = top 30 stocks ranked by combined factor TOTAL score
- Equal-weight portfolio: each stock = 1/30 weight

### Data period convention

| Data source | Year Y means | Calendar coverage |
|---|---|---|
| Year sheet (2005–2025) | Stocks ranked using year-Y factor data | Formation at end of year Y |
| `returnprice` year-Y block | Monthly returns for portfolio Y | **Mar Y → Feb Y+1** (12 months, newest-first) |
| `Return SET100SET` col Y | Benchmark data | **Jan Y → Dec Y** (months 01–12) |

> The stock return period (Mar Y – Feb Y+1) and benchmark period (Jan Y – Dec Y) are aligned **positionally** (month 1 of each = first position in their respective arrays). This is a deliberate choice matching the original `Performance` sheet template.

---

## 6. Metrics — Formulas & Definitions

All return values are in **percentage** (%). Rf is in **annual %** and converted to monthly for calculations.

### Variables

```
port[i]    = portfolio monthly return (%) for month i  (i = 1..12)
mkt[i]     = SET monthly return (%) for month i
rf_ann[i]  = Rf annual rate (%) for month i
rf[i]      = rf_ann[i] / 12          ← monthly Rf (%)
```

### Mean
```
Mean = average(port[1..12])
```
Average monthly portfolio return over 12 months.

### Var (Sample variance)
```
Var = Σ(port[i] - Mean)² / (n - 1)    where n = number of valid months
```

### Stdev (Sample standard deviation)
```
Stdev = √Var
```

### Sharpe Ratio
```
mean_rf  = average(rf[1..12])
Sharpe   = (Mean - mean_rf) / Stdev
```

### MDD (Maximum Drawdown)
```
NAV[0]   = 1.0
NAV[i]   = NAV[i-1] × (1 + port[i] / 100)
Peak[i]  = max(NAV[0..i])
DD[i]    = (NAV[i] - Peak[i]) / Peak[i]    ← always ≤ 0
MDD      = min(DD[1..12])                   ← worst (most negative) drawdown
```

### Beta (Jensen's)
```
excess_port[i] = port[i] - rf[i]
excess_mkt[i]  = mkt[i]  - rf[i]

Beta = Cov(excess_port, excess_mkt) / Var(excess_mkt)
     = sample covariance / sample variance
```

### Alpha (Jensen's Alpha)
```
mean_port_excess = Mean - mean_rf
mean_mkt_excess  = average(mkt) - mean_rf

Alpha = Mean - mean_rf - Beta × (average(mkt) - mean_rf)
```

---

## 7. Python Script Walkthrough

**Script:** `create_performance_update.py`

```
Phase 1 — Load source data (read-only workbook)
  Step 1a : Read Return SET100SET  →  dict rss[(year, month)]
  Step 1b : Read returnprice       →  dict roi_data[ticker][(cal_year, cal_month)]
  Step 1c : Read year sheets       →  dict year_ports[year] = [(port_name, [ticker×30])]

Phase 2 — Helper functions
  get_monthly_data(tickers, year)  →  12 months of per-stock ROI + benchmark + NAV
  compute_metrics(port_ret, set_vals, rf_vals)  →  7 metrics dict

Phase 3 — Main loop (1,323 iterations)
  For each (year, port):
    call get_monthly_data + compute_metrics
    append 22 rows to all_rows       (for Performance update)
    append 1 tuple to output_data    (for Out put ที่ต้องการ)

Phase 4 — Write "Performance update"
  Open workbook (write mode)
  Delete old sheet, create fresh
  ws.append(row) for each row in all_rows
  
Phase 5 — Write "Out put ที่ต้องการ"
  Unmerge all merged cells (avoids AttributeError)
  Clear rows 3+
  Write header row 2
  Write 1,323 data rows from output_data
  Save
```

### Step 1a — Reading `Return SET100SET`

```python
rss_raw = [list(r) for r in ws_rss.iter_rows(min_row=1, max_row=44, values_only=True)]

# Row 2 (index 1) has year headers
year_to_col_rss = {}
for ci, v in enumerate(rss_raw[1]):
    yr = int(str(v).split()[0])     # handles "2005 (แก้เเล้ว)" → 2005
    year_to_col_rss[yr] = ci

# Extract values into rss dict
for yr, ci in year_to_col_rss.items():
    for mi in range(12):
        rss[(yr, mi+1)] = {
            'set':    rss_raw[2 + mi][ci],   # rows 3-14
            'set100': rss_raw[17 + mi][ci],  # rows 18-29
            'rf':     rss_raw[32 + mi][ci],  # rows 33-44
        }
```

### Step 1b — Reading `returnprice`

```python
# Load entire sheet into memory (1-indexed conceptually)
rp_rows = [list(row) for row in ws_rp.iter_rows(values_only=True)]

# Build date_col_map from CPF block (always row index 1 = sheet row 2)
# Maps 0-based col index → (calendar_year, calendar_month)
for ci in range(23, len(cpf_date_row)):
    v = cpf_date_row[ci]
    if hasattr(v, 'year'):
        date_col_map[ci] = (v.year, v.month)

# Parse stock blocks (every 5 rows starting at row index 1)
for bi in range(n_blocks):
    date_ri = 1 + bi * 5        # Date row index (0-based)
    roi_ri  = date_ri + 1       # ROI row index

    # Find ticker name in year columns (0-based cols 1..21)
    ticker = next(v for v in date_row[1:22] if isinstance(v, str))

    # Map all date columns to their ROI values
    roi_data[ticker] = {
        date_col_map[ci]: float(roi_row[ci])
        for ci in date_col_map if roi_row[ci] is not None
    }
```

### get_monthly_data — building the 12 monthly values

```python
def year_col_indices_asc(year):
    # Year Y block starts at 0-based col index 23 + (2025-Y)*12
    start = 23 + (2025 - year) * 12
    cols  = list(range(start, start + 12))
    return list(reversed(cols))    # reverse = oldest month first

def get_monthly_data(tickers, year):
    col_indices = year_col_indices_asc(year)
    months      = [date_col_map.get(ci) for ci in col_indices]  # (yr, mth) tuples

    # Per-stock ROI: look up each (cal_year, cal_month) in roi_data
    stock_rois = [
        [roi_data.get(t, {}).get(dt) for dt in months]
        for t in tickers
    ]

    # Portfolio return = equal-weight mean of available stocks
    port_ret = [
        np.mean([s[mi] for s in stock_rois if s[mi] is not None]) or None
        for mi in range(12)
    ]

    # NAV / Peak / Drawdown built iteratively
    # Benchmark: look up rss[(cal_year, cal_month)]
```

### compute_metrics — the 7 statistics

```python
def compute_metrics(port_ret, set_vals, rf_vals):
    rf_mon = [r / 12 for r in rf_vals]   # annual % → monthly %

    # Only use months where all three values are available
    valid = [(p, m, r) for p, m, r in zip(port_ret, set_vals, rf_mon)
             if all(x is not None for x in (p, m, r))]

    p, mkt, rf = np.array(valid).T

    mean_p  = np.mean(p)
    var_p   = np.var(p, ddof=1)
    std_p   = np.std(p, ddof=1)
    mean_rf = np.mean(rf)
    sharpe  = (mean_p - mean_rf) / std_p

    exc_p = p   - rf
    exc_m = mkt - rf
    beta  = np.cov(exc_p, exc_m, ddof=1)[0,1] / np.var(exc_m, ddof=1)
    alpha = mean_p - mean_rf - beta * (np.mean(mkt) - mean_rf)

    # MDD computed separately from full port_ret series (including None months)
```

---

## 8. Important Conventions & Gotchas

### Rf unit conversion
Rf values in `Return SET100SET` are **annual percentage rates** (e.g., 1.84 = 1.84% per year).  
The script converts to monthly: `rf_monthly = rf_annual / 12`.

### Missing stock data
Some stocks are not in SET100 for all years. When a ticker has no ROI for a given (year, month):
- The cell is `None` in `Performance update`
- That stock is **excluded** from the portfolio return average for that month (not treated as 0)

### Merged cells in `Out put ที่ต้องการ`
The sheet has merged cells. Before clearing and rewriting, the script calls:
```python
for rng in list(ws_op.merged_cells.ranges):
    ws_op.unmerge_cells(str(rng))
```
Without this, `cell.value = None` raises `AttributeError: 'MergedCell' attribute is read-only`.

### Opening workbook twice
- **First open:** `read_only=True, data_only=True` — fast, for reading source data
- **Second open:** `data_only=True` (write mode) — for writing output sheets  
  Loading the full workbook takes longer but is required to write to it.

### "2005 portfolio" ≠ calendar year 2005 returns
The `returnprice` year-2005 block covers **Mar 2005 – Feb 2006**.  
The benchmark year-2005 column in `Return SET100SET` covers **Jan 2005 – Dec 2005**.  
These are matched **positionally** (month 1 of each = first item in array) as per the original template convention.

### KMC and other tickers with no data
Some tickers (especially older/delisted stocks) may have `None` ROI for certain months. The portfolio return is still computed as the mean of whatever stocks do have data that month.

---

## 9. How to Re-run

### Prerequisites
```
Python 3.12+
pip install openpyxl numpy
```

### Run
```bash
cd "d:\Projects\invest-Factor"
python create_performance_update.py
```

### Expected output
```
Opening workbook (read-only)…
Reading Return SET100SET…   → RSS keys loaded: 264
Reading returnprice…        → Stocks loaded: 278  unique tickers: 277
Reading year sheets…        → 63 ports per year, 21 years
Computing Performance update rows…
  1/1323 (0%)  …
  …
Total rows prepared: 29107
Opening workbook for writing…
Writing rows…
Updating 'Out put ที่ต้องการ'…
  Wrote 1323 rows
Saving file…
Done!
  'Performance update' : 29107 rows
  'Out put ที่ต้องการ' : 1323 data rows
```

### Runtime
~3–5 minutes (dominated by loading the 1,431 × 447 `returnprice` sheet and writing ~29k rows).

---

## Quick Reference Card

```
YEAR SHEET layout
  Row 3  : Port names  (col = port_start, every port group starts here)
  Row 4  : Column labels per port
  Rows 5–34 : Rank 1–30 tickers  (ticker at col port_start + 1)
  Port widths: 1F=5, 2F=6, 3F=7, 4F=8, 5F=9, 6F=10 columns

RETURNPRICE layout
  Row 1       : Year labels for monthly blocks
  Blocks 2,7,12,17,… (+5 each) :
    [0] Date row  (col 23='Date', col 24+ = datetime)
    [1] ROI row   (col 23='ROI',  col 24+ = monthly %)
  Year Y block : start_col(1-idx) = 24 + (2025−Y)×12  (12 cols)
  Order within block : NEWEST first → must reverse for Month 1..12

RETURN SET100SET layout
  Year Y → column (Y−2003) [1-indexed]
  SET    : rows 3–14  (months 01–12)
  SET100 : rows 18–29 (months 01–12)
  Rf     : rows 33–44 (months 01–12)  [annual %]

METRICS formulas
  rf_monthly = rf_annual / 12
  Mean       = avg(port_ret)
  Var        = sample_var(port_ret)
  Stdev      = sqrt(Var)
  Sharpe     = (Mean − avg_rf) / Stdev
  MDD        = min( (NAV − running_peak) / running_peak )
  Beta       = Cov(exc_port, exc_mkt) / Var(exc_mkt)    [excess = ret − rf_monthly]
  Alpha      = Mean − avg_rf − Beta×(avg_mkt − avg_rf)
```
