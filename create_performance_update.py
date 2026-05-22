# -*- coding: utf-8 -*-
"""
สร้าง sheet "Performance update" ใน Project Invest Factor.xlsx
ดึงข้อมูลจาก:
  - returnprice  : ROI รายเดือนของแต่ละหุ้น
  - Return SET100SET : ผลตอบแทน SET, SET100, Rf (1-M T-bill) รายปี
  - sheets 2005-2025 : ชื่อ Port และ Ticker rank 1-30

โครงสร้าง output (ต่อ 1 port-year):
  Row 0 : Year | Port Name | "" | ticker1..30 | "" | "Port Return" | "NAV" | "Peak" | "DD" | "SET100" | "SET" | "Rf"
  Row 1-12 : "" | "" | MM/YYYY | roi1..30 | "" | port_ret | nav | peak | dd | set100 | set | rf
  Row 13   : "" | "" | "WT"    | 1/30 × 30 | ... (blank)
  Row 14   : "" | "" | "mean"  | mean_value
  Row 15   : "" | "" | "var"   | var_value
  Row 16   : "" | "" | "stdev" | stdev_value
  Row 17   : "" | "" | "sharpe"| sharpe_value
  Row 18   : "" | "" | "MDD"   | mdd_value
  Row 19   : "" | "" | "beta"  | beta_value
  Row 20   : "" | "" | "alpha" | alpha_value
  (blank separator row)
"""

import sys, os
sys.stdout.reconfigure(encoding='utf-8') if hasattr(sys.stdout, 'reconfigure') else None

from openpyxl import load_workbook
import numpy as np

FILE = r'd:\Projects\invest-Factor\Project Invest Factor.xlsx'

# ── column layout ────────────────────────────────────────────────
YEAR_COL    = 1   # A
PORT_COL    = 2   # B
NOTE_COL    = 3   # C
STOCK_START = 4   # D  (D..AG = cols 4..33, 30 stocks)
STOCK_END   = 33  # AG
BLANK_COL   = 34  # AH
PORT_RET    = 35  # AI
NAV_COL     = 36  # AJ
PEAK_COL    = 37  # AK
DD_COL      = 38  # AL
SET100_COL  = 39  # AM
SET_COL     = 40  # AN
RF_COL      = 41  # AO
TOTAL_COLS  = 41
# ─────────────────────────────────────────────────────────────────


def pad(lst, length, fill=None):
    lst = list(lst)
    while len(lst) < length:
        lst.append(fill)
    return lst[:length]


# ══════════════════════════════════════════════════════════════════
# 1.  Read all source data (read-only, fast)
# ══════════════════════════════════════════════════════════════════
print("Opening workbook (read-only)…")
wb_r = load_workbook(FILE, read_only=True, data_only=True)


# ── 1a. Return SET100SET ──────────────────────────────────────────
# Layout:
#   Row 2         : headers  col2='2005...', col3='2006...', … col22=2025, col23=2026
#   Rows 3-14     : SET      months 01-12
#   Rows 18-29    : SET100   months 01-12
#   Rows 33-44    : Rf       months 01-12
print("Reading Return SET100SET…")
ws_rss = wb_r['Return SET100SET']
rss_raw = [list(r) for r in ws_rss.iter_rows(min_row=1, max_row=44, values_only=True)]

# build year → col index (0-based)
year_to_col_rss = {}
for ci, v in enumerate(rss_raw[1]):          # row 2 → index 1
    if v is None:
        continue
    try:
        yr = int(str(v).split()[0])
    except Exception:
        continue
    if 2005 <= yr <= 2026:
        year_to_col_rss[yr] = ci

# rss[(year, month)] = {'set': x, 'set100': x, 'rf': x}
def to_pct(v):
    """Convert Excel decimal fraction to percentage points (0.0523 → 5.23)."""
    return float(v) * 100.0 if v is not None else None

rss = {}
for yr, ci in year_to_col_rss.items():
    for mi in range(12):
        month = mi + 1
        rss[(yr, month)] = {
            'set':    to_pct(rss_raw[2 + mi][ci]),   # rows 3-14  → index 2-13
            'set100': to_pct(rss_raw[17 + mi][ci]),  # rows 18-29 → index 17-28
            'rf':     rss_raw[32 + mi][ci],           # rows 33-44 — annual %, stored as plain number (e.g. 1.5)
        }

print(f"  RSS keys loaded: {len(rss)}")


# ── 1b. returnprice ───────────────────────────────────────────────
# Structure:
#   Row 1           : year-group labels (col 2-22 = 2005-2025 for annual section;
#                     col 24+ = year for 12-month monthly blocks)
#   Blocks of 5 rows starting at row 2, 7, 12, …
#     Block row 0   : Date row  (col 23 = 'Date',  col 24+ = datetime objects)
#     Block row 1   : ROI row   (col 23 = 'ROI',   col 24+ = monthly % returns)
#   Year Y monthly block: cols 24+(2025-Y)*12  ..  35+(2025-Y)*12  (1-indexed)
#   Values are in DESCENDING date order (newest = left)
#   → reverse to get chronological (oldest first = month 1 of portfolio year)
print("Reading returnprice (loading all rows into memory – may take ~30s)…")
ws_rp = wb_r['returnprice']
rp_rows = []
for row in ws_rp.iter_rows(values_only=True):
    rp_rows.append(list(row))
print(f"  Loaded {len(rp_rows)} rows × {len(rp_rows[0]) if rp_rows else 0} cols")

# Build date map from the CPF block (row 2, index 1 in rp_rows)
# col 24..max  →  (calendar_year, calendar_month)
date_col_map = {}       # 0-based col index  →  (cal_year, cal_month)
cpf_date_row = rp_rows[1]   # row 2 (0-indexed = 1)
for ci in range(23, len(cpf_date_row)):   # col 24 onwards (0-based: 23..)
    v = cpf_date_row[ci]
    if v is not None and hasattr(v, 'year'):
        date_col_map[ci] = (v.year, v.month)

print(f"  Date columns mapped: {len(date_col_map)}")

# For each portfolio year, store the 12 col indices in ASCENDING date order
# (oldest first = month 1)
def year_col_indices_asc(year):
    """Return 12 col indices (0-based) for portfolio year Y, oldest → newest."""
    start_ci = 23 + (2025 - year) * 12   # 0-based: col 24 → index 23
    cols = list(range(start_ci, start_ci + 12))
    return list(reversed(cols))           # reverse: oldest first

# Build roi_data: ticker → {(cal_year, cal_month): roi_pct}
roi_data = {}
n_blocks = 0
for bi in range((len(rp_rows) - 2) // 5 + 1):
    date_ri = 1 + bi * 5            # 0-based row index of Date row
    roi_ri  = date_ri + 1

    if roi_ri >= len(rp_rows):
        break

    date_row_vals = rp_rows[date_ri]
    roi_row_vals  = rp_rows[roi_ri]

    # Identify ticker from year columns (0-based cols 1..21 = sheet cols 2..22)
    ticker = None
    for ci in range(1, 22):
        v = date_row_vals[ci] if ci < len(date_row_vals) else None
        if v and isinstance(v, str):
            ticker = v.strip()
            break

    if not ticker:
        continue

    # Verify ROI label
    roi_label = roi_row_vals[22] if 22 < len(roi_row_vals) else None
    if roi_label != 'ROI':
        continue

    roi_data[ticker] = {}
    for ci, (cy, cm) in date_col_map.items():
        val = roi_row_vals[ci] if ci < len(roi_row_vals) else None
        if val is not None:
            try:
                roi_data[ticker][(cy, cm)] = float(val) * 100.0  # decimal → % points
            except (TypeError, ValueError):
                pass
    n_blocks += 1

print(f"  Stocks loaded: {n_blocks}  unique tickers: {len(roi_data)}")


# ── 1c. Year sheets 2005-2025  ────────────────────────────────────
# Row 3 : port names (non-None = first col of each port group)
# Ticker column within port = port_name_col + 1 (0-based)
# Rows 5-34 : rank 1-30 tickers
print("Reading year sheets…")
year_ports = {}          # year → [(port_name, [ticker×30]), …]

for year in range(2005, 2026):
    ws_y = wb_r[str(year)]
    rows_y = [list(r) for r in
              ws_y.iter_rows(min_row=3, max_row=34, values_only=True)]
    # rows_y[0] = row 3, rows_y[2] = row 5, rows_y[31] = row 34

    row3 = rows_y[0]    # port names
    ports = []

    for ci, v in enumerate(row3):
        if v is None:
            continue
        port_name = str(v).strip()
        ticker_ci  = ci + 1          # ticker is 1 column to the right

        tickers = []
        for ri in range(2, 32):      # rows_y index 2..31 = sheet rows 5..34
            row = rows_y[ri]
            t = row[ticker_ci] if ticker_ci < len(row) else None
            tickers.append(str(t).strip() if t else None)

        ports.append((port_name, pad(tickers, 30)))

    year_ports[year] = ports
    print(f"  {year}: {len(ports)} ports")

wb_r.close()
print("Source data loaded.\n")


# ══════════════════════════════════════════════════════════════════
# 2.  Helper functions
# ══════════════════════════════════════════════════════════════════

def get_monthly_data(tickers, year):
    """
    Return parallel lists (length 12, oldest month first) for:
      port_ret, nav, peak, dd, set100_vals, set_vals, rf_vals, month_labels
      stock_rois : list of 30 lists, each length 12
    """
    col_indices = year_col_indices_asc(year)   # 12 col indices oldest→newest
    months = [date_col_map.get(ci) for ci in col_indices]  # (cal_yr, cal_mth) or None

    # ── individual stock ROIs ──
    stock_rois = []
    for ticker in tickers:
        m_rois = []
        for dt in months:
            if ticker and ticker in roi_data and dt is not None:
                m_rois.append(roi_data[ticker].get(dt))
            else:
                m_rois.append(None)
        stock_rois.append(m_rois)

    # ── benchmark ──
    set100_vals, set_vals, rf_vals = [], [], []
    for dt in months:
        bench = rss.get(dt, {}) if dt else {}
        set100_vals.append(bench.get('set100'))
        set_vals.append(bench.get('set'))
        rf_vals.append(bench.get('rf'))

    # ── portfolio return per month (equal-weight mean of available stocks) ──
    port_ret = []
    for mi in range(12):
        rois = [stock_rois[si][mi] for si in range(len(tickers))
                if stock_rois[si][mi] is not None]
        port_ret.append(float(np.mean(rois)) if rois else None)

    # ── NAV / Peak / Drawdown ──
    nav_vals, peak_vals, dd_vals = [], [], []
    cur_nav, cur_peak = 1.0, 1.0
    for r in port_ret:
        if r is None:
            nav_vals.append(None); peak_vals.append(None); dd_vals.append(None)
        else:
            cur_nav  *= (1.0 + r / 100.0)
            cur_peak  = max(cur_peak, cur_nav)
            nav_vals.append(cur_nav)
            peak_vals.append(cur_peak)
            dd_vals.append((cur_nav - cur_peak) / cur_peak)

    # ── month labels ──
    month_labels = [
        f"{dt[1]:02d}/{dt[0]}" if dt else f"{i+1:02d}"
        for i, dt in enumerate(months)
    ]

    return (port_ret, nav_vals, peak_vals, dd_vals,
            set100_vals, set_vals, rf_vals,
            stock_rois, month_labels)


def compute_metrics(port_ret, set_vals, rf_vals):
    """Return dict with mean, var, stdev, sharpe, mdd, beta, alpha."""
    # Rf values from Return SET100SET are annual %; convert to monthly %
    def safe_rf_monthly(rf_ann):
        return (rf_ann / 12.0) if rf_ann is not None else None

    rf_mon = [safe_rf_monthly(r) for r in rf_vals]

    # Valid triplets (port, set_market, rf) for beta/alpha/sharpe
    valid = [(p, m, r) for p, m, r in zip(port_ret, set_vals, rf_mon)
             if p is not None and m is not None and r is not None]

    # MDD from full series
    cur_nav, cur_peak = 1.0, 1.0
    mdd = 0.0
    for r in port_ret:
        if r is not None:
            cur_nav  *= (1.0 + r / 100.0)
            cur_peak  = max(cur_peak, cur_nav)
            mdd       = min(mdd, (cur_nav - cur_peak) / cur_peak)

    if len(valid) < 2:
        return dict(mean=None, var=None, stdev=None,
                    sharpe=None, mdd=mdd, beta=None, alpha=None)

    p_arr  = np.array([v[0] for v in valid])
    m_arr  = np.array([v[1] for v in valid])
    rf_arr = np.array([v[2] for v in valid])

    mean_p  = float(np.mean(p_arr))
    var_p   = float(np.var(p_arr,  ddof=1))
    std_p   = float(np.std(p_arr,  ddof=1))
    mean_rf = float(np.mean(rf_arr))

    sharpe = ((mean_p - mean_rf) / std_p) if std_p > 0 else None

    exc_p = p_arr  - rf_arr
    exc_m = m_arr  - rf_arr
    var_m = float(np.var(exc_m, ddof=1))

    if var_m > 0:
        cov_pm = float(np.cov(exc_p, exc_m, ddof=1)[0, 1])
        beta   = cov_pm / var_m
    else:
        beta = 0.0

    alpha = mean_p - mean_rf - beta * (float(np.mean(m_arr)) - mean_rf)

    return dict(mean=mean_p, var=var_p, stdev=std_p,
                sharpe=sharpe, mdd=mdd, beta=beta, alpha=alpha)


# ══════════════════════════════════════════════════════════════════
# 3.  Build all rows in memory, then write once
# ══════════════════════════════════════════════════════════════════
print("Computing Performance update rows…")

all_rows   = []   # rows for "Performance update" sheet
output_data = []  # (year, port_idx_in_year, port_name, metrics) for "Out put ที่ต้องการ"

# Global header (row 1)
hdr = ['Year', 'Port Name', 'Month/Note']
hdr += [f'Stock {i}' for i in range(1, 31)]
hdr += ['', 'Port Return (%)', 'NAV', 'Peak', 'Drawdown',
        'SET100 (%)', 'SET (%)', 'Rf (Annual %)']
all_rows.append(hdr)

YEARS  = list(range(2005, 2026))
done   = 0
total  = sum(len(year_ports.get(yr, [])) for yr in YEARS)

for year in YEARS:
    ports = year_ports.get(year, [])

    for port_idx, (port_name, tickers) in enumerate(ports):
        done += 1
        if done % 200 == 1:
            pct = done / total * 100
            print(f"  {done}/{total} ({pct:.0f}%)  year={year}  port={port_name[:20]}")

        (port_ret, nav_vals, peak_vals, dd_vals,
         set100_v, set_v, rf_v,
         stock_rois, month_labels) = get_monthly_data(tickers, year)

        metrics = compute_metrics(port_ret, set_v, rf_v)

        # ── collect for "Out put ที่ต้องการ" ─────────────────
        output_data.append((year, port_idx, port_name, metrics))

        # ── block header row ──────────────────────────────────
        bh = [year, port_name, '']
        bh += [t or '' for t in tickers]
        bh  = pad(bh, STOCK_END + 1)        # cols 1..33 filled
        bh += ['', 'Port Return (%)', 'NAV', 'Peak', 'Drawdown',
               'SET100 (%)', 'SET (%)', 'Rf (Annual %)']
        all_rows.append(bh)

        # ── 12 monthly data rows ──────────────────────────────
        for mi in range(12):
            row = [None, None, month_labels[mi]]
            for si in range(30):
                row.append(stock_rois[si][mi] if si < len(stock_rois) else None)
            row.append(None)                # blank col 34
            row.append(port_ret[mi])
            row.append(nav_vals[mi])
            row.append(peak_vals[mi])
            row.append(dd_vals[mi])
            row.append(set100_v[mi])
            row.append(set_v[mi])
            row.append(rf_v[mi])
            all_rows.append(row)

        # ── WT row ────────────────────────────────────────────
        wt_row = [None, None, 'WT']
        wt_row += [round(1.0 / 30, 10)] * 30
        all_rows.append(wt_row)

        # ── Metrics rows ──────────────────────────────────────
        for label, key in [('mean',   'mean'),
                            ('var',    'var'),
                            ('stdev',  'stdev'),
                            ('sharpe', 'sharpe'),
                            ('MDD',    'mdd'),
                            ('beta',   'beta'),
                            ('alpha',  'alpha')]:
            all_rows.append([None, None, label, metrics[key]])

        # blank separator
        all_rows.append([None])

print(f"\nTotal rows prepared: {len(all_rows)}")


# ══════════════════════════════════════════════════════════════════
# 4.  Write to workbook
# ══════════════════════════════════════════════════════════════════
print("Opening workbook for writing…")
wb_w = load_workbook(FILE, data_only=True)

if 'Performance update' in wb_w.sheetnames:
    del wb_w['Performance update']

ws_out = wb_w.create_sheet('Performance update')
print("Writing rows…")

for i, row in enumerate(all_rows):
    ws_out.append(row if row is not None else [])
    if (i + 1) % 5000 == 0:
        print(f"  Written {i + 1}/{len(all_rows)} rows…")

# ══════════════════════════════════════════════════════════════════
# 5.  Write metrics to "Out put ที่ต้องการ" sheet
# ══════════════════════════════════════════════════════════════════
print("Updating 'Out put ที่ต้องการ'…")
ws_op = wb_w['Out put ที่ต้องการ']

# Unmerge any merged cells (rows 3+) before clearing
for rng in list(ws_op.merged_cells.ranges):
    ws_op.unmerge_cells(str(rng))

# Clear existing data rows (keep header in row 2, wipe row 3 onward)
for row_cells in ws_op.iter_rows(min_row=3, max_row=max(ws_op.max_row, 1325)):
    for cell in row_cells:
        cell.value = None

# Write header row 2 (overwrite to ensure correct labels)
op_headers = ['ปี', 'ชื่อ Port', 'Mean', 'Var', 'Stdev',
              'Sharpe Ratio', 'MDD', 'Beta', 'Alpha']
for ci, label in enumerate(op_headers, start=1):
    ws_op.cell(row=2, column=ci).value = label

# Write data: one row per (year, port), year shown only for port_idx == 0
write_row = 3
for year, port_idx, port_name, m in output_data:
    year_cell = year if port_idx == 0 else None
    ws_op.cell(write_row, 1).value = year_cell
    ws_op.cell(write_row, 2).value = port_name
    ws_op.cell(write_row, 3).value = m.get('mean')
    ws_op.cell(write_row, 4).value = m.get('var')
    ws_op.cell(write_row, 5).value = m.get('stdev')
    ws_op.cell(write_row, 6).value = m.get('sharpe')
    ws_op.cell(write_row, 7).value = m.get('mdd')
    ws_op.cell(write_row, 8).value = m.get('beta')
    ws_op.cell(write_row, 9).value = m.get('alpha')
    write_row += 1

print(f"  Wrote {write_row - 3} rows to 'Out put ที่ต้องการ'")

print("Saving file…")
wb_w.save(FILE)
print(f"\nDone!  Both sheets saved to:\n  {FILE}")
print(f"  'Performance update' : {len(all_rows)} rows")
print(f"  'Out put ที่ต้องการ' : {write_row - 3} data rows")
