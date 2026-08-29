# -*- coding: utf-8 -*-
"""Generate TCM sector 5-year comparison report from Excel data."""
import openpyxl
import json
import os

EXCEL_PATH = os.path.join(os.path.dirname(__file__), '中证A500成分股行业分类_排序后——中药.xlsx')
OUTPUT_PATH = os.path.join(os.path.dirname(__file__), '中证A500中药板块9家公司2021-2025年五年全方位深度对比.md')

wb = openpyxl.load_workbook(EXCEL_PATH, data_only=True)
ws = wb.active

# Read all data into list of dicts
companies = []
for row_idx in range(3, ws.max_row + 1):
    code = ws.cell(row=row_idx, column=1).value
    if not code:
        continue
    comp = {}
    for col_idx in range(1, ws.max_column + 1):
        val = ws.cell(row=row_idx, column=col_idx).value
        comp[col_idx - 1] = val  # 0-indexed
    companies.append(comp)

print(f"Loaded {len(companies)} companies: {[c[1] for c in companies]}")

# Helper functions
def fmt_pct(val, decimals=2):
    """Convert decimal to percentage string."""
    if val is None or val == '' or val == '--':
        return '—'
    if isinstance(val, str):
        if val == '#NUM!' or val == '#DIV/0!':
            return '—'
        try:
            val = float(val)
        except:
            return '—'
    return f"{val * 100:.{decimals}f}%"

def fmt_num(val, decimals=2):
    """Format number."""
    if val is None or val == '' or val == '--':
        return '—'
    if isinstance(val, str):
        if val == '#NUM!' or val == '#DIV/0!':
            return '—'
        try:
            val = float(val)
        except:
            return '—'
    return f"{val:.{decimals}f}"

def fmt_date(val):
    """Format date."""
    if val is None or val == '' or val == '--':
        return '—'
    if hasattr(val, 'strftime'):
        return val.strftime('%Y-%m-%d')
    s = str(val)
    if ' 00:00:00' in s:
        s = s.replace(' 00:00:00', '')
    return s

def fmt_pe(val):
    """Format PE - could be negative (loss)."""
    if val is None or val == '' or val == '--':
        return '—'
    if isinstance(val, str):
        try:
            val = float(val)
        except:
            return val
    if val < 0:
        return '亏损'
    return f"{val:.2f}"

def fmt_pctile(val):
    """Format percentile."""
    if val is None or val == '' or val == '--':
        return '—'
    if isinstance(val, str):
        try:
            val = float(val)
        except:
            return '—'
    return f"{val * 100:.2f}%"

def fmt_pct_val(val, decimals=2):
    """Format a numeric value (already in decimal) as percentage string."""
    if val is None:
        return '—'
    return f"{val * 100:.{decimals}f}%"

def get_num(val):
    """Get numeric value, return None if not available."""
    if val is None or val == '' or val == '--':
        return None
    if isinstance(val, str):
        if val == '#NUM!' or val == '#DIV/0!':
            return None
        try:
            return float(val)
        except:
            return None
    return float(val)

def safe_avg(vals):
    """Calculate average of available values."""
    nums = [get_num(v) for v in vals]
    nums = [n for n in nums if n is not None]
    if not nums:
        return None
    return sum(nums) / len(nums)

# Extract data for each company
data = []
for c in companies:
    d = {}
    d['code'] = str(c[0])
    d['name'] = c[1]
    d['full_name'] = c[2]
    d['exchange'] = c[3]
    d['main_biz'] = c[8]
    d['nature'] = c[9]
    d['list_date'] = fmt_date(c[10])
    d['issue_pe'] = c[11] if c[11] else '—'
    d['employees'] = c[12]
    d['controller'] = c[13] if c[13] else '—'
    d['ultimate_ctrl'] = c[14] if c[14] else '—'
    d['top10_pct'] = fmt_pct(c[15])
    d['top10_float_pct'] = fmt_pct(c[16])

    # Institutional holdings (4 periods as in template)
    d['inst_2025ann'] = fmt_pct(c[17])
    d['inst_2025h1'] = fmt_pct(c[18])
    d['inst_2024ann'] = fmt_pct(c[19])
    d['inst_2024h1'] = fmt_pct(c[20])

    # Market cap
    d['mkt_cap'] = fmt_num(c[22])
    d['float_cap'] = fmt_num(c[23])

    # Valuation
    d['pe'] = fmt_pe(c[24])
    d['pe_pctile'] = fmt_pctile(c[25])
    d['pb'] = fmt_num(c[26])
    d['pb_pctile'] = fmt_pctile(c[27])
    d['div_yield'] = fmt_pct(c[28])
    d['payout_ratio'] = fmt_pct(c[29])
    d['div_financing'] = fmt_pct(c[30])

    # Goodwill
    d['goodwill'] = fmt_num(c[31])
    gw_pct = get_num(c[32])
    d['goodwill_pct'] = fmt_pct(c[32]) if gw_pct is not None else '—'

    # ROE 5 years + avg
    d['roe_2025'] = fmt_pct(c[33])
    d['roe_2024'] = fmt_pct(c[34])
    d['roe_2023'] = fmt_pct(c[35])
    d['roe_2022'] = fmt_pct(c[36])
    d['roe_2021'] = fmt_pct(c[37])
    roe_avg = get_num(c[38])
    d['roe_avg'] = fmt_pct(c[38]) if roe_avg is not None else '—'

    # Deducted profit growth 5 years (no avg column, calculate)
    dg_vals = [c[39], c[40], c[41], c[42], c[43]]
    d['dg_2025'] = fmt_pct(c[39])
    d['dg_2024'] = fmt_pct(c[40])
    d['dg_2023'] = fmt_pct(c[41])
    d['dg_2022'] = fmt_pct(c[42])
    d['dg_2021'] = fmt_pct(c[43])
    dg_avg = safe_avg(dg_vals)
    d['dg_avg'] = fmt_pct_val(dg_avg) if dg_avg is not None else '—'

    # Gross margin
    d['gm_2025'] = fmt_pct(c[44])
    d['gm_2024'] = fmt_pct(c[45])
    d['gm_2023'] = fmt_pct(c[46])
    d['gm_2022'] = fmt_pct(c[47])
    d['gm_2021'] = fmt_pct(c[48])
    gm_avg = get_num(c[49])
    d['gm_avg'] = fmt_pct(c[49]) if gm_avg is not None else '—'

    # Net margin
    d['nm_2025'] = fmt_pct(c[50])
    d['nm_2024'] = fmt_pct(c[51])
    d['nm_2023'] = fmt_pct(c[52])
    d['nm_2022'] = fmt_pct(c[53])
    d['nm_2021'] = fmt_pct(c[54])
    nm_avg = get_num(c[55])
    d['nm_avg'] = fmt_pct(c[55]) if nm_avg is not None else '—'

    # Debt ratio
    d['dr_2025'] = fmt_pct(c[56])
    d['dr_2024'] = fmt_pct(c[57])
    d['dr_2023'] = fmt_pct(c[58])
    d['dr_2022'] = fmt_pct(c[59])
    d['dr_2021'] = fmt_pct(c[60])
    dr_avg = get_num(c[61])
    d['dr_avg'] = fmt_pct(c[61]) if dr_avg is not None else '—'

    # Operating cash flow
    d['ocf_2025'] = fmt_num(c[62])
    d['ocf_2024'] = fmt_num(c[63])
    d['ocf_2023'] = fmt_num(c[64])
    d['ocf_2022'] = fmt_num(c[65])
    d['ocf_2021'] = fmt_num(c[66])
    d['ocf_avg'] = fmt_num(c[67])
    ocf_cagr = get_num(c[68])
    d['ocf_cagr'] = fmt_pct(c[68]) if ocf_cagr is not None else '—'

    # Stock price (backward adjusted)
    d['price_now'] = fmt_num(c[137])
    d['price_1y'] = fmt_num(c[138])
    d['price_3y'] = fmt_num(c[139])
    d['price_5y'] = fmt_num(c[140])
    d['price_10y'] = fmt_num(c[141])
    d['ret_1y'] = fmt_pct(c[142])
    d['ret_3y'] = fmt_pct(c[143])
    d['ret_5y'] = fmt_pct(c[144])
    d['ret_10y'] = fmt_pct(c[145])

    # 2025 financial snapshot
    d['capex_2025'] = fmt_num(c[69])
    d['fcf_2025'] = fmt_num(c[76])
    d['rev_2025'] = fmt_num(c[83])
    d['da_2025'] = fmt_num(c[95])
    d['cash_2025'] = fmt_num(c[108])
    d['debt_2025'] = fmt_num(c[115])
    d['cash_eq_2025'] = fmt_num(c[122])
    d['equity_2025'] = fmt_num(c[127])

    # FCF conversion rate (5yr avg)
    fcf_conv = get_num(c[94])
    d['fcf_conv'] = fmt_pct(c[94]) if fcf_conv is not None else '—'

    # Capex/DA ratio (5yr avg)
    capex_da = get_num(c[107])
    d['capex_da'] = fmt_num(c[107], 2) if capex_da is not None else '—'

    # Net debt ratio (5yr avg - calculate from 5 years)
    ndr_vals = [c[132], c[133], c[134], c[135], c[136]]
    ndr_avg = safe_avg(ndr_vals)
    d['ndr_avg'] = fmt_pct_val(ndr_avg) if ndr_avg is not None else '—'

    data.append(d)

# Fix: fmt_pct_val function (defined above)

for d in data:
    # Recalculate dg_avg
    pass  # Already done above, just need fmt_pct_val available

# Actually need to redo the dg_avg formatting since fmt_pct_val wasn't defined yet
# Let me just collect raw numeric values for scoring
print("\n=== Extracting numeric data for scoring ===")
for d in data:
    c = companies[data.index(d)]
    # ROE 5yr avg
    d['roe_avg_num'] = get_num(c[38])
    # Deducted growth avg
    dg_vals = [get_num(c[39]), get_num(c[40]), get_num(c[41]), get_num(c[42]), get_num(c[43])]
    d['dg_avg_num'] = safe_avg(dg_vals)
    # FCF conversion rate
    d['fcf_conv_num'] = get_num(c[94])
    # Capex/DA ratio
    d['capex_da_num'] = get_num(c[107])
    # Gross margin avg
    d['gm_avg_num'] = get_num(c[49])
    # Goodwill pct
    d['gw_pct_num'] = get_num(c[32])
    # Net debt ratio avg
    ndr_vals = [get_num(c[132]), get_num(c[133]), get_num(c[134]), get_num(c[135]), get_num(c[136])]
    d['ndr_avg_num'] = safe_avg(ndr_vals)

    # Fix dg_avg display
    if d['dg_avg_num'] is not None:
        d['dg_avg'] = fmt_pct_val(d['dg_avg_num'])
    # Fix ndr_avg display
    if d['ndr_avg_num'] is not None:
        d['ndr_avg'] = fmt_pct_val(d['ndr_avg_num'])

    print(f"{d['name']}: ROE_avg={d['roe_avg_num']}, DG_avg={d['dg_avg_num']}, "
          f"FCF_conv={d['fcf_conv_num']}, Capex/DA={d['capex_da_num']}, "
          f"GM_avg={d['gm_avg_num']}, GW_pct={d['gw_pct_num']}, NDR_avg={d['ndr_avg_num']}")

# === Calculate composite scores ===
print("\n=== Calculating composite scores ===")

# Collect values for min-max
roe_vals = [d['roe_avg_num'] for d in data if d['roe_avg_num'] is not None]
dg_vals = [d['dg_avg_num'] for d in data if d['dg_avg_num'] is not None]
ndr_vals = [d['ndr_avg_num'] for d in data if d['ndr_avg_num'] is not None]
fcf_vals = [d['fcf_conv_num'] for d in data if d['fcf_conv_num'] is not None]
capex_da_vals = [d['capex_da_num'] for d in data if d['capex_da_num'] is not None]
gm_vals = [d['gm_avg_num'] for d in data if d['gm_avg_num'] is not None]
gw_vals = [d['gw_pct_num'] for d in data if d['gw_pct_num'] is not None]

roe_min, roe_max = min(roe_vals), max(roe_vals)
dg_min, dg_max = min(dg_vals), max(dg_vals)
ndr_min, ndr_max = min(ndr_vals), max(ndr_vals)
fcf_min, fcf_max = min(fcf_vals), max(fcf_vals)
capex_da_max_dev = max(abs(v - 1) for v in capex_da_vals)  # max deviation from 1
gm_min, gm_max = min(gm_vals), max(gm_vals)

print(f"ROE: min={roe_min}, max={roe_max}")
print(f"DG: min={dg_min}, max={dg_max}")
print(f"NDR: min={ndr_min}, max={ndr_max}")
print(f"FCF: min={fcf_min}, max={fcf_max}")
print(f"Capex/DA max_dev={capex_da_max_dev}")
print(f"GM: min={gm_min}, max={gm_max}")

for d in data:
    scores = {}

    # ROE (20%)
    if d['roe_avg_num'] is not None and roe_max > roe_min:
        scores['roe'] = (d['roe_avg_num'] - roe_min) / (roe_max - roe_min) * 20
    else:
        scores['roe'] = 0

    # Deducted growth (18%)
    if d['dg_avg_num'] is not None and dg_max > dg_min:
        scores['dg'] = (d['dg_avg_num'] - dg_min) / (dg_max - dg_min) * 18
    else:
        scores['dg'] = 0

    # Net debt ratio (18%, reverse)
    if d['ndr_avg_num'] is not None and ndr_max > ndr_min:
        scores['ndr'] = (ndr_max - d['ndr_avg_num']) / (ndr_max - ndr_min) * 18
    else:
        scores['ndr'] = 0

    # FCF conversion (18%)
    if d['fcf_conv_num'] is not None and fcf_max > fcf_min:
        scores['fcf'] = (d['fcf_conv_num'] - fcf_min) / (fcf_max - fcf_min) * 18
    else:
        scores['fcf'] = 0

    # Capex/DA (16%, closer to 1 is better)
    if d['capex_da_num'] is not None and capex_da_max_dev > 0:
        scores['capex_da'] = (1 - abs(d['capex_da_num'] - 1) / capex_da_max_dev) * 16
    else:
        scores['capex_da'] = 0

    # Gross margin (5%)
    if d['gm_avg_num'] is not None and gm_max > gm_min:
        scores['gm'] = (d['gm_avg_num'] - gm_min) / (gm_max - gm_min) * 5
    else:
        scores['gm'] = 0

    # Goodwill (5%, tiered)
    if d['gw_pct_num'] is not None:
        gw = d['gw_pct_num']
        if gw < 0.10:
            scores['gw'] = 5.0
        elif gw <= 0.30:
            scores['gw'] = 5 * (0.30 - gw) / (0.30 - 0.10)
        else:
            scores['gw'] = 0.0
    else:
        scores['gw'] = 5.0  # No goodwill = safe

    d['scores'] = scores
    d['total_score'] = sum(scores.values())
    print(f"{d['name']}: ROE={scores['roe']:.2f}, DG={scores['dg']:.2f}, "
          f"NDR={scores['ndr']:.2f}, FCF={scores['fcf']:.2f}, "
          f"Capex/DA={scores['capex_da']:.2f}, GM={scores['gm']:.2f}, "
          f"GW={scores['gw']:.2f}, TOTAL={d['total_score']:.2f}")

# Sort by total score descending
data_sorted = sorted(data, key=lambda x: x['total_score'], reverse=True)

# Save extracted data to JSON for verification
with open(os.path.join(os.path.dirname(__file__), '_tcm_data.json'), 'w', encoding='utf-8') as f:
    json.dump([{k: v for k, v in d.items() if not k.endswith('_num')} for d in data],
              f, ensure_ascii=False, indent=2)

print("\n=== Data extraction and scoring complete ===")
print(f"Top: {data_sorted[0]['name']} ({data_sorted[0]['total_score']:.2f})")
print(f"Bottom: {data_sorted[-1]['name']} ({data_sorted[-1]['total_score']:.2f})")
