# -*- coding: utf-8 -*-
"“”Generate complete TCM sector comparison Markdown article from Excel data.“”"
import openpyxl
import os

EXCEL_PATH = os.path.join(os.path.dirname(__file__), '中证A500成分股行业分类_排序后——中药.xlsx')
OUTPUT_PATH = os.path.join(os.path.dirname(__file__), '中证A500中药板块9家公司2021-2025年五年全方位深度对比.md')

wb = openpyxl.load_workbook(EXCEL_PATH, data_only=True)
ws = wb.active

# Read all companies
companies = []
for row_idx in range(3, ws.max_row + 1):
    code = ws.cell(row=row_idx, column=1).value
    if not code:
        continue
    row_data = {}
    for col_idx in range(1, ws.max_column + 1):
        row_data[col_idx - 1] = ws.cell(row=row_idx, column=col_idx).value
    companies.append(row_data)

# ========== Helper functions ==========
def gn(val):
    "“”Get numeric value.“”"
    if val is None or val == '' or val == '--':
        return None
    if isinstance(val, str):
        if val in ('#NUM!', '#DIV/0!'):
            return None
        try:
            return float(val)
        except:
            return None
    return float(val)

def fp(val, d=2):
    "“”Format percentage from decimal.“”"
    n = gn(val)
    if n is None:
        return '—'
    return f"{n*100:.{d}f}%"

def fn(val, d=2):
    "“”Format number.“”"
    n = gn(val)
    if n is None:
        return '—'
    return f"{n:.{d}f}"

def fd(val):
    "“”Format date.“”"
    if val is None or val == '' or val == '--':
        return '—'
    if hasattr(val, 'strftime'):
        return val.strftime('%Y-%m-%d')
    s = str(val).replace(' 00:00:00', '')
    return s

def fpe(val):
    "“”Format PE.“”"
    n = gn(val)
    if n is None:
        return '—'
    if n < 0:
        return '亏损'
    return f"{n:.2f}"

def fpctile(val):
    "“”Format percentile from decimal.“”"
    n = gn(val)
    if n is None:
        return '—'
    return f"{n*100:.2f}%"

def fmt_employees(val):
    "“”Format employee count with comma separator.“”"
    n = gn(val)
    if n is None:
        return '—'
    return f"{int(n):,}"

def safe_avg(vals):
    nums = [gn(v) for v in vals]
    nums = [n for n in nums if n is not None]
    if not nums:
        return None
    return sum(nums) / len(nums)

def fpv(val, d=2):
    "“”Format a raw numeric value (decimal) as percentage.“”"
    if val is None:
        return '—'
    return f"{val*100:.{d}f}%"

# ========== Extract structured data ==========
data = []
for c in companies:
    d = {}
    d['code'] = str(c[0])
    d['name'] = c[1]
    d['full_name'] = c[2] or '—'
    d['exchange'] = c[3] or '—'
    d['main_biz'] = c[8] or '—'
    d['nature'] = c[9] or '—'
    d['list_date'] = fd(c[10])
    d['issue_pe'] = str(c[11]) if c[11] else '—'
    d['employees'] = fmt_employees(c[12])
    d['controller'] = str(c[13]) if c[13] else '—'
    d['ultimate_ctrl'] = str(c[14]) if c[14] else '—'
    d['top10_pct'] = fp(c[15])
    d['top10_float_pct'] = fp(c[16])
    d['inst_2025a'] = fp(c[17])
    d['inst_2025h'] = fp(c[18])
    d['inst_2024a'] = fp(c[19])
    d['inst_2024h'] = fp(c[20])
    d['mkt_cap'] = fn(c[22])
    d['float_cap'] = fn(c[23])
    d['pe'] = fpe(c[24])
    d['pe_pctile'] = fpctile(c[25])
    d['pb'] = fn(c[26])
    d['pb_pctile'] = fpctile(c[27])
    d['div_yield'] = fp(c[28])
    d['payout'] = fp(c[29])
    d['div_fin'] = fp(c[30])
    d['goodwill'] = fn(c[31])
    d['goodwill_pct'] = fp(c[32])
    # ROE
    d['roe_2025'] = fp(c[33]); d['roe_2024'] = fp(c[34]); d['roe_2023'] = fp(c[35])
    d['roe_2022'] = fp(c[36]); d['roe_2021'] = fp(c[37]); d['roe_avg'] = fp(c[38])
    # Deducted growth (no avg column)
    d['dg_2025'] = fp(c[39]); d['dg_2024'] = fp(c[40]); d['dg_2023'] = fp(c[41])
    d['dg_2022'] = fp(c[42]); d['dg_2021'] = fp(c[43])
    dg_avg = safe_avg([c[39], c[40], c[41], c[42], c[43]])
    d['dg_avg'] = fpv(dg_avg) if dg_avg is not None else '—'
    # Gross margin
    d['gm_2025'] = fp(c[44]); d['gm_2024'] = fp(c[45]); d['gm_2023'] = fp(c[46])
    d['gm_2022'] = fp(c[47]); d['gm_2021'] = fp(c[48]); d['gm_avg'] = fp(c[49])
    # Net margin
    d['nm_2025'] = fp(c[50]); d['nm_2024'] = fp(c[51]); d['nm_2023'] = fp(c[52])
    d['nm_2022'] = fp(c[53]); d['nm_2021'] = fp(c[54]); d['nm_avg'] = fp(c[55])
    # Debt ratio
    d['dr_2025'] = fp(c[56]); d['dr_2024'] = fp(c[57]); d['dr_2023'] = fp(c[58])
    d['dr_2022'] = fp(c[59]); d['dr_2021'] = fp(c[60]); d['dr_avg'] = fp(c[61])
    # Operating cash flow
    d['ocf_2025'] = fn(c[62]); d['ocf_2024'] = fn(c[63]); d['ocf_2023'] = fn(c[64])
    d['ocf_2022'] = fn(c[65]); d['ocf_2021'] = fn(c[66]); d['ocf_avg'] = fn(c[67])
    d['ocf_cagr'] = fp(c[68])
    # Stock price
    d['price_now'] = fn(c[137]); d['price_1y'] = fn(c[138]); d['price_3y'] = fn(c[139])
    d['price_5y'] = fn(c[140]); d['price_10y'] = fn(c[141])
    d['ret_1y'] = fp(c[142]); d['ret_3y'] = fp(c[143]); d['ret_5y'] = fp(c[144]); d['ret_10y'] = fp(c[145])
    # 2025 snapshot
    d['capex_2025'] = fn(c[69]); d['fcf_2025'] = fn(c[76]); d['rev_2025'] = fn(c[83])
    d['da_2025'] = fn(c[95]); d['cash_2025'] = fn(c[108]); d['debt_2025'] = fn(c[115])
    d['cash_eq_2025'] = fn(c[122]); d['equity_2025'] = fn(c[127])
    # FCF conversion rate avg
    d['fcf_conv'] = fp(c[94])
    # Capex/DA ratio avg
    d['capex_da'] = fn(c[107])
    # Net debt ratio avg
    ndr_avg = safe_avg([c[132], c[133], c[134], c[135], c[136]])
    d['ndr_avg'] = fpv(ndr_avg) if ndr_avg is not None else '—'
    # Numeric values for scoring
    d['roe_avg_n'] = gn(c[38])
    d['dg_avg_n'] = dg_avg
    d['fcf_conv_n'] = gn(c[94])
    d['capex_da_n'] = gn(c[107])
    d['gm_avg_n'] = gn(c[49])
    d['gw_pct_n'] = gn(c[32])
    d['ndr_avg_n'] = ndr_avg
    data.append(d)

# ========== Calculate composite scores ==========
roe_vals = [d['roe_avg_n'] for d in data if d['roe_avg_n'] is not None]
dg_vals = [d['dg_avg_n'] for d in data if d['dg_avg_n'] is not None]
ndr_vals = [d['ndr_avg_n'] for d in data if d['ndr_avg_n'] is not None]
fcf_vals = [d['fcf_conv_n'] for d in data if d['fcf_conv_n'] is not None]
cda_vals = [d['capex_da_n'] for d in data if d['capex_da_n'] is not None]
gm_vals = [d['gm_avg_n'] for d in data if d['gm_avg_n'] is not None]
gw_vals = [d['gw_pct_n'] for d in data if d['gw_pct_n'] is not None]

roe_min, roe_max = min(roe_vals), max(roe_vals)
dg_min, dg_max = min(dg_vals), max(dg_vals)
ndr_min, ndr_max = min(ndr_vals), max(ndr_vals)
fcf_min, fcf_max = min(fcf_vals), max(fcf_vals)
cda_max_dev = max(abs(v - 1) for v in cda_vals)
gm_min, gm_max = min(gm_vals), max(gm_vals)

for d in data:
    s = {}
    s['roe'] = (d['roe_avg_n'] - roe_min) / (roe_max - roe_min) * 20 if d['roe_avg_n'] is not None and roe_max > roe_min else 0
    s['dg'] = (d['dg_avg_n'] - dg_min) / (dg_max - dg_min) * 18 if d['dg_avg_n'] is not None and dg_max > dg_min else 0
    s['ndr'] = (ndr_max - d['ndr_avg_n']) / (ndr_max - ndr_min) * 18 if d['ndr_avg_n'] is not None and ndr_max > ndr_min else 0
    s['fcf'] = (d['fcf_conv_n'] - fcf_min) / (fcf_max - fcf_min) * 18 if d['fcf_conv_n'] is not None and fcf_max > fcf_min else 0
    s['cda'] = (1 - abs(d['capex_da_n'] - 1) / cda_max_dev) * 16 if d['capex_da_n'] is not None and cda_max_dev > 0 else 0
    s['gm'] = (d['gm_avg_n'] - gm_min) / (gm_max - gm_min) * 5 if d['gm_avg_n'] is not None and gm_max > gm_min else 0
    gw = d['gw_pct_n']
    if gw is None:
        s['gw'] = 5.0
    elif gw < 0.10:
        s['gw'] = 5.0
    elif gw <= 0.30:
        s['gw'] = 5 * (0.30 - gw) / 0.20
    else:
        s['gw'] = 0.0
    d['scores'] = s
    d['total'] = sum(s.values())

data_sorted = sorted(data, key=lambda x: x['total'], reverse=True)

# ========== Generate Markdown article ==========
lines = []

# Title and intro
lines.append("# 中证A500中药板块9家公司2021-2025年五年全方位深度对比")
lines.append("")
lines.append("中药板块是中证A500成分股中极具特色的细分赛道——覆盖品牌中药、创新中药、大健康消费品等多个领域，兼具消费属性与医药刚性需求。本文基于中证A500成分股中全部9家中药公司（东阿阿胶、云南白药、吉林敖东、华润三九、以岭药业、同仁堂、白云山、片仔癀、天士力），逐项拆解其基本面、财务指标、估值水平与市场表现，为投资决策提供一份扎实的数据参考。")
lines.append("")
lines.append("- 📌 数据来源：中证A500成分股行业分类（仅中药部分），所有财务数据均为年报口径，股价为后复权价（当前值为2026年07月31日收盘后复权价）。")
lines.append("- 📌 时间跨度：2021—2025年（共5个完整会计年度），部分公司上市较早则按实际年限计算。")
lines.append("- 📌 “—”表示原始数据未披露或无法获取。")
lines.append("")

# Chapter 1: Company overview
lines.append("## 一、公司概况（基本信息一览）")
lines.append("")
lines.append("| 证券代码 | 证券简称 | 公司名称 | 交易所/板块 | 主营业务 | 经营性质 | 上市日期 |")
lines.append("| :------- | :------- | :------- | :---------- | :------- | :------- | :------- |")
for d in data:
    lines.append(f"| {d['code']} | {d['name']} | {d['full_name']} | {d['exchange']} | {d['main_biz']} | {d['nature']} | {d['list_date']} |")
lines.append("")
lines.append("**小结**：9家中药公司以国有企业为主——央企2家（东阿阿胶、华润三九、天士力），一般国有经营性企业4家（云南白药、同仁堂、白云山、片仔癀），私营2家（吉林敖东、以岭药业）。业务覆盖阿胶滋补（东阿阿胶）、止血愈伤与大健康（云南白药）、安神补脑与金融投资（吉林敖东）、OTC自我诊疗与处方药（华润三九）、络病理论创新中药（以岭药业）、老字号精品国药（同仁堂）、大南药与大健康（白云山）、保密配方名贵中药（片仔癀）、现代中药与创新药（天士力）等多个细分领域，品牌壁垒深厚、赛道布局多元。")
lines.append("")

# Chapter 2: Shareholder info
lines.append("## 二、股东及发行信息")
lines.append("")
lines.append("| 证券简称 | 发行价/市盈率 | 员工人数 | 控股股东 | 最终控制人 | 十大股东持股占比 | 十大流通持股占比 |")
lines.append("| :------- | :------------ | :------- | :------- | :--------- | :--------------- | :--------------- |")
for d in data:
    lines.append(f"| {d['name']} | {d['issue_pe']} | {d['employees']} | {d['controller']} | {d['ultimate_ctrl']} | {d['top10_pct']} | {d['top10_float_pct']} |")
lines.append("")
# Find max/min top10
top10_nums = [(d['name'], gn(companies[data.index(d)][15])) for d in data]
top10_nums = [(n, v) for n, v in top10_nums if v is not None]
top10_nums.sort(key=lambda x: x[1], reverse=True)
emp_nums = [(d['name'], gn(companies[data.index(d)][12])) for d in data]
emp_nums = [(n, v) for n, v in emp_nums if v is not None]
emp_nums.sort(key=lambda x: x[1], reverse=True)
lines.append(f"**小结**：中药板块股权集中度整体偏高——**{top10_nums[0][0]}**（{fpv(top10_nums[0][1])}）和**{top10_nums[1][0]}**（{fpv(top10_nums[1][1])}）集中度最高，反映央企或国资背景的控股优势；**{top10_nums[-1][0]}**（{fpv(top10_nums[-1][1])}）则相对分散。员工规模方面，**{emp_nums[0][0]}**（{fmt_employees(emp_nums[0][1])}人）居首，与其医药商业流通业务体量大有关；**{emp_nums[-1][0]}**（{fmt_employees(emp_nums[-1][1])}人）最为精简。")
lines.append("")

# Chapter 3: Institutional holdings
lines.append("## 三、机构持仓占流通股比（四个报告期）")
lines.append("")
lines.append("| 证券简称 | 2025年报 | 2025半年报 | 2024年报 | 2024半年报 |")
lines.append("| :------- | -------: | ---------: | -------: | ---------: |")
for d in data:
    lines.append(f"| {d['name']} | {d['inst_2025a']} | {d['inst_2025h']} | {d['inst_2024a']} | {d['inst_2024h']} |")
lines.append("")
# Analysis
inst_2025a = [(d['name'], gn(companies[data.index(d)][17])) for d in data]
inst_2025a = [(n, v) for n, v in inst_2025a if v is not None]
inst_2025a.sort(key=lambda x: x[1], reverse=True)
inst_2024h = [(d['name'], gn(companies[data.index(d)][20])) for d in data]
inst_2024h = [(n, v) for n, v in inst_2024h if v is not None]
inst_2024h.sort(key=lambda x: x[1], reverse=True)
lines.append(f"> ⚠️ **{inst_2025a[0][0]}**机构持仓从2024半年报的{fpv(inst_2024h[[n for n,_ in inst_2024h].index(inst_2025a[0][0])][1])}变化至2025年报的{fpv(inst_2025a[0][1])}，机构关注度最高；**{inst_2025a[-1][0]}**机构持仓仅{fpv(inst_2025a[-1][1])}，机构参与度最低。")
lines.append("")
# Average
inst_avgs = []
for d in data:
    vals = [gn(companies[data.index(d)][i]) for i in [17, 18, 19, 20]]
    vals = [v for v in vals if v is not None]
    if vals:
        inst_avgs.append((d['name'], sum(vals)/len(vals)))
inst_avgs.sort(key=lambda x: x[1], reverse=True)
lines.append(f"**小结**：机构持仓占比最高的是**{inst_avgs[0][0]}**（{fpv(inst_avgs[0][1])}）和**{inst_avgs[1][0]}**（{fpv(inst_avgs[1][1])}），机构青睐度最高；最低的是**{inst_avgs[-1][0]}**（{fpv(inst_avgs[-1][1])}）。中药板块整体机构持仓水平中等偏上，品牌中药龙头更受机构资金偏爱。")
lines.append("")

# Chapter 4: Market cap
lines.append("## 四、总市值与流通市值（截至2026年07月31日收盘价）")
lines.append("")
lines.append("| 证券简称 | 总市值(亿) | 流通市值(亿) |")
lines.append("| :------- | ---------: | -----------: |")
mkt_sorted = sorted(data, key=lambda x: gn(companies[data.index(x)][22]) or 0, reverse=True)
for d in mkt_sorted:
    lines.append(f"| {d['name']} | {d['mkt_cap']} | {d['float_cap']} |")
lines.append("")
lines.append(f"**小结**：**{mkt_sorted[0]['name']}**以{mkt_sorted[0]['mkt_cap']}亿总市值居中药板块首位，**{mkt_sorted[1]['name']}**（{mkt_sorted[1]['mkt_cap']}亿）紧随其后；**{mkt_sorted[-1]['name']}**（{mkt_sorted[-1]['mkt_cap']}亿）和**{mkt_sorted[-2]['name']}**（{mkt_sorted[-2]['mkt_cap']}亿）市值较小，弹性较大。多数中药公司接近全流通状态。")
lines.append("")

# Chapter 5: Valuation & dividends
lines.append("## 五、估值与分红指标（TTM及百分位）")
lines.append("")
lines.append("| 证券简称 | PE(TTM) | PE百分位 | PB | PB百分位 | 股息率 | 股利支付率 | 派现融资比 |")
lines.append("| :------- | ------: | -------: | ---: | -------: | -----: | ---------: | ---------: |")
for d in data:
    lines.append(f"| {d['name']} | {d['pe']} | {d['pe_pctile']} | {d['pb']} | {d['pb_pctile']} | {d['div_yield']} | {d['payout']} | {d['div_fin']} |")
lines.append("")
# Find lowest PE, highest dividend
pe_nums = [(d['name'], gn(companies[data.index(d)][24])) for d in data]
pe_nums_pos = [(n, v) for n, v in pe_nums if v is not None and v > 0]
pe_nums_pos.sort(key=lambda x: x[1])
div_nums = [(d['name'], gn(companies[data.index(d)][28])) for d in data]
div_nums = [(n, v) for n, v in div_nums if v is not None]
div_nums.sort(key=lambda x: x[1], reverse=True)
pb_nums = [(d['name'], gn(companies[data.index(d)][26])) for d in data]
pb_nums = [(n, v) for n, v in pb_nums if v is not None]
pb_nums.sort(key=lambda x: x[1], reverse=True)
lines.append(f"**小结**：估值分化明显——**{pe_nums_pos[0][0]}**PE仅{fn(pe_nums_pos[0][1])}倍，为板块估值最低；**片仔癀**PE高达{d_pe if (d_pe := [d for d in data if d['name']=='片仔癀'][0]['pe']) else '—'}倍，估值溢价显著。**{div_nums[0][0]}**股息率最高（{fpv(div_nums[0][1])}），股东回报意识最强；PB方面，**{pb_nums[0][0]}**（{fn(pb_nums[0][1])}）居首，反映品牌无形资产溢价。")
lines.append("")

# Chapter 6: Goodwill
lines.append("## 六、商誉规模（2025年报）")
lines.append("")
lines.append("| 证券简称 | 商誉(亿) | 商誉占比 |")
lines.append("| :------- | -------: | -------: |")
gw_sorted = sorted(data, key=lambda x: gn(companies[data.index(x)][31]) or 0, reverse=True)
for d in gw_sorted:
    lines.append(f"| {d['name']} | {d['goodwill']} | {d['goodwill_pct']} |")
lines.append("")
lines.append("**商誉占比是指占净资产的比例，用于评估公司资产质量。**")
lines.append("")
# Analysis
gw_pcts = [(d['name'], gn(companies[data.index(d)][32])) for d in data]
gw_pcts = [(n, v) for n, v in gw_pcts if v is not None]
gw_pcts.sort(key=lambda x: x[1], reverse=True)
gw_high = [g for g in gw_pcts if g[1] > 0.30]
gw_zero = [d['name'] for d in data if gn(companies[data.index(d)][32]) is None or gn(companies[data.index(d)][31]) == 0]
lines.append(f"**小结**：**{gw_pcts[0][0]}**商誉{fn(companies[[d['name'] for d in data].index(gw_pcts[0][0])+2][31])}亿（占净资产{fpv(gw_pcts[0][1])}），主要来自并购整合（如昆药集团等），商誉减值风险需持续关注；多家公司商誉极低或无商誉——**{gw_pcts[-1][0]}**商誉占比仅{fpv(gw_pcts[-1][1])}，资产质量最为“干净”。整体而言，中药板块商誉风险远低于传媒等并购活跃行业。")
lines.append("")

# Chapter 7: ROE
lines.append("## 七、净资产收益率 ROE（五年数据及平均值）")
lines.append("")
lines.append("| 证券简称 | 2025年 | 2024年 | 2023年 | 2022年 | 2021年 | **5年平均** |")
lines.append("| :------- | ------: | ------: | -----: | ------: | -----: | ----------: |")
for d in data:
    lines.append(f"| {d['name']} | {d['roe_2025']} | {d['roe_2024']} | {d['roe_2023']} | {d['roe_2022']} | {d['roe_2021']} | **{d['roe_avg']}** |")
lines.append("")
roe_avgs = [(d['name'], d['roe_avg_n']) for d in data if d['roe_avg_n'] is not None]
roe_avgs.sort(key=lambda x: x[1], reverse=True)
lines.append(f"**小结**：**{roe_avgs[0][0]}**以{fpv(roe_avgs[0][1])}的平均ROE傲视群雄，**{roe_avgs[1][0]}**（{fpv(roe_avgs[1][1])}）和**{roe_avgs[2][0]}**（{fpv(roe_avgs[2][1])}）紧随其后，三家公司均展现出较强的股东回报能力；**{roe_avgs[-1][0]}**（{fpv(roe_avgs[-1][1])}）盈利能力偏弱，主要因投资收益波动影响。中药板块ROE整体处于10%-22%区间，盈利稳定性优于多数行业。")
lines.append("")

# Chapter 8: Deducted profit growth
lines.append("## 八、扣非净利润同比增长率（五年数据及平均值）")
lines.append("")
lines.append("| 证券简称 | 2025年 | 2024年 | 2023年 | 2022年 | 2021年 | **5年平均** |")
lines.append("| :------- | ------: | ------: | ------: | ------: | ------: | ----------: |")
for d in data:
    lines.append(f"| {d['name']} | {d['dg_2025']} | {d['dg_2024']} | {d['dg_2023']} | {d['dg_2022']} | {d['dg_2021']} | **{d['dg_avg']}** |")
lines.append("")
dg_avgs = [(d['name'], d['dg_avg_n']) for d in data if d['dg_avg_n'] is not None]
dg_avgs.sort(key=lambda x: x[1], reverse=True)
lines.append(f"**小结**：**{dg_avgs[0][0]}**以{fpv(dg_avgs[0][1])}的平均增速一骑绝尘（受益于2021年超高基数效应及业绩恢复弹性），**{dg_avgs[1][0]}**（{fpv(dg_avgs[1][1])}）和**{dg_avgs[2][0]}**（{fpv(dg_avgs[2][1])}）增速尚可；**{dg_avgs[-1][0]}**（{fpv(dg_avgs[-1][1])}）增速最低，主要因核心产品销量下滑与成本压力。需注意部分公司因基数效应导致平均值失真。")
lines.append("")

# Chapter 9: Gross margin
lines.append("## 九、毛利率（五年数据及平均值）")
lines.append("")
lines.append("| 证券简称 | 2025年 | 2024年 | 2023年 | 2022年 | 2021年 | **5年平均** |")
lines.append("| :------- | -----: | -----: | -----: | -----: | -----: | ----------: |")
for d in data:
    lines.append(f"| {d['name']} | {d['gm_2025']} | {d['gm_2024']} | {d['gm_2023']} | {d['gm_2022']} | {d['gm_2021']} | **{d['gm_avg']}** |")
lines.append("")
gm_avgs = [(d['name'], d['gm_avg_n']) for d in data if d['gm_avg_n'] is not None]
gm_avgs.sort(key=lambda x: x[1], reverse=True)
lines.append(f"**小结**：**{gm_avgs[0][0]}**（{fpv(gm_avgs[0][1])}）和**{gm_avgs[1][0]}**（{fpv(gm_avgs[1][1])}）毛利率最高，体现了品牌中药“高品牌溢价、高定价权”的特征；**{gm_avgs[-1][0]}**（{fpv(gm_avgs[-1][1])}）毛利率最低，主要因医药商业流通业务收入占比大、拉低整体毛利。中药板块毛利率分化显著，品牌中药与工业制造型企业差距明显。")
lines.append("")

# Chapter 10: Net margin
lines.append("## 十、净利率（五年数据及平均值）")
lines.append("")
lines.append("| 证券简称 | 2025年 | 2024年 | 2023年 | 2022年 | 2021年 | **5年平均** |")
lines.append("| :------- | ------: | ------: | -----: | ------: | ------: | ----------: |")
for d in data:
    lines.append(f"| {d['name']} | {d['nm_2025']} | {d['nm_2024']} | {d['nm_2023']} | {d['nm_2022']} | {d['nm_2021']} | **{d['nm_avg']}** |")
lines.append("")
nm_avgs = [(d['name'], gn(companies[data.index(d)][55])) for d in data]
nm_avgs = [(n, v) for n, v in nm_avgs if v is not None]
nm_avgs.sort(key=lambda x: x[1], reverse=True)
lines.append(f"**小结**：**{nm_avgs[0][0]}**（{fpv(nm_avgs[0][1])}）和**{nm_avgs[1][0]}**（{fpv(nm_avgs[1][1])}）净利率最高，盈利质量优异；**{nm_avgs[-1][0]}**（{fpv(nm_avgs[-1][1])}）净利率最低，与其低毛利的医药商业业务占比较大有关。中药板块净利率整体高于多数制造业行业，品牌溢价转化为利润的能力突出。")
lines.append("")

# Chapter 11: Debt ratio
lines.append("## 十一、资产负债率（五年数据及平均值）")
lines.append("")
lines.append("| 证券简称 | 2025年 | 2024年 | 2023年 | 2022年 | 2021年 | **5年平均** |")
lines.append("| :------- | -----: | -----: | -----: | -----: | -----: | ----------: |")
for d in data:
    lines.append(f"| {d['name']} | {d['dr_2025']} | {d['dr_2024']} | {d['dr_2023']} | {d['dr_2022']} | {d['dr_2021']} | **{d['dr_avg']}** |")
lines.append("")
dr_avgs = [(d['name'], gn(companies[data.index(d)][61])) for d in data]
dr_avgs = [(n, v) for n, v in dr_avgs if v is not None]
dr_avgs.sort(key=lambda x: x[1])
dr_avgs_high = sorted(dr_avgs, key=lambda x: x[1], reverse=True)
lines.append(f"**小结**：中药板块整体负债率较低，**{dr_avgs[0][0]}**（{fpv(dr_avgs[0][1])}）和**{dr_avgs[1][0]}**（{fpv(dr_avgs[1][1])}）最为保守，财务安全性极高；**{dr_avgs_high[0][0]}**负债率最高（{fpv(dr_avgs_high[0][1])}），主要因医药商业流通业务资金占用较大。多数中药公司负债率在15%-35%之间，财务结构稳健。")
lines.append("")

# Chapter 12: Operating cash flow
lines.append("## 十二、经营活动现金流净额（亿元）及复合增长率")
lines.append("")
lines.append("| 证券简称 | 2025年 | 2024年 | 2023年 | 2022年 | 2021年 | **CAGR(2021→2025)** |")
lines.append("| :------- | -----: | -----: | -----: | -----: | -----: | ------------------: |")
for d in data:
    lines.append(f"| {d['name']} | {d['ocf_2025']} | {d['ocf_2024']} | {d['ocf_2023']} | {d['ocf_2022']} | {d['ocf_2021']} | **{d['ocf_cagr']}** |")
lines.append("")
ocf_cagrs = [(d['name'], gn(companies[data.index(d)][68])) for d in data]
ocf_cagrs = [(n, v) for n, v in ocf_cagrs if v is not None]
ocf_cagrs.sort(key=lambda x: x[1], reverse=True)
ocf_2025 = [(d['name'], gn(companies[data.index(d)][62])) for d in data]
ocf_2025 = [(n, v) for n, v in ocf_2025 if v is not None]
ocf_2025.sort(key=lambda x: x[1], reverse=True)
lines.append(f"**小结**：**{ocf_2025[0][0]}**2025年经营现金流{fn(ocf_2025[0][1])}亿，绝对规模最大；**{ocf_cagrs[0][0]}**经营现金流CAGR达{fpv(ocf_cagrs[0][1])}，改善最为显著。中药板块整体现金流充沛，品牌中药龙头“先款后货”的商业模式保障了强劲的现金回收能力。")
lines.append("")

# Chapter 13: Stock price
lines.append("## 十三、股价（后复权）及年化收益率")
lines.append("")
lines.append("当前价日期是指2026年07月31日的收盘价（后复权价）。")
lines.append("")
lines.append("| 证券简称 | 当前价 | 一年前 | 三年前 | 五年前 | 十年前 | 近1年收益 | 近3年年化 | 近5年年化 | 近10年年化 |")
lines.append("| :------- | -----: | -----: | -----: | -----: | -----: | --------: | --------: | --------: | ---------: |")
for d in data:
    lines.append(f"| {d['name']} | {d['price_now']} | {d['price_1y']} | {d['price_3y']} | {d['price_5y']} | {d['price_10y']} | {d['ret_1y']} | {d['ret_3y']} | {d['ret_5y']} | {d['ret_10y']} |")
lines.append("")
ret_1y = [(d['name'], gn(companies[data.index(d)][142])) for d in data]
ret_1y = [(n, v) for n, v in ret_1y if v is not None]
ret_1y.sort(key=lambda x: x[1], reverse=True)
ret_5y = [(d['name'], gn(companies[data.index(d)][144])) for d in data]
ret_5y = [(n, v) for n, v in ret_5y if v is not None]
ret_5y.sort(key=lambda x: x[1], reverse=True)
lines.append(f"**小结**：近1年**{ret_1y[0][0]}**（{fpv(ret_1y[0][1])}）表现亮眼，**{ret_1y[-1][0]}**（{fpv(ret_1y[-1][1])}）深度回调；近5年年化收益方面，**{ret_5y[0][0]}**（{fpv(ret_5y[0][1])}）领先。中药板块股价走势分化明显，品牌溢价与业绩兑现是核心驱动因素。")
lines.append("")

# Chapter 14: 2025 financial snapshot
lines.append("## 十四、资本开支（亿）、自由现金流（亿）、营业收入（亿）、折旧与摊销（亿）、现金储备（亿）、有息负债（亿）、货币资金（亿）、所有者权益（亿）（2025年）")
lines.append("")
lines.append("| 证券简称 | 资本开支(亿) | 自由现金流(亿) | 营业收入(亿) | 折旧与摊销(亿) | 现金储备(亿) | 有息负债(亿) | 货币资金(亿) | 所有者权益(亿) |")
lines.append("| :------- | -----------: | -------------: | -----------: | -------------: | -----------: | -----------: | -----------: | -------------: |")
for d in data:
    lines.append(f"| {d['name']} | {d['capex_2025']} | {d['fcf_2025']} | {d['rev_2025']} | {d['da_2025']} | {d['cash_2025']} | {d['debt_2025']} | {d['cash_eq_2025']} | {d['equity_2025']} |")
lines.append("")
lines.append("**各指标简要分析**：")
lines.append("")
capex_sorted = sorted([(d['name'], gn(companies[data.index(d)][69])) for d in data], key=lambda x: x[1] or 0, reverse=True)
fcf_sorted = sorted([(d['name'], gn(companies[data.index(d)][76])) for d in data], key=lambda x: x[1] or 0, reverse=True)
rev_sorted = sorted([(d['name'], gn(companies[data.index(d)][83])) for d in data], key=lambda x: x[1] or 0, reverse=True)
da_sorted = sorted([(d['name'], gn(companies[data.index(d)][95])) for d in data], key=lambda x: x[1] or 0, reverse=True)
cash_sorted = sorted([(d['name'], gn(companies[data.index(d)][108])) for d in data], key=lambda x: x[1] or 0, reverse=True)
debt_sorted = sorted([(d['name'], gn(companies[data.index(d)][115])) for d in data], key=lambda x: x[1] or 0, reverse=True)
ce_sorted = sorted([(d['name'], gn(companies[data.index(d)][122])) for d in data], key=lambda x: x[1] or 0, reverse=True)
eq_sorted = sorted([(d['name'], gn(companies[data.index(d)][127])) for d in data], key=lambda x: x[1] or 0, reverse=True)
lines.append(f"- **资本开支**：**{capex_sorted[0][0]}**（{fn(capex_sorted[0][1])}亿）和**{capex_sorted[1][0]}**（{fn(capex_sorted[1][1])}亿）资本开支最大，反映在固定资产和产能扩张上的持续投入；**{capex_sorted[-1][0]}**（{fn(capex_sorted[-1][1])}亿）资本开支最小。")
lines.append("")
lines.append(f"- **自由现金流**：**{fcf_sorted[0][0]}**（{fn(fcf_sorted[0][1])}亿）和**{fcf_sorted[1][0]}**（{fn(fcf_sorted[1][1])}亿）自由现金流最为充沛；负值公司需关注其现金流质量。")
lines.append("")
lines.append(f"- **营业收入**：**{rev_sorted[0][0]}**（{fn(rev_sorted[0][1])}亿）营收规模最大，与其医药商业流通业务体量大有关；**{rev_sorted[-1][0]}**仅{fn(rev_sorted[-1][1])}亿，体量最小。")
lines.append("")
lines.append(f"- **折旧与摊销**：**{da_sorted[0][0]}**（{fn(da_sorted[0][1])}亿）折旧摊销规模最大；多数中药公司折旧摊销较小，体现轻资产运营特征。")
lines.append("")
lines.append(f"- **现金储备**：**{cash_sorted[0][0]}**（{fn(cash_sorted[0][1])}亿）和**{cash_sorted[1][0]}**（{fn(cash_sorted[1][1])}亿）现金储备最为雄厚；**{cash_sorted[-1][0]}**（{fn(cash_sorted[-1][1])}亿）相对较少。")
lines.append("")
lines.append(f"- **有息负债**：**{debt_sorted[0][0]}**（{fn(debt_sorted[0][1])}亿）有息负债规模最大；多家中药公司有息负债极低，财务杠杆极小。")
lines.append("")
lines.append(f"- **货币资金**：**{ce_sorted[0][0]}**（{fn(ce_sorted[0][1])}亿）货币资金充裕；中药板块整体货币资金充裕，“不差钱”特征明显。")
lines.append("")
lines.append(f"- **所有者权益**：**{eq_sorted[0][0]}**（{fn(eq_sorted[0][1])}亿）和**{eq_sorted[1][0]}**（{fn(eq_sorted[1][1])}亿）股东权益最高；**{eq_sorted[-1][0]}**（{fn(eq_sorted[-1][1])}亿）相对较低。")
lines.append("")

# Chapter 15: FCF conversion rate
lines.append("## 十五、自由现金流转化率（五年平均值）")
lines.append("")
lines.append("| 证券简称 | 自由现金流转化率 |")
lines.append("| :------- | ---------------: |")
fcf_conv_sorted = sorted([(d['name'], d['fcf_conv_n']) for d in data if d['fcf_conv_n'] is not None], key=lambda x: x[1], reverse=True)
for d in data:
    lines.append(f"| {d['name']} | {d['fcf_conv']} |")
lines.append("")
lines.append("> **自由现金流转化率计算公式**：自由现金流/营业收入。公司每赚到1块钱的营业收入，最终能真正落袋、变成可以自由支配的“真金白银”是多少）。")
lines.append("")
lines.append(f"**小结**：**{fcf_conv_sorted[0][0]}**（{fpv(fcf_conv_sorted[0][1])}）最高，每元营收能转化为{fpv(fcf_conv_sorted[0][1])}的自由现金流，现金回收能力极强；**{fcf_conv_sorted[-1][0]}**（{fpv(fcf_conv_sorted[-1][1])}）为负值或极低，利润现金保障能力不足。")
lines.append("")

# Chapter 16: Capex/DA ratio
lines.append("## 十六、资本开支与折旧摊销比（五年平均值）")
lines.append("")
lines.append("| 证券简称 | 资本开支/折旧摊销 |")
lines.append("| :------- | ----------------: |")
cda_sorted = sorted([(d['name'], d['capex_da_n']) for d in data if d['capex_da_n'] is not None], key=lambda x: abs(x[1]-1))
for d in data:
    lines.append(f"| {d['name']} | {d['capex_da']} |")
lines.append("")
cda_high = sorted([(d['name'], d['capex_da_n']) for d in data if d['capex_da_n'] is not None], key=lambda x: x[1], reverse=True)
lines.append(f"**小结**：**{cda_high[0][0]}**（{fn(cda_high[0][1])}）最高，投入力度远超同行，处于扩张期；**{cda_sorted[0][0]}**（{fn(cda_sorted[0][1])}）最接近1，资本投入与资产消耗基本匹配，维持稳态运营。")
lines.append("")

# Chapter 17: Net debt ratio
lines.append("## 十七、净负债率（五年平均值）")
lines.append("")
lines.append("| 证券简称 | 净负债率 |")
lines.append("| :------- | -------: |")
ndr_sorted = sorted([(d['name'], d['ndr_avg_n']) for d in data if d['ndr_avg_n'] is not None], key=lambda x: x[1])
for d in data:
    lines.append(f"| {d['name']} | {d['ndr_avg']} |")
lines.append("")
lines.append("> **净负债率计算公式**：（有息负债 − 货币资金）/ 所有者权益 × 100%。负值表示公司现金持有量超过有息负债，财务安全垫充裕。")
lines.append("")
lines.append(f"**小结**：**{ndr_sorted[0][0]}**（{fpv(ndr_sorted[0][1])}）现金充裕度最高，财务安全垫极厚；中药板块全部公司净负债率均为负值，即全部处于“净现金”状态，债务风险极低，财务安全性远优于多数行业。")
lines.append("")

# Chapter 18: Composite score ranking
lines.append("## 十八、 综合得分排名")
lines.append("")
lines.append("### 1. 权重设置：")
lines.append("")
lines.append("ROE (20%) 、扣非增速 (18%) 、净负债率 (18%) 、自由现金流转化率 (18%)、资本开支/折旧摊销 (16%)、毛利率 (5%)、商誉占比 (5%)")
lines.append("")
lines.append("### 2. 各项评分明细")
lines.append("")
lines.append("> **评分说明**：①所有指标先进行Min-Max归一化处理；②反向指标（净负债率）采用（最大值−实际值）/（最大值−最小值）方式归一化；③资本开支/折旧摊销指标以1为理想基准，越接近1得分越高，过高（过度投资）或过低（投资不足）均扣分。④ 商誉占比安全区（< 10%）：商誉占净资产比例在10%以内，属于正常并购，给满分；警戒区（10% - 30%）：风险开始显现，按比例扣分；高危区（> 30%）：一旦商誉占净资产比例超过30%，说明公司极度依赖并购来维持增长，未来业绩暴雷的概率极高，直接给予0分； ⑤最终得分换算为百分制。")
lines.append("")
lines.append("### 3. 评分规则与计算步骤")
lines.append("")
lines.append("根据给定的权重设置与评分细则，综合得分按以下步骤计算：")
lines.append("")
lines.append("![评分规则与计算步骤](./评分规则与计算步骤-各单项归一化-计算单项加权分-计算综合得分.png)")
lines.append("")
# Example calculation
top1 = data_sorted[0]
lines.append(f"### 4. 示例：{top1['name']}综合得分计算")
lines.append("")
lines.append(f"以**{top1['name']}**为例，其各项指标归一化后加权得分加总如下：")
lines.append("")
lines.append("| 指标 | 权重分值 | 归一化后加权分 | 计算逻辑备注 |")
lines.append("| :--- | :------: | :------------: | :----------- |")
roe_v = top1['roe_avg_n']
dg_v = top1['dg_avg_n']
ndr_v = top1['ndr_avg_n']
fcf_v = top1['fcf_conv_n']
cda_v = top1['capex_da_n']
gm_v = top1['gm_avg_n']
gw_v = top1['gw_pct_n']
lines.append(f"| **ROE** | 20 | **{top1['scores']['roe']:.2f}** | ({fpv(roe_v)} - 最小值{fpv(roe_min)}) / (最大值{fpv(roe_max)} - 最小值{fpv(roe_min)}) × 20 |")
lines.append(f"| **扣非增速** | 18 | **{top1['scores']['dg']:.2f}** | ({fpv(dg_v)} - 最小值{fpv(dg_min)}) / ({fpv(dg_max - dg_min)}) × 18{'，达到最大值，满分' if dg_v == dg_max else ''} |")
lines.append(f"| **净负债率（反向）** | 18 | **{top1['scores']['ndr']:.2f}** | (最大值{fpv(ndr_max)} - ({fpv(ndr_v)})) / ({fpv(ndr_max)} - ({fpv(ndr_min)})) × 18 |")
lines.append(f"| **自由现金流转化率** | 18 | **{top1['scores']['fcf']:.2f}** | ({fpv(fcf_v)} - 最小值{fpv(fcf_min)}) / ({fpv(fcf_max)} - ({fpv(fcf_min)})) × 18 |")
lines.append(f"| **资本开支/折旧摊销** | 16 | **{top1['scores']['cda']:.2f}** | 以1为基准，越近越高：(1 - |{fn(cda_v)}-1|/{fn(cda_max_dev)}) × 16 |")
lines.append(f"| **毛利率** | 5 | **{top1['scores']['gm']:.2f}** | ({fpv(gm_v)} - {fpv(gm_min)}) / ({fpv(gm_max)} - {fpv(gm_min)}) × 5 |")
gw_note = f"占比{fpv(gw_v)}（<10%安全区），给予满分" if gw_v is not None and gw_v < 0.10 else (f"占比{fpv(gw_v)}（10%-30%警戒区），按比例扣分" if gw_v is not None and gw_v <= 0.30 else (f"占比{fpv(gw_v)}（>30%高危区），得0分" if gw_v is not None else "无商誉，给予满分"))
lines.append(f"| **商誉占比** | 5 | **{top1['scores']['gw']:.2f}** | {gw_note} |")
lines.append(f"| **综合得分** | **100** | **{top1['total']:.2f}** | **各项加总** |")
lines.append("")
lines.append("### 5. 各公司得分明细")
lines.append("")
lines.append("> 以下所有单项分均为**归一化后乘以对应权重**的结果，满分为各自权重值。")
lines.append("")
lines.append("| 证券简称 | ROE (20%) | 扣非增速 (18%) | 净负债率 (18%) | 自由现金流转化率 (18%) | 资本开支/折旧摊销 (16%) | 毛利率 (5%) | 商誉占比 (5%) | **综合得分** |")
lines.append("| :------- | :-------: | :------------: | :------------: | :--------------------: | :---------------------: | :---------: | :-----------: | :----------: |")
for d in data_sorted:
    s = d['scores']
    name_bold = f"**{d['name']}**"
    lines.append(f"| {name_bold} | {s['roe']:.2f} | {s['dg']:.2f} | {s['ndr']:.2f} | {s['fcf']:.2f} | {s['cda']:.2f} | {s['gm']:.2f} | {s['gw']:.2f} | **{d['total']:.2f}** |")
lines.append("")
lines.append("### 6. 综合得分排名")
lines.append("")
lines.append("| 排名 | 证券简称 | 综合得分 | 核心特征（基于新权重） |")
lines.append("| :--: | :------- | :-------: | :--------------------- |")
rank_features = {
    '东阿阿胶': '扣非增速、自由现金流转化率、毛利率全面领先，商誉极低（0.24%），稳居榜首。',
    '同仁堂': '净负债率最优（财务安全垫最厚），品牌护城河极深，但扣非增速偏弱。',
    '片仔癀': 'ROE板块第一（22.00%），保密配方护城河极深，但资本开支/折旧摊销比过高（3.27）严重拖累得分。',
    '华润三九': 'ROE与毛利率优秀，但商誉占净资产30.93%（高危区）被直接扣光5%权重。',
    '天士力': '资本开支控制最理想（折旧摊销比1.03），自由现金流转化率较高，但ROE偏低。',
    '云南白药': '保密配方龙头，商誉极低（0.71%），但毛利率偏低（大健康业务拉低）拖累得分。',
    '以岭药业': '络病理论创新中药，商誉安全，资本投入积极，但净负债率偏高（财务安全垫偏薄）。',
    '白云山': '营收规模最大，但毛利率与净利率双垫底，商誉处于警戒区（2.35%），排名靠后。',
    '吉林敖东': 'ROE最低，净负债率最接近0（财务安全垫最薄），但"中药+金融投资"双轮驱动提供资产安全边际。',
}
for i, d in enumerate(data_sorted):
    lines.append(f"| **{i+1}** | **{d['name']}** | **{d['total']:.2f}** | {rank_features.get(d['name'], '')} |")
lines.append("")

# Chapter 19: Company summaries
lines.append("### 十九、各公司小结")
lines.append("")
company_summaries = {
    '东阿阿胶': f"**东阿阿胶（{data_sorted[0]['total']:.2f}分）**：全能型龙头。扣非增速（{fpv(data_sorted[0]['dg_avg_n'])}）、自由现金流转化率（{fpv(data_sorted[0]['fcf_conv_n'])}）和毛利率（{fpv(data_sorted[0]['gm_avg_n'])}）均为板块第一，商誉仅占净资产0.24%（安全）。央企背景与阿胶品牌壁垒深厚，是中药板块中“成长+质量+安全”属性最均衡的标的。",
    '同仁堂': f"**同仁堂（{[d['total'] for d in data_sorted if d['name']=='同仁堂'][0]:.2f}分）**：品牌护城河型资产。净负债率（{[d['ndr_avg'] for d in data_sorted if d['name']=='同仁堂'][0]}）为板块最优，财务安全垫极厚。三百余年“同仁堂”金字招牌与安宫牛黄丸等核心品种构筑极深品牌壁垒，但扣非增速偏弱，业绩拐点尚待确认。",
    '片仔癀': f"**片仔癀（{[d['total'] for d in data_sorted if d['name']=='片仔癀'][0]:.2f}分）**：ROE冠军与稀缺品种代表。ROE（{fpv([d['roe_avg_n'] for d in data_sorted if d['name']=='片仔癀'][0])}）为板块最高，国家级保密配方与天然麝香/牛黄稀缺资源构筑极高护城河。但资本开支/折旧摊销比高达{[d['capex_da'] for d in data_sorted if d['name']=='片仔癀'][0]}（过度投资）导致该项几乎不得分，业绩波动较大。",
    '华润三九': f"**华润三九（{[d['total'] for d in data_sorted if d['name']=='华润三九'][0]:.2f}分）**：OTC国民品牌龙头。ROE（{fpv([d['roe_avg_n'] for d in data_sorted if d['name']=='华润三九'][0])}）与毛利率优异，999感冒灵、皮炎平品牌护城河深厚。但商誉占净资产30.93%（高危区）被直接归零，并购整合（昆药集团）的减值风险是最大隐忧。",
    '天士力': f"**天士力（{[d['total'] for d in data_sorted if d['name']=='天士力'][0]:.2f}分）**：资本开支控制最佳。资本开支/折旧摊销比{[d['capex_da'] for d in data_sorted if d['name']=='天士力'][0]}（最接近1），自由现金流转化率较高。复方丹参滴丸为心血管中成药第一品牌，华润入主后渠道赋能空间大。但ROE偏低，扣非净利连续下滑反映经营盈利能力承压。",
    '云南白药': f"**云南白药（{[d['total'] for d in data_sorted if d['name']=='云南白药'][0]:.2f}分）**：保密配方大健康龙头。国家绝密级配方护城河极深，商誉仅0.71%。云南白药牙膏年销售额数十亿、市占率长期居国货品牌第一。但毛利率（{fpv([d['gm_avg_n'] for d in data_sorted if d['name']=='云南白药'][0])}）偏低，主要因医药商业流通业务收入占比大拉低整体毛利。",
    '以岭药业': f"**以岭药业（{[d['total'] for d in data_sorted if d['name']=='以岭药业'][0]:.2f}分）**：络病理论创新中药。通心络、参松养心、芪苈强心三大品种循证证据充分，连花清瘟品牌深入人心。商誉安全，资本投入积极。但净负债率偏高（财务安全垫偏薄），2024年计提亏损致基数异常，业绩波动较大。",
    '白云山': f"**白云山（{[d['total'] for d in data_sorted if d['name']=='白云山'][0]:.2f}分）**：综合医药集团。营收规模板块最大，“王老吉”“白云山”双全国性品牌。但毛利率（{fpv([d['gm_avg_n'] for d in data_sorted if d['name']=='白云山'][0])}）和净利率双垫底，医药商业低毛利业务拖累严重；扣非增速为板块最低，核心产品销量下滑，盈利仍在筑底。",
    '吉林敖东': f"**吉林敖东（{[d['total'] for d in data_sorted if d['name']=='吉林敖东'][0]:.2f}分）**：“中药+金融投资”双轮驱动。作为广发证券第一大股东，投资收益构筑利润安全垫。安神补脑液为独家OTC明星品种。但ROE（{fpv([d['roe_avg_n'] for d in data_sorted if d['name']=='吉林敖东'][0])}）最低，净负债率最接近0（财务安全垫最薄），中药主业成长性不足，排名末位。",
}
for i, d in enumerate(data_sorted):
    lines.append(f"{i+1}. {company_summaries.get(d['name'], '')}")
lines.append("")

# Chapter 20: Final summary
lines.append("### 二十、最终总结与关键结论")
lines.append("")
lines.append("1. **商誉成为区分优劣的关键“一票否决”项**：")
lines.append("   新增的商誉占比（5%）权重虽小，但**分段扣分制**（>30%直接归零）对排名产生了实质影响。**华润三九**因商誉占比超30%被大幅扣分，排名后移；而**东阿阿胶**、**片仔癀**、**吉林敖东**等商誉极低或无商誉的公司获得加分，排名提升。")
lines.append("")
lines.append("2. **第一梯队（>70分）仅东阿阿胶一家**：")
lines.append("   东阿阿胶在七项指标中未出现明显短板，扣非增速、自由现金流转化率、毛利率均为板块第一，商誉安全，是中药板块基本面综合实力最强的稀缺标的。")
lines.append("")
lines.append("3. **第二梯队座次重塑，同仁堂跃居第二**：")
lines.append("   同仁堂凭借**净负债率最优**和**品牌护城河极深**的绝对优势，超越片仔癀成为亚军。片仔癀因资本开支/折旧摊销比过高（3.27，过度投资）被扣分，退居第三。")
lines.append("")
lines.append("4. **中药板块内部出现分化**：")
lines.append("   品牌中药公司虽整体毛利率高、商誉低，但成长性与资本效率分化明显。片仔癀ROE最高但过度投资拖累得分；华润三九ROE优秀但商誉高危；白云山营收最大但盈利质量最弱。")
lines.append("")
lines.append("5. **高ROE≠高得分，片仔癀与华润三九的隐忧**：")
lines.append("   两者虽具备高ROE和强品牌壁垒，但片仔癀“过度投资”（资本开支/折旧摊销3.27）和华润三九“商誉高危”（30.93%）的问题在评分中充分暴露，投资时需结合估值与风险权衡。")
lines.append("")
lines.append("6. **中药板块整体财务安全性极高**：")
lines.append("   全部9家公司净负债率均为负值（净现金状态），资产负债率普遍低于35%，远优于多数行业。中药行业“先款后货”的商业模式与充沛的现金流，构筑了极强的财务安全垫。")
lines.append("")
lines.append("7. **投资逻辑再升级**：")
lines.append("   在原有“高成长、高股息、高毛利、高弹性”四条主线基础上，**新增“商誉安全边际”作为硬性筛选标准**。建议优先规避商誉占净资产超过30%的公司，在安全区内精选“质量（ROE）+成长（增速）+回报（现金流）”兼备的标的。")
lines.append("")
lines.append('**以上评估体系的是"公司好不好“，但投资还需要评估”股票贵不贵“。PEG（市盈率相对盈利增长比率）结合您的”扣非增速"指标，能很好地判断成长股的性价比；而股息率则能反映公司对股东的真实回报意愿，是长期资金非常看重的指标。实际投资时还需要评估估值是否合理股息率是否在自己能接受范围。**')
lines.append("")
lines.append("> 本内容由人工智能基于公开信息及相关数据生成，仅供研究与交流，不构成任何投资建议、收益承诺或交易依据。市场有风险，投资需谨慎。数据可能存在延迟、遗漏或误差，请独立判断并根据自身风险承受能力审慎决策。")

# Write output
content = '\n'.join(lines)
with open(OUTPUT_PATH, 'w', encoding='utf-8') as f:
    f.write(content)

print(f"Article generated: {OUTPUT_PATH}")
print(f"Total lines: {len(lines)}")
print(f"Total chars: {len(content)}")
