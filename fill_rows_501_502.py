# -*- coding: utf-8 -*-
"""填充 中证A500成分股行业分类_排序后.xlsx 第501行(片仔癀)/502行(天士力)
数据源: _pzh_tsl_data.json; 公式列(39/50/56/62/68-69/75-76/82-83/89/90-95/101-108/114-115/121-122/133-137/143-146)已预置, 本脚本不覆盖
"""
import json

import openpyxl

XL = r"D:\投资\中证A500\中证A500成分股行业分类_排序后.xlsx"
J = r"D:\投资\中证A500\_pzh_tsl_data.json"

data = json.load(open(J, encoding="utf-8"))
wb = openpyxl.load_workbook(XL, data_only=False)
ws = wb.active

YEARS = ["2025", "2024", "2023", "2022", "2021"]

# 后复权月K锚点: 目标月份 -> (列, 说明)
KL_ANCHORS = [("2026-08", 138, "当前"), ("2025-08", 139, "一年前"),
              ("2023-08", 140, "三年前"), ("2021-08", 141, "五年前"),
              ("2016-08", 142, "十年前")]


def kline_close(d, prefix):
    for row in d["kline"]:
        if row[0].startswith(prefix):
            return round(float(row[2]), 2)  # [日期,开,收,高,低,量] -> index2 收盘
    raise ValueError("kline 未找到 " + prefix)


def num(v):
    """亿元 -> 保留2位小数的数值"""
    return round(v / 1e8, 2)


def pct(v):
    """百分比数值(14.84) -> 小数(0.1484)"""
    return round(v / 100, 4)


def sum_formula(*parts):
    """=SUM(a,b,c) 公式, 跳过 None/0"""
    items = [p for p in parts if p]
    return "=SUM(" + ",".join(str(p) for p in items) + ")"


def fill_row(row, sec, div_pay, cash_fin, texts):
    d = data[sec]
    m, b, cf = d["main"], d["balance"], d["cashflow"]

    # 16-17 十大股东/十大流通股东
    ws.cell(row, 16).value = round(d["top10"][1], 4)
    ws.cell(row, 17).value = round(d["top10_float"][1], 4)

    # 18-22 机构持仓 5期 (2025年报/2025半年报/2024年报/2024半年报/2023年报)
    org_dates = ["2025-12-31", "2025-06-30", "2024-12-31", "2024-06-30", "2023-12-31"]
    for i, dt in enumerate(org_dates):
        ws.cell(row, 18 + i).value = round(d["org_hold"][dt] / 100, 4)

    # 30-31 股利支付率/派现融资比
    ws.cell(row, 30).value = div_pay
    ws.cell(row, 31).value = cash_fin

    # 32-33 商誉/商誉占比 (两家公司当前无商誉)
    ws.cell(row, 32).value = "--"
    ws.cell(row, 33).value = "--"

    # 34-38 ROE
    for i, yr in enumerate(YEARS):
        ws.cell(row, 34 + i).value = pct(m[yr]["roe_jq"])
    # 40-44 扣非同比
    for i, yr in enumerate(YEARS):
        ws.cell(row, 40 + i).value = pct(m[yr]["kf_yoy"])
    # 45-49 毛利率
    for i, yr in enumerate(YEARS):
        ws.cell(row, 45 + i).value = pct(m[yr]["gm"])
    # 51-55 净利率
    for i, yr in enumerate(YEARS):
        ws.cell(row, 51 + i).value = pct(m[yr]["jm"])
    # 57-61 资产负债率
    for i, yr in enumerate(YEARS):
        ws.cell(row, 57 + i).value = pct(m[yr]["zcfzl"])
    # 63-67 经营活动现金流净额
    for i, yr in enumerate(YEARS):
        ws.cell(row, 63 + i).value = num(cf[yr]["ocf"])
    # 70-74 资本开支
    for i, yr in enumerate(YEARS):
        ws.cell(row, 70 + i).value = num(cf[yr]["capex"])
    # 84-88 营业收入
    for i, yr in enumerate(YEARS):
        ws.cell(row, 84 + i).value = num(m[yr]["revenue"])
    # 96-100 折旧与摊销 =SUM(固定资产折旧,无形资产摊销,长期待摊费用摊销)
    for i, yr in enumerate(YEARS):
        ws.cell(row, 96 + i).value = sum_formula(
            round(cf[yr]["fa_depr"] / 1e8, 2),
            round(cf[yr]["ia_amort"] / 1e8, 2),
            round(cf[yr]["lpe_amort"] / 1e8, 2),
        )
    # 109-113 现金储备 = 货币资金 + 交易性金融资产
    for i, yr in enumerate(YEARS):
        cash = b[yr]["monetary"] + (b[yr]["fin_asset"] or 0)
        ws.cell(row, 109 + i).value = num(cash)
    # 116-120 有息负债 =SUM(短借,一年内到期,长借,租赁负债)
    for i, yr in enumerate(YEARS):
        ws.cell(row, 116 + i).value = sum_formula(
            round(b[yr]["short_loan"] / 1e8, 2) if b[yr]["short_loan"] else None,
            round(b[yr]["nc_liab_1y"] / 1e8, 2) if b[yr]["nc_liab_1y"] else None,
            round(b[yr]["lt_loan"] / 1e8, 2) if b[yr]["lt_loan"] else None,
            round(b[yr]["lease_liab"] / 1e8, 2) if b[yr]["lease_liab"] else None,
        )
    # 123-127 货币资金
    for i, yr in enumerate(YEARS):
        ws.cell(row, 123 + i).value = num(b[yr]["monetary"])
    # 128-132 归母所有者权益
    for i, yr in enumerate(YEARS):
        ws.cell(row, 128 + i).value = num(b[yr]["parent_equity"])
    # 138-142 后复权股价
    for prefix, col, _ in KL_ANCHORS:
        ws.cell(row, col).value = kline_close(d, prefix)
    # 147-151 定性文本
    for col, txt in zip(range(147, 152), texts):
        ws.cell(row, col).value = txt


PZH_TEXTS = [
    "适用估值方式：\n1. 市盈率（PE）：公司为消费属性突出的品牌中药龙头，业绩长期稳健，PE（TTM约42倍）是市场定价主要锚，适合与自身历史分位（当前约37%）及品牌中药同业横向对比。\n2. 市净率（PB）辅证：净资产含大量账面低估的战略储备（天然麝香、天然牛黄等）与品牌无形资产，PB（约7倍）高于普通中药企业，反映稀缺性溢价。\n3. 股息率：连续多年高比例分红（2025年股利支付率83.01%），兼具成长与红利属性。\n注：天然牛黄等核心原材料价格波动对毛利率影响大（2025年毛利率回落至36.4%），估值时应结合原材料成本周期判断盈利中枢。",
    "1. 云南白药：品牌中药市值第一梯队，白药系列在止血愈伤领域占主导，与片仔癀同属国家级保密配方阵营，大健康消费品延伸方向竞争激烈。\n2. 同仁堂：老字号中药龙头，安宫牛黄丸等高端中药在急救退热领域与片仔癀形成高端品牌竞争，同为“双天然”（天然牛黄、天然麝香）核心使用者。\n3. 东阿阿胶：滋补养生细分龙头，阿胶系列与片仔癀在滋补保健消费场景客群重叠。\n4. 步长制药、以岭药业：心脑血管中成药龙头，在慢病用药与医院端市场与公司系列产品形成竞争。",
    "中药行业处于政策与需求双重驱动的成长期。政策端，中医药振兴发展重大工程持续推进，中药新药审评审批提速、医保支付倾斜；需求端，人口老龄化与“治未病”健康意识提升带动品牌中药与滋补养生消费扩容。但行业亦面临中成药集采常态化、天然牛黄/天然麝香等原材料价格高位波动、部分品种医保控费等挑战。具备国家级保密配方、道地药材资源与强品牌溢价的企业壁垒深厚，龙头强者恒强格局延续。",
    "1. 国家级保密配方与稀缺资源：片仔癀配方及工艺为国家绝密级，天然麝香、天然牛黄等原材料受国家配额管制，供给稀缺构筑极高护城河；2025年新获阿根廷天然牛黄进口批件，缓解原料瓶颈。\n2. 品牌中药龙头：“药中茅台”定位，保肝护肝、清热解毒领域认知度极高，具备自主提价能力。\n3. 第二增长曲线：片仔癀化妆品与大健康消费品业务持续拓展，“圆山计划”推进582家名医馆建设，渠道下沉打开增量空间。\n4. 财务稳健：资产负债率仅14%，几乎无有息负债压力，无商誉减值风险。",
    "2025年为公司主动调整之年：受锭剂提价后销量回落与天然牛黄成本高企影响，营收同比下滑16.6%、归母净利下滑27.5%、经营现金流仅0.77亿元（同比降逾九成）；但边际改善信号已现——天然牛黄价格从180万元/公斤高点回落至约52万元，成本压力显著缓解，叠加83%的股利支付率提供安全边际。展望2026年，若终端动销随价格体系理顺而恢复、成本回落传导至毛利率修复，业绩有望触底回升。风险在于提价对销量的持续压制、原材料价格反复与消费复苏不及预期。中长期看，稀缺资源+国家级保密配方赋予公司穿越周期的配置价值。",
]

TSL_TEXTS = [
    "适用估值方式：\n1. 市盈率（PE）：主业已进入稳定增长期，PE（TTM约21倍）可对标中药OTC与创新药企业估值中枢。\n2. 分部估值（SOTP）：“现代中药+生物药+化药”三药协同，33项在研创新药管线与成熟中药业务风险收益特征不同，宜将中药主业（PE估值）与创新药管线（按研发进度折现或可比交易估值）分别估值后加总。\n3. 市净率（PB）：PB约1.9倍处于历史中低位，叠加华润入主后资产质量与渠道改善预期，具备估值修复弹性。\n注：2025年归母净利增长主要依赖金融资产公允价值变动，扣非净利下滑23.6%，估值时应剔除一次性损益、聚焦经营性盈利中枢。",
    "1. 以岭药业：通心络、参松养心胶囊在心脑血管中成药领域与复方丹参滴丸直接竞争，是最主要对手。\n2. 步长制药：稳心颗粒、脑心通胶囊等在心脑血管市场市占率领先，医院端竞争激烈。\n3. 上海和黄药业：麝香保心丸在心血管急救领域与复方丹参滴丸正面竞争。\n4. 达仁堂：速效救心丸为心血管急救经典品种，品牌老字号、渠道成熟。\n注：复方丹参滴丸以约7.5%市占率居心血管中药第一，竞争格局相对稳固。",
    "心血管中成药市场规模约505亿元，老龄化驱动需求长期扩容，但行业正经历深刻变革：中成药集采常态化推动价格体系重塑，同质化品种承压、独家品种受益；中药审评审批改革鼓励循证医学证据，具备临床价值的大品种集中度提升；华润、国药等央企对中药资产的并购整合加速，行业资源向头部央企平台集聚，拥有渠道、品牌与研发实力的企业份额有望持续提升。",
    "1. 央企赋能：华润三九控股28%、实控人变更为国务院国资委后，依托华润体系60万+药店终端与OTC渠道资源，复方丹参滴丸等核心品种“以价换量”空间打开（2025年销量1.57亿盒、同比+1.78%）。\n2. 大单品+创新管线：复方丹参滴丸为心血管中成药第一品牌（市占率约7.5%），已获批糖尿病视网膜病变第二适应症；33项在研创新药（含多项临床后期），布局CGT、小核酸等前沿领域，2026年6月中药1.1类创新药枣仁宁心滴丸获批。\n3. 三药协同：现代中药+生物药+化药多板块布局，166个医保品种、14个独家品种构筑品种壁垒。\n4. 数智化转型：自研“数智本草”大模型，以AI赋能研发与循证医学体系。",
    "公司“十五五”目标为工业营收翻番至150亿元。短期看，华润赋能下OTC渠道放量与核心品种销量回升支撑业绩韧性，2026年上半年扣非净利同比+36%验证改善趋势；中期看，33项在研管线陆续进入收获期，枣仁宁心滴丸获批上市与复方丹参滴丸糖网适应症放量构成第二增长曲线。风险方面，需关注扣非净利连续下滑反映的经营盈利能力压力、中药注射剂行业整体下行、创新药研发投入与商业化兑现的时间差。整体看，公司兼具央企整合红利与创新药管线期权，估值处历史中低位，具备中长期配置价值。",
]

fill_row(501, "600436.SH", 0.8301, 849.84, PZH_TEXTS)
fill_row(502, "600535.SH", 0.4191, 219.36, TSL_TEXTS)

wb.save(XL)
print("saved ok")

# ===== 校验 =====
wb2 = openpyxl.load_workbook(XL, data_only=False)
ws2 = wb2.active
empty = []
for r in (501, 502):
    for c in list(range(16, 23)) + list(range(30, 34)) + \
            list(range(34, 89)) + list(range(96, 101)) + \
            list(range(109, 133)) + list(range(138, 143)) + list(range(147, 152)):
        if ws2.cell(r, c).value in (None, ""):
            empty.append((r, c))
print("空单元格:", empty if empty else "无")
# 抽查关键值
for r in (501, 502):
    print(r, ws2.cell(r, 1).value, ws2.cell(r, 3).value, "| C16:", ws2.cell(r, 16).value,
          "| C30:", ws2.cell(r, 30).value, "| C31:", ws2.cell(r, 31).value,
          "| C96:", ws2.cell(r, 96).value, "| C116:", ws2.cell(r, 116).value,
          "| C138:", ws2.cell(r, 138).value, "| C142:", ws2.cell(r, 142).value)
