const fs = require("fs");
const path = require("path");
const XLSX = require("xlsx");

// ====================== 配置项 ======================
const CONFIG = {
  startRow: 492,
  endRow: 492,
  excelPath: "中证A500成分股行业分类_排序后.xlsx",
  outputDir: "./output_md/通信服务",
};

// 初始化输出目录
if (!fs.existsSync(CONFIG.outputDir)) {
  fs.mkdirSync(CONFIG.outputDir, { recursive: true });
}

// 格式化工具
function formatValue(v) {
  return v == null || v === "" ? "--" : String(v).trim();
}
function formatPercent(v) {
  const num = Number(v);
  return isNaN(num) ? formatValue(v) : num + "%";
}
// 日期：YYYY/MM/DD → YYYY-MM-DD
function formatDate(d) {
  if (!d) return "XXXX-XX-XX";
  if (typeof d === "number") {
    const dt = XLSX.SSF.parse_date_code(d);
    return `${dt.y}-${String(dt.m).padStart(2, "0")}-${String(dt.d).padStart(2, "0")}`;
  }
  let str = String(d).trim();
  return str.replace(/\//g, "-");
}

// ====================== 生成 MD（完全按模板） ======================
function generateMd(stock) {
  return `# 【中证 \`A500\` 成分股解析】认识 ${formatValue(stock.证券简称)}

> - <small>中证行业分类等基础数据来源：[中证指数](https://www.csindex.com.cn/)。</small>
> - <small>其他信息来源是已公开披露的财报等，数据截止 2026-08-07。</small>
> - <small>市场有风险，投资需谨慎。本文仅作个股知识普及，仅供参考，不构成任何投资建议。</small>
> - <small>本文从基础信息、股东与持仓、估值水平、财务核心、市场表现、行业与竞争力六大维度，梳理 40 余项核心指标，全面解析公司基本面与投资价值。</small>

## 一、基础信息：快速认识公司

核心关键词：**身份标识、核心业务、上市背景**

- **证券代码**：${formatValue(stock.证券代码)}
- **证券简称**：${formatValue(stock.证券简称)}
- **公司名称**：${formatValue(stock.公司名称)}
- **交易所/板块**：${formatValue(stock.交易所板块)}
- **中证行业分类**：
  - 一级：${formatValue(stock.中证一级行业分类)}
  - 二级：${formatValue(stock.中证二级行业分类)}
  - 三级：${formatValue(stock.中证三级行业分类)}
  - 四级：${formatValue(stock.中证四级行业分类)}
- **主营业务**：${formatValue(stock.主营业务)}
- **经营性质**：${formatValue(stock.经营性质)}
- **上市日期**：${formatDate(stock.上市日期)}
- **发行价/市盈率**：${formatValue(stock.发行价市盈率)}
- **员工人数**：${formatValue(stock.员工人数)}人（最新披露数据）

## 二、股东与持仓：看股权结构与资金偏好

核心关键词：**控股权、股东集中度、机构认可度**

- **控股股东**：${formatValue(stock.控股股东)}
- **最终控制人**：${formatValue(stock.最终控制人)}
- **股东集中度**：
  - 十大股东合计持股占比：${formatPercent(stock.十大股东合计持股占比)}
  - 十大流通股东合计持股占比：${formatPercent(stock.十大流通股东合计持股占比)}
- **机构持仓**：机构持仓占流通股比
  - 2025年报：${formatPercent(stock.机构持仓占流通股比2025年报)}
  - 2025中报：${formatPercent(stock.机构持仓占流通股比2025中报)}
  - 2024年报：${formatPercent(stock.机构持仓占流通股比2024年报)}
  - 2024中报：${formatPercent(stock.机构持仓占流通股比2024中报)}
  - 2023年报：${formatPercent(stock.机构持仓占流通股比2023年报)}

## 三、估值水平：判断公司估值合理性

核心关键词：**估值指标、历史分位、分红能力**

> - **指标百分位** ，表示个股估值指标在历史区间内所处的水平，**采用*剔除负值*的全部历史数据计算**。
> - 以市盈率为例：假设市盈率百分位为 \`P%\`，表示该市盈率比历史上 \`(100-P)%\` 的时候都要低。
> - 若当前估值指标百分位小于等于 \`30%\`，估值状态显示“估值较低”;
> - 若当前估值指标百分位大于 \`30%\` 且小于等于 \`70%\`，估值状态显示“估值中等”;
> - 若当前估值指标百分位大于 \`70%\`，估值状态显示“估值较高”。

- **市值规模**（亿）：
  - 总市值：${formatValue(stock.总市值)}
  - 流通市值：${formatValue(stock.流通市值)}
- **市盈率（PE）**：
  - 市盈率（TTM）：${formatValue(stock.市盈率TTM)}倍
  - 市盈率百分位：${formatPercent(stock.市盈率百分位)}
- **市净率（PB）**：
  - 市净率：${formatValue(stock.市净率)}倍
  - 市净率百分位：${formatPercent(stock.市净率百分位)}
- **分红相关**：
  - 股息率：${formatPercent(stock.股息率)}（最新分红口径）
  - 股利支付率：${formatPercent(stock.股利支付率)}
  - 派现融资比：${formatValue(stock.派现融资比)}（上市后累计派现金额/累计融资，反映公司分红能力与融资情况）
- **适用估值方式**：

## 四、近5年财务核心指标：解析盈利与偿债能力

核心关键词：**盈利增长、盈利能力、财务健康度**

### 4.1 盈利增长与盈利能力
- **净资产收益率（ROE）**：
  - 2025年：${formatPercent(stock.ROE2025)}
  - 2024年：${formatPercent(stock.ROE2024)}
  - 2023年：${formatPercent(stock.ROE2023)}
  - 2022年：${formatPercent(stock.ROE2022)}
  - 2021年：${formatPercent(stock.ROE2021)}

- **扣非净利润同比增长率**：
  - 2025年：${formatPercent(stock.扣非2025)}
  - 2024年：${formatPercent(stock.扣非2024)}
  - 2023年：${formatPercent(stock.扣非2023)}
  - 2022年：${formatPercent(stock.扣非2022)}
  - 2021年：${formatPercent(stock.扣非2021)}

- **毛利率**：
  - 2025年：${formatPercent(stock.毛利率2025)}
  - 2024年：${formatPercent(stock.毛利率2024)}
  - 2023年：${formatPercent(stock.毛利率2023)}
  - 2022年：${formatPercent(stock.毛利率2022)}
  - 2021年：${formatPercent(stock.毛利率2021)}

- **净利率**：
  - 2025年：${formatPercent(stock.净利率2025)}
  - 2024年：${formatPercent(stock.净利率2024)}
  - 2023年：${formatPercent(stock.净利率2023)}
  - 2022年：${formatPercent(stock.净利率2022)}
  - 2021年：${formatPercent(stock.净利率2021)}

### 4.2 财务健康与现金流
- **资产负债率**：
  - 2025年：${formatPercent(stock.负债2025)}
  - 2024年：${formatPercent(stock.负债2024)}
  - 2023年：${formatPercent(stock.负债2023)}
  - 2022年：${formatPercent(stock.负债2022)}
  - 2021年：${formatPercent(stock.负债2021)}

- **经营活动现金流净额**（亿）：
  - 2025年：${formatValue(stock.经营活动现金流净额2025)}
  - 2024年：${formatValue(stock.经营活动现金流净额2024)}
  - 2023年：${formatValue(stock.经营活动现金流净额2023)}
  - 2022年：${formatValue(stock.经营活动现金流净额2022)}
  - 2021年：${formatValue(stock.经营活动现金流净额2021)}

- **资本开支**（亿）：
  - 2025年：${formatValue(stock.资本开支2025)}
  - 2024年：${formatValue(stock.资本开支2024)}
  - 2023年：${formatValue(stock.资本开支2023)}
  - 2022年：${formatValue(stock.资本开支2022)}
  - 2021年：${formatValue(stock.资本开支2021)}

- **自由现金流**（亿）：
  - 2025年：${formatValue(stock.自由现金流2025)}
  - 2024年：${formatValue(stock.自由现金流2024)}
  - 2023年：${formatValue(stock.自由现金流2023)}
  - 2022年：${formatValue(stock.自由现金流2022)}
  - 2021年：${formatValue(stock.自由现金流2021)}

- **营业收入**（亿）：
  - 2025年：${formatValue(stock.营业收入2025)}
  - 2024年：${formatValue(stock.营业收入2024)}
  - 2023年：${formatValue(stock.营业收入2023)}
  - 2022年：${formatValue(stock.营业收入2022)}
  - 2021年：${formatValue(stock.营业收入2021)}

- **自由现金流转化率**（亿）：
  - 2025年：${formatValue(stock.自由现金流转化率2025)}
  - 2024年：${formatValue(stock.自由现金流转化率2024)}
  - 2023年：${formatValue(stock.自由现金流转化率2023)}
  - 2022年：${formatValue(stock.自由现金流转化率2022)}
  - 2021年：${formatValue(stock.自由现金流转化率2021)}

- **折旧与摊销**（亿）：
  - 2025年：${formatValue(stock.折旧与摊销2025)}
  - 2024年：${formatValue(stock.折旧与摊销2024)}
  - 2023年：${formatValue(stock.折旧与摊销2023)}
  - 2022年：${formatValue(stock.折旧与摊销2022)}
  - 2021年：${formatValue(stock.折旧与摊销2021)}

- **资本开支与折旧摊销比**：
  - 2025年：${formatValue(stock.资本开支与折旧摊销比2025)}
  - 2024年：${formatValue(stock.资本开支与折旧摊销比2024)}
  - 2023年：${formatValue(stock.资本开支与折旧摊销比2023)}
  - 2022年：${formatValue(stock.资本开支与折旧摊销比2022)}
  - 2021年：${formatValue(stock.资本开支与折旧摊销比2021)}

- **现金储备**（亿）：
  - 2025年：${formatValue(stock.现金储备2025)}
  - 2024年：${formatValue(stock.现金储备2024)}
  - 2023年：${formatValue(stock.现金储备2023)}
  - 2022年：${formatValue(stock.现金储备2022)}
  - 2021年：${formatValue(stock.现金储备2021)}

- **有息负债**（亿）：
  - 2025年：${formatValue(stock.有息负债2025)}
  - 2024年：${formatValue(stock.有息负债2024)}
  - 2023年：${formatValue(stock.有息负债2023)}
  - 2022年：${formatValue(stock.有息负债2022)}
  - 2021年：${formatValue(stock.有息负债2021)}

- **货币资金**（亿）：
  - 2025年：${formatValue(stock.货币资金2025)}
  - 2024年：${formatValue(stock.货币资金2024)}
  - 2023年：${formatValue(stock.货币资金2023)}
  - 2022年：${formatValue(stock.货币资金2022)}
  - 2021年：${formatValue(stock.货币资金2021)}

- **所有者权益**（亿）：
  - 2025年：${formatValue(stock.所有者权益2025)}
  - 2024年：${formatValue(stock.所有者权益2024)}
  - 2023年：${formatValue(stock.所有者权益2023)}
  - 2022年：${formatValue(stock.所有者权益2022)}
  - 2021年：${formatValue(stock.所有者权益2021)}

- **净负债率**：
  - 2025年：${formatPercent(stock.净负债率2025)}
  - 2024年：${formatPercent(stock.净负债率2024)}
  - 2023年：${formatPercent(stock.净负债率2023)}
  - 2022年：${formatPercent(stock.净负债率2022)}
  - 2021年：${formatPercent(stock.净负债率2021)}

> - 净负债率=(有息负债−货币资金)/所有者权益*100%。
> - 负数意味着公司的现金远大于有息负债。持续为负且绝对值变大表示财务安全垫越来越厚。
> - 由负转正：这是一个危险信号。说明公司开始大幅举债，可能是为了激进扩张，也可能是主业造血能力下降需要借钱度日。需结合现金流表警惕。
> - 持续为正且上升：杠杆率在攀升，风险在累积。除非公司处于高速成长期（如早期的京东、特斯拉），否则对于成熟期企业这是利空。

## 五、市场表现：看股价走势与收益水平

- **年化收益率** ：

<small>截止 2026-08-07，若上市不足年限，标注“--”</small>

  - 近1年：${formatPercent(stock.年化近1年)}
  - 近3年：${formatPercent(stock.年化近3年)}
  - 近5年：${formatPercent(stock.年化近5年)}
  - 近10年：${formatPercent(stock.年化近10年)}

## 六、行业与竞争力：看公司未来潜力
- **竞争对手**：
- **行业发展**：
- **自身优势**：
- **未来前景**：

## 结尾总结
${formatValue(stock.证券简称)}作为中证 \`A500\` 成分股，在【行业特点】领域具备优势，从核心指标来看，；同时需关注。
`;
}

// ====================== 主执行：按Excel列顺序完整映射 ======================
async function run() {
  try {
    const wb = XLSX.readFile(CONFIG.excelPath);
    const ws = wb.Sheets[wb.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(ws, { header: "A", raw: false });

    for (let i = CONFIG.startRow - 1; i <= CONFIG.endRow - 1; i++) {
      const r = rows[i];
      if (!r) continue;

      // 按你提供的Excel表头完整按列映射（一个都不缺）
      const stock = {
        证券代码: r.A,
        证券简称: r.B,
        公司名称: r.C,
        交易所板块: r.D,
        中证一级行业分类: r.E,
        中证二级行业分类: r.F,
        中证三级行业分类: r.G,
        中证四级行业分类: r.H,
        主营业务: r.I,
        经营性质: r.J,
        上市日期: r.K,
        发行价市盈率: r.L,
        员工人数: r.M,
        控股股东: r.N,
        最终控制人: r.O,
        十大股东合计持股占比: r.P,
        十大流通股东合计持股占比: r.Q,
        机构持仓占流通股比2025年报: r.R,
        机构持仓占流通股比2025中报: r.S,
        机构持仓占流通股比2024年报: r.T,
        机构持仓占流通股比2024中报: r.U,
        机构持仓占流通股比2023年报: r.V,
        总市值: r.W,
        流通市值: r.X,
        市盈率TTM: r.Y,
        市盈率百分位: r.Z,
        市净率: r.AA,
        市净率百分位: r.AB,
        股息率: r.AC,
        股利支付率: r.AD,
        派现融资比: r.AE,
        // 商誉
        融资规模: r.AF,
        融资占净资产比: r.AG,
        // ROE 5年
        ROE2025: r.AH,
        ROE2024: r.AI,
        ROE2023: r.AJ,
        ROE2022: r.AK,
        ROE2021: r.AL,
        // 扣非净利润 5年
        扣非2025: r.AN,
        扣非2024: r.AO,
        扣非2023: r.AP,
        扣非2022: r.AQ,
        扣非2021: r.AR,
        // 毛利率 5年
        毛利率2025: r.AS,
        毛利率2024: r.AT,
        毛利率2023: r.AU,
        毛利率2022: r.AV,
        毛利率2021: r.AW,
        // 净利率 5年
        净利率2025: r.AY,
        净利率2024: r.AZ,
        净利率2023: r.BA,
        净利率2022: r.BB,
        净利率2021: r.BC,
        // 资产负债率 5年
        负债2025: r.BE,
        负债2024: r.BF,
        负债2023: r.BG,
        负债2022: r.BH,
        负债2021: r.BI,
        // 经营活动现金流净额（亿） 5年
        经营活动现金流净额2025: r.BK,
        经营活动现金流净额2024: r.BL,
        经营活动现金流净额2023: r.BM,
        经营活动现金流净额2022: r.BN,
        经营活动现金流净额2021: r.BO,
        // 资本开支（亿）（购建固定资产、无形资产和其他长期资产所支付的现金）
        资本开支2025: r.BR,
        资本开支2024: r.BS,
        资本开支2023: r.BT,
        资本开支2022: r.BU,
        资本开支2021: r.BV,
        // 自由现金流（亿）
        自由现金流2025: r.BY,
        自由现金流2024: r.BZ,
        自由现金流2023: r.CA,
        自由现金流2022: r.CB,
        自由现金流2021: r.CC,
        // 营业收入（亿）
        营业收入2025: r.CF,
        营业收入2024: r.CG,
        营业收入2023: r.CH,
        营业收入2022: r.CI,
        营业收入2021: r.CJ,
        // 自由现金流转化率 5年（自由现金流/营业收入，公司每赚到1块钱的营业收入，最终能真正落袋、变成可以自由支配的“真金白银”是多少）
        自由现金流转化率2025: r.CL,
        自由现金流转化率2024: r.CM,
        自由现金流转化率2023: r.CN,
        自由现金流转化率2022: r.CO,
        自由现金流转化率2021: r.CP,
        // 折旧与摊销（亿）（固定资产折旧、油气资产折耗、生产性生物资产折旧+无形资产摊销+长期待摊费用摊销） 5年
        折旧与摊销2025: r.CR,
        折旧与摊销2024: r.CS,
        折旧与摊销2023: r.CT,
        折旧与摊销2022: r.CU,
        折旧与摊销2021: r.CV,
        // 资本开支与折旧摊销比 5年
        资本开支与折旧摊销比2025: r.CY,
        资本开支与折旧摊销比2024: r.CZ,
        资本开支与折旧摊销比2023: r.DA,
        资本开支与折旧摊销比2022: r.DB,
        资本开支与折旧摊销比2021: r.DC,
        // 现金储备（亿） 5年
        现金储备2025: r.DE,
        现金储备2024: r.DF,
        现金储备2023: r.DG,
        现金储备2022: r.DH,
        现金储备2021: r.DI,
        //有息负债（亿）（短期借款+一年内到期的非流动负债+长期借款+其他有息负债如租赁负债）
        有息负债2025: r.DL,
        有息负债2024: r.DM,
        有息负债2023: r.DN,
        有息负债2022: r.DO,
        有息负债2021: r.DP,
        // 货币资金（亿）（资产负债表->流动资产->货币资金） 5年
        货币资金2025: r.DS,
        货币资金2024: r.DT,
        货币资金2023: r.DU,
        货币资金2022: r.DV,
        货币资金2021: r.DW,
        // 所有者权益（亿）（资产负债表->所有者权益->归属于母公司所有者权益合计） 5年
        所有者权益2025: r.DX,
        所有者权益2024: r.DY,
        所有者权益2023: r.DZ,
        所有者权益2022: r.EA,
        所有者权益2021: r.EB,
        // 净负债率 (有息负债−货币资金)/所有者权益 5年
        净负债率2025: r.EC,
        净负债率2024: r.ED,
        净负债率2023: r.EE,
        净负债率2022: r.EF,
        净负债率2021: r.EG,
        // 年化收益率
        年化近1年: r.EM,
        年化近3年: r.EN,
        年化近5年: r.EO,
        年化近10年: r.EP,
      };

      if (!stock.证券简称) continue;

      const filename = `认识${stock.证券简称}.md`;
      const filepath = path.join(CONFIG.outputDir, filename);
      fs.writeFileSync(filepath, generateMd(stock), "utf8");
      console.log(`✅ 生成成功：${filename}`);
    }
    console.log("\n🎉 全部生成完成！");
  } catch (err) {
    console.error("❌ 报错：", err);
  }
}

run();
