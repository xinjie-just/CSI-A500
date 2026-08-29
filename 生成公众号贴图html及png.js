#!/usr/bin/env node
/**
 * md_to_cards.js — 「中证A500成分股解析」Markdown → 微信公众号贴图卡片（PNG）
 *
 * 用法:
 *   node md_to_cards.js <输入.md> <输出目录>
 * 示例:
 *   node md_to_cards.js "D:/投资/中证A500/公众号原始md文档/医药卫生/认识白云山.md" "D:/投资/中证A500/公众号贴图/白云山"
 *
 * 依赖: 无需 npm 安装任何包（纯 Node 内置模块 + Edge 无头浏览器截图）
 * 链路: 解析标准 md 模板 → 每章生成一张 1080x1440(3:4) 卡片 HTML → Edge headless 截图 → PNG
 */

const fs = require("fs");
const path = require("path");
const { execFileSync } = require("child_process");

const EDGE_CANDIDATES = [
  "C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe",
  "C:/Program Files/Microsoft/Edge/Application/msedge.exe",
  "C:/Program Files/Google/Chrome/Application/chrome.exe",
  "C:/Program Files (x86)/Google/Chrome/Application/chrome.exe",
];
const CARD_W = 1080,
  CARD_H = 1440; // 微信公众号图片消息推荐 3:4

/* ------------------------------------------------------------------ */
/* 工具函数                                                             */
/* ------------------------------------------------------------------ */
const esc = (s) =>
  String(s == null ? "" : s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
const clean = (s) =>
  String(s || "")
    .replace(/\*\*/g, "")
    .replace(/`/g, "")
    .replace(/<small>/g, "")
    .replace(/<\/small>/g, "")
    .replace(/\[(.+?)\]\(.+?\)/g, "$1")
    .replace(/\\/g, "")
    .trim();
const num = (s) => {
  const m = String(s).match(/-?\d+(\.\d+)?/);
  return m ? parseFloat(m[0]) : null;
};
const isNeg = (s) => /-\d/.test(String(s));
const colorNum = (s) =>
  `<span class="${isNeg(s) ? "dn" : "up"}">${esc(s)}</span>`; // 涨红跌绿

function findBrowser() {
  for (const p of EDGE_CANDIDATES) if (fs.existsSync(p)) return p;
  throw new Error("未找到 Edge/Chrome 浏览器，请修改脚本顶部 EDGE_CANDIDATES");
}

/* ------------------------------------------------------------------ */
/* Markdown 解析（适配《【中证A500成分股解析】认识XXX》标准模板）          */
/* ------------------------------------------------------------------ */
function parseMd(md) {
  const lines = md.split(/\r?\n/);
  const doc = { title: "", cutoff: "", notes: [], sections: [] };
  let cur = null,
    curSub = null,
    curItem = null;

  for (const raw of lines) {
    const line = raw.replace(/\s+$/, "");
    if (/^#\s+/.test(line)) {
      doc.title = clean(line.replace(/^#\s+/, ""));
      continue;
    }
    const cm = line.match(/数据截止\s*([\d-]+)/);
    if (cm) doc.cutoff = cm[1];

    const m = line.match(/^##\s+(.+)$/);
    if (m) {
      cur = { heading: clean(m[1]), keywords: "", subs: [] };
      doc.sections.push(cur);
      curSub = null;
      curItem = null;
      continue;
    }
    if (!cur) {
      if (/^>\s*-/.test(line))
        doc.notes.push(clean(line.replace(/^>\s*-\s*/, "")));
      continue;
    }

    const sm = line.match(/^###\s+(.+)$/);
    if (sm) {
      curSub = { heading: clean(sm[1]), items: [], paras: [], notes: [] };
      cur.subs.push(curSub);
      curItem = null;
      continue;
    }
    const km = line.match(/^核心关键词：\*\*(.+?)\*\*/);
    if (km) {
      cur.keywords = clean(km[1]);
      continue;
    }
    if (!curSub && line.trim()) {
      curSub = { heading: "", items: [], paras: [], notes: [] };
      cur.subs.push(curSub);
    }

    if (/^>\s*-/.test(line)) {
      curSub.notes.push(clean(line.replace(/^>\s*-\s*/, "")));
      continue;
    }

    // 一级加粗条目: - **label**：value
    const im = line.match(/^-\s+\*\*(.+?)\*\*\s*[：:]\s*(.*)$/);
    if (im) {
      curItem = { label: clean(im[1]), value: clean(im[2]), years: null };
      curSub.items.push(curItem);
      continue;
    }
    // 一级普通条目: - label：value
    const pm = line.match(/^-\s+(.+?)\s*[：:]\s*(.*)$/);
    if (pm) {
      curItem = { label: clean(pm[1]), value: clean(pm[2]), years: null };
      curSub.items.push(curItem);
      continue;
    }
    // 二级条目（年份或子属性）: 两个空格缩进 - xxx：yyy
    const ym = line.match(/^\s{2,}-\s+(.+?)\s*[：:]\s*(.*)$/);
    if (ym && curItem) {
      (curItem.years = curItem.years || []).push([clean(ym[1]), clean(ym[2])]);
      continue;
    }
    // 编号列表: 1. **label**：value
    const nm = line.match(/^\d+[.、]\s+\*\*(.+?)\*\*\s*[：:]\s*(.*)$/);
    if (nm) {
      curSub.items.push({ label: clean(nm[1]), value: clean(nm[2]) });
      continue;
    }
    // 普通段落
    const t = line.trim();
    if (t && !/^[->#]/.test(t)) curSub.paras.push(clean(t));
  }
  return doc;
}

/* 按标签在章节中找条目（忽略标签末尾的（单位）括号） */
function findItem(sec, label) {
  for (const sub of sec.subs)
    for (const it of sub.items)
      if (
        it.label === label ||
        it.label === label + "（亿）" ||
        it.label === label + "（单位：亿元）" ||
        it.label.startsWith(label + "（")
      )
        return it;
  return null;
}
function subOf(sec, i) {
  return sec.subs[i] || { heading: "", items: [], paras: [], notes: [] };
}

/* ------------------------------------------------------------------ */
/* 设计系统（浅底深字研报风 + 深蓝品牌色 + 涨红跌绿）                        */
/* ------------------------------------------------------------------ */
const CSS = `
* { margin:0; padding:0; box-sizing:border-box; }
html,body { width:${CARD_W}px; height:${CARD_H}px; background:#eef1f6; }
body { font-family:"Microsoft YaHei","PingFang SC","Source Han Sans SC",sans-serif; -webkit-font-smoothing:antialiased; }
.card { width:${CARD_W}px; height:${CARD_H}px; background:#f7f9fc; position:relative; overflow:hidden;
  display:flex; flex-direction:column; padding:60px 64px 44px; color:#1a2433; }
/* ---- 装饰 ---- */
.deco { position:absolute; pointer-events:none; }
.deco-tl { top:-140px; right:-140px; width:420px; height:420px; border-radius:50%;
  background:radial-gradient(circle, rgba(19,51,95,.07) 0%, rgba(19,51,95,0) 70%); }
.deco-bl { bottom:-160px; left:-160px; width:380px; height:380px; border-radius:50%;
  background:radial-gradient(circle, rgba(200,163,95,.10) 0%, rgba(200,163,95,0) 70%); }
/* ---- 页眉 ---- */
.hd { display:flex; justify-content:space-between; align-items:center; margin-bottom:34px; position:relative; z-index:2; }
.hd-brand { display:flex; align-items:center; gap:12px; font-size:24px; font-weight:700; color:#13335f; letter-spacing:1px; }
.hd-brand .dot { width:14px; height:14px; border-radius:4px; background:linear-gradient(135deg,#1d4e89,#c8a35f); }
.hd-page { font-size:22px; color:#9aa7b8; font-weight:600; letter-spacing:2px; }
/* ---- 标题区 ---- */
.sec-no { font-size:96px; font-weight:800; color:rgba(19,51,95,.08); line-height:1; position:absolute; top:120px; right:64px; }
.sec-tt { font-size:52px; font-weight:800; color:#13335f; line-height:1.25; position:relative; z-index:2; }
.sec-sub { font-size:27px; color:#5a6a80; margin-top:10px; position:relative; z-index:2; }
.sec-kw { display:flex; flex-wrap:wrap; gap:12px; margin-top:24px; position:relative; z-index:2; }
.kw { font-size:23px; color:#1d4e89; background:rgba(29,78,137,.08); border:1px solid rgba(29,78,137,.22);
  padding:8px 20px; border-radius:999px; font-weight:600; }
.rule { height:3px; width:96px; background:linear-gradient(90deg,#1d4e89,#c8a35f); border-radius:2px; margin:30px 0 34px; position:relative; z-index:2; }
/* ---- 内容块 ---- */
.body { flex:1; display:flex; flex-direction:column; gap:26px; position:relative; z-index:2; min-height:0; }
.panel { background:#fff; border:1px solid #e3e9f2; border-radius:20px; padding:28px 30px;
  box-shadow:0 4px 18px rgba(19,51,95,.05); }
.panel-t { font-size:27px; font-weight:700; color:#13335f; margin-bottom:18px; display:flex; align-items:center; gap:10px; }
.panel-t::before { content:""; width:8px; height:26px; border-radius:4px; background:linear-gradient(180deg,#1d4e89,#c8a35f); }
/* KV 行 */
.kv { display:flex; font-size:26px; line-height:1.55; padding:10px 0; border-bottom:1px dashed #e8edf4; }
.kv:last-child { border-bottom:none; }
.kv .k { color:#5a6a80; flex:0 0 230px; }
.kv .v { color:#1a2433; font-weight:600; flex:1; }
.kv .v.long { font-size:22px; font-weight:500; color:#3a4759; }
/* 统计瓦片 */
.tiles { display:grid; grid-template-columns:1fr 1fr; gap:22px; }
.tile { background:#fff; border:1px solid #e3e9f2; border-radius:20px; padding:26px 28px;
  box-shadow:0 4px 18px rgba(19,51,95,.05); }
.tile .tl { font-size:23px; color:#5a6a80; }
.tile .tv { font-size:52px; font-weight:800; color:#13335f; margin-top:8px; line-height:1.1; }
.tile .tv small { font-size:26px; font-weight:600; color:#5a6a80; margin-left:4px; }
.tile .ts { font-size:21px; color:#9aa7b8; margin-top:8px; }
.up { color:#d5403d; } .dn { color:#189e6f; }
.chip { display:inline-block; font-size:20px; font-weight:700; padding:5px 16px; border-radius:999px; margin-top:10px; }
.chip.low { color:#189e6f; background:rgba(24,158,111,.10); }
.chip.mid { color:#c07b12; background:rgba(192,123,18,.10); }
.chip.high { color:#d5403d; background:rgba(213,64,61,.10); }
/* 表格 */
table.fin { width:100%; border-collapse:collapse; background:#fff; border-radius:20px; overflow:hidden;
  box-shadow:0 4px 18px rgba(19,51,95,.05); font-size:25px; }
table.fin th { background:#13335f; color:#fff; padding:18px 10px; font-size:24px; font-weight:700; }
table.fin td { padding:17px 10px; text-align:center; border-bottom:1px solid #edf1f7; font-weight:600; }
table.fin td:first-child { text-align:left; padding-left:24px; color:#5a6a80; font-weight:600; }
table.fin tr:last-child td { border-bottom:none; }
table.fin tr:nth-child(even) td { background:#f8fafc; }
/* 提示框 */
.tip { background:rgba(200,163,95,.08); border:1px solid rgba(200,163,95,.35); border-radius:16px;
  padding:20px 26px; font-size:23px; color:#7a5f2e; line-height:1.6; }
.tip b { color:#5c4718; }
/* 高亮结论框 */
.hl { background:linear-gradient(135deg, rgba(19,51,95,.92), rgba(29,78,137,.92)); color:#fff;
  border-radius:20px; padding:28px 32px; font-size:26px; line-height:1.7; }
.hl .hl-t { font-size:25px; font-weight:700; color:#e5cd9a; margin-bottom:12px; letter-spacing:1px; }
/* 药丸链 */
.pills { display:flex; flex-wrap:wrap; gap:14px; align-items:center; }
.pill { font-size:24px; font-weight:700; padding:12px 24px; border-radius:999px;
  background:rgba(29,78,137,.08); color:#1d4e89; border:1px solid rgba(29,78,137,.25); }
.pill.gold { background:rgba(200,163,95,.12); color:#8a6a2c; border-color:rgba(200,163,95,.45); }
.pill+.pill::before { content:""; }
.psep { color:#9aa7b8; font-size:24px; font-weight:400; }
/* 横向条形图 */
.bar-row { display:flex; align-items:center; gap:18px; margin:16px 0; }
.bar-y { flex:0 0 150px; font-size:24px; color:#5a6a80; font-weight:600; text-align:right; }
.bar-t { flex:1; height:34px; background:#edf1f7; border-radius:17px; overflow:hidden; }
.bar-f { height:100%; border-radius:17px; background:linear-gradient(90deg,#1d4e89,#3d74b8); }
.bar-v { flex:0 0 130px; font-size:25px; font-weight:800; color:#13335f; }
/* 竞对/段落块 */
.comp { background:#fff; border-left:8px solid #1d4e89; border-radius:14px; padding:22px 26px;
  box-shadow:0 3px 12px rgba(19,51,95,.05); }
.comp .cn { font-size:27px; font-weight:800; color:#13335f; margin-bottom:8px; }
.comp .ct { font-size:24px; color:#4a586c; line-height:1.65; }
.para { font-size:25px; color:#3a4759; line-height:1.75; text-align:justify; }
/* 总结要点 */
.pt { display:flex; gap:16px; background:#fff; border:1px solid #e3e9f2; border-radius:16px;
  padding:20px 24px; font-size:25px; line-height:1.6; color:#3a4759; box-shadow:0 3px 12px rgba(19,51,95,.05); }
.pt .ic { flex:0 0 34px; height:34px; border-radius:10px; display:flex; align-items:center; justify-content:center;
  font-size:20px; font-weight:800; color:#fff; margin-top:4px; }
.pt .ic.ok { background:#1d4e89; } .pt .ic.rk { background:#c07b12; }
/* 页脚 */
.ft { margin-top:auto; padding-top:26px; border-top:1px solid #dde4ee; display:flex;
  justify-content:space-between; align-items:center; position:relative; z-index:2; }
.ft-l { font-size:20px; color:#9aa7b8; line-height:1.5; }
.ft-r { font-size:20px; color:#9aa7b8; font-weight:600; text-align:right; }
/* ============ 封面（深蓝）============ */
.cover { background:linear-gradient(160deg,#0e2a4f 0%,#13335f 45%,#1d4e89 100%); color:#fff; }
.cover .deco-c1 { position:absolute; top:-180px; right:-180px; width:560px; height:560px; border-radius:50%;
  background:radial-gradient(circle, rgba(200,163,95,.18) 0%, rgba(200,163,95,0) 70%); }
.cover .deco-c2 { position:absolute; bottom:-220px; left:-160px; width:520px; height:520px; border-radius:50%;
  background:radial-gradient(circle, rgba(255,255,255,.06) 0%, rgba(255,255,255,0) 70%); }
.cover .grid { position:absolute; inset:0;
  background-image:linear-gradient(rgba(255,255,255,.04) 1px, transparent 1px),
                   linear-gradient(90deg, rgba(255,255,255,.04) 1px, transparent 1px);
  background-size:90px 90px; }
.cv-badge { display:inline-flex; align-items:center; gap:14px; border:1px solid rgba(229,205,154,.5);
  color:#e5cd9a; font-size:26px; font-weight:700; letter-spacing:3px; padding:12px 28px; border-radius:999px; }
.cv-badge::before { content:""; width:12px; height:12px; border-radius:50%; background:#e5cd9a; }
.cv-name { font-size:150px; font-weight:900; letter-spacing:6px; line-height:1.15; margin:34px 0 10px; }
.cv-code { font-size:44px; color:#e5cd9a; font-weight:700; letter-spacing:2px; }
.cv-sub { font-size:26px; color:rgba(255,255,255,.75); margin-top:16px; letter-spacing:1px; }
.cv-dims { display:grid; grid-template-columns:repeat(3,1fr); gap:18px; margin-top:44px; }
.cv-dim { border:1px solid rgba(255,255,255,.22); background:rgba(255,255,255,.07); border-radius:16px;
  padding:22px 10px; text-align:center; }
.cv-dim .n { font-size:22px; color:#e5cd9a; font-weight:800; }
.cv-dim .t { font-size:25px; color:#fff; font-weight:700; margin-top:6px; }
.cv-foot { margin-top:auto; border-top:1px solid rgba(255,255,255,.18); padding-top:28px;
  font-size:21px; color:rgba(255,255,255,.62); line-height:1.7; }
`;

function cardShell(inner, meta) {
  return `<!DOCTYPE html><html><head><meta charset="utf-8"><style>${CSS}</style></head>
<body><div class="card">
<div class="deco deco-tl"></div><div class="deco deco-bl"></div>
<div class="hd"><div class="hd-brand"><span class="dot"></span>中证A500 · 成分股解析</div>
<div class="hd-page">${String(meta.idx).padStart(2, "0")} / ${String(meta.total).padStart(2, "0")}</div></div>
${inner}
<div class="ft"><div class="ft-l">${esc(meta.name)}（${esc(meta.code)}）· 数据截止 ${esc(meta.cutoff)}<br>来源：中证指数 / 公司公开披露财报</div>
<div class="ft-r">仅供学习参考<br>不构成投资建议</div></div>
</div></body></html>`;
}

function secHeader(sec, ord) {
  const parts = sec.heading.split("：");
  const main = parts[0],
    sub = parts[1] || "";
  return `<div class="sec-no">${esc(ord)}</div>
<div class="sec-tt">${esc(main)}</div>${sub ? `<div class="sec-sub">${esc(sub)}</div>` : ""}
${
  sec.keywords
    ? `<div class="sec-kw">${sec.keywords
        .split("、")
        .map((k) => `<span class="kw">${esc(k)}</span>`)
        .join("")}</div>`
    : ""
}
<div class="rule"></div>`;
}

/* ------------------------------------------------------------------ */
/* 各章节渲染                                                            */
/* ------------------------------------------------------------------ */
function renderCover(doc, meta, idx, total) {
  const it = (l) => findItem(meta.sec1, l);
  const code = it("证券代码")?.value || meta.code;
  const board = it("交易所/板块")?.value || "";
  const ind = it("中证行业分类")?.years || [];
  const comp = it("公司名称")?.value || "";
  const pills = ind
    .map(
      ([k, v], i) =>
        `<span class="pill ${i === 0 ? "gold" : ""}">${esc(v)}</span>`,
    )
    .join('<span class="psep">›</span>');
  const dims = [
    ["01", "基础信息"],
    ["02", "股东与持仓"],
    ["03", "估值水平"],
    ["04", "财务核心"],
    ["05", "市场表现"],
    ["06", "行业与竞争力"],
  ];
  return `<!DOCTYPE html><html><head><meta charset="utf-8"><style>${CSS}</style></head>
<body><div class="card cover">
<div class="grid"></div><div class="deco-c1"></div><div class="deco-c2"></div>
<div class="hd"><div class="hd-brand" style="color:#e5cd9a"><span class="dot" style="background:#e5cd9a"></span>中证A500 · 成分股解析</div>
<div class="hd-page" style="color:rgba(255,255,255,.55)">${String(idx).padStart(2, "0")} / ${String(total).padStart(2, "0")}</div></div>
<div style="flex:1;display:flex;flex-direction:column;justify-content:center;position:relative;z-index:2">
<div><span class="cv-badge">认识个股 · 第 ${esc(meta.name)} 篇</span></div>
<div class="cv-name">${esc(meta.name)}</div>
<div class="cv-code">${esc(code)} · ${esc(board)}</div>
<div class="cv-sub">${esc(comp)}</div>
<div style="margin-top:40px"><div class="pills">${pills}</div></div>
<div class="cv-dims">${dims.map((d) => `<div class="cv-dim"><div class="n">${d[0]}</div><div class="t">${d[1]}</div></div>`).join("")}</div>
</div>
<div class="cv-foot">数据截止 ${esc(meta.cutoff)} · 来源：中证指数 / 公司公开披露财报<br>
市场有风险，投资需谨慎。本文仅作个股知识普及，仅供参考，不构成任何投资建议。</div>
</div></body></html>`;
}

function renderProfile(sec, meta) {
  const it = (l) => findItem(sec, l);
  const kvRows = [
    ["公司名称", it("公司名称")?.value, false],
    ["主营业务", it("主营业务")?.value, true],
    ["经营性质", it("经营性质")?.value, false],
    ["上市日期", it("上市日期")?.value, false],
    ["发行价 / 市盈率", it("发行价/市盈率")?.value, false],
    ["员工人数", it("员工人数")?.value, false],
  ].filter((r) => r[1]);
  const ind = it("中证行业分类")?.years || [];
  return (
    secHeader(sec, "壹") +
    `<div class="body">
<div class="tiles">
<div class="tile"><div class="tl">证券代码</div><div class="tv">${esc(it("证券代码")?.value || "")}</div><div class="ts">证券简称：${esc(it("证券简称")?.value || "")}</div></div>
<div class="tile"><div class="tl">交易所 / 板块</div><div class="tv" style="font-size:44px">${esc(it("交易所/板块")?.value || "")}</div><div class="ts">上市日期：${esc(it("上市日期")?.value || "")}</div></div>
</div>
<div class="panel"><div class="panel-t">中证行业分类</div><div class="pills">
${ind.map(([k, v], i) => `<span class="pill ${i === 0 ? "gold" : ""}">${esc(k)} · ${esc(v)}</span>`).join("")}
</div></div>
<div class="panel"><div class="panel-t">公司名片</div>
${kvRows.map((r) => `<div class="kv"><div class="k">${esc(r[0])}</div><div class="v${r[2] ? " long" : ""}">${esc(r[1])}</div></div>`).join("")}
</div></div>`
  );
}

function renderHolders(sec, meta) {
  const ctrl = findItem(sec, "控股股东")?.value || "";
  const fin = findItem(sec, "最终控制人")?.value || "";
  const ten = findItem(sec, "股东集中度")?.years || [];
  const inst = findItem(sec, "机构持仓")?.years || [];
  const instPairs = inst
    .filter(([k, v]) => v && v !== "--")
    .map(([k, v]) => [k, num(v)])
    .reverse(); // 时间正序
  const maxV = Math.max(...instPairs.map((p) => p[1]), 100);
  return (
    secHeader(sec, "贰") +
    `<div class="body">
<div class="panel"><div class="panel-t">控股链条</div>
<div style="display:flex;align-items:center;gap:16px">
<div style="flex:1;background:rgba(200,163,95,.10);border:1px solid rgba(200,163,95,.4);border-radius:14px;padding:20px;text-align:center">
<div style="font-size:21px;color:#8a6a2c">最终控制人</div><div style="font-size:27px;font-weight:800;color:#13335f;margin-top:6px">${esc(fin)}</div></div>
<div style="font-size:34px;color:#9aa7b8">→</div>
<div style="flex:1.2;background:rgba(29,78,137,.07);border:1px solid rgba(29,78,137,.3);border-radius:14px;padding:20px;text-align:center">
<div style="font-size:21px;color:#1d4e89">控股股东</div><div style="font-size:27px;font-weight:800;color:#13335f;margin-top:6px">${esc(ctrl)}</div></div>
<div style="font-size:34px;color:#9aa7b8">→</div>
<div style="flex:0.9;background:#13335f;border-radius:14px;padding:20px;text-align:center">
<div style="font-size:21px;color:rgba(255,255,255,.7)">上市公司</div><div style="font-size:27px;font-weight:800;color:#fff;margin-top:6px">${esc(meta.name)}</div></div>
</div></div>
<div class="tiles">
${ten.map(([k, v]) => `<div class="tile"><div class="tl">${esc(k)}</div><div class="tv">${esc(v)}<small></small></div><div class="ts">合计持股占比</div></div>`).join("")}
</div>
<div class="panel" style="flex:1"><div class="panel-t">机构持仓占流通股比（趋势）</div>
${instPairs
  .map(
    ([k, v]) => `<div class="bar-row"><div class="bar-y">${esc(k)}</div>
<div class="bar-t"><div class="bar-f" style="width:${((v / maxV) * 100).toFixed(1)}%"></div></div>
<div class="bar-v">${esc(String(v))}%</div></div>`,
  )
  .join("")}
<div style="font-size:21px;color:#9aa7b8;margin-top:6px">注：缺失期（如 2023年报）为未披露或暂无数据。</div>
</div></div>`
  );
}

function pctChip(p) {
  const v = num(p);
  if (v == null) return "";
  if (v <= 30) return '<span class="chip low">估值较低</span>';
  if (v <= 70) return '<span class="chip mid">估值中等</span>';
  return '<span class="chip high">估值较高</span>';
}

function renderValuation(sec, meta) {
  const sub = subOf(sec, 0);
  const g = (l) => {
    const it = findItem(sec, l);
    return it ? it.years || [] : [];
  };
  const mv = g("市值规模");
  const pe = g("市盈率（PE）");
  const pb = g("市净率（PB）");
  const dv = g("分红相关");
  const gv = (arr, key) => {
    const r = (arr || []).find((x) => x[0].includes(key));
    return r ? r[1] : "";
  };
  const tip = (sub.notes[0] || "").replace(/^[-·]\s*/, "");
  const evYears = (findItem(sec, "适用估值方式") || {}).years || [];
  const evPara = sub.paras.find((p) => /PE|估值/.test(p)) || "";
  const evText = [...evYears.map((x) => x[1]), evPara]
    .filter(Boolean)
    .map((s) => esc(s))
    .join("<br>");
  return (
    secHeader(sec, "叁") +
    `<div class="body">
<div class="tip"><b>怎么看百分位：</b>${esc(tip.slice(0, 80))}${tip.length > 80 ? "……" : ""}</div>
<div class="tiles">
<div class="tile"><div class="tl">总市值</div><div class="tv">${esc(gv(mv, "总市值"))}<small>亿</small></div><div class="ts">流通市值 ${esc(gv(mv, "流通市值"))} 亿</div></div>
<div class="tile"><div class="tl">股息率</div><div class="tv" style="color:#d5403d">${esc(gv(dv, "股息率"))}</div><div class="ts">最新分红口径</div></div>
</div>
<div class="panel"><div class="panel-t">核心估值指标</div>
<div class="kv"><div class="k">市盈率 PE(TTM)</div><div class="v">${esc(gv(pe, "TTM"))}　<span style="color:#5a6a80;font-weight:400">历史百分位 ${esc(gv(pe, "百分位"))}</span></div></div>
<div class="kv"><div class="k">市净率 PB</div><div class="v">${esc(gv(pb, "市净率"))}　<span style="color:#5a6a80;font-weight:400">历史百分位 ${esc(gv(pb, "百分位"))}</span></div></div>
<div class="kv"><div class="k">估值状态（PE）</div><div class="v">${pctChip(gv(pe, "百分位"))}</div></div>
<div class="kv"><div class="k">股利支付率</div><div class="v">${esc(gv(dv, "股利支付率"))}　<span style="color:#5a6a80;font-weight:400">派现融资比 ${esc(gv(dv, "派现融资比"))}</span></div></div>
</div>
<div class="hl"><div class="hl-t">适用估值方式</div>${evText}</div>
</div>`
  );
}

function renderFinTable(sub, meta, ordZh, cardTitle, items) {
  const years =
    (items.find((i) => i.years && i.years.length) || {}).years || [];
  const ylabels = years.map((y) => y[0].replace("年", ""));
  return `<div class="sec-no">${esc(ordZh)}</div>
<div class="sec-tt">${esc(cardTitle)}</div><div class="sec-sub">${esc(sub.heading || "")}</div>
<div class="rule"></div>
<div class="body">
<table class="fin">
<tr><th style="text-align:left;padding-left:24px">指标（单位：亿 / %）</th>${ylabels.map((y) => `<th>${esc(y)}</th>`).join("")}</tr>
${items
  .map((it) => {
    const vals = it.years || [];
    const row = ylabels
      .map((y, i) => {
        const v = vals[i] ? vals[i][1] : "";
        return `<td>${/^[-+]?\d/.test(v) ? colorNum(v) : esc(v)}</td>`;
      })
      .join("");
    return `<tr><td>${esc(it.label)}</td>${row}</tr>`;
  })
  .join("")}
</table></div>`;
}

function renderReturns(sec, meta) {
  const sub = subOf(sec, 0);
  const items = sub.items.filter((i) => i.label !== "年化收益率");
  const negs = items.filter((i) => isNeg(i.value)).length;
  const insight =
    negs === items.length && items.length > 0
      ? `${meta.name}近 1 年至近 10 年年化收益率均为负，长期回报承压，股价核心矛盾通常指向业绩增长与基本面预期。`
      : negs === 0
        ? `${meta.name}各周期年化收益率均为正，长期复利表现较好。`
        : `${meta.name}长短期年化收益分化（${negs}/${items.length} 个周期为负），需结合业绩周期与行业景气理解。`;
  return (
    secHeader(sec, "伍") +
    `<div class="body">
<div class="tip"><b>年化收益率：</b>按不同持有周期计算的复合年化回报，衡量长期持有的实际体验。截止 ${esc(meta.cutoff)}。</div>
<div style="flex:1;display:grid;grid-template-columns:1fr 1fr;gap:26px;align-content:center">
${items
  .map((it) => {
    const v = it.value;
    const neg = isNeg(v);
    return `<div class="tile" style="text-align:center;padding:44px 20px">
<div class="tl" style="font-size:28px">${esc(it.label)}</div>
<div class="tv ${neg ? "dn" : "up"}" style="font-size:74px;margin-top:16px">${esc(v)}</div>
<div class="ts" style="font-size:23px;margin-top:10px">${neg ? "▼ 期间收益为负" : "▲ 期间收益为正"}</div></div>`;
  })
  .join("")}
</div>
<div class="hl"><div class="hl-t">读数要点</div>${esc(insight)}</div>
</div>`
  );
}

function renderTextCard(subs, meta, ordZh, cardTitle, sub2title) {
  return `<div class="sec-no">${esc(ordZh)}</div>
<div class="sec-tt">${esc(cardTitle)}</div><div class="sec-sub">${esc(sub2title || "")}</div>
<div class="rule"></div>
<div class="body">
${subs
  .map(
    (s) => `
${s.heading ? `<div class="panel-t" style="margin-bottom:6px">${esc(s.heading)}</div>` : ""}
${s.items.map((it) => `<div class="comp"><div class="cn">${esc(it.label)}</div><div class="ct">${esc(it.value)}</div></div>`).join("")}
${s.paras.map((p) => `<div class="para">${esc(p)}</div>`).join("")}
${s.notes.map((n) => `<div class="tip">${esc(n)}</div>`).join("")}
`,
  )
  .join("")}
</div>`;
}

function renderSummary(sec, meta) {
  const para = (sec.subs[0] || {}).paras.join("") || "";
  const points = para
    .split(/[；;]/)
    .map((s) => s.replace(/^[，,。]/, "").trim())
    .filter((s) => s.length > 3);
  return `<div class="sec-no">柒</div>
<div class="sec-tt">总结</div><div class="sec-sub">一页看懂 ${esc(meta.name)}</div>
<div class="rule"></div>
<div class="body" style="gap:20px">
<div class="hl" style="flex:0 0 auto"><div class="hl-t">核心定位</div>${esc(points[0] ? points[0].slice(0, 60) + "……" : "")}</div>
${points
  .map((p, i) => {
    const risk = /风险|需关注|不及预期|饱和|拖累/.test(p);
    return `<div class="pt"><div class="ic ${risk ? "rk" : "ok"}">${risk ? "!" : "✓"}</div><div>${esc(p)}。</div></div>`;
  })
  .join("")}
<div class="tip" style="margin-top:auto"><b>风险提示：</b>市场有风险，投资需谨慎。本文仅作个股知识普及，仅供参考，不构成任何投资建议。数据来自中证指数及公司公开披露财报，截止 ${esc(meta.cutoff)}。</div>
</div>`;
}

/* ------------------------------------------------------------------ */
/* 主流程                                                               */
/* ------------------------------------------------------------------ */
function main() {
  const [input, outArg] = process.argv.slice(2);
  if (!input) {
    console.error("用法: node md_to_cards.js <输入.md> <输出目录>");
    process.exit(1);
  }
  const md = fs.readFileSync(path.resolve(input), "utf-8");
  const doc = parseMd(md);
  const sec1 = doc.sections.find((s) => /^一、/.test(s.heading)) || {
    subs: [],
  };
  const nameM = doc.title.match(/认识\s*(.+)$/);
  const meta = {
    name:
      (findItem(sec1, "证券简称") || {}).value || (nameM ? nameM[1] : "个股"),
    code: (findItem(sec1, "证券代码") || {}).value || "",
    cutoff: doc.cutoff || "—",
    sec1,
  };
  const outDir = path.resolve(
    outArg || path.join(process.cwd(), meta.name + "贴图"),
  );
  fs.mkdirSync(outDir, { recursive: true });
  const htmlDir = path.join(outDir, "_html");
  fs.mkdirSync(htmlDir, { recursive: true });

  const sec = (n) => doc.sections.find((s) => s.heading.startsWith(n));
  const s1 = sec("一"),
    s2 = sec("二"),
    s3 = sec("三"),
    s4 = sec("四"),
    s5 = sec("五"),
    s6 = sec("六"),
    s7 = sec("七");

  /* --- 组装卡片 --- */
  const fin = s4 ? s4.subs : [];
  const finCardSpecs = [];
  fin.forEach((sub, si) => {
    const items = sub.items.filter((i) => i.years && i.years.length);
    const chunks = [];
    for (let i = 0; i < items.length; i += 7)
      chunks.push(items.slice(i, i + 7));
    chunks.forEach((ch, ci) => {
      const t =
        fin.length > 1
          ? `财务核心（${si + 1}/${fin.length}）${chunks.length > 1 ? ` · ${ci + 1}/${chunks.length}` : ""}`
          : "财务核心";
      finCardSpecs.push({ sub, title: t, items: ch });
    });
  });
  const txtCards = [];
  if (s6) {
    const subs = s6.subs.filter((s) => s.paras.length || s.items.length);
    for (let i = 0; i < subs.length; i += 2)
      txtCards.push(subs.slice(i, i + 2));
  }
  const TOTAL =
    1 +
    (s1 ? 1 : 0) +
    (s2 ? 1 : 0) +
    (s3 ? 1 : 0) +
    finCardSpecs.length +
    (s5 ? 1 : 0) +
    txtCards.length +
    (s7 ? 1 : 0);
  let idx = 1;
  const R = [];

  R.push(renderCover(doc, meta, idx++, TOTAL));
  if (s1)
    R.push(
      cardShell(renderProfile(s1, meta), { ...meta, idx: idx++, total: TOTAL }),
    );
  if (s2)
    R.push(
      cardShell(renderHolders(s2, meta), { ...meta, idx: idx++, total: TOTAL }),
    );
  if (s3)
    R.push(
      cardShell(renderValuation(s3, meta), {
        ...meta,
        idx: idx++,
        total: TOTAL,
      }),
    );
  finCardSpecs.forEach((spec) =>
    R.push(
      cardShell(renderFinTable(spec.sub, meta, "肆", spec.title, spec.items), {
        ...meta,
        idx: idx++,
        total: TOTAL,
      }),
    ),
  );
  if (s5)
    R.push(
      cardShell(renderReturns(s5, meta), { ...meta, idx: idx++, total: TOTAL }),
    );
  txtCards.forEach((subs, i) =>
    R.push(
      cardShell(
        renderTextCard(
          subs,
          meta,
          "陆",
          `行业与竞争力${txtCards.length > 1 ? ` · ${i + 1}/${txtCards.length}` : ""}`,
          s6.heading.split("：")[1] || "",
        ),
        { ...meta, idx: idx++, total: TOTAL },
      ),
    ),
  );
  if (s7)
    R.push(
      cardShell(renderSummary(s7, meta), { ...meta, idx: idx++, total: TOTAL }),
    );

  /* --- 写 HTML --- */
  const htmlFiles = R.map((html, i) => {
    const f = path.join(htmlDir, `card-${String(i + 1).padStart(2, "0")}.html`);
    fs.writeFileSync(f, html, "utf-8");
    return f;
  });

  /* --- 预览页 --- */
  const preview = `<!DOCTYPE html><html><head><meta charset="utf-8"><title>${esc(meta.name)} 公众号贴图预览</title>
<style>body{background:#2b3442;margin:0;padding:40px;display:flex;flex-wrap:wrap;gap:30px;font-family:"Microsoft YaHei",sans-serif}
img{width:340px;display:block;border-radius:10px;box-shadow:0 8px 30px rgba(0,0,0,.35)}</style></head>
<body>${htmlFiles.map((f, i) => `<img src="card-${String(i + 1).padStart(2, "0")}.html.png" loading="lazy">`).join("")}</body></html>`;
  fs.writeFileSync(path.join(htmlDir, "preview.html"), preview, "utf-8");

  /* --- Edge 无头截图 --- */
  const browser = findBrowser();
  const pngs = [];
  for (let i = 0; i < htmlFiles.length; i++) {
    const out = htmlFiles[i] + ".png";
    const args = [
      "--headless=new",
      "--disable-gpu",
      "--hide-scrollbars",
      "--force-device-scale-factor=1",
      `--window-size=${CARD_W},${CARD_H}`,
      `--screenshot=${out}`,
      "file:///" + htmlFiles[i].replace(/\\/g, "/"),
    ];
    try {
      execFileSync(browser, args, { stdio: "ignore", timeout: 60000 });
    } catch (e) {
      try {
        execFileSync(browser, ["--headless", ...args.slice(1)], {
          stdio: "ignore",
          timeout: 60000,
        });
      } catch (e2) {
        console.error(`截图失败: card-${i + 1}: ${e2.message}`);
        process.exit(1);
      }
    }
    if (!fs.existsSync(out)) {
      console.error(`截图失败: ${out}`);
      process.exit(1);
    }
    const final = path.join(
      outDir,
      `card-${String(i + 1).padStart(2, "0")}.png`,
    );
    fs.copyFileSync(out, final);
    pngs.push(final);
    console.log(`[${i + 1}/${htmlFiles.length}] ${path.basename(final)}`);
  }
  console.log(`\n完成：${pngs.length} 张卡片 → ${outDir}`);
  console.log(`预览: ${path.join(htmlDir, "preview.html")}`);
}

/* 主流程入口 */
main();
