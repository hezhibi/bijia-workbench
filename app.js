/* ============================================================
   比价工作台 · 分析引擎 + UI
   纯静态：xlsx 解析 / 归一化 / 匹配 / 价差 全部在浏览器内完成
   ============================================================ */

// ---------------- 型号与券规则 ----------------
const MODEL_PATTERNS = [
  ["iPhone 17 Pro Max", /iPhone\s*17\s*Pro\s*Max/i],
  ["iPhone 17 Pro",     /iPhone\s*17\s*Pro(?!\s*Max)/i],
  ["iPhone 17",         /iPhone\s*17(?!\s*Pro)/i],
  ["iPhone 16 Pro Max", /iPhone\s*16\s*Pro\s*Max/i],
  ["iPhone 16 Pro",     /iPhone\s*16\s*Pro(?!\s*Max)/i],
  ["iPhone 16",         /iPhone\s*16(?!\s*Pro)/i],
  ["iPhone 15 Pro Max", /iPhone\s*15\s*Pro\s*Max/i],
  ["iPhone 15 Pro",     /iPhone\s*15\s*Pro(?!\s*Max)/i],
  ["iPhone 15",         /iPhone\s*15(?!\s*Pro)/i],
  ["iPhone 14 Pro Max", /iPhone\s*14\s*Pro\s*Max/i],
  ["iPhone 14 Pro",     /iPhone\s*14\s*Pro(?!\s*Max)/i],
  ["iPhone 14",         /iPhone\s*14(?!\s*Pro)/i],
];
function canonModel(text) {
  for (const [canon, pat] of MODEL_PATTERNS) if (pat.test(text)) return canon;
  return null;
}
function seriesOf(model) { const m = model.match(/iPhone (\d+)/); return m ? m[1] : ""; }
function couponFor(model) {
  const s = seriesOf(model);
  if (s === "14" || s === "15") return 400;
  if (s === "16") return 600;
  if (model === "iPhone 17 Pro Max") return 600;
  return 0;
}
const MODEL_ORDER = ["iPhone 14 Pro","iPhone 14 Pro Max","iPhone 15 Pro","iPhone 15 Pro Max","iPhone 16 Pro","iPhone 16 Pro Max"];
// 全机型顺序（排序用）：从早到晚。MODEL_ORDER 仅用于总览图表的 6 机型迭代口径，勿混用。
const FULL_MODEL_ORDER = ["iPhone 14","iPhone 14 Pro","iPhone 14 Pro Max","iPhone 15","iPhone 15 Pro","iPhone 15 Pro Max","iPhone 16","iPhone 16 Pro","iPhone 16 Pro Max","iPhone 17","iPhone 17 Pro","iPhone 17 Pro Max"];
function modelRank(m) { const i = FULL_MODEL_ORDER.indexOf(m); return i === -1 ? 99 : i; }
const SHORT = {"iPhone 14 Pro":"14 Pro","iPhone 14 Pro Max":"14 Pro Max","iPhone 15 Pro":"15 Pro","iPhone 15 Pro Max":"15 Pro Max","iPhone 16 Pro":"16 Pro","iPhone 16 Pro Max":"16 Pro Max","iPhone 14":"14","iPhone 15":"15","iPhone 16":"16","iPhone 17":"17","iPhone 17 Pro":"17 Pro","iPhone 17 Pro Max":"17 Pro Max"};
const ST_ORDER = {"128G":0,"256G":1,"512G":2,"1TB":3};
const COND_ORDER = {"":-1,"90新":0,"95新":1,"98新":2,"99新":3,"准新":4};

// ---------------- 跨层规格/日期/口径契约 ----------------
function normalizeCondText(cond) {
  let s = String(cond || "").trim().replace(/\s+/g, " ");
  s = s.replace(/^9新(?=($|[\/／|（(\s]))/, "90新");
  s = s.replace(/^准新机(?=($|[\/／|（(\s]))/, "准新");
  return s;
}
function normalizeCondBase(cond) {
  const s = normalizeCondText(cond);
  const m = s.match(/^(准新|\d+新|精品)/);
  return m ? normalizeCondText(m[1]) : "";
}
function validCalendarDate(y, m, d) {
  y = Number(y); m = Number(m); d = Number(d);
  if (!Number.isInteger(y) || !Number.isInteger(m) || !Number.isInteger(d)) return false;
  if (y < 1900 || y > 2100 || m < 1 || m > 12 || d < 1 || d > 31) return false;
  const dt = new Date(y, m - 1, d);
  return dt.getFullYear() === y && dt.getMonth() === m - 1 && dt.getDate() === d;
}
function validDateText(s) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(s || ""))) return false;
  const [y, m, d] = String(s).split("-").map(Number);
  return validCalendarDate(y, m, d);
}
function dateSortKey(s) {
  if (!validDateText(s)) return null;
  return Date.UTC(...String(s).split("-").map((x, i) => Number(x) - (i === 1 ? 1 : 0)));
}
function compareBusinessDates(a, b) {
  const ka = dateSortKey(a), kb = dateSortKey(b);
  if (ka === null && kb === null) return 0;
  if (ka === null) return -1;
  if (kb === null) return 1;
  return ka - kb;
}
function oursBusinessDate(ours) {
  return (ours && (validDateText(ours.sourceDate) ? ours.sourceDate : validDateText(ours.exportedAt) ? ours.exportedAt : null)) || "";
}
function normalizePriceBasis(v) {
  return v === "paid" ? "paid" : (v === "estimated" ? "estimated" : "listed");
}
function rowCouponUnknown(r) {
  return !!(r && (r.couponUnknown || normalizePriceBasis(r.priceBasis || r.compPriceBasis) !== "paid"));
}
function compRowsCouponStats(rows) {
  const arr = rows || [];
  const n = arr.length;
  const unknown = arr.filter(rowCouponUnknown).length;
  return { total: n, unknown, allUnknown: n > 0 && unknown === n, anyUnknown: unknown > 0 };
}
function priceBasisLabel(rowOrStats) {
  const unknown = typeof rowOrStats === "boolean" ? rowOrStats : rowCouponUnknown(rowOrStats);
  return unknown ? "挂牌参考价（券后未知）" : "券后价";
}
function qualityLabel(q) {
  const s = q || "";
  return { success: "完整", partial: "部分完整", failed: "采集失败", confirmed_empty: "确认空集" }[s] || "legacy/未标质量";
}
function snapshotRows(snap) { return (snap && Array.isArray(snap.rows)) ? snap.rows : []; }
function isBadEmptySnapshot(snap) {
  return !!snap && snapshotRows(snap).length === 0 && snap.qualityStatus !== "confirmed_empty";
}
function snapshotQualityRank(snap) {
  if (!snap) return [-1, 0, 0, 0, 0, ""];
  const qRank = { failed: 0, confirmed_empty: 1, partial: 3, success: 4 }[snap.qualityStatus] ?? 2;
  const rows = snapshotRows(snap).length;
  const valid = Number.isFinite(snap.validCount) ? snap.validCount : rows;
  const total = Number.isFinite(snap.totalCount) ? snap.totalCount : Math.max(valid, 1);
  return [qRank, rows ? 1 : 0, Number(snap.contractVersion || 0), valid, total ? valid / total : 0, String(snap.generatedAt || snap.bundleGeneratedAt || "")];
}
function compareSnapshotQuality(a, b) {
  const aa = snapshotQualityRank(a), bb = snapshotQualityRank(b);
  for (let i = 0; i < aa.length; i++) {
    if (aa[i] > bb[i]) return 1;
    if (aa[i] < bb[i]) return -1;
  }
  return 0;
}
function snapshotContentKey(snap) {
  if (!snap) return "null";
  if (snap.inputFingerprint) return String(snap.inputFingerprint);
  const rowArr = snapshotRows(snap).slice(0, 2000);
  const rows = rowArr.map(r => [r.model, r.color, r.storage, r.cond, r.battery, r.final, r.skuId || "", r.observedAt || ""].join("|")).join(";");
  let h = 2166136261;
  const text = rows + "|" + rowArr.length;
  for (let i = 0; i < text.length; i++) { h ^= text.charCodeAt(i); h = Math.imul(h, 16777619); }
  return "fnv1a:" + (h >>> 0).toString(16) + ":" + rows.length;
}
function snapshotIdentityKey(snap) {
  return [snap?.date || "", snapshotContentKey(snap)].join("|");
}
function observedSummary(rows) {
  const dates = [...new Set((rows || []).map(r => r.observedAt).filter(validDateText))].sort();
  return {
    freshCount: (rows || []).filter(r => r.fresh).length,
    seededCount: (rows || []).filter(r => r.seededFrom || r.carriedFromState || r.reused).length,
    min: dates[0] || "", max: dates[dates.length - 1] || "", distinct: dates.length,
  };
}

// ---------------- 我方表解析 ----------------
function parseOursSheet(rows2d) {
  // 表头: 商品名称 商品规格 商品价格 优惠券 券后价
  const out = [];
  const errors = [];
  for (let i = 1; i < rows2d.length; i++) {
    const r = rows2d[i];
    const name = r[0], spec = r[1], price = parseFloat(r[2]);
    if (!name || !spec || isNaN(price)) continue;
    const color = ((spec.match(/机身颜色:([^，,}]+)/) || [])[1] || "").trim();
    const storage = ((spec.match(/存储容量:([^，,}]+)/) || [])[1] || "").trim().toUpperCase().replace("GB", "G");
    const condRaw = ((spec.match(/套餐类型:([^，,}]+)/) || [])[1] || "").trim();
    // 电池档：'95新（电池90%以上）' → cond=95新, battery=原电90%以上（容忍缺失右括号）
    let battery = "", cond = condRaw;
    const bm = condRaw.match(/^(\d+新|准新)\s*（\s*电池\s*(\d+)%以上\s*）?\s*$/);
    if (bm && bm[2]) { cond = normalizeCondBase(bm[1]); battery = `原电${bm[2]}%以上`; }
    else {
      const cm = condRaw.match(/^(\d+新|准新机?)/);
      if (cm) cond = normalizeCondBase(cm[1]);
    }
    const model = canonModel(String(name));
    if (!model) { errors.push(`第${i+1}行型号未识别: ${String(name).slice(0,40)}`); continue; }
    if (!color || !storage || !cond) { errors.push(`第${i+1}行规格解析失败`); continue; }
    // 优惠券以 Excel 第 4 列（索引 3）为准；缺失/非数值才回退系列固定券额并显式标记。
    const couponCellMissing = r.length < 4 || r[3] === null || r[3] === undefined || r[3] === "";
    const excelCoupon = couponCellMissing ? NaN : Number(r[3]);
    const couponFallback = !(Number.isFinite(excelCoupon) && excelCoupon >= 0);
    const coupon = couponFallback ? couponFor(model) : excelCoupon;
    out.push({ model, color, storage, cond, battery, price, coupon, final: price - coupon, couponFallback, name: String(name) });
  }
  return { skus: out, errors };
}

// ---------------- 竞品表解析（鹅创格式：分块手工表） ----------------
function parseSpecLabel(label) {
  const m = String(label).match(/^\s*(1TB|512G|256G|128G)\s+(\d+)成?新(换电100%|原装电池(.+))?\s*$/);
  if (!m) return null;
  const storage = m[1], cond = normalizeCondBase(m[2] + "新");
  const tail = m[3] || "";
  let battery;
  if (tail.includes("换电")) battery = "换电100%";
  else {
    const mm = tail.match(/原装电池(.+)/);
    battery = "原电" + (mm ? mm[1] : "");
  }
  return { storage, cond, battery };
}

const COMP_MODEL_MAP = {
  "苹果14pro": "iPhone 14 Pro", "苹果14pm": "iPhone 14 Pro Max",
  "苹果15pro": "iPhone 15 Pro", "苹果15promax": "iPhone 15 Pro Max",
  "苹果16pro": "iPhone 16 Pro", "苹果16promax": "iPhone 16 Pro Max",
};

function compColorToOurs(model, cc) {
  // Object.create(null) 防原型链污染 —— comp 颜色若叫 "toString"/"constructor" 会返回函数(属性测试 P17 反例)
  const m = Object.assign(Object.create(null), { "黑":"深空黑色","紫":"暗紫色","银":"银色","金":"金色","原色":"原色钛金属","白色":"白色钛金属","蓝色":"蓝色钛金属","沙漠金":"沙漠色钛金属","随机颜色":"随机颜色" });
  if (cc === "黑色") {
    // 仅 Pro 系 15 起映射为黑色钛金属；标准版黑色保持「黑色」
    if (/Pro/.test(model)) {
      const s = parseInt(seriesOf(model), 10);
      return s >= 15 ? "黑色钛金属" : "深空黑色";
    }
    return "黑色";
  }
  return typeof m[cc] === "string" ? m[cc] : cc;
}

function battRank(b) {
  // 全序排序键: 粗档 × 1000 + 细档(首数字) —— 修复 95-98 与 99-100 同档导致的输入顺序依赖
  if (!b) return 9999; // 无电池信息只表示未知，不再伪装成高档电池参与双向配对
  if (b.includes("换电")) return 0;
  const m = String(b).match(/(\d+)/);
  const low = m ? parseInt(m[1], 10) : 85;
  const coarse = low < 85 ? 1 : low < 90 ? 2 : low < 95 ? 3 : 4;
  return coarse * 1000 + low;
}

function parseCompetitorSheet(rows2d) {
  // 结构：A列出现 苹果xx 单独成行 = 型号分节标题；三组列 (A-D, F-I, J-M)，组内 标签|颜色|日常价|券后价
  const warnings = [];
  const NCOL = 13;
  const sectionRows = [];
  for (let r = 0; r < rows2d.length; r++) {
    const a = rows2d[r][0];
    if (typeof a === "string" && a.trim().startsWith("苹果")) {
      const rest = rows2d[r].slice(1, NCOL).filter(v => v !== null && v !== undefined && v !== "");
      if (rest.length === 0) {
        const key = a.replace(/（.*?）/g, "").trim().toLowerCase().replace(/\s+/g, "");
        sectionRows.push({ row: r, key, raw: a.trim() });
      }
    }
  }
  if (!sectionRows.length) return { rows: [], errors: ["未找到任何型号分节标题（苹果14Pro/15pro 等）"], warnings };
  const unknownSections = sectionRows.filter(s => !COMP_MODEL_MAP[s.key]).map(s => s.raw);
  if (unknownSections.length) warnings.push("未识别的型号分节（已跳过）：" + unknownSections.join("、"));

  const groups = [[0,1,2,3],[5,6,7,8],[9,10,11,12]];
  const out = [];
  const errors = [];
  for (let si = 0; si < sectionRows.length; si++) {
    const { row: startRow, key } = sectionRows[si];
    const model = COMP_MODEL_MAP[key];
    if (!model) continue;
    const endRow = si + 1 < sectionRows.length ? sectionRows[si + 1].row : rows2d.length;
    for (const [lc, cc, dc, qc] of groups) {
      let curLabel = null;
      for (let r = startRow + 1; r < endRow; r++) {
        const row = rows2d[r] || [];
        const lv = row[lc];
        if (typeof lv === "string" && /^\s*(1TB|512G|256G|128G)/.test(lv)) curLabel = lv.trim();
        const color = row[cc], daily = row[dc], couponP = row[qc];
        if (color === null || color === undefined || color === "" ) continue;
        if (typeof color === "string" && color.includes("苹果")) continue; // 表头行
        if (typeof daily !== "number" || isNaN(daily)) continue;
        const parsed = curLabel ? parseSpecLabel(curLabel) : null;
        if (!parsed) { errors.push(`第${r+1}行(${model})规格标签无法解析: ${curLabel}`); continue; }
        const hasCoupon = (typeof couponP === "number" && !isNaN(couponP));
        out.push({
          model, color: String(color).trim(), storage: parsed.storage, cond: parsed.cond,
          battery: parsed.battery, daily,
          final: hasCoupon ? couponP : daily,
          hasCouponCol: hasCoupon,
          coupon: hasCoupon ? Math.max(0, daily - couponP) : 0,
          couponUnknown: !hasCoupon,
          priceBasis: hasCoupon ? "paid" : "listed",
        });
      }
    }
  }
  // 去重（同键同电池档重复行）
  const seen = new Set(), dedup = [];
  for (const c of out) {
    const k = [c.model,c.storage,c.cond,c.color,c.battery,c.final].join("|");
    if (seen.has(k)) continue;
    seen.add(k); dedup.push(c);
  }
  return { rows: dedup, errors, warnings };
}

// ---------------- 匹配与价差 ----------------
// 口径（operator 2026-12-11 定）：颜色不参与比价。
// 溢价色（白/银/星光）与随机色两侧同时剔除，正常色取券后价均值；
// 每行 = 一个规格（机型×容量×成色×我方电池档），两侧均为正常色均值。
// 防失真背景：白色两侧溢价幅度不同（竞对+100 我们+200），逐色对比会把结构性溢价误读为竞争力差距。
const PREMIUM_COLORS = new Set(["白色钛金属", "银色", "星光色", "白色", "银白色"]);

function isPremiumColor(c) {
  if (!c) return false;
  return PREMIUM_COLORS.has(c) || c === "随机颜色" || /随机颜色|不挑颜色/.test(c);
}

function mean(xs) { return xs.reduce((a, b) => a + b, 0) / xs.length; }

function canonicalBatteryLabel(b) {
  const raw = String(b || "").trim().replace(/\s+/g, " ");
  if (!raw) return "";
  if (/换电|更换新电池|新电池\s*100%/.test(raw)) return "换电100%";
  const rangeM = raw.match(/(\d+)\s*%?\s*[-–—~～]\s*(\d+)\s*%?/);
  const nums = rangeM ? [rangeM[1], rangeM[2]] : [...raw.matchAll(/(\d+)\s*%/g)].map(m => m[1]);
  if (nums.length >= 2 && /[-–—~～]/.test(raw)) return `原电${nums[0]}-${nums[1]}%`;
  if (nums.length) return `原电${nums[0]}%` + (/以上|大于|≥/.test(raw) ? "以上" : "");
  return raw;
}

function batteryIsHigh90(b) {
  const m = String(b || "").match(/(\d+)/);
  return !!(m && Number(m[1]) >= 90);
}

function compareAll(oursSkus, compRows) {
  // 1) 我方按 型号×容量×成色 聚合，内部再分普通/90%+ 两个电池层级。
  const oGroups = new Map(); // key: model|storage|cond → {lo:[],hi:[]}
  for (const o0 of oursSkus) {
    const o = { ...o0, cond: normalizeCondBase(o0.cond), battery: canonicalBatteryLabel(o0.battery) };
    if (isPremiumColor(o.color)) continue; // 溢价色/随机色剔除
    if (!o.model || !o.storage || !o.cond) continue;
    const key = [o.model, o.storage, o.cond].join("|");
    if (!oGroups.has(key)) oGroups.set(key, { lo: [], hi: [] });
    const ourHi = batteryIsHigh90(o.battery);
    oGroups.get(key)[ourHi ? "hi" : "lo"].push(o);
  }

  // 2) 竞对按 型号×容量×成色 聚合；电池档只在同规格内部排序选择。
  //    无明确成色（cond="" / condUnknown）的记录不参与同档比价。
  const cGroups = new Map();
  for (const c0 of compRows) {
    const cond = normalizeCondBase(c0.cond);
    const c = { ...c0, cond, battery: canonicalBatteryLabel(c0.battery) };
    if (!cond || c.condUnknown) continue;
    if (isPremiumColor(c.color) || isPremiumColor(compColorToOurs(c.model, c.color))) continue;
    const key = [c.model, c.storage, c.cond].join("|");
    if (!cGroups.has(key)) cGroups.set(key, []);
    cGroups.get(key).push(c);
  }

  const compBySpecBatt = new Map(); // specKey → sorted bucket array
  for (const [key, rows2] of cGroups) {
    const buckets = new Map();
    for (const c of rows2) {
      const bk = c.battery || "";
      if (!buckets.has(bk)) buckets.set(bk, []);
      buckets.get(bk).push(c);
    }
    const arr = [...buckets.entries()].map(([battery, rs]) => {
      const unknownCount = rs.filter(rowCouponUnknown).length;
      const observed = rs.map(r => r.observedAt).filter(validDateText).sort();
      return {
        battery,
        rank: battRank(battery),
        meanFinal: Math.round(mean(rs.map(r => r.final))),
        meanDaily: Math.round(mean(rs.map(r => r.daily ?? r.final))),
        couponMean: Math.round(mean(rs.map(r => r.coupon || 0))),
        n: rs.length,
        couponUnknown: unknownCount > 0,
        couponUnknownCount: unknownCount,
        priceBasis: unknownCount > 0 ? "listed" : "paid",
        priceVia: [...new Set(rs.map(r => r.priceVia).filter(Boolean))],
        observedMin: observed[0] || "",
        observedMax: observed[observed.length - 1] || "",
        freshCount: rs.filter(r => r.fresh).length,
        seededCount: rs.filter(r => r.seededFrom || r.carriedFromState).length,
        reusedCount: rs.filter(r => r.reused).length,
        versions: [...new Set(rs.map(r => r.version).filter(Boolean))],
        skuIds: [...new Set(rs.map(r => r.skuId).filter(Boolean))],
      };
    }).sort((a, b) => (a.rank - b.rank) || a.battery.localeCompare(b.battery, "zh"));
    compBySpecBatt.set(key, arr);
  }

  // 3) 生成规格行。
  // strict：竞品确有多个电池档，普通档对最低档、90+档对最高档；
  // single_bucket_ref：竞品只有一个电池档，只允许一个降级参考样本；
  // no_battery_ref：竞品没有电池信息，按独立竞品规格只允许一个降级参考样本。
  const rows = [];
  function bucketMeta(rec, base) {
    rec.compBattery = base.battery;
    rec.compBatteryDetail = base.batteryDetail || "";
    rec.compDaily = base.meanDaily;
    rec.compFinal = base.meanFinal;
    rec.diff = rec.ourFinal - base.meanFinal;
    rec.compHasCouponCol = base.couponMean > 0;
    rec.compCoupon = base.couponMean;
    rec.compN = base.n;
    rec.compPriceBasis = base.priceBasis;
    rec.priceBasis = base.priceBasis;
    rec.couponUnknown = !!base.couponUnknown;
    rec.priceLabel = priceBasisLabel(rec.couponUnknown);
    rec.compPriceVia = base.priceVia.join("/");
    rec.compObservedAtMin = base.observedMin;
    rec.compObservedAtMax = base.observedMax;
    rec.compObservedAt = base.observedMin && base.observedMin === base.observedMax ? base.observedMin : (base.observedMin ? `${base.observedMin}~${base.observedMax}` : "");
    rec.compFreshCount = base.freshCount;
    rec.compSeededCount = base.seededCount;
    rec.compReusedCount = base.reusedCount;
    rec.compVersions = base.versions;
    rec.compVersion = base.versions.join("/");
    rec.compVersionMixed = base.versions.length > 1;
    if (rec.compVersionMixed) {
      rec.versionMatchLevel = "mixed_version_ref";
      rec.versionMatchNote = "竞品同规格混入多个版本，降级参考，不作无声同版均价";
      rec.matchDegraded = true;
      rec.batteryMatchNote += "；版本混合参考";
    } else if (base.versions.length === 1) {
      const cv = base.versions[0];
      const ov = rec.ourVersion || "";
      rec.versionMatchLevel = ov && ov === cv ? "strict" : "single_version_ref";
      rec.versionMatchNote = ov ? (ov === cv ? "版本严格一致" : `版本口径不同（我方${ov} / 竞品${cv}）`) : `竞品版本：${cv}；我方版本未标注`;
    } else {
      rec.versionMatchLevel = "no_version_ref";
      rec.versionMatchNote = "双方版本未标注";
    }
    rec.compSkuIds = base.skuIds;
  }
  function emit(model, storage, cond, tier, os, base, level, buckets) {
    const ourMean = Math.round(mean(os.map(o => o.final)));
    const ourPriceMean = Math.round(mean(os.map(o => o.price ?? o.final)));
    const rec = {
      model, storage, cond,
      color: "正常色均值", // 口径标记 —— 消费端展示用
      colors: [...new Set(os.map(o => o.color))], // 参与均值的我方颜色（诊断用）
      ourPrice: ourPriceMean, coupon: Math.round(mean(os.map(o => o.coupon || 0))),
      ourFinal: ourMean, ourBattery: os[0].battery || "",
      ourBatteryTier: tier,
      ourN: os.length,
      ourVersions: [...new Set(os.map(o => o.version).filter(Boolean))],
      ourVersion: [...new Set(os.map(o => o.version).filter(Boolean))].join("/"),
      batteryMatchLevel: level,
      matchDegraded: level !== "strict",
      batteryMatchNote: level === "strict"
        ? "电池档严格对齐"
        : level === "single_bucket_ref"
          ? "竞品仅单一电池档，降级参考"
          : "竞品无电池信息，降级参考",
      independentSampleKey: [model, storage, cond, level === "strict" ? tier : "ref"].join("|"),
    };
    bucketMeta(rec, base);
    // 另一档对照只在严格多档时有意义。
    if (level === "strict" && buckets.length > 1) {
      const other = tier === "hi" ? buckets[0] : buckets[buckets.length - 1];
      if (other !== base) {
        rec.compFinalT2 = other.meanFinal;
        rec.compBattT2 = other.battery;
        rec.diffT2 = ourMean - other.meanFinal;
      }
    }
    rows.push(rec);
  }

  for (const [specKey, os2] of oGroups) {
    const [model, storage, cond] = specKey.split("|");
    const buckets = compBySpecBatt.get(specKey);
    if (!buckets || !buckets.length) continue;
    const lo = os2.lo, hi = os2.hi;
    // 无电池信息是未知，不是一个可参与排序的“最高档/最低档”。严格多档只在真实电池桶内判定。
    const knownBuckets = buckets.filter(b => b.battery);
    const unknownBucket = buckets.find(b => !b.battery) || null;
    const lowest = knownBuckets[0] || unknownBucket || buckets[0];
    const highest = knownBuckets[knownBuckets.length - 1] || unknownBucket || buckets[buckets.length - 1];
    const hasRealMultiBuckets = knownBuckets.length >= 2;
    const highestIsHi = battRank(highest.battery) >= 3000 && battRank(highest.battery) < 9999;

    if (hasRealMultiBuckets) {
      if (lo.length) emit(model, storage, cond, "lo", lo, lowest, "strict", buckets);
      // 高档只有在竞品最高档确实达到 90%+ 时才严格；否则不能伪装成严格高档匹配。
      if (hi.length && highestIsHi) emit(model, storage, cond, "hi", hi, highest, "strict", buckets);
      else if (hi.length && !lo.length) {
        const level = highest.battery ? "single_bucket_ref" : "no_battery_ref";
        emit(model, storage, cond, "hi", hi, highest, level, buckets);
      }
      continue;
    }

    // 单电池档/无电池：同一独立竞品规格只产出一个参考样本；优先普通档，避免双向配对虚增样本。
    const base = buckets[0];
    const level = base.battery ? "single_bucket_ref" : "no_battery_ref";
    if (lo.length) emit(model, storage, cond, "lo", lo, base, level, buckets);
    else if (hi.length) emit(model, storage, cond, "hi", hi, base, level, buckets);
  }
  return rows;
}

function summarize(rows) {
  const byModel = new Map();
  for (const r of rows) {
    if (!byModel.has(r.model)) byModel.set(r.model, []);
    byModel.get(r.model).push(r);
  }
  const stats = [];
  for (const mdl of FULL_MODEL_ORDER) {
    const rs = byModel.get(mdl) || [];
    if (!rs.length) continue;
    const diffs = rs.map(r => r.diff);
    stats.push({
      model: mdl, n: rs.length,
      neg: diffs.filter(d => d < 0).length,
      zero: diffs.filter(d => d === 0).length,
      pos: diffs.filter(d => d > 0).length,
      avg: diffs.reduce((a, b) => a + b, 0) / diffs.length,
      mn: Math.min(...diffs), mx: Math.max(...diffs),
    });
  }
  return stats;
}

// ---------------- 存储层（IndexedDB） ----------------
const DB = {
  open() {
    return new Promise((res, rej) => {
      const req = indexedDB.open("bijia-workbench", 1);
      req.onupgradeneeded = () => req.result.createObjectStore("kv");
      req.onsuccess = () => res(req.result);
      req.onerror = () => rej(req.error);
    });
  },
  async get(key) {
    const db = await this.open();
    return new Promise((res) => {
      const tx = db.transaction("kv").objectStore("kv").get(key);
      tx.onsuccess = () => res(tx.result);
      tx.onerror = () => res(undefined);
    });
  },
  async set(key, val) {
    const db = await this.open();
    return new Promise((res, rej) => {
      const tx = db.transaction("kv", "readwrite").objectStore("kv").put(val, key);
      tx.onsuccess = () => res();
      tx.onerror = () => rej(tx.error);
    });
  },
};

// ---------------- 数据加密（公开托管保护） ----------------
// 仓库公开可见，价格数据 AES-GCM 加密存放；密码口头分发，每浏览器输一次后本机记住。
const Crypto0 = {
  SALT: "bijia-workbench-v1",
  async deriveKey(password) {
    const enc = new TextEncoder();
    const base = await crypto.subtle.importKey("raw", enc.encode(password), "PBKDF2", false, ["deriveKey"]);
    return crypto.subtle.deriveKey(
      { name: "PBKDF2", salt: enc.encode(this.SALT), iterations: 100000, hash: "SHA-256" },
      base, { name: "AES-GCM", length: 256 }, true, ["encrypt", "decrypt"]);
  },
  async decryptJson(key, payload) {
    const iv = Uint8Array.from(atob(payload.iv), c => c.charCodeAt(0));
    const ct = Uint8Array.from(atob(payload.ct), c => c.charCodeAt(0));
    const plain = await crypto.subtle.decrypt({ name: "AES-GCM", iv }, key, ct);
    return JSON.parse(new TextDecoder().decode(plain));
  },
  async encryptJson(key, obj) {
    const iv = crypto.getRandomValues(new Uint8Array(12));
    const data = new TextEncoder().encode(JSON.stringify(obj));
    const ct = await crypto.subtle.encrypt({ name: "AES-GCM", iv }, key, data);
    const b64 = buf => { const u = new Uint8Array(buf); let s = ""; for (let i = 0; i < u.length; i += 8192) s += String.fromCharCode.apply(null, u.subarray(i, i + 8192)); return btoa(s); };
    return { v: 1, iv: b64(iv.buffer), ct: b64(ct) };
  },
  async exportKey(key) {
    const jwk = await crypto.subtle.exportKey("jwk", key);
    return JSON.stringify(jwk);
  },
  async importKey(jwkStr) {
    return crypto.subtle.importKey("jwk", JSON.parse(jwkStr), { name: "AES-GCM" }, true, ["encrypt", "decrypt"]);
  },
};

async function unlockFlow() {
  // 已缓存 key 先解开当前内嵌基线才可用：密码轮换后旧 key 仍能 import 成功，但 AES-GCM 解密会失败。
  const cached = localStorage.getItem("bijia.key");
  if (cached) {
    let key = null;
    try {
      key = await Crypto0.importKey(cached);
    } catch (e) {
      localStorage.removeItem("bijia.key");
    }
    if (key) {
      const r = await fetch("data-encrypted.json");
      const payload = await r.json();
      try {
        await Crypto0.decryptJson(key, payload);
        return key;
      } catch (e) {
        // 只移除失效登录态；④ 的 bijia.kbWebhook / bijia.ghToken 与密码 key 无关，必须保留。
        localStorage.removeItem("bijia.key");
      }
    }
  }
  return new Promise(resolve => {
    const gate = document.createElement("div");
    gate.style.cssText = "position:fixed;inset:0;background:var(--bg);z-index:200;display:flex;align-items:center;justify-content:center;padding:20px";
    gate.innerHTML = `<div style="max-width:340px;width:100%;text-align:center">
      <div style="font-size:18px;font-weight:700;margin-bottom:6px">锐购 · 比价工作台</div>
      <div style="color:var(--muted);font-size:13px;margin-bottom:18px">价格数据已加密保护，输入工作台密码继续<br>（每台设备只需输一次）</div>
      <input id="gateInput" type="password" placeholder="工作台密码" style="width:100%;padding:10px 14px;font-size:15px;border-radius:10px;border:1px solid var(--border);background:var(--card);color:var(--fg);margin-bottom:10px;box-sizing:border-box">
      <button id="gateBtn" style="width:100%;padding:10px;border:none;border-radius:10px;background:var(--accent);color:#fff;font-size:15px;cursor:pointer">进入</button>
      <div id="gateErr" style="color:#f87171;font-size:12.5px;margin-top:8px;display:none">密码不对，再试一次</div>
    </div>`;
    document.body.append(gate);
    const input = gate.querySelector("#gateInput");
    const tryUnlock = async () => {
      const pw = input.value;
      if (!pw) return;
      try {
        const key = await Crypto0.deriveKey(pw);
        // 用加密数据试解密验证密码
        const r = await fetch("data-encrypted.json");
        const payload = await r.json();
        await Crypto0.decryptJson(key, payload);
        localStorage.setItem("bijia.key", await Crypto0.exportKey(key));
        gate.remove();
        resolve(key);
      } catch (e) {
        gate.querySelector("#gateErr").style.display = "";
      }
    };
    gate.querySelector("#gateBtn").addEventListener("click", tryUnlock);
    input.addEventListener("keydown", e => { if (e.key === "Enter") tryUnlock(); });
    input.focus();
  });
}

// ---------------- 内嵌/本地快照质量合并 ----------------
function snapshotFailedOrBadEmpty(snap) {
  return !!snap && (snap.qualityStatus === "failed" || isBadEmptySnapshot(snap));
}
function snapshotUsable(snap) {
  return !!snap && snapshotRows(snap).length > 0 && snap.qualityStatus !== "failed";
}
function betterSamePeriodSnapshot(a, b) {
  if (!a) return b;
  if (!b) return a;
  // 先比较质量/覆盖/契约，忽略生成时间；人工上传不能仅因上传时间较新就静默压过同等自动快照。
  const stripTime = x => ({ ...x, generatedAt: "", bundleGeneratedAt: "" });
  const coreCmp = compareSnapshotQuality(stripTime(a), stripTime(b));
  if (coreCmp > 0) return a;
  if (coreCmp < 0) return b;
  const am = a.sourceType === "manual" || a.manual === true;
  const bm = b.sourceType === "manual" || b.manual === true;
  if (am !== bm) return am ? b : a;
  const cmp = compareSnapshotQuality(a, b);
  if (cmp > 0) return a;
  if (cmp < 0) return b;
  return snapshotContentKey(a) >= snapshotContentKey(b) ? a : b;
}
function chooseLatestSnapshot(embedded, local) {
  if (!embedded) return { winner: local || null, loser: embedded || null, reason: "only_local" };
  if (!local) return { winner: embedded, loser: null, reason: "only_embedded" };
  const eBad = snapshotFailedOrBadEmpty(embedded);
  const lBad = snapshotFailedOrBadEmpty(local);
  if (eBad && !lBad) return { winner: local, loser: embedded, reason: "embedded_bad_empty_or_failed" };
  if (lBad && !eBad) return { winner: embedded, loser: local, reason: "local_bad_empty_or_failed" };
  const dc = compareBusinessDates(embedded.date, local.date);
  if (dc > 0) return { winner: embedded, loser: local, reason: "embedded_newer" };
  if (dc < 0) {
    // 新日期若异常缩水且非 success，不能让 older 有效快照被静默倒退覆盖。
    const er = snapshotRows(embedded).length, lr = snapshotRows(local).length;
    if (er > 0 && lr > 0 && lr < er * 0.5 && local.qualityStatus !== "success") {
      return { winner: embedded, loser: local, reason: "local_newer_but_abnormal_shrink" };
    }
    return { winner: local, loser: embedded, reason: "local_newer" };
  }
  const winner = betterSamePeriodSnapshot(embedded, local);
  return { winner, loser: winner === embedded ? local : embedded, reason: "same_period_quality" };
}
function mergeSnapshotHistory(entries) {
  const byDate = new Map();
  for (const h of entries || []) {
    if (!h || !validDateText(h.date)) continue;
    const cur = byDate.get(h.date);
    byDate.set(h.date, cur ? betterSamePeriodSnapshot(cur, h) : h);
  }
  return [...byDate.values()]
    .sort((a, b) => compareBusinessDates(a.date, b.date) || snapshotContentKey(a).localeCompare(snapshotContentKey(b)))
    .slice(-30);
}

// ---------------- 应用状态 ----------------
const State = {
  ours: null,          // {skus, exportedAt, fileName}
  oursIsOverride: false,
  competitors: {},     // name -> {createdAt, latest:{date,fileName,rows,errors,warnings}, history:[]}
  async load(key) {
    const r = await fetch("data-encrypted.json");
    const payload = await r.json();
    const bundle = await Crypto0.decryptJson(key, payload);
    const oursOv = await DB.get("oursOverride");
    const comps = await DB.get("competitors");
    // 我方基线：只按真实业务日期 sourceDate/exportedAt 竞争；bundledAt 不参与版本新旧判断。
    const embeddedOurs = {
      skus: bundle.ours.skus,
      sourceDate: bundle.ours.sourceDate || bundle.ours.exportedAt,
      exportedAt: bundle.ours.exportedAt || bundle.ours.sourceDate,
      bundledAt: bundle.ours.bundledAt,
      fileName: bundle.ours.fileName,
    };
    const ovDate = oursBusinessDate(oursOv);
    const embDate = oursBusinessDate(embeddedOurs);
    if (oursOv && ovDate && compareBusinessDates(ovDate, embDate) >= 0) {
      this.ours = { ...oursOv, sourceDate: ovDate, exportedAt: ovDate };
      this.oursIsOverride = true;
    } else {
      this.ours = embeddedOurs;
      this.oursIsOverride = false;
    }

    // 竞品：内嵌自动快照 vs IndexedDB 本地缓存，先做坏空/失败快照拦截，再按日期和质量合并。
    const embedded = bundle.competitors || {};
    const local = comps || {};
    const merged = {};
    for (const name of new Set([...Object.keys(embedded), ...Object.keys(local)])) {
      const e0 = embedded[name], l0 = local[name];
      if (e0 && !l0) { merged[name] = { ...e0, mergeDecision: "only_embedded" }; continue; }
      if (l0 && !e0) { merged[name] = { ...l0, mergeDecision: "only_local" }; continue; }
      const pick = chooseLatestSnapshot(e0.latest, l0.latest);
      const newer = pick.winner === e0.latest ? e0 : l0;
      const older = pick.winner === e0.latest ? l0 : e0;
      const hist = mergeSnapshotHistory([
        ...(newer.history || []),
        ...(older.history || []),
        ...(older.latest && pick.loser ? [older.latest] : []),
      ]);
      merged[name] = {
        ...newer,
        latest: pick.winner,
        history: hist,
        mergeDecision: pick.reason,
      };
    }
    this.competitors = merged;
  },
  async saveOurs() { if (this.oursIsOverride) await DB.set("oursOverride", this.ours); },
  async saveComps() { await DB.set("competitors", this.competitors); },
};

// ---------------- 文件读取 ----------------
function readXlsx(file) {
  return new Promise((res, rej) => {
    const fr = new FileReader();
    fr.onload = () => {
      try {
        const wb = XLSX.read(fr.result, { type: "array" });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null, raw: true });
        res(rows);
      } catch (e) { rej(e); }
    };
    fr.onerror = () => rej(fr.error);
    fr.readAsArrayBuffer(file);
  });
}

function fmtMoney(v) { return (v === null || v === undefined) ? "" : (Math.round(v * 100) / 100).toString(); }
function fmtDiff(v) { if (v === null || v === undefined) return ""; return (v > 0 ? "+" : "") + Math.round(v); }
function todayStr() { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,"0")}-${String(d.getDate()).padStart(2,"0")}`; }

function parseDateFromFileName(fileName, defaultYear) {
  // 优先完整年月日：2026-12-08 / 2026.12.08 / 2026/12/08 / 20261208；
  // 再识别 12.08 / 12-08 / 1208。非法月份/日期一律返回 null，绝不参与新旧比较。
  const s = String(fileName || "");
  const today = new Date();
  const year0 = Number(defaultYear) || today.getFullYear();
  function build(y, m, d) {
    if (!validCalendarDate(y, m, d)) return null;
    return `${y}-${String(m).padStart(2, "0")}-${String(d).padStart(2, "0")}`;
  }
  function crossYear(y, m, d) {
    let out = build(y, m, d);
    if (!out) return null;
    const dt = new Date(Date.UTC(y, m - 1, d));
    const now = new Date(Date.UTC(today.getFullYear(), today.getMonth(), today.getDate()));
    if ((dt - now) / 86400000 > 30) out = build(y - 1, m, d);
    return out;
  }
  let m = s.match(/(?<![\d.\-_/])((?:19|20)\d{2})[-._/](\d{1,2})[-._/](\d{1,2})(?!\d)/);
  if (m) return build(Number(m[1]), Number(m[2]), Number(m[3]));
  m = s.match(/(?<!\d)((?:19|20)\d{2})(\d{2})(\d{2})(?!\d)/);
  if (m) return build(Number(m[1]), Number(m[2]), Number(m[3]));
  m = s.match(/(?<!\d)(\d{1,2})[-._](\d{1,2})(?!\d)/);
  if (m) return crossYear(year0, Number(m[1]), Number(m[2]));
  m = s.match(/(?<!\d)(\d{2})(\d{2})(?!\d)/);
  if (m) return crossYear(year0, Number(m[1]), Number(m[2]));
  return null;
}

function guessCompDate(fileName, rows) {
  return parseDateFromFileName(fileName);
}

function guessOursDate(fileName) {
  return parseDateFromFileName(fileName);
}

// ---------------- 渲染 ----------------
const $ = sel => document.querySelector(sel);
const el = (tag, attrs, ...children) => {
  const e = document.createElement(tag);
  if (attrs) for (const [k, v] of Object.entries(attrs)) {
    if (k === "class") e.className = v;
    else if (k === "html") e.innerHTML = v;
    else if (k.startsWith("on")) e.addEventListener(k.slice(2), v);
    else e.setAttribute(k, v);
  }
  for (const c of children) if (c !== null && c !== undefined) e.append(c);
  return e;
};

let CURRENT = { compName: null, rows: [], stats: [] };

function competitorNamesSorted() {
  return Object.keys(State.competitors).sort((a, b) => (a === "鹅创" ? -1 : b === "鹅创" ? 1 : a.localeCompare(b)));
}

function clearCurrentDerived() {
  CURRENT.rows = [];
  CURRENT.stats = [];
  CURRENT.matrix = [];
  CURRENT.evidence = null;
}

function evaluateEvidence(rows, snapshot) {
  const arr = rows || [];
  const independent = new Set(arr.map(r => r.independentSampleKey || [r.model, r.storage, r.cond, r.ourBatteryTier || ""].join("|")));
  const byModel = new Map();
  for (const r of arr) {
    if (!byModel.has(r.model)) byModel.set(r.model, []);
    byModel.get(r.model).push(r);
  }
  const modelsWithData = byModel.size;
  const qualifiedModels = [...byModel.values()].filter(rs => rs.length >= 8).length;
  const coupon = compRowsCouponStats(arr);
  const validCount = Number.isFinite(snapshot?.validCount) ? snapshot.validCount : snapshotRows(snapshot).length;
  const totalCount = Number.isFinite(snapshot?.totalCount) ? snapshot.totalCount : validCount;
  const sourceCoverage = totalCount ? validCount / totalCount : null;
  const incomplete = !!snapshot?.incomplete || snapshot?.qualityStatus === "partial" || snapshot?.qualityStatus === "failed";
  let level = "sufficient";
  let label = "样本可用";
  let reason = "";
  if (!arr.length) {
    level = "empty";
    label = "无可比样本";
    reason = "当前过滤条件下没有可比规格";
  } else if (coupon.allUnknown) {
    level = "listed_reference";
    label = "挂牌参考（券后未知）";
    reason = "全部竞品价格为挂牌参考价，券后未知，不作主推/调价依据";
  } else if (arr.length < 8 || qualifiedModels < 2 || (sourceCoverage !== null && sourceCoverage < 0.5)) {
    level = "insufficient";
    label = "样本不足";
    reason = `独立样本 ${independent.size}，满 8 对机型 ${qualifiedModels} 个` + (sourceCoverage !== null ? `，源覆盖 ${(sourceCoverage * 100).toFixed(0)}%` : "");
  } else if (incomplete) {
    level = "partial";
    label = "部分完整数据";
    reason = "源数据为 partial/incomplete，结论仅作行情参考";
  }
  return {
    level, label, reason,
    rows: arr.length,
    independentSamples: independent.size,
    modelsWithData,
    qualifiedModels,
    couponUnknownCount: coupon.unknown,
    couponUnknownRows: coupon.unknown,
    allCouponUnknown: coupon.allUnknown,
    anyCouponUnknown: coupon.anyUnknown,
    sourceCoverage,
    incomplete,
    observed: observedSummary(snapshotRows(snapshot)),
  };
}

function computeFor(compName) {
  const comp = State.competitors[compName];
  if (!comp || !comp.latest) return null;
  const rows = compareAll(State.ours.skus, comp.latest.rows);
  const stats = summarize(rows);
  const matrix = buildPostureMatrix(State.ours.skus, comp.latest.rows, rows);
  const evidence = evaluateEvidence(rows, comp.latest);
  return { rows, stats, matrix, evidence, comp };
}

function renderOverview() {
  const host = $("#tab-overview");
  host.innerHTML = "";
  const compNames = competitorNamesSorted();
  if (!compNames.length) {
    clearCurrentDerived();
    host.append(el("div", { class: "card" }, "还没有竞品数据，请到「数据管理」上传竞品表格。"));
    return;
  }
  const sel = el("select", { id: "compSel", onchange: e => { CURRENT.compName = e.target.value; clearCurrentDerived(); renderAll(); } });
  for (const n of compNames) {
    const c = State.competitors[n];
    sel.append(el("option", { value: n, selected: n === CURRENT.compName ? "" : null }, c.latest ? `${n}（${c.latest.date}）` : `${n}（未传数据）`));
  }
  if (!CURRENT.compName || !State.competitors[CURRENT.compName]) CURRENT.compName = compNames[0];
  sel.value = CURRENT.compName;

  const result = computeFor(CURRENT.compName);
  if (!result) {
    clearCurrentDerived();
    host.append(el("div", { class: "row-bar" }, sel), el("div", { class: "card" }, `「${CURRENT.compName}」还没有数据——到「数据管理」上传它的第一期价格表。`));
    return;
  }
  const { rows, stats, comp, evidence } = result;
  CURRENT.rows = rows;
  CURRENT.stats = stats;
  CURRENT.matrix = result.matrix;
  CURRENT.evidence = evidence;

  const totalN = evidence.independentSamples;
  const totalNeg = stats.reduce((a, s) => a + s.neg, 0);
  const totalZero = stats.reduce((a, s) => a + s.zero, 0);
  const totalPos = stats.reduce((a, s) => a + s.pos, 0);
  const worst = stats.length ? stats.reduce((a, b) => a.avg > b.avg ? a : b) : null;
  const best = stats.length ? stats.reduce((a, b) => a.avg < b.avg ? a : b) : null;
  const pct = n => totalN ? `${(n / totalN * 100).toFixed(0)}%` : "—";
  const negLabel = evidence.anyCouponUnknown ? "我方挂牌差为负" : "我方更便宜";
  const posLabel = evidence.anyCouponUnknown ? "我方挂牌差为正" : "我方更贵";
  const q = comp.latest || {};
  const obs = evidence.observed || { freshCount: 0, seededCount: 0, min: "", max: "" };
  const ingestBits = [];
  if (comp.lastIngest?.action) ingestBits.push(`最近入库：${comp.lastIngest.action}${comp.lastIngest.reason ? "（" + comp.lastIngest.reason + "）" : ""}`);
  if (comp.recoveredLatestFrom?.date) ingestBits.push(`已从 ${comp.recoveredLatestFrom.replacedEmptyDate || "坏空快照"} 恢复至 ${comp.recoveredLatestFrom.date}`);
  const qualityText = `源质量：${qualityLabel(q.qualityStatus)}${q.incomplete ? " / incomplete" : ""} · 有效 ${q.validCount ?? snapshotRows(q).length}/${q.totalCount ?? snapshotRows(q).length} · 鲜采 ${q.freshCount ?? obs.freshCount} / 历史回补或复用 ${q.seededCount ?? obs.seededCount}` + (obs.min ? ` · 真实观察日 ${obs.min}${obs.max && obs.max !== obs.min ? " ~ " + obs.max : ""}` : "");

  const kpi = el("div", { class: "kpi-row" },
    kpiCard("独立可比规格", totalN, `${comp.latest.date} 数据 · 比较行 ${rows.length}`),
    kpiCard(negLabel, totalNeg, `占 ${pct(totalNeg)}`, evidence.anyCouponUnknown ? "gray" : "green"),
    kpiCard("持平", totalZero, `占 ${pct(totalZero)}`, "gray"),
    kpiCard(posLabel, totalPos, `占 ${pct(totalPos)}`, !evidence.anyCouponUnknown && totalPos > totalNeg ? "red" : "gray"),
  );
  host.append(
    el("div", { class: "row-bar" },
      el("label", {}, "对比竞品："), sel,
      el("span", { class: "muted" }, `竞品文件：${comp.latest.fileName || "—"} · 我方基线：${oursBusinessDate(State.ours) || State.ours.exportedAt}${State.oursIsOverride ? "（已上传新版）" : "（内嵌）"}`),
    ),
    el("div", { class: "alert gray" }, `ℹ ${qualityText}${ingestBits.length ? "；" + ingestBits.join("；") : ""}`),
    kpi,
  );

  if (evidence.anyCouponUnknown) {
    host.append(el("div", { class: "alert gray" }, `⚠ 价格口径：${CURRENT.compName} 存在券后未知价格${evidence.allCouponUnknown ? "（全部可比行）" : "（部分可比行）"}，下方价差只能看挂牌参考差距，严禁当作成交价优劣、主推或调价依据。`));
  } else if (evidence.level === "insufficient" || evidence.level === "empty") {
    host.append(el("div", { class: "alert gray" }, `⚠ ${evidence.label}：${evidence.reason}。本页不输出承压/优势等确定性结论。`));
  } else {
    if (worst) {
      host.append(el("div", { class: "alert red" }, `⚠ 最大短板参考：${SHORT[worst.model]} 平均比 ${CURRENT.compName} 贵 ${Math.round(worst.avg)} 元（范围 ${worst.mn >= 0 ? "+" : ""}${Math.round(worst.mn)} ~ +${Math.round(worst.mx)}），${worst.pos}/${worst.n} 个 SKU 处于劣势。`));
    }
    if (best) {
      host.append(el("div", { class: "alert green" }, `✓ 最强优势参考：${SHORT[best.model]} 平均便宜 ${Math.abs(Math.round(best.avg))} 元，${best.neg}/${best.n} 个 SKU 占优。`));
    }
  }

  host.append(el("h3", {}, `各型号平均价差（我方券后价 − 竞品${evidence.anyCouponUnknown ? "挂牌参考价" : "券后价"}）`));
  host.append(el("div", { class: "card" }, divergingChart(stats), el("div", { class: "note" }, "负数（绿）= 我方价格更低。颜色为两侧正常色均值；无电池/单电池档竞品只计一个降级参考样本。")));

  host.append(el("h3", {}, "胜负分布（按独立可比规格计数）"));
  host.append(el("div", { class: "card" }, winlossBars(stats)));

  host.append(el("h3", {}, "容量 × 成色 平均价差矩阵（元）"));
  host.append(el("div", { class: "card" }, matrixTable(rows)));

  const note16 = rows.some(r => r.compFinalT2);
  if (note16) {
    const t2rows = rows.filter(r => r.diffT2 !== undefined);
    const avgT2 = t2rows.reduce((a, r) => a + r.diffT2, 0) / t2rows.length;
    host.append(el("div", { class: "note", style: "margin-top:10px" }, `提示：严格多电池档规格可在明细表查看「对另一电池档价差」；当前均值 ${fmtDiff(avgT2)} 元。`));
  }
}

function kpiCard(label, val, sub, color) {
  return el("div", { class: "kpi" },
    el("div", { class: "kpi-label" }, label),
    el("div", { class: "kpi-val" + (color ? " " + color : "") }, String(val)),
    el("div", { class: "kpi-sub" }, sub),
  );
}

function estimateChartTextWidth(text, fontSize) {
  let units = 0;
  for (const ch of String(text)) {
    if (/\s/.test(ch)) units += 0.36;
    else if (/[0-9]/.test(ch)) units += 0.62;
    else if (/[A-Za-z]/.test(ch)) units += 0.68;
    else if (/[+\-—–]/.test(ch)) units += 0.66;
    else units += 1;
  }
  return units * fontSize;
}

function chartTickValues(minV, maxV) {
  const span = Math.max(1, maxV - minV);
  const raw = span / 5;
  const pow = 10 ** Math.floor(Math.log10(raw));
  const norm = raw / pow;
  const step = (norm <= 1 ? 1 : norm <= 2 ? 2 : norm <= 5 ? 5 : 10) * pow;
  const out = [];
  for (let v = Math.ceil(minV / step) * step; v <= maxV + 1e-9; v += step) {
    const rv = Math.abs(v) < step / 1000 ? 0 : Math.round(v);
    if (rv !== 0) out.push(rv);
  }
  return out;
}

function divergingChartSvg(stats) {
  const W = 760, rowH = 38, top = 8, bottom = 25;
  if (!stats.length) return `<svg width="${W}" height="40" viewBox="0 0 ${W} 40" style="display:block;max-width:100%"></svg>`;
  const labelFont = 12.5, valueFont = 12;
  const maxNameW = Math.max(...stats.map(s => estimateChartTextWidth(SHORT[s.model] || s.model, labelFont)));
  const maxValueW = Math.max(...stats.map(s => estimateChartTextWidth(fmtDiff(s.avg), valueFont)));
  const labelW = Math.ceil(Math.max(86, Math.min(150, maxNameW + 18)));
  const valuePad = Math.ceil(maxValueW + 10);
  const labelX = 10 + labelW;
  const plotX = labelX + 14 + valuePad;
  const rightPad = 14;
  const plotW = W - plotX - valuePad - rightPad;
  const dataMin = Math.min(0, ...stats.map(s => Math.min(s.mn, s.avg)));
  const dataMax = Math.max(0, ...stats.map(s => Math.max(s.mx, s.avg)));
  const dataSpan = Math.max(1, dataMax - dataMin);
  const pad = Math.max(20, dataSpan * 0.04);
  const minV = dataMin - pad, maxV = dataMax + pad;
  const negSpan = Math.max(0, -minV), posSpan = Math.max(0, maxV);
  const scale = plotW / Math.max(1, negSpan + posSpan);
  const zeroX = plotX + negSpan * scale;
  const plotRight = plotX + plotW;
  const chartBottom = top + rowH * stats.length;
  const H = chartBottom + bottom;
  const svg = [`<svg width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" style="display:block;max-width:100%" role="img" aria-label="各型号平均价差">`];
  for (const v of chartTickValues(minV, maxV)) {
    const x = zeroX + v * scale;
    if (x < plotX || x > plotRight) continue;
    svg.push(`<line x1="${x}" y1="${top}" x2="${x}" y2="${chartBottom}" stroke="#8883" stroke-width="0.5" stroke-dasharray="3,3"/><text x="${x}" y="${H-8}" font-size="10" fill="#8b93a5" text-anchor="middle">${fmtDiff(v)}</text>`);
  }
  svg.push(`<line x1="${zeroX}" y1="${top}" x2="${zeroX}" y2="${chartBottom}" stroke="#9ca3af" stroke-width="1.4" opacity="0.75"/>`);
  stats.forEach((s, i) => {
    const rowTop = top + i * rowH;
    const cy = rowTop + rowH / 2;
    const bw = Math.abs(s.avg) * scale;
    const x = s.avg < 0 ? zeroX - bw : zeroX;
    const color = s.avg < 0 ? "#22c55e" : s.avg > 0 ? "#ef4444" : "#94a3b8";
    const label = SHORT[s.model] || s.model;
    const rangeX1 = Math.max(plotX, Math.min(plotRight, zeroX + s.mn * scale));
    const rangeX2 = Math.max(plotX, Math.min(plotRight, zeroX + s.mx * scale));
    svg.push(`<text x="${labelX}" y="${cy+4.5}" font-size="${labelFont}" fill="#e6e9ef" text-anchor="end">${label}</text>`);
    svg.push(`<line x1="${rangeX1}" y1="${cy}" x2="${rangeX2}" y2="${cy}" stroke="#94a3b8" stroke-width="2" opacity="0.55"/>`);
    svg.push(`<rect x="${x}" y="${cy-9}" width="${Math.max(bw, 1.5)}" height="18" rx="4" fill="${color}" opacity="0.92"/>`);
    const valueLabel = fmtDiff(s.avg);
    const valueW = estimateChartTextWidth(valueLabel, valueFont);
    let tx, anchor, fill, halo = "";
    if (bw >= valueW + 14) {
      tx = x + bw - 6;
      anchor = "end";
      fill = "#ffffff";
      halo = ` stroke="#0f1115" stroke-width="2.5" paint-order="stroke"`;
    } else if (s.avg < 0) {
      tx = x - 7;
      anchor = "end";
      fill = "#4ade80";
    } else {
      tx = x + bw + 7;
      anchor = "start";
      fill = s.avg > 0 ? "#f87171" : "#9ca3af";
    }
    svg.push(`<text x="${tx}" y="${cy+4}" font-size="${valueFont}" font-weight="700" fill="${fill}" text-anchor="${anchor}"${halo}>${valueLabel}</text>`);
  });
  svg.push("</svg>");
  return svg.join("");
}

function divergingChart(stats) {
  return el("div", { html: divergingChartSvg(stats) });
}

function winlossBars(stats) {
  const host = el("div");
  for (const s of stats) {
    const pw = 100 / s.n;
    host.append(el("div", { style: "margin-bottom:10px", html: `
      <div style="display:flex;justify-content:space-between;font-size:12px;margin-bottom:3px">
        <span>${SHORT[s.model]} <span style="opacity:.6">(${s.n}个SKU)</span></span>
        <span><b style="color:#16a34a">低${s.neg}</b> · <span style="opacity:.7">平${s.zero}</span> · <b style="color:#dc2626">贵${s.pos}</b></span>
      </div>
      <div style="display:flex;height:14px;border-radius:7px;overflow:hidden;background:#8882">
        <div style="width:${s.neg*pw}%;background:#22c55e"></div>
        <div style="width:${s.zero*pw}%;background:#94a3b8"></div>
        <div style="width:${s.pos*pw}%;background:#ef4444"></div>
      </div>` }));
  }
  return host;
}

function matrixTable(rows) {
  const conds = ["90新", "95新", "98新", "99新"];
  const agg = new Map();
  for (const r of rows) {
    const k = [r.model, r.storage, r.cond].join("|");
    if (!agg.has(k)) agg.set(k, []);
    agg.get(k).push(r.diff);
  }
  const t = el("table", { class: "mt" });
  t.append(el("tr", {}, el("th", {}, "型号·容量"), ...conds.map(c => el("th", {}, c))));
  for (const mdl of FULL_MODEL_ORDER) {
    const storages = [...new Set(rows.filter(r => r.model === mdl).map(r => r.storage))]
      .sort((a, b) => (ST_ORDER[a] ?? 9) - (ST_ORDER[b] ?? 9));
    for (const st of storages) {
      const tr = el("tr", {}, el("td", {}, `${SHORT[mdl]} · ${st}`));
      for (const c of conds) {
        const v = agg.get([mdl, st, c].join("|"));
        if (v && v.length) {
          const a = v.reduce((x, y) => x + y, 0) / v.length;
          tr.append(el("td", { class: a < 0 ? "g" : a > 0 ? "r" : "z" }, fmtDiff(a)));
        } else tr.append(el("td", {}, "—"));
      }
      t.append(tr);
    }
  }
  return t;
}

// ---------------- 明细 ----------------
function renderDetail() {
  const host = $("#tab-detail");
  host.innerHTML = "";
  if (!CURRENT.rows.length) { host.append(el("div", { class: "card" }, "暂无对比数据")); return; }
  const rows = CURRENT.rows;
  const evidence = CURRENT.evidence || evaluateEvidence(rows, State.competitors[CURRENT.compName]?.latest);
  const negLabel = evidence.anyCouponUnknown ? "我方挂牌差为负" : "我方更便宜";
  const posLabel = evidence.anyCouponUnknown ? "我方挂牌差为正" : "我方更贵";

  // 筛选器
  const models = [...new Set(rows.map(r => r.model))];
  const storages = [...new Set(rows.map(r => r.storage))].sort((a, b) => (ST_ORDER[a] ?? 9) - (ST_ORDER[b] ?? 9));
  const conds = [...new Set(rows.map(r => r.cond))].sort((a, b) => (COND_ORDER[a] ?? 9) - (COND_ORDER[b] ?? 9));
  const fModel = el("select", {}, el("option", { value: "" }, "全部型号"), ...models.map(m => el("option", { value: m }, SHORT[m] || m)));
  const fSt = el("select", {}, el("option", { value: "" }, "全部容量"), ...storages.map(x => el("option", { value: x }, x)));
  const fCond = el("select", {}, el("option", { value: "" }, "全部成色"), ...conds.map(c => el("option", { value: c }, c)));
  const fSide = el("select", {},
    el("option", { value: "" }, "全部胜负"),
    el("option", { value: "pos" }, `🔴 ${posLabel}`),
    el("option", { value: "neg" }, `🟢 ${negLabel}`),
    el("option", { value: "zero" }, "⚪ 持平"));

  const tableHost = el("div");
  const redraw = () => {
    const fm = fModel.value, fs = fSt.value, fc = fCond.value, fz = fSide.value;
    let rs = rows.filter(r => (!fm || r.model === fm) && (!fs || r.storage === fs) && (!fc || r.cond === fc));
    if (fz === "pos") rs = rs.filter(r => r.diff > 0);
    if (fz === "neg") rs = rs.filter(r => r.diff < 0);
    if (fz === "zero") rs = rs.filter(r => r.diff === 0);
    rs.sort((a, b) => {
      const mo = modelRank(a.model) - modelRank(b.model);
      if (mo) return mo;
      const so = (ST_ORDER[a.storage] ?? 9) - (ST_ORDER[b.storage] ?? 9);
      if (so) return so;
      const co = (COND_ORDER[a.cond] ?? 9) - (COND_ORDER[b.cond] ?? 9);
      if (co) return co;
      return b.diff - a.diff;
    });
    tableHost.innerHTML = "";
    const t = el("table", { class: "mt detail" });
    t.append(el("tr", {},
      ...["型号","容量","成色","颜色口径","我方券后","竞品价格","价差","我方电池档","竞品电池档","匹配等级","我方版本","竞品版本","版本匹配","价格口径","竞品观察日","竞对样本","严格对照另一档"].map(h => el("th", {}, h))));
    for (const r of rs) {
      t.append(el("tr", {},
        el("td", {}, SHORT[r.model] || r.model),
        el("td", {}, r.storage),
        el("td", {}, r.cond),
        el("td", { class: "sm" }, r.color),
        el("td", { class: "num" }, fmtMoney(r.ourFinal)),
        el("td", { class: "num" }, fmtMoney(r.compFinal)),
        el("td", { class: "num " + (r.diff < 0 ? "g" : r.diff > 0 ? "r" : "z") }, fmtDiff(r.diff)),
        el("td", { class: "sm" }, r.ourBattery || "无标注"),
        el("td", { class: "sm" }, (r.compBattery || "无电池信息") + (r.compCoupon ? ` ·券¥${r.compCoupon}` : "")),
        el("td", { class: "sm" }, `${r.batteryMatchLevel}${r.matchDegraded ? "（降级）" : ""}`),
        el("td", { class: "sm" }, r.ourVersion || "未标注"),
        el("td", { class: "sm" }, r.compVersion || "无版本信息"),
        el("td", { class: "sm" }, r.versionMatchLevel || "no_version_ref"),
        el("td", { class: "sm" }, r.priceLabel || priceBasisLabel(r)),
        el("td", { class: "sm" }, r.compObservedAt || "未知"),
        el("td", { class: "num sm" }, String(r.compN ?? "—")),
        el("td", { class: "num sm " + (r.diffT2 === undefined ? "" : r.diffT2 < 0 ? "g" : r.diffT2 > 0 ? "r" : "z") }, r.diffT2 === undefined ? "—" : `${fmtDiff(r.diffT2)}（${r.compBattT2 || ""}）`),
      ));
    }
    tableHost.append(el("div", { class: "muted", style: "margin:6px 0" }, `共 ${rs.length} 行（筛选视图）；统计母体始终是未筛选的 ${rows.length} 行 / ${evidence.independentSamples} 个独立样本`), t);
  };
  for (const f of [fModel, fSt, fCond, fSide]) f.addEventListener("change", redraw);
  redraw();

  const btnCsv = el("button", { class: "btn", onclick: () => exportCsv(rows, CURRENT.compName) }, "导出 CSV");
  const btnMd = el("button", { class: "btn", onclick: () => exportMarkdown(CURRENT.compName) }, "复制 Markdown 报告");
  host.append(
    el("div", { class: "alert gray" }, `ℹ 明细口径：同机型+容量+成色、两侧正常色均值对比；竞品价格列为「${evidence.anyCouponUnknown ? "挂牌参考价（券后未知）" : "券后价"}」。匹配等级 strict / single_bucket_ref / no_battery_ref 会直接展示。`),
    el("div", { class: "row-bar wrap" }, fModel, fSt, fCond, fSide, el("span", { style: "flex:1" }), btnCsv, btnMd),
    tableHost,
  );
}

function csvCell(v) {
  const x = String(v ?? "");
  return /[",\n]/.test(x) ? '"' + x.replace(/"/g, '""') + '"' : x;
}

function csvReport(rows, compName = CURRENT.compName) {
  const head = [
    "竞品","竞品期次","型号","容量","成色","颜色口径","我方挂牌价","我方优惠券","我方券后价","我方电池档",
    "竞品日常价","竞品价格","价差","竞品电池档","电池匹配等级","我方版本","竞品版本","版本匹配等级","竞品价格口径","竞品券","竞品观察日起","竞品观察日止","竞对样本数","另一档竞品价格","另一档价差"
  ].join(",");
  const comp = State.competitors[compName];
  const date = comp?.latest?.date || "";
  const lines = rows.map(r => [
    compName, date, r.model, r.storage, r.cond, r.color, r.ourPrice, r.coupon, r.ourFinal, r.ourBattery || "无标注",
    r.compDaily, r.compFinal, r.diff, r.compBattery || "无电池信息", r.batteryMatchLevel, r.ourVersion || "未标注", r.compVersion || "无版本信息", r.versionMatchLevel || "no_version_ref", r.priceLabel || priceBasisLabel(r), r.compCoupon ?? "",
    r.compObservedAtMin || "", r.compObservedAtMax || "", r.compN ?? "", r.compFinalT2 ?? "", r.diffT2 ?? ""
  ].map(csvCell).join(","));
  return head + "\n" + lines.join("\n");
}

function exportCsv(rows, compName = CURRENT.compName) {
  const blob = new Blob(["﻿" + csvReport(rows, compName)], { type: "text/csv" });
  const a = el("a", { href: URL.createObjectURL(blob), download: `比价明细_${compName}_${todayStr()}.csv` });
  a.click();
}

function markdownReport(compName) {
  const comp = State.competitors[compName];
  if (!comp || !comp.latest) return "";
  // 摘要/导出必须绑定目标竞品独立计算，绝不串读全局 CURRENT。
  const rows = compareAll(State.ours.skus, comp.latest.rows || []);
  const stats = summarize(rows);
  const evidence = evaluateEvidence(rows, comp.latest);
  const lines = [];
  lines.push(`# 比价分析报告 · ${compName} · ${comp.latest.date}`);
  lines.push("");
  lines.push(`> 我方基线：${oursBusinessDate(State.ours) || State.ours.exportedAt}（${State.ours.fileName || "内嵌/上传价表"}）；导出范围：${POSTURE_MODEL_ORDER.length} 个机型全量可比母体`);
  lines.push(`> 价差 = 我方券后价 − ${evidence.anyCouponUnknown ? "竞品挂牌参考价（券后未知）" : "竞品券后价"}；负数=我方更低。竞品文件：${comp.latest.fileName || "—"}`);
  lines.push(`> 统计母体：独立可比规格 ${evidence.independentSamples} 个 / 比较行 ${rows.length} 行；源质量 ${qualityLabel(comp.latest.qualityStatus)}${comp.latest.incomplete ? "（incomplete）" : ""}；证据等级：${evidence.label}${evidence.reason ? "（" + evidence.reason + "）" : ""}`);
  lines.push("");
  lines.push(`| 型号 | 可比规格 | ${evidence.anyCouponUnknown ? "挂牌差为负" : "我方更低"} | 持平 | ${evidence.anyCouponUnknown ? "挂牌差为正" : "我方更高"} | 平均价差 | 区间 |`);
  lines.push(`|---|---|---|---|---|---|---|`);
  for (const x of stats) {
    lines.push(`| ${x.model} | ${x.n} | ${x.neg} | ${x.zero} | ${x.pos} | ${fmtDiff(x.avg)} | ${fmtDiff(x.mn)}~${fmtDiff(x.mx)} |`);
  }
  lines.push("");
  lines.push(`## SKU 明细`);
  lines.push("");
  lines.push(`| 型号 | 容量 | 成色 | 颜色口径 | 我方券后 | 竞品价格 | 价差 | 我方电池档 | 竞品电池档 | 匹配等级 | 我方版本 | 竞品版本 | 版本匹配 | 价格口径 | 竞品观察日 |`);
  lines.push(`|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|`);
  const sorted = [...rows].sort((a, b) => modelRank(a.model) - modelRank(b.model) || (ST_ORDER[a.storage] ?? 9) - (ST_ORDER[b.storage] ?? 9) || (COND_ORDER[a.cond] ?? 9) - (COND_ORDER[b.cond] ?? 9) || b.diff - a.diff);
  for (const r of sorted) {
    lines.push(`| ${r.model} | ${r.storage} | ${r.cond} | ${r.color} | ${r.ourFinal} | ${r.compFinal} | ${fmtDiff(r.diff)} | ${r.ourBattery || "无标注"} | ${r.compBattery || "无电池信息"} | ${r.batteryMatchLevel} | ${r.ourVersion || "未标注"} | ${r.compVersion || "无版本信息"} | ${r.versionMatchLevel || "no_version_ref"} | ${r.priceLabel || priceBasisLabel(r)} | ${r.compObservedAt || "未知"} |`);
  }
  return lines.join("\n");
}

function exportMarkdown(compName = CURRENT.compName) {
  const text = markdownReport(compName);
  navigator.clipboard.writeText(text).then(() => toast(`Markdown 已复制到剪贴板（${compName}）`));
}

// ---------------- 数据管理 ----------------
function renderData() {
  const host = $("#tab-data");
  host.innerHTML = "";

  // 我方价格卡
  const oursCard = el("div", { class: "card" },
    el("h4", {}, "① 我方价格表（基线）"),
    el("div", { class: "muted" }, `当前版本：${State.ours.exportedAt || "日期未知"} · ${State.ours.skus.length} 个 SKU · 来源：${State.ours.fileName}${State.oursIsOverride ? "（上传覆盖版）" : "（内嵌基线）"}`),
    el("div", { class: "muted", style: "margin:4px 0 10px" }, "价格不变时无需任何操作；有变动时上传新的抖店导出表即替换。"),
    uploadZone("ours", "上传我方价格表（productExport xlsx）", async file => {
      try {
        const rows2d = await readXlsx(file);
        const { skus, errors } = parseOursSheet(rows2d);
        if (skus.length < 50) { toast(`只解析到 ${skus.length} 个 SKU，疑似文件不对，未替换`, true); return; }
        const bizDate = guessOursDate(file.name);
        State.ours = { skus, sourceDate: bizDate, exportedAt: bizDate, sourceDateUnknown: !bizDate, uploadedAt: new Date().toISOString(), fileName: file.name };
        State.oursIsOverride = true;
        await State.saveOurs();
        toast(`已替换我方价格表：${skus.length} 个 SKU` + (errors.length ? `（${errors.length} 行跳过）` : "") + (bizDate ? "" : "；文件名无日期，本次仅临时使用，刷新后不会压过有日期的内嵌基线"));
        renderAll();
        syncAfterUpload("ours", null, file, skus.length);
      } catch (e) { toast("解析失败：" + e.message, true); }
    }),
  );

  // 竞品卡
  const compCards = el("div");
  for (const [name, c] of Object.entries(State.competitors)) {
    const histRows = (c.history || []).slice().reverse().map(h =>
      el("tr", {}, el("td", {}, h.date), el("td", {}, h.fileName || "—"), el("td", { class: "num" }, String(h.rows ? h.rows.length : 0))));
    compCards.append(el("div", { class: "card", style: "margin-top:12px" },
      el("h4", {}, `竞品「${name}」`),
      el("div", { class: "muted" }, c.latest
        ? `当前数据：${c.latest.date} · ${c.latest.rows.length} 行 · 文件：${c.latest.fileName || "—"}`
        : "还没有数据——上传第一期价格表后开始对比"),
      uploadZone("comp-" + name, `上传「${name}」新一期价格表`, async file => {
        try {
          const rows2d = await readXlsx(file);
          const { rows, errors, warnings } = parseCompetitorSheet(rows2d);
          if (rows.length < 30) { toast(`只解析到 ${rows.length} 行，疑似文件格式不对，未收录`, true); return; }
          const date = guessCompDate(file.name, rows);
          if (!date) { toast("文件名里没有可识别的合法日期（支持 2026-12-08 / 12.08 / 1208），未收录", true); return; }
          const rows2 = rows.map(r => ({ ...r, priceBasis: r.priceBasis || "paid", couponUnknown: !!r.couponUnknown, observedAt: r.observedAt || date }));
          if (c.latest) (c.history = c.history || []).push(c.latest);
          c.latest = {
            date, fileName: file.name, rows: rows2, errors, warnings,
            qualityStatus: "partial", incomplete: true,
            freshCount: rows2.length, seededCount: 0, validCount: rows2.length, totalCount: rows2.length,
            inputFingerprint: "manual:" + snapshotContentKey({ rows: rows2 }),
            generatedAt: new Date().toISOString(), sourceType: "manual", uploadedAt: new Date().toISOString(),
          };
          await State.saveComps();
          toast(`已收录「${name}」${date} 数据：${rows.length} 行` + (warnings && warnings.length ? " ⚠" + warnings[0] : ""));
          renderAll();
          syncAfterUpload("competitor", name, file, rows.length);
        } catch (e) { toast("解析失败：" + e.message, true); }
      }),
      histRows.length ? el("details", { style: "margin-top:8px" },
        el("summary", { class: "muted" }, `历史版本（${histRows.length}）`),
        el("table", { class: "mt sm-table" }, el("tr", {}, el("th", {}, "日期"), el("th", {}, "文件"), el("th", {}, "行数")), ...histRows)) : null,
      el("div", { style: "margin-top:8px" },
        el("button", { class: "btn danger sm-btn", onclick: async () => {
          if (!confirm(`确定删除竞品「${name}」及其全部历史？`)) return;
          delete State.competitors[name];
          if (CURRENT.compName === name) CURRENT.compName = null;
          await State.saveComps();
          renderAll();
        } }, "删除该竞品")),
    ));
  }

  // 新增竞品
  const newNameInput = el("input", { type: "text", placeholder: "新竞品名称，如：某某数码", class: "inp" });
  const newCompCard = el("div", { class: "card", style: "margin-top:12px;border-style:dashed" },
    el("h4", {}, "② 新增竞品"),
    el("div", { class: "muted", style: "margin-bottom:8px" }, "先填名称，再上传它的第一期价格表。格式需与鹅创一致（分块表：型号分节 + 标签/颜色/日常价/券后价）。"),
    el("div", { class: "row-bar" }, newNameInput,
      el("button", { class: "btn", onclick: () => {
        const n = newNameInput.value.trim();
        if (!n) return toast("先填竞品名称", true);
        if (State.competitors[n]) return toast("该竞品已存在", true);
        State.competitors[n] = { createdAt: todayStr(), latest: null, history: [] };
        State.saveComps().then(renderAll);
      } }, "创建"),
    ),
  );

  // 备份恢复
  const backupCard = el("div", { class: "card", style: "margin-top:12px" },
    el("h4", {}, "③ 备份 / 迁移"),
    el("div", { class: "muted", style: "margin-bottom:8px" }, "数据保存在当前浏览器里。换电脑/换浏览器前请先导出快照，再到新设备导入。"),
    el("div", { class: "row-bar" },
      el("button", { class: "btn", onclick: exportSnapshot }, "导出快照 JSON"),
      el("button", { class: "btn", onclick: () => $("#importFile").click() }, "导入快照"),
      el("input", { type: "file", id: "importFile", accept: ".json", style: "display:none", onchange: async e => {
        const f = e.target.files[0]; if (!f) return;
        try {
          const j = JSON.parse(await f.text());
          if (j.oursOverride) { State.ours = j.oursOverride; State.oursIsOverride = true; await State.saveOurs(); }
          if (j.competitors) { State.competitors = j.competitors; await State.saveComps(); }
          toast("快照已导入"); renderAll();
        } catch (err) { toast("导入失败：" + err.message, true); }
      } }),
    ),
  );

  // 知识库同步配置
  const whInput = el("input", { type: "text", class: "inp", style: "width:min(420px,70vw)", placeholder: "webhook 地址（https://relay.t3.codes/v1/hooks/…）", value: getKbWebhook() });
  const tkInput = el("input", { type: "password", class: "inp", style: "width:min(420px,70vw)", placeholder: "GitHub 同步令牌（ghp_… 或 github_pat_…）", value: getGhToken() });
  const kbCard = el("div", { class: "card", style: "margin-top:12px" },
    el("h4", {}, "④ 知识库同步"),
    el("div", { class: "muted", style: "margin-bottom:8px" },
      "两项都填好后，每次上传表格会自动加密同步进知识库（ruigou-ops/bijia），手机/电脑都能随时查。",
      el("br"), "数据经 AES-256 加密后传输，公开仓库里也读不出价格。两项留空则数据只存在本浏览器。"),
    el("div", { class: "row-bar" }, whInput),
    el("div", { class: "row-bar", style: "margin-top:6px" }, tkInput,
      el("button", { class: "btn", onclick: () => {
        localStorage.setItem("bijia.kbWebhook", whInput.value.trim());
        localStorage.setItem("bijia.ghToken", tkInput.value.trim());
        toast((whInput.value.trim() && tkInput.value.trim()) ? "已保存，下次上传自动同步" : "已保存（未填全则同步关闭）");
        renderData();
      } }, "保存")),
    el("div", { class: "muted sm" }, (getGhToken() && getKbWebhook()) ? "当前状态：已配置 ✓" : "当前状态：未配置或缺一项"),
  );

  host.append(oursCard, compCards, newCompCard, backupCard, kbCard);
}

// ---------------- 知识库同步（GitHub 收件箱 + webhook 触发） ----------------
// 数据通道 = GitHub 仓库 inbox/ 目录（加密）；webhook 只负责触发接收端立即拉取。
function getKbWebhook() { return localStorage.getItem("bijia.kbWebhook") || ""; }
function getGhToken() { return localStorage.getItem("bijia.ghToken") || ""; }
const GH_REPO = "hezhibi/bijia-workbench";
const GH_BRANCH = "main";

async function ghPutFile(path, contentB64, message) {
  const token = getGhToken();
  // 已存在则必须带 sha 覆盖
  let sha = null;
  try {
    const r0 = await fetch(`https://api.github.com/repos/${GH_REPO}/contents/${path}?ref=${GH_BRANCH}`,
      { headers: { Authorization: "Bearer " + token, Accept: "application/vnd.github+json" } });
    if (r0.ok) sha = (await r0.json()).sha;
  } catch (e) { /* 不存在就新建 */ }
  const body = { message, content: contentB64, branch: GH_BRANCH };
  if (sha) body.sha = sha;
  const r = await fetch(`https://api.github.com/repos/${GH_REPO}/contents/${path}`, {
    method: "PUT",
    headers: { Authorization: "Bearer " + token, Accept: "application/vnd.github+json", "Content-Type": "application/json" },
    body: JSON.stringify(body),
  });
  if (!r.ok) throw new Error("GitHub 写入失败 " + r.status + " " + (await r.text()).slice(0, 120));
  return true;
}

function utf8ToB64(str) {
  const u = new TextEncoder().encode(str);
  let s = "";
  for (let i = 0; i < u.length; i += 8192) s += String.fromCharCode.apply(null, u.subarray(i, i + 8192));
  return btoa(s);
}

function buildSummaryMd(compName) {
  // 知识库摘要必须绑定上传目标竞品重新计算；绝不读取全局 CURRENT 造成串源。
  return markdownReport(compName);
}

function triggerKbWebhook(url, payload) {
  // application/json 会触发 CORS preflight；webhook 端不处理 OPTIONS 时浏览器根本不会发出 POST。
  // text/plain 是 safelisted Content-Type，配合 no-cors 做 fire-and-forget；响应不可读属预期。
  try {
    fetch(url, {
      method: "POST",
      mode: "no-cors",
      headers: { "Content-Type": "text/plain;charset=UTF-8" },
      body: JSON.stringify(payload),
    }).catch(() => { /* 定时扫尾兜底 */ });
  } catch (e) { /* 定时扫尾兜底 */ }
}

async function kbSync(payload) {
  const url = getKbWebhook();
  if (!url) return { skipped: true };
  triggerKbWebhook(url, payload);
  return { queued: true };
}

function fileToB64(file) {
  return new Promise((res, rej) => {
    const fr = new FileReader();
    fr.onload = () => {
      const bin = new Uint8Array(fr.result);
      let s = "";
      for (let i = 0; i < bin.length; i += 8192) s += String.fromCharCode.apply(null, bin.subarray(i, i + 8192));
      res(btoa(s));
    };
    fr.onerror = () => rej(fr.error);
    fr.readAsArrayBuffer(file);
  });
}

async function syncAfterUpload(type, compName, file, rowsCount) {
  if (!getGhToken() || !getKbWebhook()) {
    toast("提示：知识库同步未配置（数据管理→④），数据只存在本浏览器");
    return;
  }
  toast("正在写入加密包到 GitHub 收件箱…");
  try {
    const key = await Crypto0.importKey(localStorage.getItem("bijia.key"));
    const date = type === "competitor" ? State.competitors[compName].latest.date : todayStr();
    const name = compName || "我方";
    const safeBase = file.name.replace(/[^\w.一-鿿-]+/g, "_").slice(-60);
    const fileB64 = file.size < 400 * 1024 ? await fileToB64(file) : null;

    // 1. 加密数据包（含行数据+分析摘要+文件本体）写入 GitHub 收件箱
    const bundle = {
      source: "bijia-workbench",
      type, competitor: compName, date,
      fileName: file.name, rowsCount, fileB64,
      oursBaseline: { sourceDate: oursBusinessDate(State.ours), exportedAt: State.ours.exportedAt, fileName: State.ours.fileName, skuCount: State.ours.skus.length },
      summaryMd: type === "competitor" ? buildSummaryMd(compName) : null,
      oursSkus: type === "ours" ? State.ours.skus : null,
      compRows: type === "competitor" ? State.competitors[compName].latest.rows : null,
      at: new Date().toISOString(),
    };
    const encPayload = await Crypto0.encryptJson(key, bundle);
    const inboxPath = `inbox/${date}-${encodeURIComponent(name)}-${safeBase}.json`;
    await ghPutFile(inboxPath, utf8ToB64(JSON.stringify(encPayload)), `bijia inbox: ${type} ${name} ${date}`);

    // 2. webhook 只发 fire-and-forget 信号，不带数据；text/plain + no-cors 避免 preflight，响应不可读属预期。
    // 触发失败不影响收件箱数据，半小时定时扫尾会兜底消费。
    triggerKbWebhook(getKbWebhook(), { signal: "bijia-upload", type, competitor: compName, date, at: bundle.at });

    toast("✓ 加密包已写入 GitHub 收件箱；知识库将在半小时内自动同步（webhook 即时触发，定时任务扫尾兜底）");
  } catch (e) {
    toast("知识库同步失败：" + e.message + "（数据已存本浏览器，可在数据管理导出快照手动同步）", true);
  }
}

function uploadZone(id, label, handler) {
  const zone = el("div", { class: "upload-zone", id: "uz-" + id },
    el("div", {}, "📄 " + label),
    el("div", { class: "muted sm" }, "点击选择或拖入 .xlsx 文件"),
    el("input", { type: "file", accept: ".xlsx,.xls", style: "display:none", onchange: e => { const f = e.target.files[0]; if (f) handler(f); e.target.value = ""; } }),
  );
  const input = zone.querySelector("input");
  zone.addEventListener("click", () => input.click());
  zone.addEventListener("dragover", e => { e.preventDefault(); zone.classList.add("over"); });
  zone.addEventListener("dragleave", () => zone.classList.remove("over"));
  zone.addEventListener("drop", e => {
    e.preventDefault(); zone.classList.remove("over");
    const f = e.dataTransfer.files[0];
    if (f) handler(f);
  });
  return zone;
}

function exportSnapshot() {
  const j = {
    exportedAt: new Date().toISOString(),
    oursOverride: State.oursIsOverride ? State.ours : null,
    competitors: State.competitors,
  };
  const blob = new Blob([JSON.stringify(j)], { type: "application/json" });
  el("a", { href: URL.createObjectURL(blob), download: `比价工作台快照_${todayStr()}.json` }).click();
}

// ---------------- 态势页（竞争全景） ----------------
const POSTURE_MODEL_ORDER = ["iPhone 14","iPhone 14 Pro","iPhone 14 Pro Max","iPhone 15","iPhone 15 Pro","iPhone 15 Pro Max","iPhone 16","iPhone 16 Pro","iPhone 16 Pro Max","iPhone 17","iPhone 17 Pro","iPhone 17 Pro Max"];
const POSTURE_SHORT = {"iPhone 14":"14","iPhone 14 Pro":"14P","iPhone 14 Pro Max":"14PM","iPhone 15":"15","iPhone 15 Pro":"15P","iPhone 15 Pro Max":"15PM","iPhone 16":"16","iPhone 16 Pro":"16P","iPhone 16 Pro Max":"16PM","iPhone 17":"17","iPhone 17 Pro":"17P","iPhone 17 Pro Max":"17PM"};
const POSTURE_ST = {"128G":0,"256G":1,"512G":2,"1TB":3,"2TB":4};

function postureDiffColor(d) {
  if (d === null || d === undefined) return "var(--muted)";
  if (d <= -200) return "#16a34a";
  if (d < 0) return "#22c55e";
  if (d === 0) return "var(--muted)";
  if (d <= 200) return "#f59e0b";
  return "#ef4444";
}
function postureDiffBg(d) {
  if (d === null || d === undefined) return "transparent";
  if (d <= -200) return "rgba(22,163,74,.18)";
  if (d < 0) return "rgba(34,197,94,.12)";
  if (d === 0) return "transparent";
  if (d <= 200) return "rgba(245,158,11,.12)";
  return "rgba(239,68,68,.15)";
}

// 规格矩阵：机型×容量×成色 → 双方规格均值/最低价/覆盖状态。
// 竞品侧过滤与 compareAll 完全一致：同色映射、剔除溢价/随机色、无成色记录不参与同档覆盖。
function buildPostureMatrix(oursSkus, compRows, cmpRows = []) {
  const oursIdx = new Map(), compIdx = new Map(), compRawIdx = new Map(), cmpIdx = new Map();
  function add(map, key, row) {
    if (!map.has(key)) map.set(key, []);
    map.get(key).push(row);
  }
  for (const o0 of oursSkus) {
    const o = { ...o0, cond: normalizeCondBase(o0.cond), battery: canonicalBatteryLabel(o0.battery) };
    if (isPremiumColor(o.color) || !o.cond) continue;
    add(oursIdx, [o.model, o.storage, o.cond].join("|"), o);
  }
  for (const c0 of compRows || []) {
    const cond = normalizeCondBase(c0.cond);
    const c = { ...c0, cond, battery: canonicalBatteryLabel(c0.battery) };
    if (isPremiumColor(c.color) || isPremiumColor(compColorToOurs(c.model, c.color))) continue;
    if (!c.model || !c.storage) continue;
    add(compRawIdx, [c.model, c.storage, c.cond || "<未知成色>"].join("|"), c);
    if (!cond || c.condUnknown) continue;
    add(compIdx, [c.model, c.storage, cond].join("|"), c);
  }
  for (const r of cmpRows || []) add(cmpIdx, [r.model, r.storage, r.cond].join("|"), r);

  const matrix = [];
  for (const model of POSTURE_MODEL_ORDER) {
    const keys = new Set();
    for (const k of oursIdx.keys()) if (k.startsWith(model + "|")) keys.add(k);
    for (const k of compIdx.keys()) if (k.startsWith(model + "|")) keys.add(k);
    const sorted = [...keys].sort((a, b) => {
      const pa = a.split("|"), pb = b.split("|");
      return (POSTURE_ST[pa[1]] ?? 9) - (POSTURE_ST[pb[1]] ?? 9) || (COND_ORDER[pa[2]] ?? 9) - (COND_ORDER[pb[2]] ?? 9);
    });
    for (const k of sorted) {
      const [, st, cd] = k.split("|");
      const oo = oursIdx.get(k) || [];
      const cc = compIdx.get(k) || [];
      const rr = cmpIdx.get(k) || [];
      const rawKeysSameCell = [...compRawIdx.keys()].filter(x => x.startsWith(model + "|" + st + "|"));
      const rawRows = rawKeysSameCell.flatMap(x => compRawIdx.get(x) || []);
      const compHasUnknownOnly = !cc.length && rawRows.length > 0;
      const ourMin = oo.length ? Math.min(...oo.map(x => x.final)) : null;
      const compMin = cc.length ? Math.min(...cc.map(x => x.final)) : null;
      const ourMean = oo.length ? Math.round(mean(oo.map(x => x.final))) : null;
      const compMean = cc.length ? Math.round(mean(cc.map(x => x.final))) : null;
      const cmpMeanDiff = rr.length ? mean(rr.map(x => x.diff)) : null;
      const cmpMinDiff = rr.length ? Math.min(...rr.map(x => x.diff)) : null;
      matrix.push({
        model, storage: st, cond: cd,
        ourN: oo.length, compN: cc.length, cmpN: rr.length,
        ourMin, compMin, ourMean, compMean,
        diff: cmpMeanDiff, diffMean: cmpMeanDiff, diffMin: cmpMinDiff,
        priceBasis: rr.some(r => rowCouponUnknown(r)) ? "listed" : "paid",
        couponUnknown: rr.some(r => rowCouponUnknown(r)),
        batteryMatchLevels: [...new Set(rr.map(r => r.batteryMatchLevel))],
        compBatteries: [...new Set(cc.map(c => c.battery || "无电池信息"))],
        compObservedMin: (cc.map(c => c.observedAt).filter(validDateText).sort()[0] || ""),
        compObservedMax: (cc.map(c => c.observedAt).filter(validDateText).sort().slice(-1)[0] || ""),
        compUnknownOnly: compHasUnknownOnly,
        coverage: oo.length && cc.length ? "both" : (oo.length ? (compHasUnknownOnly ? "ours_uncertain" : "ours_only") : (cc.length ? "comp_only" : (compHasUnknownOnly ? "unknown" : "empty"))),
      });
    }
  }
  return matrix;
}

function decidePostureVerdict(rows, evidence, winModels, loseModels) {
  if (!rows.length) return { verdict: "无可比样本", sub: "当前没有同机型+容量+成色的可比规格", canConclude: false };
  if (evidence.anyCouponUnknown) return { verdict: "挂牌参考（券后未知）", sub: "存在券后未知价格，不作主推/调价依据", canConclude: false };
  if (evidence.level === "insufficient" || evidence.level === "empty") return { verdict: "样本不足", sub: evidence.reason || "样本覆盖不足", canConclude: false };
  const canConclude = evidence.level === "sufficient" || evidence.level === "partial";
  if (!canConclude) return { verdict: "样本不足", sub: evidence.reason || "样本覆盖不足", canConclude: false };
  if (loseModels >= 4 && winModels === 0) return { verdict: "承压风险", sub: "多个足样本机型平均落后，需要逐格复核", canConclude: true };
  if (winModels >= 4) return { verdict: "优势参考", sub: "多个足样本机型平均领先；仍只是当前快照参考", canConclude: true };
  if (winModels >= 2 || loseModels >= 2) return { verdict: "互有胜负", sub: "足样本机型胜负分散", canConclude: true };
  return { verdict: "贴身竞争", sub: "足样本机型多数在贴身区间", canConclude: true };
}

function renderPosture() {
  const host = $("#tab-posture");
  if (!host) return;
  host.innerHTML = "";
  const compNames = competitorNamesSorted();
  if (!compNames.length) {
    clearCurrentDerived();
    host.append(el("div", { class: "card" }, "还没有竞品数据，请到「数据管理」上传竞品表格。"));
    return;
  }
  if (!CURRENT.compName || !State.competitors[CURRENT.compName]) CURRENT.compName = compNames[0];
  const sel = el("select", { id: "postureCompSel", onchange: e => { CURRENT.compName = e.target.value; clearCurrentDerived(); renderAll(); } });
  for (const n of compNames) {
    const c = State.competitors[n];
    sel.append(el("option", { value: n, selected: n === CURRENT.compName ? "" : null }, c.latest ? `${n}（${c.latest.date}）` : `${n}（未传数据）`));
  }
  sel.value = CURRENT.compName;
  const compName = CURRENT.compName;
  const comp = State.competitors[compName];
  if (!comp || !comp.latest) {
    clearCurrentDerived();
    host.append(
      el("div", { class: "row-bar" }, el("label", {}, "对比竞品："), sel),
      el("div", { class: "card" }, `「${compName}」还没有数据——到「数据管理」上传它的第一期价格表。`),
    );
    return;
  }
  const result = computeFor(compName);
  if (!result) {
    clearCurrentDerived();
    host.append(el("div", { class: "row-bar" }, el("label", {}, "对比竞品："), sel), el("div", { class: "card" }, "暂无可用快照"));
    return;
  }
  const { rows, matrix, evidence } = result;
  CURRENT.rows = rows;
  CURRENT.stats = result.stats;
  CURRENT.matrix = matrix;
  CURRENT.evidence = evidence;
  const compRows = comp.latest.rows || [];
  const oursSkus = State.ours.skus;
  const q = comp.latest;
  const dataIncomplete = q.qualityStatus !== "success" || !!q.incomplete;
  const priceWord = evidence.anyCouponUnknown ? "挂牌差" : "价差";
  const compPriceWord = evidence.anyCouponUnknown ? "竞品挂牌参考价（券后未知）" : "竞品券后价";

  host.append(el("div", { class: "row-bar" },
    el("label", {}, "对比竞品："), sel,
    el("span", { class: "muted" }, `竞品文件：${q.fileName || "—"} · ${q.date} · ${snapshotRows(q).length} 行 · ${qualityLabel(q.qualityStatus)}`),
  ));
  host.append(el("div", { class: "alert gray" }, `ℹ 真实观察日分布：鲜采 ${evidence.observed.freshCount} / 历史回补或复用 ${evidence.observed.seededCount}${evidence.observed.min ? ` · ${evidence.observed.min}${evidence.observed.max !== evidence.observed.min ? " ~ " + evidence.observed.max : ""}` : ""}；价格口径：${compPriceWord}。`));

  // ---------- 头版总评：与总览/明细同一 compareAll 母体 ----------
  const byModel = new Map();
  for (const r of rows) {
    if (!byModel.has(r.model)) byModel.set(r.model, []);
    byModel.get(r.model).push(r);
  }
  const modelStats = [];
  for (const mdl of POSTURE_MODEL_ORDER) {
    const rs = byModel.get(mdl) || [];
    if (!rs.length) { modelStats.push({ model: mdl, n: 0, neg: 0, zero: 0, pos: 0, avg: null, mn: null, mx: null }); continue; }
    const diffs = rs.map(r => r.diff);
    modelStats.push({
      model: mdl, n: rs.length,
      neg: diffs.filter(d => d < 0).length,
      zero: diffs.filter(d => d === 0).length,
      pos: diffs.filter(d => d > 0).length,
      avg: mean(diffs), mn: Math.min(...diffs), mx: Math.max(...diffs),
    });
  }
  const qualified = modelStats.filter(x => x.n >= 8);
  const winModels = qualified.filter(x => x.avg < -50).length;
  const closeModels = qualified.filter(x => x.avg >= -50 && x.avg <= 100).length;
  const loseModels = qualified.filter(x => x.avg > 100).length;
  const watchModels = modelStats.filter(x => x.n > 0 && x.n < 8).length;
  const verdictInfo = decidePostureVerdict(rows, evidence, winModels, loseModels);
  const canConclude = verdictInfo.canConclude;
  const verdict = verdictInfo.verdict;
  const verdictSub = verdictInfo.sub;
  const bestS = qualified.length ? qualified.reduce((a, b) => b.avg < a.avg ? b : a) : null;
  const worstS = qualified.length ? qualified.reduce((a, b) => b.avg > a.avg ? b : a) : null;
  host.append(el("div", { class: "posture-hero" },
    el("h2", {}, `${compName}竞争态势 · ${q.date}`),
    el("p", { html: `<b>总评：${verdict}。</b>${verdictSub}。${POSTURE_MODEL_ORDER.length} 机型中 ${winModels} 个领先参考、${closeModels} 个贴身、${loseModels} 个落后参考${watchModels ? `、${watchModels} 个小样本观察中` : ""}。独立可比规格 <b>${evidence.independentSamples}</b> 个（比较行 ${rows.length}）。` }),
    el("p", { html: canConclude && bestS && worstS ? `最大王牌参考：<b>${POSTURE_SHORT[bestS.model]} 平均${fmtDiff(bestS.avg)}（n=${bestS.n}）</b>；最大短板参考：<b>${POSTURE_SHORT[worstS.model]} 平均${fmtDiff(worstS.avg)}（n=${worstS.n}）</b>。` : "最大王牌/最大短板：样本或券口径不足，不输出。" }),
  ));

  // ---------- 热力图 ----------
  const normalCompRows = compRows.filter(c => !isPremiumColor(c.color) && !isPremiumColor(compColorToOurs(c.model, c.color)));
  const compAnyCond = (model, st) => {
    const arr = normalCompRows.filter(c => c.model === model && c.storage === st && normalizeCondBase(c.cond) && !c.condUnknown);
    if (!arr.length) return null;
    const best = arr.reduce((m, x) => x.final < m.final ? x : m, arr[0]);
    return { price: best.final, cond: normalizeCondBase(best.cond), rows: arr.length, unknown: arr.some(rowCouponUnknown) };
  };
  const oursAnyCond = (model, st) => {
    const arr = oursSkus.filter(o => o.model === model && o.storage === st && !isPremiumColor(o.color));
    if (!arr.length) return null;
    const best = arr.reduce((m, x) => x.final < m.final ? x : m, arr[0]);
    return { price: best.final, cond: normalizeCondBase(best.cond), rows: arr.length };
  };
  const storages = ["128G", "256G", "512G", "1TB", "2TB"];
  const heatRows = [];
  function uncertainCell(text = "未采到 / 数据不完整") {
    return `<td class="empty"><div class="cv">${text}</div><div class="cp">不可推定无货</div></td>`;
  }
  for (const m of POSTURE_MODEL_ORDER) {
    const cells = [];
    for (const st of storages) {
      const cell = matrix.find(x => x.model === m && x.storage === st && x.cond === "95新");
      const compAny = compAnyCond(m, st);
      const oursAny = oursAnyCond(m, st);
      if (cell && cell.coverage === "both") {
        const d = cell.diff;
        const basis = cell.couponUnknown ? "挂牌差" : "规格均值差";
        cells.push(`<td style="background:${postureDiffBg(d)}"><div class="cd" style="color:${postureDiffColor(d)}">${fmtDiff(d)}</div><div class="cp">${basis} · 我方¥${cell.ourMean} vs 竞对¥${cell.compMean}</div><div class="cp">${cell.compBatteries.join("/") || "无电池信息"}</div></td>`);
        continue;
      }
      if (cell && (cell.coverage === "ours_uncertain" || cell.coverage === "unknown")) { cells.push(uncertainCell()); continue; }
      if (compAny && oursAny) {
        // 双方都有有效记录但不是同成色同档：只做异成色参考，不给红绿主推结论。
        const d = oursAny.price - compAny.price;
        const basis = compAny.unknown ? "异成色挂牌参考" : "异成色参考";
        cells.push(`<td class="empty"><div class="cd" style="color:var(--muted)">${fmtDiff(d)}</div><div class="cp">${basis}</div><div class="cp">${oursAny.cond}¥${oursAny.price} vs ${compAny.cond}¥${compAny.price}</div></td>`);
      } else if (!compAny && oursAny) {
        cells.push(dataIncomplete ? uncertainCell() : `<td class="whitespace"><div class="cv">竞对未覆盖</div><div class="cp">我方¥${oursAny.price}（仅完整采集可判）</div></td>`);
      } else if (compAny && !oursAny) {
        cells.push(dataIncomplete ? uncertainCell() : `<td class="dangerzone"><div class="cv">我方未覆盖</div><div class="cp">竞对${compAny.cond}¥${compAny.price}（仅完整采集可判）</div></td>`);
      } else {
        cells.push('<td class="empty">—</td>');
      }
    }
    heatRows.push(`<tr><td class="mh">${POSTURE_SHORT[m]}</td>${cells.join("")}</tr>`);
  }
  host.append(el("div", { class: "card" },
    el("div", { class: "pt-title" }, "机型 × 容量 价差热力图", el("span", { class: "pt-sub" }, `95新主力规格 · 同机型+容量+成色的两侧正常色规格均值对比 · 负（绿）= 我方${priceWord}更低`)),
    el("div", { html: `<table class="heat"><tr><th></th>${storages.map(x => `<th>${x}</th>`).join("")}</tr>${heatRows.join("")}</table>` }),
    el("div", { class: "note" }, `空格 = 双方都没有有效同档记录。「异成色参考」不参与同档红绿胜负；源数据为 partial/failed/incomplete 时显示「未采到/数据不完整」，绝不把采集缺失解释为竞对无货或我方独占。` ),
  ));

  // ---------- 胜负全景 ----------
  const bars = modelStats.filter(x => x.n).map(x => {
    const negPct = x.n ? x.neg / x.n * 100 : 0, zeroPct = x.n ? x.zero / x.n * 100 : 0, posPct = x.n ? x.pos / x.n * 100 : 0;
    const cls = x.avg < -50 ? "good" : x.avg <= 0 ? "ok" : x.avg <= 100 ? "warn" : "bad";
    return `<div class="vrow"><div class="vm">${POSTURE_SHORT[x.model]}</div><div class="vbar"><div class="vneg" style="width:${negPct}%"></div><div class="vzero" style="width:${zeroPct}%"></div><div class="vpos" style="width:${posPct}%"></div></div><div class="vn ${cls}">${fmtDiff(x.avg)}<span class="vsub">${x.neg}胜/${x.pos}负 n=${x.n}</span></div></div>`;
  });
  const hasBatteryData = compRows.some(c => c.battery && !isPremiumColor(c.color));
  host.append(el("div", { class: "card" },
    el("div", { class: "pt-title" }, `${POSTURE_MODEL_ORDER.length} 机型胜负全景`, el("span", { class: "pt-sub" }, `真实口径：同机型+容量+成色，两侧正常色均值对比${hasBatteryData ? "；严格多电池档才按电池档对齐，单档/无电池只作降级参考" : "；该竞品未标注电池档位"}`)),
    el("div", { html: bars.join("") }),
  ));

  // ---------- 主推建议 ----------
  const pushCards = [];
  if (!canConclude) {
    pushCards.push({ medal: "ℹ", title: "不作主推 / 调价依据", tag: evidence.anyCouponUnknown ? "挂牌参考（券后未知）" : "样本不足", desc: evidence.anyCouponUnknown ? "该竞品存在券后未知价，只能比较挂牌参考差，严禁输出确定性主推、全胜或调价结论。" : evidence.reason || "样本覆盖不足。", cls: "ok" });
  } else {
    const crush = modelStats.filter(x => x.n >= 8 && x.neg === x.n && x.n > 0);
    for (const x of crush) pushCards.push({ medal: "🥇", title: POSTURE_SHORT[x.model] + " 全系", tag: "全胜参考", desc: `${x.n}/${x.n} 个独立样本均为我方更低，平均低 ¥${Math.abs(Math.round(x.avg))}。`, cls: "good" });
    const strong = modelStats.filter(x => x.n >= 8 && x.avg < -150 && x.pos > 0 && !crush.includes(x));
    for (const x of strong) pushCards.push({ medal: "🥈", title: POSTURE_SHORT[x.model], tag: "优势参考", desc: `平均低 ¥${Math.abs(Math.round(x.avg))}，${x.neg}胜/${x.pos}负，仍需看局部负差。`, cls: "good" });
    const close = modelStats.filter(x => x.n >= 8 && x.avg >= -50 && x.avg <= 100 && !crush.includes(x) && !strong.includes(x));
    if (close.length) pushCards.push({ medal: "⚔️", title: close.map(x => POSTURE_SHORT[x.model]).join(" / "), tag: "贴身缠斗", desc: "胜负参半的足样本机型，适合逐格看明细而不是整体调价。", cls: "ok" });
    if (!pushCards.length) pushCards.push({ medal: "ℹ", title: "暂无明确主推机型", tag: "观察", desc: "没有满足满 8 个独立样本且方向明确的机型。", cls: "ok" });
  }
  host.append(el("div", { class: "card" },
    el("div", { class: "pt-title" }, "主推建议", el("span", { class: "pt-sub" }, `基于 ${q.date} ${compName} ${evidence.anyCouponUnknown ? "挂牌参考价（券后未知）" : "券后价"}生成`)),
    el("div", { html: `<div class="pushgrid">${pushCards.map(c => `<div class="push ${c.cls}"><div class="pm">${c.medal}</div><div class="pt">${c.title}</div><div class="ptag">${c.tag}</div><div class="pd">${c.desc}</div></div>`).join("")}</div>` }),
  ));

  // ---------- 警戒清单 ----------
  const warns = [];
  if (canConclude) {
    const sysLose = modelStats.filter(x => x.n >= 8 && x.pos === x.n && x.n > 0 && x.avg > 100);
    for (const x of sysLose) warns.push({ title: x.model, diff: fmtDiff(x.avg), tag: "系统性落后参考", desc: `${x.n}/${x.n} 个独立样本均为我方更高，建议复查定价或货况。` });
    const smallLose = modelStats.filter(x => x.n > 0 && x.n < 8 && x.avg > 100);
    if (smallLose.length) warns.push({ title: "小样本落后", diff: "观察中", tag: "样本不足，不妄动", desc: smallLose.map(x => `${POSTURE_SHORT[x.model]}（${x.n}对 ${fmtDiff(x.avg)}）`).join("、") + "。样本不足，不据此调价。" });
    const partial = modelStats.filter(x => x.n >= 8 && x.pos > 0 && x.neg > 0 && x.mx >= 150);
    for (const x of partial) warns.push({ title: `${x.model} 部分规格`, diff: `峰值 ${fmtDiff(x.mx)}`, tag: "局部失守参考", desc: `同机型 ${x.neg}胜${x.pos}负，建议逐格看明细，不要整体动价。` });
  } else {
    warns.push({ title: "结论保护", diff: "—", tag: evidence.anyCouponUnknown ? "券后未知" : "样本不足", desc: "当前快照不满足确定性警戒结论条件，仅展示事实分布。" });
  }
  if (warns.length) {
    host.append(el("div", { class: "card" },
      el("div", { class: "pt-title" }, "警戒清单", el("span", { class: "pt-sub" }, "只基于足样本且券口径明确的数据")),
      el("div", { html: warns.map(w => `<div class="wrow"><div class="wt">${w.title}</div><div class="wd2">${w.diff}</div><div class="wtg">${w.tag}</div><div class="wdesc">${w.desc}</div></div>`).join("") }),
    ));
  }

  // ---------- 覆盖版图：partial/failed 时不可推定缺货/独占 ----------
  const coverageKeys = new Map();
  for (const m0 of matrix) {
    const key = m0.model + "|" + m0.storage;
    if (!coverageKeys.has(key)) coverageKeys.set(key, { model: m0.model, storage: m0.storage, ours: false, comp: false, uncertain: false });
    const g = coverageKeys.get(key);
    if (m0.ourN) g.ours = true;
    if (m0.compN) g.comp = true;
    if (m0.compUnknownOnly || m0.coverage === "unknown" || m0.coverage === "ours_uncertain") g.uncertain = true;
  }
  const gapList = [...coverageKeys.values()];
  const bothN = gapList.filter(g => g.comp && g.ours).length;
  const uncertainN = dataIncomplete ? gapList.filter(g => (g.ours && !g.comp) || (g.comp && !g.ours) || g.uncertain).length : 0;
  const oursOnlyN = !dataIncomplete ? gapList.filter(g => !g.comp && g.ours).length : 0;
  const compOnlyN = !dataIncomplete ? gapList.filter(g => g.comp && !g.ours).length : 0;
  host.append(el("div", { class: "card" },
    el("div", { class: "pt-title" }, "规格覆盖版图", el("span", { class: "pt-sub" }, `机型×容量 共 ${gapList.length} 格 · ${dataIncomplete ? "源数据不完整，覆盖缺失不可推定为无货/独占" : "完整采集下按任意成色有货计覆盖"}`)),
    el("div", { html: `<div class="covrow">
      <div class="covstat"><div class="bignum">${bothN}</div><div class="biglabel">交锋格<br><span class="mut">双方同场竞技</span></div></div>
      <div class="covstat"><div class="bignum ${dataIncomplete ? "" : "green"}">${dataIncomplete ? uncertainN : oursOnlyN}</div><div class="biglabel">${dataIncomplete ? "覆盖未知格" : "竞对未覆盖格"}<br><span class="mut">${dataIncomplete ? "未采到/不完整，不可推定" : "仅完整采集可判"}</span></div></div>
      <div class="covstat"><div class="bignum ${dataIncomplete ? "" : "red"}">${dataIncomplete ? "—" : compOnlyN}</div><div class="biglabel">${dataIncomplete ? "空缺不可判" : "我方未覆盖格"}<br><span class="mut">${dataIncomplete ? "源不完整" : "仅完整采集可判"}</span></div></div>
    </div>` }),
  ));

  // ---------- 电池口径 ----------
  if (!hasBatteryData) {
    host.append(el("div", { class: "card" },
      el("div", { class: "pt-title" }, "竞对电池档位分布", el("span", { class: "pt-sub" }, "该竞品价格表未标注电池档位")),
      el("div", { class: "muted" }, "— 无电池信息统一按 no_battery_ref 降级参考，独立样本不虚增。"),
    ));
  } else {
    const battDist = new Map();
    for (const c of normalCompRows) {
      if (!normalizeCondBase(c.cond) || c.condUnknown) continue;
      if (!battDist.has(c.model)) battDist.set(c.model, new Map());
      const bd = battDist.get(c.model);
      const b = canonicalBatteryLabel(c.battery) || "无标注";
      bd.set(b, (bd.get(b) || 0) + 1);
    }
    const battRows = [];
    for (const m of POSTURE_MODEL_ORDER) {
      const bd = battDist.get(m);
      if (!bd) continue;
      const parts = [...bd.entries()].map(([b, n]) => `${b}×${n}`).join(" · ");
      battRows.push(`<tr><td class="mh">${POSTURE_SHORT[m]}</td><td>${parts}</td></tr>`);
    }
    const strictN = rows.filter(r => r.batteryMatchLevel === "strict").length;
    const singleN = rows.filter(r => r.batteryMatchLevel === "single_bucket_ref").length;
    const noN = rows.filter(r => r.batteryMatchLevel === "no_battery_ref").length;
    host.append(el("div", { class: "card" },
      el("div", { class: "pt-title" }, "竞对电池档位分布", el("span", { class: "pt-sub" }, `匹配等级：strict ${strictN} / single_bucket_ref ${singleN} / no_battery_ref ${noN}`)),
      el("div", { html: `<table class="heat">${battRows.join("")}</table>` }),
      el("div", { class: "note" }, "strict 只在我方普通/90+ 与竞品多电池档真实对齐时成立；竞品仅一个电池档或无电池信息时只计一个降级参考样本，明细表会展示双方电池口径与真实观察日。"),
    ));
  }
}

// ---------------- 说明页 ----------------
function renderHelp() {
  $("#tab-help").innerHTML = `
  <div class="card">
    <h4>这个工作台怎么用</h4>
    <ol style="line-height:1.9;padding-left:20px">
      <li><b>平时什么也不用做</b>——打开「总览」就是最新对比结果。</li>
      <li><b>每天统计完竞品价格</b>：到「数据管理」→ 对应竞品卡片 → 上传当天的 xlsx，自动替换为最新一期（旧的进历史）。</li>
      <li><b>我方价格变了</b>：上传新的抖店 productExport 表即替换基线；不变就不用管。</li>
      <li><b>来了新竞品</b>：数据管理 → 新增竞品，填名称、传表格。</li>
      <li><b>要发报告/留档</b>：明细页右上角「复制 Markdown 报告」直接粘贴到飞书/微信，或「导出 CSV」。</li>
    </ol>
    <h4>口径说明（重要）</h4>
    <ul style="line-height:1.9;padding-left:20px">
      <li>我方券后价 = 挂牌价 − Excel 第 4 列优惠券；券列缺失或非数值才回退系列固定券额并显式标记。</li>
      <li>价差 = 我方券后价 − 竞品价格。券口径明确时是竞品券后价；券后未知时统一标注为「挂牌参考价（券后未知）」，不作主推/调价依据。<b>负数（绿）= 我方口径值更低</b>。</li>
      <li>同档比较口径是「同机型+容量+成色，两侧正常色均值」；白色/银色/星光等溢价色与随机色两侧同时剔除。</li>
      <li>电池只有竞品真实多档时才 strict 对齐；竞品单电池档或无电池信息只作 single_bucket_ref / no_battery_ref 降级参考，明细和导出会显示双方电池口径。</li>
      <li>源数据 partial / failed / incomplete 时，缺记录只表示「未采到/数据不完整」，不能推定竞对无货或我方独占。</li>
      <li>竞品「随机颜色/不挑颜色」SKU 不参与比价。</li>
      <li>颜色映射：紫→暗紫色、黑(14系)→深空黑色、黑色(15/16系)→黑色钛金属、原色→原色钛金属、沙漠金→沙漠色钛金属。</li>
    </ul>
    <h4>数据存在哪</h4>
    <ul style="line-height:1.9;padding-left:20px">
      <li>所有数据保存在<b>当前浏览器</b>里（IndexedDB），清浏览器数据会丢——定期到数据管理「导出快照」备份。</li>
      <li>内嵌基线随加密 bundle 自动加载；数据管理页会显示我方价表真实业务日期、竞品期次、源质量和观察日分布。</li>
    </ul>
    <h4>知识库同步（可选）</h4>
    <ul style="line-height:1.9;padding-left:20px">
      <li>到「数据管理」④ 填入 webhook 地址 + GitHub 同步令牌（找管理员要），之后每次上传表格都会<b>自动加密同步</b>进知识库（ruigou-ops/bijia），手机/电脑随时能查历史报告和原始表。</li>
      <li>数据用工作台口令派生的密钥做 AES-256 加密后才上传，公开仓库里也读不出价格。</li>
      <li>令牌和 webhook 只存在本机浏览器，不会进仓库；换电脑需要重新填一次。</li>
    </ul>
  </div>`;
}

// ---------------- 工具 ----------------
function toast(msg, isErr) {
  const t = el("div", { class: "toast" + (isErr ? " err" : "") }, msg);
  document.body.append(t);
  setTimeout(() => t.classList.add("show"), 10);
  setTimeout(() => { t.classList.remove("show"); setTimeout(() => t.remove(), 400); }, 3600);
}

function switchTab(name) {
  document.querySelectorAll(".tab-btn").forEach(b => b.classList.toggle("active", b.dataset.tab === name));
  document.querySelectorAll(".tab-pane").forEach(p => p.style.display = p.id === "tab-" + name ? "" : "none");
}

function renderAll() {
  renderOverview();
  renderDetail();
  renderData();
  renderPosture();
}

// ---------------- 启动 ----------------
(async function main() {
  document.querySelectorAll(".tab-btn").forEach(b => b.addEventListener("click", () => switchTab(b.dataset.tab)));
  const key = await unlockFlow();
  await State.load(key);
  renderAll();
  renderHelp();
})();
