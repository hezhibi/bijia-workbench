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
const COND_ORDER = {"90新":0,"95新":1,"98新":2,"99新":3,"准新":4};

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
    if (bm && bm[2]) { cond = bm[1]; battery = `原电${bm[2]}%以上`; }
    else {
      const cm = condRaw.match(/^(\d+新|准新)/);
      if (cm) cond = cm[1];
    }
    const model = canonModel(String(name));
    if (!model) { errors.push(`第${i+1}行型号未识别: ${String(name).slice(0,40)}`); continue; }
    if (!color || !storage || !cond) { errors.push(`第${i+1}行规格解析失败`); continue; }
    const coupon = couponFor(model);
    out.push({ model, color, storage, cond, battery, price, coupon, final: price - coupon, name: String(name) });
  }
  return { skus: out, errors };
}

// ---------------- 竞品表解析（鹅创格式：分块手工表） ----------------
function parseSpecLabel(label) {
  const m = String(label).match(/^\s*(1TB|512G|256G|128G)\s+(\d+)成?新(换电100%|原装电池(.+))?\s*$/);
  if (!m) return null;
  const storage = m[1], cond = m[2] === "9" ? "90新" : m[2] + "新";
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
  if (!b) return 2000;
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
        out.push({
          model, color: String(color).trim(), storage: parsed.storage, cond: parsed.cond,
          battery: parsed.battery, daily,
          final: (typeof couponP === "number" && !isNaN(couponP)) ? couponP : daily,
          hasCouponCol: (typeof couponP === "number" && !isNaN(couponP)),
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

function compareAll(oursSkus, compRows) {
  // 1) 我方按规格聚合（电池档参与分组 —— 电池档对齐规则不变）
  const oGroups = new Map(); // key: model|storage|cond|battTier → rows
  for (const o of oursSkus) {
    if (isPremiumColor(o.color)) continue; // 溢价色/随机色剔除
    const ourHi = o.battery && /9\d%/.test(o.battery);
    const tier = ourHi ? "hi" : "lo";
    const key = [o.model, o.storage, o.cond, tier].join("|");
    if (!oGroups.has(key)) oGroups.set(key, []);
    oGroups.get(key).push(o);
  }
  // 2) 竞对按规格+电池档聚合（颜色映射到我们的命名后聚合，溢价色剔除）
  const cGroups = new Map(); // key: model|storage|cond|rankKey → rows
  for (const c of compRows) {
    if (isPremiumColor(c.color) || isPremiumColor(compColorToOurs(c.model, c.color))) continue;
    const key = [c.model, c.storage, c.cond].join("|");
    if (!cGroups.has(key)) cGroups.set(key, []);
    cGroups.get(key).push(c);
  }
  // 竞对每个规格内按电池档分桶，桶内取正常色均值
  const compBySpecBatt = new Map(); // key model|storage|cond → sorted bucket array [{rank, meanFinal, meanDaily, battery, n, couponMean}]
  for (const [key, rows2] of cGroups) {
    const buckets = new Map();
    for (const c of rows2) {
      const rk = battRank(c.battery);
      if (!buckets.has(rk)) buckets.set(rk, []);
      buckets.get(rk).push(c);
    }
    const arr = [...buckets.entries()].map(([rank, rs]) => ({
      rank,
      meanFinal: Math.round(mean(rs.map(r => r.final))),
      meanDaily: Math.round(mean(rs.map(r => r.daily ?? r.final))),
      couponMean: Math.round(mean(rs.map(r => r.coupon || 0))),
      battery: rs[0].battery || "",
      n: rs.length,
    })).sort((a, b) => a.rank - b.rank);
    compBySpecBatt.set(key, arr);
  }
  // 3) 生成规格行
  const rows = [];
  for (const [key, os] of oGroups) {
    const [model, storage, cond, tier] = key.split("|");
    const specKey = [model, storage, cond].join("|");
    const buckets = compBySpecBatt.get(specKey);
    if (!buckets || !buckets.length) continue;
    const ourHi = tier === "hi";
    const base = ourHi ? buckets[buckets.length - 1] : buckets[0];
    const ourMean = Math.round(mean(os.map(o => o.final)));
    const ourPriceMean = Math.round(mean(os.map(o => o.price ?? o.final)));
    const rec = {
      model, storage, cond,
      color: "正常色均值", // 口径标记 —— 消费端展示用
      colors: [...new Set(os.map(o => o.color))], // 参与均值的我方颜色（诊断用）
      ourPrice: ourPriceMean, coupon: Math.round(mean(os.map(o => o.coupon || 0))),
      ourFinal: ourMean, ourBattery: os[0].battery || "",
      ourN: os.length,
      compBattery: base.battery, compDaily: base.meanDaily, compFinal: base.meanFinal,
      diff: ourMean - base.meanFinal,
      compHasCouponCol: base.couponMean > 0, compCoupon: base.couponMean,
      compN: base.n,
    };
    // 另一档对照（竞对多电池档时）
    const other = ourHi ? buckets[0] : buckets[buckets.length - 1];
    if (buckets.length > 1 && other !== base) {
      rec.compFinalT2 = other.meanFinal;
      rec.compBattT2 = other.battery;
      rec.diffT2 = ourMean - other.meanFinal;
    }
    rows.push(rec);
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
  for (const mdl of MODEL_ORDER) {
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
  // 已缓存 key 直接用
  const cached = localStorage.getItem("bijia.key");
  if (cached) {
    try { return await Crypto0.importKey(cached); } catch (e) { localStorage.removeItem("bijia.key"); }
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
    // 我方基线：内嵌较新则用内嵌（自动管道每日更新）；本地上传覆盖版较新则保留覆盖版
    const embeddedOurs = { skus: bundle.ours.skus, exportedAt: bundle.ours.exportedAt, fileName: bundle.ours.fileName };
    if (oursOv && String(oursOv.exportedAt) >= String(embeddedOurs.exportedAt)) {
      this.ours = oursOv; this.oursIsOverride = true;
    } else {
      this.ours = embeddedOurs; this.oursIsOverride = false;
    }
    // 竞品：按竞对逐个比较内嵌与本地日期，谁新用谁；history 取并集去重
    const embedded = bundle.competitors || {};
    const local = comps || {};
    const merged = {};
    for (const name of new Set([...Object.keys(embedded), ...Object.keys(local)])) {
      const e = embedded[name], l = local[name];
      if (e && !l) { merged[name] = e; continue; }
      if (l && !e) { merged[name] = l; continue; }
      const eDate = e.latest?.date || "";
      const lDate = l.latest?.date || "";
      const newer = eDate >= lDate ? e : l;
      const older = eDate >= lDate ? l : e;
      // 合并历史：两边 history + 败方的 latest（若不在胜方 history/latest 里）按日期去重
      const seen = new Set();
      const hist = [];
      const pushHist = h => {
        if (!h || !h.date) return;
        const k = h.date + "|" + (h.rows ? h.rows.length : 0);
        if (seen.has(k)) return;
        seen.add(k); hist.push(h);
      };
      for (const h of (newer.history || [])) pushHist(h);
      for (const h of (older.history || [])) pushHist(h);
      if (older.latest && older.latest.date && older.latest.date !== newer.latest?.date) pushHist(older.latest);
      hist.sort((a, b) => String(a.date) < String(b.date) ? -1 : 1);
      merged[name] = { ...newer, history: hist };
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

function guessCompDate(fileName, rows) {
  // 从文件名猜日期：12.08 / 1208 / 12-08 / 2026-12-08
  const m = String(fileName).match(/(\d{1,2})[.\-_](\d{1,2})/);
  if (m) {
    const mm = m[1].padStart(2, "0"), dd = m[2].padStart(2, "0");
    const year = new Date().getFullYear();
    return `${year}-${mm}-${dd}`;
  }
  return todayStr();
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

function computeFor(compName) {
  const comp = State.competitors[compName];
  if (!comp || !comp.latest) return null;
  const rows = compareAll(State.ours.skus, comp.latest.rows);
  const stats = summarize(rows);
  return { rows, stats, comp };
}

function renderOverview() {
  const host = $("#tab-overview");
  host.innerHTML = "";
  // 默认主竞品「鹅创」排最前，特价福利机等次级竞品在后
  const compNames = competitorNamesSorted();
  if (!compNames.length) {
    host.append(el("div", { class: "card" }, "还没有竞品数据，请到「数据管理」上传竞品表格。"));
    return;
  }
  // 竞品选择
  const sel = el("select", { id: "compSel", onchange: e => { CURRENT.compName = e.target.value; renderAll(); } });
  for (const n of compNames) {
    const c = State.competitors[n];
    sel.append(el("option", { value: n, selected: n === CURRENT.compName ? "" : null }, c.latest ? `${n}（${c.latest.date}）` : `${n}（未传数据）`));
  }
  if (!CURRENT.compName || !State.competitors[CURRENT.compName]) CURRENT.compName = compNames[0];
  sel.value = CURRENT.compName;

  const result = computeFor(CURRENT.compName);
  if (!result) {
    host.append(el("div", { class: "row-bar" }, sel), el("div", { class: "card" }, `「${CURRENT.compName}」还没有数据——到「数据管理」上传它的第一期价格表。`));
    return;
  }
  const { rows, stats, comp } = result;
  CURRENT.rows = rows; CURRENT.stats = stats;

  const totalN = stats.reduce((a, s) => a + s.n, 0);
  const totalNeg = stats.reduce((a, s) => a + s.neg, 0);
  const totalZero = stats.reduce((a, s) => a + s.zero, 0);
  const totalPos = stats.reduce((a, s) => a + s.pos, 0);
  const worst = stats.length ? stats.reduce((a, b) => a.avg > b.avg ? a : b) : null;
  const best = stats.length ? stats.reduce((a, b) => a.avg < b.avg ? a : b) : null;

  // KPI
  const kpi = el("div", { class: "kpi-row" },
    kpiCard("可比 SKU", totalN, `${comp.latest.date} 数据`),
    kpiCard("我方更便宜", totalNeg, `占 ${(totalNeg/totalN*100).toFixed(0)}%`, "green"),
    kpiCard("持平", totalZero, `占 ${(totalZero/totalN*100).toFixed(0)}%`, "gray"),
    kpiCard("我方更贵", totalPos, `占 ${(totalPos/totalN*100).toFixed(0)}%`, totalPos > totalNeg ? "red" : "gray"),
  );
  host.append(
    el("div", { class: "row-bar" },
      el("label", {}, "对比竞品："), sel,
      el("span", { class: "muted" }, `竞品文件：${comp.latest.fileName || "—"} · 我方基线：${State.ours.exportedAt}${State.oursIsOverride ? "（已上传新版）" : "（内嵌）"}`),
    ),
    kpi,
  );

  if (worst) {
    host.append(el("div", { class: "alert red" }, `⚠ 最大短板：${SHORT[worst.model]} 平均比 ${CURRENT.compName} 贵 ${Math.round(worst.avg)} 元（范围 ${worst.mn >= 0 ? "+" : ""}${Math.round(worst.mn)} ~ +${Math.round(worst.mx)}），${worst.pos}/${worst.n} 个 SKU 处于劣势。`));
  }
  if (best) {
    host.append(el("div", { class: "alert green" }, `✓ 最强优势：${SHORT[best.model]} 平均便宜 ${Math.abs(Math.round(best.avg))} 元，${best.neg}/${best.n} 个 SKU 占优。`));
  }

  // 图1：平均价差条形
  host.append(el("h3", {}, "各型号平均价差（我方券后价 − 竞品券后价）"));
  host.append(el("div", { class: "card" }, divergingChart(stats), el("div", { class: "note" }, "负数（绿）= 我方更便宜。14/15 系列竞品为换电 100% 机芯；16 系列取竞品最低电池档对比。")));

  // 图2：胜负分布
  host.append(el("h3", {}, "胜负分布（按 SKU 计数）"));
  host.append(el("div", { class: "card" }, winlossBars(stats)));

  // 矩阵
  host.append(el("h3", {}, "容量 × 成色 平均价差矩阵（元）"));
  host.append(el("div", { class: "card" }, matrixTable(rows)));

  // 电池档提示
  const note16 = rows.some(r => r.compFinalT2);
  if (note16) {
    const t2rows = rows.filter(r => r.diffT2 !== undefined);
    const avgT2 = t2rows.reduce((a, r) => a + r.diffT2, 0) / t2rows.length;
    host.append(el("div", { class: "note", style: "margin-top:10px" }, `提示：若对比竞品 16 系列最高电池档（90%+），价差平均 ${fmtDiff(avgT2)} 元——明细表中可逐行查看「对高档电池价差」。`));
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
  for (const mdl of MODEL_ORDER) {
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

  // 筛选器
  const models = [...new Set(rows.map(r => r.model))];
  const storages = [...new Set(rows.map(r => r.storage))].sort((a, b) => (ST_ORDER[a] ?? 9) - (ST_ORDER[b] ?? 9));
  const conds = [...new Set(rows.map(r => r.cond))].sort((a, b) => (COND_ORDER[a] ?? 9) - (COND_ORDER[b] ?? 9));
  const fModel = el("select", {}, el("option", { value: "" }, "全部型号"), ...models.map(m => el("option", { value: m }, SHORT[m] || m)));
  const fSt = el("select", {}, el("option", { value: "" }, "全部容量"), ...storages.map(s => el("option", { value: s }, s)));
  const fCond = el("select", {}, el("option", { value: "" }, "全部成色"), ...conds.map(c => el("option", { value: c }, c)));
  const fSide = el("select", {},
    el("option", { value: "" }, "全部胜负"),
    el("option", { value: "pos" }, "🔴 我方更贵"),
    el("option", { value: "neg" }, "🟢 我方更便宜"),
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
      ...["型号","容量","成色","颜色","我方券后","竞品券后","价差","竞品电池","对高档电池价差"].map(h => el("th", {}, h))));
    for (const r of rs) {
      t.append(el("tr", {},
        el("td", {}, SHORT[r.model] || r.model),
        el("td", {}, r.storage),
        el("td", {}, r.cond),
        el("td", {}, r.color),
        el("td", { class: "num" }, fmtMoney(r.ourFinal)),
        el("td", { class: "num" }, fmtMoney(r.compFinal)),
        el("td", { class: "num " + (r.diff < 0 ? "g" : r.diff > 0 ? "r" : "z") }, fmtDiff(r.diff)),
        el("td", { class: "sm" }, r.compBattery + (r.compCoupon ? ` ·券¥${r.compCoupon / 100}` : "")),
        el("td", { class: "num sm " + (r.diffT2 === undefined ? "" : r.diffT2 < 0 ? "g" : r.diffT2 > 0 ? "r" : "z") }, r.diffT2 === undefined ? "—" : fmtDiff(r.diffT2)),
      ));
    }
    tableHost.append(el("div", { class: "muted", style: "margin:6px 0" }, `共 ${rs.length} 行`), t);
  };
  for (const f of [fModel, fSt, fCond, fSide]) f.addEventListener("change", redraw);
  redraw();

  const btnCsv = el("button", { class: "btn", onclick: () => exportCsv(rows) }, "导出 CSV");
  const btnMd = el("button", { class: "btn", onclick: () => exportMarkdown() }, "复制 Markdown 报告");
  host.append(
    el("div", { class: "row-bar wrap" }, fModel, fSt, fCond, fSide, el("span", { style: "flex:1" }), btnCsv, btnMd),
    tableHost,
  );
}

function exportCsv(rows) {
  const head = "型号,容量,成色,颜色,我方挂牌价,优惠券,我方券后价,竞品电池档,竞品日常价,竞品券后价,价差,竞品高档电池券后,对高档价差";
  const lines = rows.map(r => [r.model, r.storage, r.cond, r.color, r.ourPrice, r.coupon, r.ourFinal, r.compBattery, r.compDaily, r.compFinal, r.diff, r.compFinalT2 ?? "", r.diffT2 ?? ""].join(","));
  const blob = new Blob(["﻿" + head + "\n" + lines.join("\n")], { type: "text/csv" });
  const a = el("a", { href: URL.createObjectURL(blob), download: `比价明细_${CURRENT.compName}_${todayStr()}.csv` });
  a.click();
}

function exportMarkdown() {
  const compName = CURRENT.compName;
  const comp = State.competitors[compName];
  const lines = [];
  lines.push(`# 比价分析报告 · ${compName} · ${comp.latest.date}`);
  lines.push("");
  lines.push(`> 我方基线：${State.ours.exportedAt}（券后价=挂牌价−优惠券：14/15系−400，16系−600，17PM−600，17/17Pro不减）`);
  lines.push(`> 价差 = 我方券后价 − 竞品券后价；负数=我方更便宜`);
  lines.push("");
  lines.push(`| 型号 | 可比SKU | 我方便宜 | 持平 | 我方贵 | 平均价差 | 区间 |`);
  lines.push(`|---|---|---|---|---|---|---|`);
  for (const s of CURRENT.stats) {
    lines.push(`| ${s.model} | ${s.n} | ${s.neg} | ${s.zero} | ${s.pos} | ${fmtDiff(s.avg)} | ${fmtDiff(s.mn)}~${fmtDiff(s.mx)} |`);
  }
  lines.push("");
  lines.push(`## SKU 明细`);
  lines.push("");
  lines.push(`| 型号 | 容量 | 成色 | 颜色 | 我方券后 | 竞品券后 | 价差 | 竞品电池 |`);
  lines.push(`|---|---|---|---|---|---|---|---|`);
  const sorted = [...CURRENT.rows].sort((a, b) => modelRank(a.model) - modelRank(b.model) || b.diff - a.diff);
  for (const r of sorted) {
    lines.push(`| ${r.model} | ${r.storage} | ${r.cond} | ${r.color} | ${r.ourFinal} | ${r.compFinal} | ${fmtDiff(r.diff)} | ${r.compBattery} |`);
  }
  navigator.clipboard.writeText(lines.join("\n")).then(() => toast("Markdown 已复制到剪贴板"));
}

// ---------------- 数据管理 ----------------
function renderData() {
  const host = $("#tab-data");
  host.innerHTML = "";

  // 我方价格卡
  const oursCard = el("div", { class: "card" },
    el("h4", {}, "① 我方价格表（基线）"),
    el("div", { class: "muted" }, `当前版本：${State.ours.exportedAt} · ${State.ours.skus.length} 个 SKU · 来源：${State.ours.fileName}${State.oursIsOverride ? "（上传覆盖版）" : "（内嵌基线）"}`),
    el("div", { class: "muted", style: "margin:4px 0 10px" }, "价格不变时无需任何操作；有变动时上传新的抖店导出表即替换。"),
    uploadZone("ours", "上传我方价格表（productExport xlsx）", async file => {
      try {
        const rows2d = await readXlsx(file);
        const { skus, errors } = parseOursSheet(rows2d);
        if (skus.length < 50) { toast(`只解析到 ${skus.length} 个 SKU，疑似文件不对，未替换`, true); return; }
        State.ours = { skus, exportedAt: todayStr(), fileName: file.name };
        State.oursIsOverride = true;
        await State.saveOurs();
        toast(`已替换我方价格表：${skus.length} 个 SKU` + (errors.length ? `（${errors.length} 行跳过）` : ""));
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
          if (c.latest) (c.history = c.history || []).push(c.latest);
          c.latest = { date, fileName: file.name, rows, errors, warnings };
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
  const comp = State.competitors[compName];
  if (!comp || !comp.latest) return "";
  const lines = [];
  lines.push(`# 比价分析 · ${compName} · ${comp.latest.date}`);
  lines.push("");
  lines.push(`> 自动生成于比价工作台。我方基线：${State.ours.exportedAt}（${State.ours.fileName}）`);
  lines.push(`> 价差 = 我方券后价 − 竞品券后价；负数=我方更便宜。竞品文件：${comp.latest.fileName || "—"}`);
  lines.push("");
  lines.push(`| 型号 | 可比SKU | 我方便宜 | 持平 | 我方贵 | 平均价差 | 区间 |`);
  lines.push(`|---|---|---|---|---|---|---|`);
  for (const s of CURRENT.stats) {
    lines.push(`| ${s.model} | ${s.n} | ${s.neg} | ${s.zero} | ${s.pos} | ${fmtDiff(s.avg)} | ${fmtDiff(s.mn)}~${fmtDiff(s.mx)} |`);
  }
  lines.push("");
  lines.push("## SKU 明细");
  lines.push("");
  lines.push("| 型号 | 容量 | 成色 | 颜色 | 我方券后 | 竞品券后 | 价差 | 竞品电池 |");
  lines.push("|---|---|---|---|---|---|---|---|");
  const sorted = [...CURRENT.rows].sort((a, b) => modelRank(a.model) - modelRank(b.model) || (ST_ORDER[a.storage] ?? 9) - (ST_ORDER[b.storage] ?? 9) || (COND_ORDER[a.cond] ?? 9) - (COND_ORDER[b.cond] ?? 9) || b.diff - a.diff);
  for (const r of sorted) {
    lines.push(`| ${r.model} | ${r.storage} | ${r.cond} | ${r.color} | ${r.ourFinal} | ${r.compFinal} | ${fmtDiff(r.diff)} | ${r.compBattery} |`);
  }
  return lines.join("\n");
}

async function kbSync(payload) {
  const url = getKbWebhook();
  if (!url) return { skipped: true };
  try {
    const r = await fetch(url, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    });
    return { ok: r.ok, status: r.status };
  } catch (e) {
    return { ok: false, error: String(e) };
  }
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
  toast("正在同步到知识库…");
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
      oursBaseline: { exportedAt: State.ours.exportedAt, fileName: State.ours.fileName, skuCount: State.ours.skus.length },
      summaryMd: type === "competitor" ? buildSummaryMd(compName) : null,
      oursSkus: type === "ours" ? State.ours.skus : null,
      compRows: type === "competitor" ? State.competitors[compName].latest.rows : null,
      at: new Date().toISOString(),
    };
    const encPayload = await Crypto0.encryptJson(key, bundle);
    const inboxPath = `inbox/${date}-${encodeURIComponent(name)}-${safeBase}.json`;
    await ghPutFile(inboxPath, utf8ToB64(JSON.stringify(encPayload)), `bijia inbox: ${type} ${name} ${date}`);

    // 2. webhook 触发接收端立即处理（body 只是信号，不带数据；触发失败有半小时定时兜底）
    try {
      await fetch(getKbWebhook(), {
        method: "POST", headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ signal: "bijia-upload", type, competitor: compName, date, at: bundle.at }),
      });
    } catch (e) { /* 忽略，定时兜底会处理 */ }

    toast("✓ 已同步到知识库（加密传输）");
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

// 规格矩阵：机型×容量×成色 → 双方最低价/覆盖状态
function buildPostureMatrix(oursSkus, compRows) {
  const oursIdx = new Map(), compIdx = new Map();
  for (const o of oursSkus) {
    const k = [o.model, o.storage, o.cond].join("|");
    if (!oursIdx.has(k)) oursIdx.set(k, []);
    oursIdx.get(k).push(o);
  }
  for (const c of compRows) {
    if (isPremiumColor(c.color)) continue;
    const k = [c.model, c.storage, c.cond].join("|");
    if (!compIdx.has(k)) compIdx.set(k, []);
    compIdx.get(k).push(c);
  }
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
      // 竞对同规格多电池档时取最低档价（口径对齐 compareAll）
      const cheapest = arr => arr.reduce((m, x) => {
        const v = x.final;
        return v < m ? v : m;
      }, Infinity);
      const ourMin = oo.length ? Math.min(...oo.map(x => x.final)) : null;
      // 竞对：先按电池档排序取最低档里的最低价
      let compMin = null;
      if (cc.length) {
        const sortedCc = [...cc].sort((a, b) => battRank(a.battery) - battRank(b.battery));
        const lowestRank = battRank(sortedCc[0].battery);
        const lows = sortedCc.filter(c => battRank(c.battery) === lowestRank);
        compMin = Math.min(...lows.map(x => x.final));
      }
      matrix.push({
        model, storage: st, cond: cd,
        ourN: oo.length, compN: cc.length, ourMin, compMin,
        diff: (ourMin !== null && compMin !== null) ? ourMin - compMin : null,
        coverage: oo.length && cc.length ? "both" : (oo.length ? "ours_only" : "comp_only"),
      });
    }
  }
  return matrix;
}

function renderPosture() {
  const host = $("#tab-posture");
  if (!host) return;
  host.innerHTML = "";
  const compNames = competitorNamesSorted();
  if (!compNames.length) {
    host.append(el("div", { class: "card" }, "还没有竞品数据，请到「数据管理」上传竞品表格。"));
    return;
  }
  if (!CURRENT.compName || !State.competitors[CURRENT.compName]) CURRENT.compName = compNames[0];
  const sel = el("select", { id: "postureCompSel", onchange: e => { CURRENT.compName = e.target.value; renderAll(); } });
  for (const n of compNames) {
    const c = State.competitors[n];
    sel.append(el("option", { value: n, selected: n === CURRENT.compName ? "" : null }, c.latest ? `${n}（${c.latest.date}）` : `${n}（未传数据）`));
  }
  sel.value = CURRENT.compName;
  const compName = CURRENT.compName;
  const comp = State.competitors[compName];
  if (!comp || !comp.latest) {
    host.append(
      el("div", { class: "row-bar" }, el("label", {}, "对比竞品："), sel),
      el("div", { class: "card" }, `「${compName}」还没有数据——到「数据管理」上传它的第一期价格表。`),
    );
    return;
  }
  host.append(el("div", { class: "row-bar" },
    el("label", {}, "对比竞品："), sel,
    el("span", { class: "muted" }, `竞品文件：${comp.latest.fileName || "—"} · ${comp.latest.date} · ${comp.latest.rows.length} 行`),
  ));
  const compRows = comp.latest.rows;
  const oursSkus = State.ours.skus;
  const rows = compareAll(oursSkus, compRows);
  const matrix = buildPostureMatrix(oursSkus, compRows);
  const hasBatteryData = compRows.some(c => c.battery && !isPremiumColor(c.color));

  // ---------- 头版总评 ----------
  const byModel = new Map();
  for (const r of rows) {
    if (!byModel.has(r.model)) byModel.set(r.model, []);
    byModel.get(r.model).push(r);
  }
  const modelStats = [];
  for (const mdl of POSTURE_MODEL_ORDER) {
    const rs = byModel.get(mdl) || [];
    if (!rs.length) { modelStats.push({ model: mdl, n: 0 }); continue; }
    const diffs = rs.map(r => r.diff);
    modelStats.push({
      model: mdl, n: rs.length,
      neg: diffs.filter(d => d < 0).length,
      zero: diffs.filter(d => d === 0).length,
      pos: diffs.filter(d => d > 0).length,
      avg: diffs.reduce((a, b) => a + b, 0) / diffs.length,
      mn: Math.min(...diffs), mx: Math.max(...diffs),
    });
  }
  // 小样本（<8 对）不贴胜负标签，归入「观察」
  const winModels = modelStats.filter(s => s.n >= 8 && s.avg < -50).length;
  const closeModels = modelStats.filter(s => s.n >= 8 && s.avg >= -50 && s.avg <= 100).length;
  const loseModels = modelStats.filter(s => s.n >= 8 && s.avg > 100).length;
  const watchModels = modelStats.filter(s => s.n > 0 && s.n < 8).length;
  const bestS = modelStats.filter(s => s.n).reduce((a, b) => !a || b.avg < a.avg ? b : a, null);
  const worstS = modelStats.filter(s => s.n).reduce((a, b) => !a || b.avg > a.avg ? b : a, null);
  host.append(el("div", { class: "posture-hero" },
    el("h2", {}, `${compName}竞争态势 · ${comp.latest.date}`),
    el("p", { html: `<b>总评：${winModels >= 4 ? "优势在我" : winModels >= 2 ? "互有胜负" : "承压"}。</b>${POSTURE_MODEL_ORDER.length} 机型中 ${winModels} 个全胜或净胜、${closeModels} 个贴身、${loseModels} 个落后${watchModels ? `、${watchModels} 个小样本观察中` : ""}。严格对齐可比 <b>${rows.length} 对</b> SKU。` }),
    el("p", { html: bestS && worstS ? `最大王牌：<b>${POSTURE_SHORT[bestS.model]} 平均${fmtDiff(bestS.avg)}</b>；最大短板：<b>${POSTURE_SHORT[worstS.model]} 平均${fmtDiff(worstS.avg)}</b>。` : "" }),
  ));

  // ---------- 热力图 ----------
  // 辅助：竞对在该 机型×容量 下任意成色的最低价（成色错位兜底，避免误报「只我们有」）
  const compAnyCond = (model, st) => {
    const rows = compRows.filter(c => c.model === model && c.storage === st && !isPremiumColor(c.color));
    if (!rows.length) return null;
    const sorted = [...rows].sort((a, b) => battRank(a.battery) - battRank(b.battery));
    const lowestRank = battRank(sorted[0].battery);
    const lows = sorted.filter(c => battRank(c.battery) === lowestRank);
    const best = lows.reduce((m, x) => x.final < m.final ? x : m, lows[0]);
    return { price: best.final, cond: best.cond };
  };
  const oursAnyCond = (model, st) => {
    const rows = oursSkus.filter(o => o.model === model && o.storage === st && !isPremiumColor(o.color));
    if (!rows.length) return null;
    const best = rows.reduce((m, x) => x.final < m.final ? x : m, rows[0]);
    return { price: best.final, cond: best.cond };
  };
  const storages = ["128G", "256G", "512G", "1TB", "2TB"];
  const heatRows = [];
  for (const m of POSTURE_MODEL_ORDER) {
    const cells = [];
    for (const st of storages) {
      const cell = matrix.find(x => x.model === m && x.storage === st && x.cond === "95新");
      const compAny = compAnyCond(m, st);
      const oursAny = oursAnyCond(m, st);
      if (!cell) {
        // 双方都没有 95新这一档 —— 但可能其他成色有货
        if (compAny && !oursAny) {
          cells.push(`<td class="dangerzone"><div class="cv">竞对${compAny.cond}</div><div class="cp">¥${compAny.price}（我们无货）</div></td>`);
        } else if (!compAny && oursAny) {
          cells.push(`<td class="whitespace"><div class="cv">只我们有</div><div class="cp">¥${oursAny.price}</div></td>`);
        } else if (compAny && oursAny) {
          // 双方都有货但都不是95新 —— 异档对照
          const d = oursAny.price - compAny.price;
          cells.push(`<td style="background:${postureDiffBg(d)}"><div class="cd" style="color:${postureDiffColor(d)}">${fmtDiff(d)}</div><div class="cp">${oursAny.cond}¥${oursAny.price} vs ${compAny.cond}¥${compAny.price}</div></td>`);
        } else {
          cells.push('<td class="empty">—</td>');
        }
        continue;
      }
      if (cell.coverage === "ours_only") {
        // 我方有95新，竞对没有——但竞对可能有其他成色（成色错位情报，不是空白）
        if (compAny) {
          const d = cell.ourMin - compAny.price;
          cells.push(`<td style="background:${postureDiffBg(d)}"><div class="cd" style="color:${postureDiffColor(d)}">${fmtDiff(d)}</div><div class="cp">95新¥${cell.ourMin} vs ${compAny.cond}¥${compAny.price}</div></td>`);
        } else {
          cells.push(`<td class="whitespace"><div class="cv">只我们有</div><div class="cp">¥${cell.ourMin}</div></td>`);
        }
      } else if (cell.coverage === "comp_only") {
        if (oursAny) {
          const d = oursAny.price - cell.compMin;
          cells.push(`<td style="background:${postureDiffBg(d)}"><div class="cd" style="color:${postureDiffColor(d)}">${fmtDiff(d)}</div><div class="cp">${oursAny.cond}¥${oursAny.price} vs 95新¥${cell.compMin}</div></td>`);
        } else {
          cells.push(`<td class="dangerzone"><div class="cv">只竞对有</div><div class="cp">¥${cell.compMin}</div></td>`);
        }
      } else {
        cells.push(`<td style="background:${postureDiffBg(cell.diff)}"><div class="cd" style="color:${postureDiffColor(cell.diff)}">${fmtDiff(cell.diff)}</div><div class="cp">¥${cell.ourMin} vs ¥${cell.compMin}</div></td>`);
      }
    }
    heatRows.push(`<tr><td class="mh">${POSTURE_SHORT[m]}</td>${cells.join("")}</tr>`);
  }
  host.append(el("div", { class: "card" },
    el("div", { class: "pt-title" }, "机型 × 容量 价差热力图", el("span", { class: "pt-sub" }, "95新主力规格 · 双方最低价对最低价 · 负（绿）= 我方便宜")),
    el("div", { html: `<table class="heat"><tr><th></th>${storages.map(s => `<th>${s}</th>`).join("")}</tr>${heatRows.join("")}</table>` }),
    el("div", { class: "note" }, "空格 = 双方都没有该规格。异档格（如「95新¥x vs 90新¥y」）= 竞对没有同成色、用相邻成色对照——竞对低成色低价抢客的情报。「只我们有」= 竞对该容量完全无货。点击「SKU 明细」逐格深挖。"),
  ));

  // ---------- 胜负全景 ----------
  const bars = modelStats.filter(s => s.n).map(s => {
    const negPct = s.neg / s.n * 100, zeroPct = s.zero / s.n * 100, posPct = s.pos / s.n * 100;
    const cls = s.avg < -50 ? "good" : s.avg <= 0 ? "ok" : s.avg <= 100 ? "warn" : "bad";
    return `<div class="vrow"><div class="vm">${POSTURE_SHORT[s.model]}</div><div class="vbar"><div class="vneg" style="width:${negPct}%"></div><div class="vzero" style="width:${zeroPct}%"></div><div class="vpos" style="width:${posPct}%"></div></div><div class="vn ${cls}">${fmtDiff(s.avg)}<span class="vsub">${s.neg}胜/${s.pos}负</span></div></div>`;
  });
  host.append(el("div", { class: "card" },
    el("div", { class: "pt-title" }, `${POSTURE_MODEL_ORDER.length} 机型胜负全景`, el("span", { class: "pt-sub" }, `严格对齐：同机型+容量+成色+颜色${hasBatteryData ? " · 电池档对齐（我方90+对竞对最高档）" : " · 该竞品未标注电池档位"}`)),
    el("div", { html: bars.join("") }),
  ));

  // ---------- 主推建议（数据驱动生成） ----------
  const pushCards = [];
  // 全胜机型聚合：pos=0 且样本足够
  const crush = modelStats.filter(s => s.n >= 8 && s.pos === 0 && s.avg < 0);
  if (crush.length) {
    // 按系列分组（14 系一起说）
    const s14 = crush.filter(s => s.model.includes("14"));
    const sRest = crush.filter(s => !s.model.includes("14"));
    if (s14.length) {
      const comp14all = s14.flatMap(s => compRows.filter(c => c.model === s.model));
      const comp14hd = comp14all.filter(c => c.battery && c.battery.includes("换电")).length;
      const allN = s14.reduce((a, s) => a + s.n, 0);
      const avgAll = s14.reduce((a, s) => a + s.avg * s.n, 0) / allN;
      pushCards.push({
        medal: "🥇", title: "iPhone 14 全系（含 Pro/PM）", tag: "全面碾压，无一败阵",
        desc: `${allN}/${allN} 对全胜，平均便宜 ¥${Math.abs(Math.round(avgAll))}。` +
          (comp14hd > comp14all.length * 0.5 ? "竞对 14 系多为换电 100% 机芯、我们是原电——价格更低还口径更优，话术可直接打「同价买原电」。" : ""),
        cls: "good",
      });
    }
    for (const s of sRest) {
      pushCards.push({
        medal: "🥇", title: POSTURE_SHORT[s.model] + " 全系", tag: "全胜零败",
        desc: `${s.n}/${s.n} 对全胜，平均便宜 ¥${Math.abs(Math.round(s.avg))}。`, cls: "good",
      });
    }
  }
  // 净胜但有败阵的机型（断层优势）
  const strong = modelStats.filter(s => s.n >= 8 && s.avg < -150 && s.pos > 0 && !crush.includes(s));
  for (const s of strong) {
    pushCards.push({ medal: "🥈", title: POSTURE_SHORT[s.model], tag: "断层优势", desc: `平均便宜 ¥${Math.abs(Math.round(s.avg))}，最大单规格差 ¥${Math.abs(Math.round(s.mn))}。${s.neg}胜/${s.pos}负，胜面远大于负。`, cls: "good" });
  }
  // 贴身机聚合
  const close = modelStats.filter(s => s.n >= 8 && s.avg >= -50 && s.avg <= 100 && !crush.includes(s) && !strong.includes(s));
  if (close.length) {
    const names = close.map(s => POSTURE_SHORT[s.model]).join(" / ");
    pushCards.push({ medal: "⚔️", title: names, tag: hasBatteryData ? "贴身缠斗，靠颜色与电池口径打" : "贴身缠斗，靠颜色与成色口径打", desc: hasBatteryData ? "胜负参半的机型。赢面在颜色齐备度和电池口径，适合搭配话术主推而非价格硬刚。" : "胜负参半的机型。赢面在颜色齐备度和成色结构，适合搭配话术主推而非价格硬刚。", cls: "ok" });
  }
  host.append(el("div", { class: "card" },
    el("div", { class: "pt-title" }, "主推建议", el("span", { class: "pt-sub" }, `基于 ${comp.latest.date} ${compName}实价自动生成`)),
    el("div", { html: `<div class="pushgrid">${pushCards.map(c => `<div class="push ${c.cls}"><div class="pm">${c.medal}</div><div class="pt">${c.title}</div><div class="ptag">${c.tag}</div><div class="pd">${c.desc}</div></div>`).join("")}</div>` }),
  ));

  // ---------- 警戒清单 ----------
  const warns = [];
  // 系统性落后：样本足够且全负
  const sysLose = modelStats.filter(s => s.n >= 8 && s.neg === 0 && s.avg > 100);
  for (const s of sysLose) {
    warns.push({ title: s.model, diff: fmtDiff(s.avg), tag: "系统性落后", desc: `${s.n}/${s.n} 对全负，非偶然。非走量款可不硬拼，或复查我方定价。` });
  }
  // 小样本高价差：归为观察而非定论
  const smallLose = modelStats.filter(s => s.n > 0 && s.n < 8 && s.avg > 100);
  if (smallLose.length) {
    const names = smallLose.map(s => `${POSTURE_SHORT[s.model]}（${s.n}对 ${fmtDiff(s.avg)}）`).join("、");
    warns.push({ title: "小样本落后", diff: "观察中", tag: "样本不足，不妄动", desc: `${names}。竞对在这些机型货极稀，可能是引流价而非主力成交价——建议连续观察数日再决定是否调价。` });
  }
  // 胜负参半但峰值大的机型
  const partial = modelStats.filter(s => s.n >= 8 && s.pos > 0 && s.neg > 0 && s.mx >= 150);
  for (const s of partial) {
    warns.push({ title: `${s.model} 部分规格`, diff: `峰值 ${fmtDiff(s.mx)}`, tag: "局部失守", desc: `同机型 ${s.neg}胜${s.pos}负——颗粒度问题，建议逐格看明细表调整，不要整体动价。` });
  }
  // 规格空缺：按 机型×容量 任意成色口径判定（成色错位不算空缺）
  const gapSet = new Map();
  for (const m of matrix) {
    const key = m.model + "|" + m.storage;
    if (!gapSet.has(key)) gapSet.set(key, { model: m.model, storage: m.storage, ours: false, comp: false, compConds: new Set() });
    const g = gapSet.get(key);
    if (m.ourN) g.ours = true;
    if (m.compN) { g.comp = true; g.compConds.add(m.cond); }
  }
  const realGaps = [...gapSet.values()].filter(g => g.comp && !g.ours);
  if (realGaps.length) {
    const list = realGaps.map(g => `${POSTURE_SHORT[g.model]} ${g.storage}`).join("、");
    warns.push({ title: "规格空缺", diff: `${realGaps.length} 格`, tag: "竞对有货我们没货", desc: `${list}。竞对在有货的地方我们没有，就是白送的订单——评估是否补货。` });
  }
  if (warns.length) {
    host.append(el("div", { class: "card" },
      el("div", { class: "pt-title" }, "警戒清单", el("span", { class: "pt-sub" }, "竞对占优或需要决策的位置")),
      el("div", { html: warns.map(w => `<div class="wrow"><div class="wt">${w.title}</div><div class="wd2">${w.diff}</div><div class="wtg">${w.tag}</div><div class="wdesc">${w.desc}</div></div>`).join("") }),
    ));
  }

  // ---------- 覆盖版图（机型×容量 任意成色口径） ----------
  const gapList = [...gapSet.values()];
  const bothN = gapList.filter(g => g.comp && g.ours).length;
  const oursOnlyN = gapList.filter(g => !g.comp && g.ours).length;
  const compOnlyN2 = realGaps.length;
  host.append(el("div", { class: "card" },
    el("div", { class: "pt-title" }, "规格覆盖版图", el("span", { class: "pt-sub" }, `机型×容量 共 ${gapList.length} 格 · 任意成色有货即算覆盖`)),
    el("div", { html: `<div class="covrow">
      <div class="covstat"><div class="bignum">${bothN}</div><div class="biglabel">交锋格<br><span class="mut">双方同场竞技</span></div></div>
      <div class="covstat"><div class="bignum green">${oursOnlyN}</div><div class="biglabel">独占格<br><span class="mut">竞对没有的规格</span></div></div>
      <div class="covstat"><div class="bignum red">${compOnlyN2}</div><div class="biglabel">空缺格<br><span class="mut">我们没货的规格</span></div></div>
    </div>` }),
  ));

  // ---------- 电池口径 ----------
  if (!hasBatteryData) {
    host.append(el("div", { class: "card" },
      el("div", { class: "pt-title" }, "竞对电池档位分布", el("span", { class: "pt-sub" }, "该竞品价格表未标注电池档位")),
      el("div", { class: "muted" }, "— 没有电池字段，本页不按电池档做额外解读。"),
    ));
  } else {
    const battDist = new Map();
    for (const c of compRows) {
      if (isPremiumColor(c.color)) continue;
      const k = c.model;
      if (!battDist.has(k)) battDist.set(k, new Map());
      const bd = battDist.get(k);
      const b = c.battery || "无标注";
      bd.set(b, (bd.get(b) || 0) + 1);
    }
    const battRows = [];
    for (const m of POSTURE_MODEL_ORDER) {
      const bd = battDist.get(m);
      if (!bd) continue;
      const parts = [...bd.entries()].map(([b, n]) => `${b}×${n}`).join(" · ");
      battRows.push(`<tr><td class="mh">${POSTURE_SHORT[m]}</td><td>${parts}</td></tr>`);
    }
    const hasSwappedBattery = compRows.some(c => c.battery && c.battery.includes("换电"));
    host.append(el("div", { class: "card" },
      el("div", { class: "pt-title" }, "竞对电池档位分布", el("span", { class: "pt-sub" }, "比价口径：我方普通档对竞对最低档，我方90+档对竞对最高档")),
      el("div", { html: `<table class="heat">${battRows.join("")}</table>` }),
      el("div", { class: "note" }, hasSwappedBattery ? "竞对换电机芯与我方原电口径不同——价格相当时我方实为占优。具体每档价差见「SKU 明细」的电池档对照列。" : "具体每档价差见「SKU 明细」的电池档对照列。"),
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
      <li>我方券后价 = 挂牌价 − 优惠券（14/15 系列减 400，16 系列减 600，17 Pro Max 减 600，17/17 Pro 不减）。</li>
      <li>价差 = 我方券后价 − 竞品券后价。<b>负数（绿）= 我们更便宜</b>，正数（红）= 我们更贵。</li>
      <li>竞品 14/15 系列是「换电 100%」（换过新电池），我们是原电——注意产品口径不完全对等。</li>
      <li>竞品 16 系列按电池健康度分档，主对比取<b>最低档</b>；明细表里有「对高档电池价差」列。</li>
      <li>竞品 16 Pro Max 表里没有券后价列，按日常价对比；16 Pro 用其「新人价」当券后价。</li>
      <li>竞品「随机颜色」SKU 不参与颜色对颜色的比价（我们没有对应 SKU）。</li>
      <li>颜色映射：紫→暗紫色、黑(14系)→深空黑色、黑色(15/16系)→黑色钛金属、原色→原色钛金属、沙漠金→沙漠色钛金属。</li>
    </ul>
    <h4>数据存在哪</h4>
    <ul style="line-height:1.9;padding-left:20px">
      <li>所有数据保存在<b>当前浏览器</b>里（IndexedDB），清浏览器数据会丢——定期到数据管理「导出快照」备份。</li>
      <li>内嵌基线 = 2026-12-08 抖店导出表 + 鹅创 12.08 价格表，新设备首次打开自动加载。</li>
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
