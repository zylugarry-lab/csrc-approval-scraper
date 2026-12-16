/* 备案汇总引擎（浏览器端） */
const PRODUCT_TYPES = ["固定收益类", "权益类", "混合类", "期货和衍生品类"];
const CATEGORY_TYPES = ["集合", "单一"];
const PTYPE_ALIAS = {
  商品及金融衍生品类: "期货和衍生品类",
  期货及商品衍生品类: "期货和衍生品类",
  期货及衍生品类: "期货和衍生品类",
  混合型: "混合类",
};

function sheetKey(name) {
  return String(name || "").trim();
}

function normName(s) {
  if (s == null) return "";
  let t = String(s).trim().replace(/ /g, "").replace(/\u3000/g, "");
  t = t.replace(/^(国泰海通|国泰君安|海通资管|海通)/, "");
  t = t.replace(/(单一资产管理计划|集合资产管理计划|定向资产管理合同|资产管理计划|资产管理合同)$/, "");
  return t;
}

function excelSerialToDate(n) {
  // Excel serial date (1900 system)
  const ms = Math.round((n - 25569) * 86400 * 1000);
  const d = new Date(ms);
  return new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate()));
}

function asDate(v) {
  if (v == null || v === "") return null;
  if (v instanceof Date && !isNaN(v)) {
    return new Date(Date.UTC(v.getFullYear(), v.getMonth(), v.getDate()));
  }
  if (typeof v === "number" && isFinite(v)) return excelSerialToDate(v);
  const s = String(v).trim();
  const m = s.match(/^(\d{4})[./-](\d{1,2})[./-](\d{1,2})/);
  if (m) return new Date(Date.UTC(+m[1], +m[2] - 1, +m[3]));
  return null;
}

function isoDate(d) {
  const y = d.getUTCFullYear();
  const m = String(d.getUTCMonth() + 1).padStart(2, "0");
  const day = String(d.getUTCDate()).padStart(2, "0");
  return `${y}-${m}-${day}`;
}

function parseISO(s) {
  const [y, m, d] = s.split("-").map(Number);
  return new Date(Date.UTC(y, m - 1, d));
}

function toFloat(v) {
  if (v == null || v === "") return null;
  if (typeof v === "number") return v;
  const t = String(v).trim().replace(/,/g, "").replace(/，/g, "");
  const n = Number(t);
  return Number.isFinite(n) ? n : null;
}

function rowsFromSheet(wb, sheetName) {
  const ws = wb.Sheets[sheetName];
  if (!ws) return [];
  return XLSX.utils.sheet_to_json(ws, { header: 1, defval: null, raw: true });
}

function headerMap(row0) {
  const map = {};
  const dups = {};
  (row0 || []).forEach((h, i) => {
    if (h == null || h === "") return;
    const key = String(h).replace(/\n/g, "").trim();
    if (!(key in map)) map[key] = i;
    else {
      if (!dups[key]) dups[key] = [map[key]];
      dups[key].push(i);
    }
  });
  return { map, dups };
}

function findSheets(wb) {
  const names = wb.SheetNames || [];
  let est = null;
  let chg = null;
  for (const n of names) {
    const k = sheetKey(n);
    if (!est && k.startsWith("成立备案")) est = n;
    if (!chg && k.startsWith("变更&终止&清算")) chg = n;
  }
  // prefer 2026 if multiple
  for (const n of names) {
    const k = sheetKey(n);
    if (k.startsWith("成立备案2026")) est = n;
    if (k.startsWith("变更&终止&清算2026")) chg = n;
  }
  return { est, chg };
}

function buildPtypeIndex(wb) {
  const index = new Map();
  for (const name of wb.SheetNames || []) {
    const k = sheetKey(name);
    if (!k.startsWith("成立备案")) continue;
    const rows = rowsFromSheet(wb, name);
    if (!rows.length) continue;
    const { map, dups } = headerMap(rows[0]);
    const shortC = map["产品简称"] ?? map["产品名称"] ?? 2;
    const fullC = map["产品全称"] ?? 8;
    let ptypeC = map["类型"];
    if (dups["类型"] && dups["类型"].length >= 2) ptypeC = dups["类型"][1];
    else if (map["类型"] != null && Object.keys(map).filter((x) => x === "类型").length) {
      // if only one 类型 and it's establishment, often second occurrence via scan
      const typeCols = [];
      rows[0].forEach((h, i) => {
        if (String(h || "").replace(/\n/g, "").trim() === "类型") typeCols.push(i);
      });
      if (typeCols.length >= 2) ptypeC = typeCols[1];
      else if (typeCols.length === 1 && typeCols[0] > 5) ptypeC = typeCols[0];
    }
    for (let r = 1; r < rows.length; r++) {
      const row = rows[r] || [];
      let pt = row[ptypeC];
      if (pt == null || pt === "") continue;
      pt = PTYPE_ALIAS[String(pt).trim()] || String(pt).trim();
      if (!PRODUCT_TYPES.includes(pt)) continue;
      for (const c of [shortC, fullC]) {
        const n = normName(row[c]);
        if (!n) continue;
        if (!index.has(n)) index.set(n, new Set());
        index.get(n).add(pt);
      }
    }
  }
  return index;
}

function resolvePtype(name, index) {
  const hits = index.get(normName(name));
  if (!hits) {
    const s = String(name || "");
    if (/债|固收|货币|利率/.test(s)) return "固定收益类";
    return null;
  }
  const arr = [...hits];
  return arr.length === 1 ? arr[0] : null;
}

function emptyEstGrid() {
  const g = {};
  for (const cat of CATEGORY_TYPES) {
    g[cat] = {};
    for (const pt of PRODUCT_TYPES) g[cat][pt] = { count: 0, scale: 0 };
  }
  return g;
}

function emptyEndGrid() {
  const g = {};
  for (const cat of CATEGORY_TYPES) g[cat] = { 终止: 0, 清算: 0 };
  return g;
}

function inRange(d, start, end) {
  return d && d >= start && d <= end;
}

function summarizeWorkbook(wb, opts) {
  const start = parseISO(opts.start);
  const end = parseISO(opts.end);
  const establishField = opts.establishDateField || "成立时间";
  const changeField = opts.changeDateField || "生效时间";
  const includeHost = !!opts.includeHostChange;

  const { est, chg } = findSheets(wb);
  if (!est) throw new Error("未找到成立备案工作表");
  if (!chg) throw new Error("未找到变更&终止&清算工作表");

  const ptypeIndex = buildPtypeIndex(wb);
  const establish = emptyEstGrid();
  const change = emptyEstGrid();
  const ending = emptyEndGrid();
  const establishSkipped = [];
  const missingScale = [];
  const changeUnmatched = [];
  const contentBreakdown = {};

  // --- establish ---
  const estRows = rowsFromSheet(wb, est);
  const estHead = headerMap(estRows[0]);
  const typeCols = [];
  (estRows[0] || []).forEach((h, i) => {
    if (String(h || "").replace(/\n/g, "").trim() === "类型") typeCols.push(i);
  });
  const catC = typeCols[0] ?? estHead.map["类型"] ?? 1;
  const ptypeC = typeCols[1] ?? typeCols[0] ?? 12;
  const dateC = estHead.map[establishField] ?? 5;
  const scaleC = estHead.map["规模（万元）"] ?? 10;
  const scaleYiC = estHead.map["规模（亿元）"];
  const shortC = estHead.map["产品简称"] ?? estHead.map["产品名称"] ?? 2;
  const seqC = estHead.map["序号"];

  let establishRows = 0;
  for (let r = 1; r < estRows.length; r++) {
    const row = estRows[r] || [];
    const raw = row[dateC];
    const d = asDate(raw);
    if (!inRange(d, start, end)) continue;
    if (typeof raw === "string") {
      establishSkipped.push({ row: r + 1, name: row[shortC], reason: `${establishField}=${raw}` });
      continue;
    }
    if (seqC != null && (row[seqC] == null || row[seqC] === "")) {
      establishSkipped.push({ row: r + 1, name: row[shortC], reason: "无序号" });
      continue;
    }
    const cat = String(row[catC] || "").trim();
    let pt = String(row[ptypeC] || "").trim();
    pt = PTYPE_ALIAS[pt] || pt;
    if (!CATEGORY_TYPES.includes(cat) || !PRODUCT_TYPES.includes(pt)) {
      establishSkipped.push({ row: r + 1, name: row[shortC], reason: `分类/类型异常: ${cat}/${pt}` });
      continue;
    }
    let scale = toFloat(row[scaleC]);
    if (scale == null && scaleYiC != null) {
      const yi = toFloat(row[scaleYiC]);
      if (yi) scale = yi * 10000;
    }
    if (scale == null) {
      missingScale.push({ row: r + 1, name: row[shortC], category: cat, product_type: pt });
      scale = 0;
    }
    establish[cat][pt].count += 1;
    establish[cat][pt].scale += scale;
    establishRows += 1;
  }

  // --- change / ending ---
  const chRows = rowsFromSheet(wb, chg);
  const chHead = headerMap(chRows[0]);
  const chCatC = chHead.map["类型"] ?? 0;
  const chNameC = chHead.map["产品名称"] ?? 1;
  const chContentC = chHead.map["备案内容"] ?? 2;
  const chDateC = chHead.map[changeField] ?? 3;

  let changeRows = 0;
  let endingRows = 0;
  for (let r = 1; r < chRows.length; r++) {
    const row = chRows[r] || [];
    const d = asDate(row[chDateC]);
    if (!inRange(d, start, end)) continue;
    const content = String(row[chContentC] || "").trim();
    const cat = String(row[chCatC] || "").trim();
    const name = row[chNameC];
    contentBreakdown[content] = (contentBreakdown[content] || 0) + 1;

    const isChange = content === "变更" || (includeHost && content === "变更投资主办");
    if (isChange) {
      if (!CATEGORY_TYPES.includes(cat)) {
        changeUnmatched.push({ row: r + 1, name, category: cat, reason: "分类为空/异常" });
        continue;
      }
      const pt = resolvePtype(name, ptypeIndex);
      if (!pt) {
        changeUnmatched.push({ row: r + 1, name, category: cat, content, reason: "未匹配到产品类型" });
        continue;
      }
      change[cat][pt].count += 1;
      changeRows += 1;
      continue;
    }

    if (content === "终止" || content === "清算" || content === "终止、清算") {
      if (!CATEGORY_TYPES.includes(cat)) continue;
      if (content === "终止、清算") {
        ending[cat]["终止"] += 1;
        ending[cat]["清算"] += 1;
      } else {
        ending[cat][content] += 1;
      }
      endingRows += 1;
    }
  }

  const estRowsOut = [];
  let estTotalCount = 0;
  let estTotalScale = 0;
  for (const cat of CATEGORY_TYPES) {
    for (const pt of PRODUCT_TYPES) {
      const item = establish[cat][pt];
      estTotalCount += item.count;
      estTotalScale += item.scale;
      estRowsOut.push({ category: cat, product_type: pt, count: item.count, scale: +item.scale.toFixed(4) });
    }
  }

  const chgRowsOut = [];
  let chgTotal = 0;
  for (const cat of CATEGORY_TYPES) {
    for (const pt of PRODUCT_TYPES) {
      const c = change[cat][pt].count;
      chgTotal += c;
      chgRowsOut.push({ category: cat, product_type: pt, count: c });
    }
  }

  const endRowsOut = [];
  let endTotal = 0;
  for (const cat of CATEGORY_TYPES) {
    for (const kind of ["终止", "清算"]) {
      const c = ending[cat][kind];
      endTotal += c;
      endRowsOut.push({ category: cat, kind, count: c });
    }
  }

  const title = `${start.getUTCFullYear()}年${String(start.getUTCMonth() + 1).padStart(2, "0")}${String(start.getUTCDate()).padStart(2, "0")}-${String(end.getUTCMonth() + 1).padStart(2, "0")}${String(end.getUTCDate()).padStart(2, "0")}`;

  return {
    meta: {
      start: isoDate(start),
      end: isoDate(end),
      establish_sheet: est,
      change_sheet: chg,
      establish_date_field: establishField,
      change_date_field: changeField,
      include_host_change: includeHost,
      title,
    },
    establish: {
      rows: estRowsOut,
      total_count: estTotalCount,
      total_scale: +estTotalScale.toFixed(4),
      matched_rows: establishRows,
      skipped_count: establishSkipped.length,
      missing_scale_count: missingScale.length,
      missing_scale: missingScale.slice(0, 80),
    },
    change: {
      rows: chgRowsOut,
      total_count: chgTotal,
      matched_rows: changeRows,
      unmatched_count: changeUnmatched.length,
      unmatched: changeUnmatched.slice(0, 80),
    },
    ending: {
      rows: endRowsOut,
      total_count: endTotal,
      matched_rows: endingRows,
    },
    content_breakdown: contentBreakdown,
  };
}

window.BeianEngine = { summarizeWorkbook, isoDate, parseISO };
