/* 轻量汇总：只吃预生成 JSON，不解析 xlsx */
const PRODUCT_TYPES = ["固定收益类", "权益类", "混合类", "期货和衍生品类"];
const CATEGORY_TYPES = ["集合", "单一"];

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

function emptyEst() {
  const g = {};
  for (const cat of CATEGORY_TYPES) {
    g[cat] = {};
    for (const pt of PRODUCT_TYPES) g[cat][pt] = { count: 0, scale: 0 };
  }
  return g;
}

function emptyEnd() {
  const g = {};
  for (const cat of CATEGORY_TYPES) g[cat] = { 终止: 0, 清算: 0 };
  return g;
}

function dateFieldKey(field) {
  if (field === "成立时间" || field === "生效时间") return field === "成立时间" ? "d" : "e";
  if (field === "提交日期") return "b";
  if (field === "备案截至时间") return "u";
  return "d";
}

function summarizeSnapshot(snap, opts) {
  const start = opts.start;
  const end = opts.end;
  const estKey = dateFieldKey(opts.establishDateField || "成立时间");
  const chKey = dateFieldKey(opts.changeDateField || "生效时间");
  const endKey = dateFieldKey(opts.endingDateField || opts.changeDateField || "生效时间");
  const includeHost = !!opts.includeHostChange;

  const establish = emptyEst();
  const change = emptyEst();
  const ending = emptyEnd();
  const contentBreakdown = {};
  let missingScale = 0;
  let establishRows = 0;
  let changeRows = 0;
  let endingRows = 0;
  const unmatched = [];

  const estList = snap.establish || [];
  for (let i = 0; i < estList.length; i++) {
    const row = estList[i];
    const d = row[estKey] || row.d;
    if (!d || d < start || d > end) continue;
    const cat = row.c;
    const pt = row.p;
    if (!establish[cat] || !establish[cat][pt]) continue;
    let scale = row.s;
    if (scale == null) {
      missingScale += 1;
      scale = 0;
    }
    establish[cat][pt].count += 1;
    establish[cat][pt].scale += Number(scale) || 0;
    establishRows += 1;
  }

  const chList = snap.change || [];
  for (let i = 0; i < chList.length; i++) {
    const row = chList[i];
    const content = row.t;
    const cat = row.c;

    const isChange = content === "变更" || (includeHost && content === "变更投资主办");
    if (isChange) {
      const d = row[chKey];
      if (!d || d < start || d > end) continue;
      contentBreakdown[content] = (contentBreakdown[content] || 0) + 1;
      if (!CATEGORY_TYPES.includes(cat)) {
        unmatched.push({ name: row.n, category: cat, reason: "分类为空/异常" });
        continue;
      }
      let pt = row.p;
      if (!pt || !PRODUCT_TYPES.includes(pt)) {
        unmatched.push({ name: row.n, category: cat, reason: "未匹配到产品类型" });
        continue;
      }
      change[cat][pt].count += 1;
      changeRows += 1;
      continue;
    }

    if (content === "终止" || content === "清算" || content === "终止、清算") {
      const d = row[endKey];
      if (!d || d < start || d > end) continue;
      contentBreakdown[content] = (contentBreakdown[content] || 0) + 1;
      if (!CATEGORY_TYPES.includes(cat)) continue;
      if (content === "终止、清算") {
        ending[cat]["终止"] += 1;
        ending[cat]["清算"] += 1;
      } else {
        ending[cat][content] += 1;
      }
      endingRows += 1;
      continue;
    }

    const d = row[chKey];
    if (d && d >= start && d <= end) {
      contentBreakdown[content] = (contentBreakdown[content] || 0) + 1;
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
      estRowsOut.push({
        category: cat,
        product_type: pt,
        count: item.count,
        scale: Math.round(item.scale * 10000) / 10000,
      });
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

  const s = parseISO(start);
  const e = parseISO(end);
  const title = `${s.getUTCFullYear()}年${String(s.getUTCMonth() + 1).padStart(2, "0")}${String(s.getUTCDate()).padStart(2, "0")}-${String(e.getUTCMonth() + 1).padStart(2, "0")}${String(e.getUTCDate()).padStart(2, "0")}`;

  return {
    meta: {
      start,
      end,
      title,
      establish_date_field: opts.establishDateField || "成立时间",
      change_date_field: opts.changeDateField || "生效时间",
      include_host_change: includeHost,
    },
    establish: {
      rows: estRowsOut,
      total_count: estTotalCount,
      total_scale: Math.round(estTotalScale * 10000) / 10000,
      matched_rows: establishRows,
      missing_scale_count: missingScale,
      skipped_count: 0,
    },
    change: {
      rows: chgRowsOut,
      total_count: chgTotal,
      matched_rows: changeRows,
      unmatched_count: unmatched.length,
      unmatched: unmatched.slice(0, 80),
    },
    ending: {
      rows: endRowsOut,
      total_count: endTotal,
      matched_rows: endingRows,
    },
    content_breakdown: contentBreakdown,
  };
}

window.BeianEngine = { summarizeSnapshot, isoDate, parseISO };
