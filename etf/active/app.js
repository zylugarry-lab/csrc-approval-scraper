const SSE_FUNDS = [
  ["581000", "摩根大盘成长"],
  ["581010", "汇添富均衡策略智选"],
  ["581020", "华安均衡慧选"],
  ["581030", "华夏质量甄选"],
  ["581050", "易方达品质均衡"],
  ["581060", "永赢景气均衡"],
  ["581070", "平安红利景气"],
  ["581080", "招商价值智选"],
  ["581090", "华泰柏瑞价值精选"],
];
const SZ_CODES = ["158900", "158901", "158902", "158903", "158905", "158906", "158907", "158908", "158909"];
const KIND_ORDER = { 新进: 0, 调出: 1, 加仓: 2, 减仓: 3 };

const dayInput = document.getElementById("day");
const prevInput = document.getElementById("prev");
const runBtn = document.getElementById("run");
const downloadBtn = document.getElementById("download");
const statusEl = document.getElementById("status");
const summaryEl = document.getElementById("summary");
const toolbar = document.getElementById("toolbar");
const tableWrap = document.getElementById("tableWrap");
const tbody = document.getElementById("tbody");
const topTitle = document.getElementById("topTitle");
const topWrap = document.getElementById("topWrap");
const topBody = document.getElementById("topBody");

let manifest = { sseDates: [], szDates: [], priceDates: [] };
let resultRows = [];
let topRows = [];
let marketFilter = "全部";

function ymd(date) {
  const y = date.getFullYear();
  const m = String(date.getMonth() + 1).padStart(2, "0");
  const d = String(date.getDate()).padStart(2, "0");
  return `${y}${m}${d}`;
}

function iso(day) {
  return `${day.slice(0, 4)}-${day.slice(4, 6)}-${day.slice(6, 8)}`;
}

function parseDay(value) {
  return (value || "").replaceAll("-", "");
}

function shiftWeekday(day, step) {
  const date = new Date(`${iso(day)}T00:00:00`);
  do {
    date.setDate(date.getDate() + step);
  } while (date.getDay() === 0 || date.getDay() === 6);
  return ymd(date);
}

function lastWeekday(from) {
  const date = new Date(from);
  while (date.getDay() === 0 || date.getDay() === 6) date.setDate(date.getDate() - 1);
  return ymd(date);
}

function setStatus(text, isError) {
  statusEl.textContent = text;
  statusEl.classList.toggle("err", Boolean(isError));
}

function parseSse(xmlText) {
  const doc = new DOMParser().parseFromString(xmlText, "application/xml");
  const holdings = {};
  doc.querySelectorAll("Component").forEach((node) => {
    const code = (node.querySelector("InstrumentID")?.textContent || "").trim();
    const name = (node.querySelector("InstrumentName")?.textContent || "").replaceAll(" ", "").trim();
    const qty = Number((node.querySelector("Quantity")?.textContent || "0").replaceAll(",", ""));
    if (code && code !== "159900") holdings[code] = { name, qty };
  });
  return holdings;
}

function parseSz(text) {
  const titleLine = text.split(/\r?\n/).map((line) => line.trim()).find(Boolean) || "";
  const name = titleLine.replace("申购赎回清单", "").trim();
  const holdings = {};
  let inComponents = false;
  for (const line of text.split(/\r?\n/)) {
    if (line.includes("组合信息内容")) {
      inComponents = true;
      continue;
    }
    if (!inComponents) continue;
    if (/^-{5,}$/.test(line.trim())) {
      if (Object.keys(holdings).length) break;
      continue;
    }
    const match = line.match(/^\s*(\d{6})\s+(\S+)\s+([\d,]+)/);
    if (!match || match[1] === "159900") continue;
    holdings[match[1]] = { name: match[2].replaceAll(" ", ""), qty: Number(match[3].replaceAll(",", "")) };
  }
  return { name, holdings };
}

function diffHoldings(previous, today) {
  const codes = new Set([...Object.keys(previous), ...Object.keys(today)]);
  const rows = [];
  for (const code of codes) {
    const old = previous[code];
    const now = today[code];
    if (!old) rows.push({ kind: "新进", code, name: now.name, prev: null, day: now.qty, delta: now.qty });
    else if (!now) rows.push({ kind: "调出", code, name: old.name, prev: old.qty, day: null, delta: -old.qty });
    else if (old.qty !== now.qty) {
      const delta = now.qty - old.qty;
      rows.push({ kind: delta > 0 ? "加仓" : "减仓", code, name: now.name || old.name, prev: old.qty, day: now.qty, delta });
    }
  }
  rows.sort((a, b) => KIND_ORDER[a.kind] - KIND_ORDER[b.kind] || a.code.localeCompare(b.code));
  return rows;
}

async function loadSse(code, day) {
  const response = await fetch(`../data/沪市/${day}/ssepcf_${code}_${day}.xml`);
  if (!response.ok) return null;
  return parseSse(await response.text());
}

async function loadSz(code, day) {
  const archived = `../data/深市/${day}/ETF${code}${day}.txt`;
  let response = await fetch(archived);
  if (!response.ok) {
    const live = `https://reportdocs.static.szse.cn/files/text/etf/ETF${code}${day}.txt`;
    response = await fetch(live);
  }
  if (!response.ok) return null;
  const buffer = await response.arrayBuffer();
  const text = new TextDecoder("gbk").decode(buffer);
  if (!text.includes("申购赎回")) return null;
  const parsed = parseSz(text);
  if (!Object.keys(parsed.holdings).length) return null;
  return parsed;
}

async function loadPrices(day) {
  const response = await fetch(`../data/收盘价/${day}.json`);
  if (!response.ok) return null;
  return response.json();
}

function rankTop(holdings, prices) {
  const valued = [];
  for (const [code, info] of Object.entries(holdings)) {
    if (info.qty <= 0) continue;
    const price = prices[code];
    if (!price || !price.close) continue;
    valued.push({
      code,
      name: info.name,
      qty: info.qty,
      close: Number(price.close),
      priceDay: price.day || "",
      value: info.qty * Number(price.close),
    });
  }
  valued.sort((a, b) => b.value - a.value || a.code.localeCompare(b.code));
  const total = valued.reduce((sum, item) => sum + item.value, 0);
  return valued.slice(0, 10).map((item, index) => ({
    ...item,
    rank: index + 1,
    weight: total ? item.value / total : 0,
  }));
}

function render() {
  const rows = resultRows.filter((row) => marketFilter === "全部" || row.market === marketFilter);
  tbody.innerHTML = rows.map((row) => `
    <tr>
      <td>${row.market}</td>
      <td>${row.fund}</td>
      <td>${row.fundName}</td>
      <td class="tag-${row.kind}">${row.kind}</td>
      <td>${row.code}</td>
      <td>${row.name}</td>
      <td>${row.prev ?? ""}</td>
      <td>${row.day ?? ""}</td>
      <td>${row.delta}</td>
    </tr>
  `).join("");
  const tops = topRows.filter((row) => marketFilter === "全部" || row.market === marketFilter);
  topBody.innerHTML = tops.map((row) => `
    <tr>
      <td>${row.day}</td>
      <td>${row.market}</td>
      <td>${row.fund}</td>
      <td>${row.fundName}</td>
      <td>${row.rank}</td>
      <td>${row.code}</td>
      <td>${row.name}</td>
      <td>${row.qty}</td>
      <td>${row.close.toFixed(2)}</td>
      <td>${row.priceDay}</td>
      <td>${(row.weight * 100).toFixed(2)}%</td>
    </tr>
  `).join("");
}

function downloadExcel() {
  const day = parseDay(dayInput.value);
  const prev = parseDay(prevInput.value);
  const book = XLSX.utils.book_new();
  for (const market of ["沪市", "深市"]) {
    const rows = resultRows.filter((row) => row.market === market).map((row) => ({
      基金代码: row.fund,
      基金简称: row.fundName,
      变动: row.kind,
      股票代码: row.code,
      股票名称: row.name,
      [`${Number(prev.slice(4, 6))}/${Number(prev.slice(6, 8))}股数`]: row.prev,
      [`${Number(day.slice(4, 6))}/${Number(day.slice(6, 8))}股数`]: row.day,
      变动股数: row.delta,
    }));
    const sheet = XLSX.utils.json_to_sheet(rows.length ? rows : [{ 基金代码: "", 基金简称: "", 变动: "", 股票代码: "", 股票名称: "" }]);
    XLSX.utils.book_append_sheet(book, sheet, `${market}持股变动`);
  }
  for (const market of ["沪市", "深市"]) {
    const rows = topRows.filter((row) => row.market === market).map((row) => ({
      日期: row.day,
      基金代码: row.fund,
      基金简称: row.fundName,
      排名: row.rank,
      股票代码: row.code,
      股票名称: row.name,
      股数: row.qty,
      收盘价: row.close,
      价格日期: row.priceDay,
      权重: row.weight,
    }));
    const sheet = XLSX.utils.json_to_sheet(rows.length ? rows : [{ 日期: "", 基金代码: "", 基金简称: "" }]);
    XLSX.utils.book_append_sheet(book, sheet, `${market}前十大`);
  }
  XLSX.writeFile(book, `主动ETF-PCF持股变动-${day}.xlsx`);
}

async function collectTop(day, notes) {
  const prices = await loadPrices(day);
  if (!prices) {
    notes.push(`${day} 没有收盘价，前十大先不算。`);
    return;
  }
  const priceDays = new Set();
  if (manifest.sseDates.includes(day)) {
    for (const [code, name] of SSE_FUNDS) {
      const holdings = await loadSse(code, day);
      if (!holdings) continue;
      for (const item of rankTop(holdings, prices)) {
        priceDays.add(item.priceDay);
        topRows.push({ day, market: "沪市", fund: code, fundName: name, ...item });
      }
    }
  }
  for (const code of SZ_CODES) {
    const parsed = await loadSz(code, day);
    if (!parsed) continue;
    for (const item of rankTop(parsed.holdings, prices)) {
      priceDays.add(item.priceDay);
      topRows.push({ day, market: "深市", fund: code, fundName: parsed.name || code, ...item });
    }
  }
  const used = [...priceDays].filter(Boolean).sort();
  if (used.length === 1 && used[0] === day) notes.push(`${day} 前十大按 ${day} 收盘价排序。`);
  else if (used.length) notes.push(`${day} 前十大按 ${used.join("、")} 收盘价排序。`);
}

async function generate() {
  const day = parseDay(dayInput.value);
  const prev = parseDay(prevInput.value);
  if (!/^\d{8}$/.test(day) || !/^\d{8}$/.test(prev)) {
    setStatus("请选择生成日期和对比日期。", true);
    return;
  }
  if (day === prev) {
    setStatus("生成日期和对比日期不能是同一天。", true);
    return;
  }
  runBtn.disabled = true;
  downloadBtn.classList.add("hidden");
  toolbar.classList.add("hidden");
  tableWrap.classList.add("hidden");
  topTitle.classList.add("hidden");
  topWrap.classList.add("hidden");
  summaryEl.textContent = "";
  resultRows = [];
  topRows = [];
  marketFilter = "全部";
  const notes = [];
  try {
    setStatus("正在读取清单…");
    const sseReady = manifest.sseDates.includes(day) && manifest.sseDates.includes(prev);
    if (!manifest.sseDates.includes(day) || !manifest.sseDates.includes(prev)) {
      const missing = [day, prev].filter((item) => !manifest.sseDates.includes(item));
      notes.push(`沪市没有 ${missing.join("、")} 的存档，这几天的沪市对比做不了。`);
    }
    if (sseReady) {
      for (const [code, name] of SSE_FUNDS) {
        const [before, after] = await Promise.all([loadSse(code, prev), loadSse(code, day)]);
        if (!before || !after) {
          notes.push(`沪市 ${code} 清单不完整。`);
          continue;
        }
        for (const change of diffHoldings(before, after)) {
          resultRows.push({ market: "沪市", fund: code, fundName: name, ...change });
        }
      }
    }
    let szOk = 0;
    const szNames = {};
    for (const code of SZ_CODES) {
      const [before, after] = await Promise.all([loadSz(code, prev), loadSz(code, day)]);
      if (!before || !after) {
        notes.push(`深市 ${code} 在所选日期没有清单。`);
        continue;
      }
      szOk += 1;
      szNames[code] = after.name || before.name;
      for (const change of diffHoldings(before.holdings, after.holdings)) {
        resultRows.push({ market: "深市", fund: code, fundName: szNames[code], ...change });
      }
    }
    await collectTop(prev, notes);
    await collectTop(day, notes);
    const unchanged = [];
    const seen = new Set(resultRows.map((row) => row.fund));
    if (sseReady) {
      for (const [code, name] of SSE_FUNDS) if (!seen.has(code)) unchanged.push(`${code} ${name}`);
    }
    if (szOk) {
      for (const code of SZ_CODES) {
        if (!seen.has(code) && !notes.some((note) => note.includes(code))) {
          unchanged.push(szNames[code] ? `${code} ${szNames[code]}` : code);
        }
      }
    }
    summaryEl.innerHTML = `
      <p>对比 ${prev} → ${day}，变动 ${resultRows.length} 条。</p>
      <p>${unchanged.length ? "无变动：" + unchanged.join("、") : "所选范围内没有完全没动的基金。"}</p>
      ${notes.map((note) => `<p>${note}</p>`).join("")}
    `;
    render();
    toolbar.classList.remove("hidden");
    tableWrap.classList.remove("hidden");
    if (topRows.length) {
      topTitle.classList.remove("hidden");
      topWrap.classList.remove("hidden");
    }
    downloadBtn.classList.remove("hidden");
    setStatus("");
  } catch (error) {
    setStatus(`生成失败：${error.message || error}`, true);
  } finally {
    runBtn.disabled = false;
  }
}

async function boot() {
  try {
    const response = await fetch("../data/manifest.json");
    if (response.ok) manifest = await response.json();
  } catch (error) {
    manifest = { sseDates: [], szDates: [], priceDates: [] };
  }
  const latestArchive = [...(manifest.sseDates || [])].reverse()[0];
  const latest = latestArchive || lastWeekday(new Date());
  dayInput.value = iso(latest);
  const archivedBefore = [...(manifest.sseDates || [])].reverse().find((item) => item < latest);
  prevInput.value = iso(archivedBefore || shiftWeekday(latest, -1));
  setStatus("");
}

runBtn.addEventListener("click", generate);
downloadBtn.addEventListener("click", downloadExcel);
toolbar.addEventListener("click", (event) => {
  const button = event.target.closest("button[data-market]");
  if (!button) return;
  marketFilter = button.dataset.market;
  render();
});
boot();
