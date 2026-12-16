const $ = (id) => document.getElementById(id);

const DATA_URL = "./data/filing.xlsx";
const META_URL = "./data/meta.json";
const DOCS_URL = "https://docs.qq.com/sheet/DS0ZwRnVRS1NURnF1";

let workbook = null;
let meta = { source: DATA_URL, synced_at: null, docs_url: DOCS_URL };

function fmtScale(n) {
  const x = Number(n) || 0;
  if (Number.isInteger(x)) return x.toLocaleString("zh-CN");
  return x.toLocaleString("zh-CN", { maximumFractionDigits: 4 });
}

function setStatus(el, text, isError = false) {
  el.textContent = text || "";
  el.classList.toggle("error", !!isError);
}

function mondayOf(d = new Date()) {
  const x = new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()));
  const day = (x.getUTCDay() + 6) % 7;
  x.setUTCDate(x.getUTCDate() - day);
  return x;
}

function defaultWeek() {
  const start = mondayOf(new Date());
  const end = new Date(start);
  end.setUTCDate(start.getUTCDate() + 4);
  return [BeianEngine.isoDate(start), BeianEngine.isoDate(end)];
}

function weekOffset(weeksAgo) {
  const start = mondayOf(new Date());
  start.setUTCDate(start.getUTCDate() - weeksAgo * 7);
  const end = new Date(start);
  end.setUTCDate(start.getUTCDate() + 4);
  return [BeianEngine.isoDate(start), BeianEngine.isoDate(end)];
}

function monthRange(offset = 0) {
  const now = new Date();
  const y = now.getFullYear();
  const m = now.getMonth() + offset;
  const start = new Date(Date.UTC(y, m, 1));
  const end =
    offset === 0
      ? new Date(Date.UTC(now.getFullYear(), now.getMonth(), now.getDate()))
      : new Date(Date.UTC(y, m + 1, 0));
  return [BeianEngine.isoDate(start), BeianEngine.isoDate(end)];
}

function groupSpan(rows, key) {
  const counts = {};
  for (const r of rows) counts[r[key]] = (counts[r[key]] || 0) + 1;
  return counts;
}

function renderEstablish(data) {
  const body = $("tbodyEstablish");
  const foot = $("tfootEstablish");
  body.innerHTML = "";
  foot.innerHTML = "";
  const spans = groupSpan(data.rows, "category");
  const seen = {};
  for (const r of data.rows) {
    const tr = document.createElement("tr");
    let cat = "";
    if (!seen[r.category]) {
      seen[r.category] = true;
      cat = `<td rowspan="${spans[r.category]}">${r.category}</td>`;
    }
    tr.innerHTML = `${cat}<td>${r.product_type}</td><td class="num">${r.count}</td><td class="num">${fmtScale(r.scale)}</td>`;
    body.appendChild(tr);
  }
  foot.innerHTML = `<tr><td>合计</td><td>-</td><td class="num">${data.total_count}</td><td class="num">${fmtScale(data.total_scale)}</td></tr>`;
}

function renderChange(data) {
  const body = $("tbodyChange");
  const foot = $("tfootChange");
  body.innerHTML = "";
  foot.innerHTML = "";
  const spans = groupSpan(data.rows, "category");
  const seen = {};
  for (const r of data.rows) {
    const tr = document.createElement("tr");
    let cat = "";
    if (!seen[r.category]) {
      seen[r.category] = true;
      cat = `<td rowspan="${spans[r.category]}">${r.category}</td>`;
    }
    tr.innerHTML = `${cat}<td>${r.product_type}</td><td class="num">${r.count}</td>`;
    body.appendChild(tr);
  }
  foot.innerHTML = `<tr><td>合计</td><td>-</td><td class="num">${data.total_count}</td></tr>`;
}

function renderEnding(data) {
  const body = $("tbodyEnding");
  const foot = $("tfootEnding");
  body.innerHTML = "";
  foot.innerHTML = "";
  const spans = groupSpan(data.rows, "category");
  const seen = {};
  for (const r of data.rows) {
    const tr = document.createElement("tr");
    let cat = "";
    if (!seen[r.category]) {
      seen[r.category] = true;
      cat = `<td rowspan="${spans[r.category]}">${r.category}</td>`;
    }
    tr.innerHTML = `${cat}<td>${r.kind}</td><td class="num">${r.count}</td>`;
    body.appendChild(tr);
  }
  foot.innerHTML = `<tr><td>合计</td><td>-</td><td class="num">${data.total_count}</td></tr>`;
}

function renderAlerts(data) {
  const bits = [];
  if (data.change.unmatched_count) {
    bits.push(`<div class="note warn">变更有 <strong>${data.change.unmatched_count}</strong> 条未匹配产品类型，已从汇总剔除。</div>`);
  }
  if (data.establish.missing_scale_count) {
    bits.push(`<div class="note warn">成立有 <strong>${data.establish.missing_scale_count}</strong> 只规模为空，数量已计入、规模按 0。</div>`);
  }
  if (data.establish.skipped_count) {
    bits.push(`<div class="note">成立侧跳过 ${data.establish.skipped_count} 条（失败/无序号等）。</div>`);
  }
  $("alerts").innerHTML = bits.join("");

  const ul = $("unmatchedList");
  ul.innerHTML = "";
  const unmatched = data.change.unmatched || [];
  if (!unmatched.length) ul.innerHTML = "<li>无</li>";
  else {
    for (const item of unmatched) {
      const li = document.createElement("li");
      li.textContent = `${item.category || "?"} · ${item.name || ""}（${item.reason}）`;
      ul.appendChild(li);
    }
  }

  const cl = $("contentList");
  cl.innerHTML = "";
  const keys = Object.keys(data.content_breakdown || {});
  if (!keys.length) cl.innerHTML = "<li>区间内无变更/终止/清算记录</li>";
  else {
    for (const k of keys.sort()) {
      const li = document.createElement("li");
      li.textContent = `${k}：${data.content_breakdown[k]} 条`;
      cl.appendChild(li);
    }
  }
}

function updateTitles(m) {
  const tag = `${m.title} `;
  $("titleEstablish").textContent = `${tag}成立备案汇总`;
  $("titleChange").textContent = `${tag}变更备案汇总`;
  $("titleEnding").textContent = `${tag}终止、清算备案汇总`;
  const synced = meta.synced_at || "未知";
  $("sourceMeta").innerHTML = `数据同步 <strong>${synced}</strong>`;
}

function runSummary() {
  if (!workbook) {
    setStatus($("runStatus"), "数据尚未加载", true);
    return;
  }
  const start = $("startDate").value;
  const end = $("endDate").value;
  if (!start || !end) {
    setStatus($("runStatus"), "请选择日期", true);
    return;
  }
  try {
    const data = BeianEngine.summarizeWorkbook(workbook, {
      start,
      end,
      establishDateField: $("establishField").value,
      changeDateField: $("changeField").value,
      includeHostChange: $("includeHost").checked,
    });
    updateTitles(data.meta);
    renderEstablish(data.establish);
    renderChange(data.change);
    renderEnding(data.ending);
    renderAlerts(data);
    setStatus(
      $("runStatus"),
      `完成 · 成立 ${data.establish.matched_rows} · 变更 ${data.change.matched_rows} · 终止清算 ${data.ending.matched_rows}`
    );
  } catch (e) {
    setStatus($("runStatus"), String(e.message || e), true);
  }
}

async function loadWorkbook(buffer) {
  workbook = XLSX.read(buffer, { type: "array", cellDates: true });
  runSummary();
}

async function loadFromRepo() {
  setStatus($("sourceStatus"), "加载仓库数据…");
  try {
    const [bin, metaRes] = await Promise.all([
      fetch(`${DATA_URL}?t=${Date.now()}`).then((r) => {
        if (!r.ok) throw new Error(`filing.xlsx ${r.status}`);
        return r.arrayBuffer();
      }),
      fetch(`${META_URL}?t=${Date.now()}`)
        .then((r) => (r.ok ? r.json() : null))
        .catch(() => null),
    ]);
    if (metaRes) meta = { ...meta, ...metaRes };
    await loadWorkbook(bin);
    setStatus(
      $("sourceStatus"),
      `已加载同步数据 · sheets: ${(workbook.SheetNames || []).join(" / ")} · 同步于 ${meta.synced_at || "-"}`
    );
  } catch (e) {
    setStatus($("sourceStatus"), String(e.message || e), true);
  }
}

async function loadUpload(file) {
  setStatus($("sourceStatus"), `读取 ${file.name}…`);
  try {
    const buf = await file.arrayBuffer();
    meta = { ...meta, source: file.name, synced_at: new Date().toISOString().slice(0, 19).replace("T", " ") };
    await loadWorkbook(buf);
    setStatus($("sourceStatus"), `已用本地上传：${file.name}（不会写回仓库，刷新后恢复同步数据）`);
  } catch (e) {
    setStatus($("sourceStatus"), String(e.message || e), true);
  }
}

function bindPresets() {
  const box = $("presets");
  const items = [
    ["本周", () => weekOffset(0)],
    ["上周", () => weekOffset(1)],
    ["本月", () => monthRange(0)],
    ["上月", () => monthRange(-1)],
    ["1207-1211", () => ["2026-12-07", "2026-12-11"]],
  ];
  for (const [label, fn] of items) {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "chip";
    btn.textContent = label;
    btn.addEventListener("click", () => {
      const [a, b] = fn();
      $("startDate").value = a;
      $("endDate").value = b;
      [...box.querySelectorAll(".chip")].forEach((c) => c.classList.remove("active"));
      btn.classList.add("active");
      runSummary();
    });
    box.appendChild(btn);
  }
}

function init() {
  const [a, b] = defaultWeek();
  $("startDate").value = a;
  $("endDate").value = b;
  bindPresets();

  $("docsLink").href = DOCS_URL;
  $("btnRun").addEventListener("click", runSummary);
  $("btnReload").addEventListener("click", loadFromRepo);
  $("fileInput").addEventListener("change", (e) => {
    const f = e.target.files && e.target.files[0];
    if (f) loadUpload(f);
  });
  $("establishField").addEventListener("change", runSummary);
  $("changeField").addEventListener("change", runSummary);
  $("includeHost").addEventListener("change", runSummary);

  loadFromRepo();
}

init();
