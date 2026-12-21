const $ = (id) => document.getElementById(id);

const DATA_URL = "./data/filing.json";
const META_URL = "./data/meta.json";
const DOCS_URL = "https://docs.qq.com/sheet/DS0ZwRnVRS1NURnF1";
const SYNC_URL = "https://beian-sync-proxy.app.workbuddy.host/api/snapshot?fresh=1&sharecode=T6P3I6X3CY";

let snapshot = null;
let meta = { synced_at: null, docs_url: DOCS_URL };
let runTimer = null;

function fmtScale(n) {
  // 底层存万元，展示亿元
  const yi = (Number(n) || 0) / 10000;
  if (Math.abs(yi) < 0.00005) return "0";
  return yi.toLocaleString("zh-CN", { maximumFractionDigits: 4 });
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

function fillTable(body, foot, htmlBody, htmlFoot) {
  // 一次写 innerHTML，避免逐行 append 触发多次回流
  body.innerHTML = htmlBody;
  foot.innerHTML = htmlFoot;
}

function renderEstablish(data) {
  const spans = groupSpan(data.rows, "category");
  const seen = {};
  let html = "";
  for (const r of data.rows) {
    let cat = "";
    if (!seen[r.category]) {
      seen[r.category] = true;
      cat = `<td rowspan="${spans[r.category]}">${r.category}</td>`;
    }
    html += `<tr>${cat}<td>${r.product_type}</td><td class="num">${r.count}</td><td class="num">${fmtScale(r.scale)}</td></tr>`;
  }
  fillTable(
    $("tbodyEstablish"),
    $("tfootEstablish"),
    html,
    `<tr><td>合计</td><td>-</td><td class="num">${data.total_count}</td><td class="num">${fmtScale(data.total_scale)}</td></tr>`
  );
}

function renderChange(data) {
  const spans = groupSpan(data.rows, "category");
  const seen = {};
  let html = "";
  for (const r of data.rows) {
    let cat = "";
    if (!seen[r.category]) {
      seen[r.category] = true;
      cat = `<td rowspan="${spans[r.category]}">${r.category}</td>`;
    }
    html += `<tr>${cat}<td>${r.product_type}</td><td class="num">${r.count}</td></tr>`;
  }
  fillTable(
    $("tbodyChange"),
    $("tfootChange"),
    html,
    `<tr><td>合计</td><td>-</td><td class="num">${data.total_count}</td></tr>`
  );
}

function renderEnding(data) {
  const spans = groupSpan(data.rows, "category");
  const seen = {};
  let html = "";
  for (const r of data.rows) {
    let cat = "";
    if (!seen[r.category]) {
      seen[r.category] = true;
      cat = `<td rowspan="${spans[r.category]}">${r.category}</td>`;
    }
    html += `<tr>${cat}<td>${r.kind}</td><td class="num">${r.count}</td></tr>`;
  }
  fillTable(
    $("tbodyEnding"),
    $("tfootEnding"),
    html,
    `<tr><td>合计</td><td>-</td><td class="num">${data.total_count}</td></tr>`
  );
}

function renderAlerts(data) {
  const bits = [];
  if (data.change.unmatched_count) {
    bits.push(`<div class="note warn">变更有 <strong>${data.change.unmatched_count}</strong> 条未匹配产品类型，已从汇总剔除。</div>`);
  }
  if (data.establish.missing_scale_count) {
    bits.push(`<div class="note warn">成立有 <strong>${data.establish.missing_scale_count}</strong> 只规模为空，数量已计入、规模按 0。</div>`);
  }
  $("alerts").innerHTML = bits.join("");

  const unmatched = data.change.unmatched || [];
  $("unmatchedList").innerHTML = unmatched.length
    ? unmatched.map((item) => `<li>${item.category || "?"} · ${item.name || ""}（${item.reason}）</li>`).join("")
    : "<li>无</li>";

  const breakdown = data.content_breakdown || {};
  const keys = Object.keys(breakdown);
  $("contentList").innerHTML = keys.length
    ? keys.sort().map((k) => `<li>${k}：${breakdown[k]} 条</li>`).join("")
    : "<li>区间内无变更/终止/清算记录</li>";
}

function updateTitles(m) {
  const tag = `${m.title} `;
  $("titleEstablish").textContent = `${tag}成立备案汇总`;
  $("titleChange").textContent = `${tag}变更备案汇总`;
  $("titleEnding").textContent = `${tag}终止、清算备案汇总`;
  $("chartTitleEstablish").textContent = `${tag}成立备案构成`;
  $("chartTitleChange").textContent = `${tag}变更备案构成`;
  $("chartTitleEnding").textContent = `${tag}终止、清算构成`;
  $("sourceMeta").innerHTML = `数据同步 <strong>${meta.synced_at || "-"}</strong>`;
}

function runSummaryNow() {
  if (!snapshot) {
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
    const t0 = performance.now();
    const data = BeianEngine.summarizeSnapshot(snapshot, {
      start,
      end,
      establishDateField: $("establishField").value,
      changeDateField: $("changeField").value,
      endingDateField: $("endingField").value,
      includeHostChange: $("includeHost").checked,
    });
    updateTitles(data.meta);
    renderEstablish(data.establish);
    renderChange(data.change);
    renderEnding(data.ending);
    BeianCharts.renderEstablishChart($("chartEstablish"), data.establish);
    BeianCharts.renderTypeChart($("chartChange"), data.change, `${data.change.total_count}只`);
    BeianCharts.renderEndingChart($("chartEnding"), data.ending);
    renderAlerts(data);
    const ms = Math.round(performance.now() - t0);
    setStatus(
      $("runStatus"),
      `完成 ${ms}ms · 成立 ${data.establish.matched_rows} · 变更 ${data.change.matched_rows} · 终止清算 ${data.ending.matched_rows}`
    );
  } catch (e) {
    setStatus($("runStatus"), String(e.message || e), true);
  }
}

function runSummary() {
  if (runTimer) clearTimeout(runTimer);
  runTimer = setTimeout(runSummaryNow, 0);
}

async function loadFromRepo(forceSync = false) {
  setStatus($("sourceStatus"), forceSync ? "正在从腾讯文档同步…（约 10 秒）" : "加载中…");
  try {
    if (forceSync) {
      const res = await fetch(SYNC_URL, { cache: "no-store" });
      if (!res.ok) throw new Error(`同步失败 ${res.status}`);
      const payload = await res.json();
      if (!payload?.snapshot) throw new Error("同步返回没有数据");
      snapshot = payload.snapshot;
      meta = { ...meta, ...(payload.meta || {}) };
    } else {
      const bust = `t=${Date.now()}`;
      const [snapRes, metaRes] = await Promise.all([
        fetch(`${DATA_URL}?${bust}`),
        fetch(`${META_URL}?${bust}`).catch(() => null),
      ]);
      if (!snapRes.ok) throw new Error(`filing.json ${snapRes.status}`);
      snapshot = await snapRes.json();
      if (metaRes && metaRes.ok) {
        meta = { ...meta, ...(await metaRes.json()) };
      }
    }
    const c = snapshot.counts || {};
    const suffix = forceSync ? " · 实时同步" : "";
    setStatus(
      $("sourceStatus"),
      `已加载 · 成立 ${c.establish || 0} 条 · 变更终止 ${c.change || 0} 条 · 同步于 ${meta.synced_at || "-"}${suffix}`
    );
    runSummaryNow();
  } catch (e) {
    if (forceSync) setStatus($("sourceStatus"), `实时同步失败：${String(e.message || e)}；当前仍显示上一次快照。`, true);
    else setStatus($("sourceStatus"), String(e.message || e), true);
  }
}

function syncDateFieldsBySpan(start, end) {
  if (!start || !end) return;
  const days = Math.round((new Date(end) - new Date(start)) / 86400000) + 1;
  $("changeField").value = "生效时间";
  $("endingField").value = days <= 7 ? "提交日期" : "生效时间";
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
      syncDateFieldsBySpan(a, b);
      [...box.querySelectorAll(".chip")].forEach((c) => c.classList.remove("active"));
      btn.classList.add("active");
      runSummary();
    });
    box.appendChild(btn);
  }
}

function init() {
  const [a, b] = weekOffset(0);
  $("startDate").value = a;
  $("endDate").value = b;
  syncDateFieldsBySpan(a, b);
  bindPresets();
  $("docsLink").href = DOCS_URL;
  $("btnRun").addEventListener("click", runSummary);
  $("btnReload").addEventListener("click", () => loadFromRepo(true));
  const onDateChange = () => {
    syncDateFieldsBySpan($("startDate").value, $("endDate").value);
    runSummary();
  };
  $("startDate").addEventListener("change", onDateChange);
  $("endDate").addEventListener("change", onDateChange);
  $("establishField").addEventListener("change", runSummary);
  $("changeField").addEventListener("change", runSummary);
  $("endingField").addEventListener("change", runSummary);
  $("includeHost").addEventListener("change", runSummary);
  $("btnParse").addEventListener("click", previewNotice);
  $("btnClearNotice").addEventListener("click", () => {
    $("noticeInput").value = "";
    $("parsePreview").hidden = true;
    setStatus($("parseStatus"), "");
  });
  loadFromRepo();
}

function previewNotice() {
  const text = $("noticeInput").value.trim();
  if (!text) {
    setStatus($("parseStatus"), "请先粘贴发行通知文字", true);
    return;
  }
  const { row, notes, missing } = NoticeParser.parseNotice(text);
  const order = [
    "类型", "产品简称", "产品全称", "发行第一天", "发行最后一天", "成立时间", "提交日期",
    "备案截至时间", "月份", "规模（万元）", "产品类型", "投资部门", "投资经理", "市场部门",
    "客户经理", "委托人", "代销机构", "托管行", "产品经理", "投资策略", "成立规则", "产品代码",
  ];
  $("parseBody").innerHTML = order
    .map((k) => `<tr><td>${k}</td><td>${row[k] || "—"}</td></tr>`)
    .join("");
  const extra = [];
  if (missing.length) extra.push(`未识别：${missing.join("、")}`);
  extra.push(...notes);
  $("parseNotes").innerHTML = extra.map((x) => `<li>${x}</li>`).join("");
  $("parsePreview").hidden = false;
  setStatus($("parseStatus"), "已识别，仅预览，未写入文档");
}

init();
