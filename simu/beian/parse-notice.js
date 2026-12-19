/* 从发行通知粘贴文本识别成立备案字段。只预览，不写入。 */
(function () {
  const HOLIDAYS = new Set([
    "2026-01-01", "2026-01-02",
    "2026-02-16", "2026-02-17", "2026-02-18", "2026-02-19", "2026-02-20",
    "2026-04-06",
    "2026-05-01", "2026-05-04", "2026-05-05",
    "2026-06-19",
    "2026-09-25",
    "2026-10-01", "2026-10-02", "2026-10-05", "2026-10-06", "2026-10-07",
    "2027-01-01",
  ]);
  const MAKEUP = new Set([
    "2026-01-04", "2026-02-14", "2026-02-28",
    "2026-05-09", "2026-09-20", "2026-10-10",
  ]);

  const DEPT = {
    固收: "固定收益投资部",
    固定收益: "固定收益投资部",
    基金: "基金投资部",
    FOF: "基金投资部",
    权益: "权益投资部",
    量化: "量化投资部",
    多资产: "多资产策略投资部",
    综合策略: "综合策略投资部",
  };
  const MARKET = {
    机构: "机构企业客户部",
    财富: "财富管理部",
    产品: "产品管理部",
    北京: "北京分公司",
  };

  function iso(d) {
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
  }
  function parseISO(s) {
    const m = String(s).match(/(\d{4})[./-](\d{1,2})[./-](\d{1,2})/);
    if (!m) return null;
    return new Date(+m[1], +m[2] - 1, +m[3]);
  }
  function isWorkday(d) {
    const k = iso(d);
    if (MAKEUP.has(k)) return true;
    if (HOLIDAYS.has(k)) return false;
    const w = d.getDay();
    return w !== 0 && w !== 6;
  }
  function addWorkdays(d, n) {
    const x = new Date(d.getTime());
    let left = n;
    while (left > 0) {
      x.setDate(x.getDate() + 1);
      if (isWorkday(x)) left -= 1;
    }
    return x;
  }

  function norm(text) {
    return String(text || "")
      .replace(/\u00a0/g, " ")
      .replace(/[：:]/g, "：")
      .replace(/\r/g, "");
  }

  const STOP = "产品名称|产品全称|产品代码|发行起始日期|发行第一天|发行开始日期|发行结束日期|发行最后一天|发行截止日期|托管人|托管行|销售机构|代销机构|产品经理|产品类型|投资策略|委托人";

  function grab(text, labels) {
    for (const lab of labels) {
      const re = new RegExp(lab + "\\s*：?\\s*(.+?)(?=\\s*(?:" + STOP + ")|\\n|$)");
      const m = text.match(re);
      if (m && m[1].trim() && m[1].trim() !== lab) return m[1].replace(/\t/g, " ").trim();
    }
    return "";
  }

  function firstDate(text, labels) {
    for (const lab of labels) {
      const re = new RegExp(lab + "[\\s\\S]{0,24}?(\\d{4}[./-]\\d{1,2}[./-]\\d{1,2})");
      const m = text.match(re);
      if (m) {
        const d = parseISO(m[1]);
        if (d) return iso(d);
      }
    }
    return "";
  }

  function names(s) {
    return String(s || "")
      .replace(/[，,、;/|]/g, " ")
      .split(/\s+/)
      .map((x) => x.trim())
      .filter((x) => x && !/^(固收|固定收益|基金|权益|量化|多资产|综合策略|机构|财富|产品|北京)$/.test(x));
  }

  function shortName(full) {
    return String(full || "")
      .replace(/^国泰海通/, "")
      .replace(/(集合|单一)资产管理计划$/, "")
      .trim();
  }

  function categoryOf(full, text) {
    if (/单一资产管理计划/.test(full) || /单一/.test(text.slice(0, 80))) return "单一";
    if (/集合资产管理计划/.test(full) || /集合/.test(text.slice(0, 80))) return "集合";
    return "";
  }

  function salesOrg(text) {
    const block = grab(text, ["销售机构", "代销机构"]);
    if (!block) {
      const m = text.match(/销售机构[\s\S]{0,40}?([^\n]+)/);
      return m ? m[1].replace(/中国证监会认可.*/, "").trim() : "";
    }
    return block.replace(/中国证监会认可.*/, "").trim();
  }

  function parseNotice(raw) {
    const text = norm(raw);
    const notes = [];
    const full =
      grab(text, ["产品名称", "产品全称"]) ||
      ((text.match(/国泰海通[^\n\t]{2,40}资产管理计划/) || [])[0] || "");
    const cat = categoryOf(full, text);
    const start = firstDate(text, ["发行起始日期", "发行第一天", "发行开始日期"]);
    const end = firstDate(text, ["发行结束日期", "发行最后一天", "发行截止日期"]);
    const tMatch = text.match(/T\s*\+\s*([12])/i);
    const tPlus = tMatch ? +tMatch[1] : null;

    let establish = "";
    let deadline = "";
    let month = "";
    if (end && tPlus) {
      const endD = parseISO(end);
      const estD = addWorkdays(endD, tPlus);
      establish = iso(estD);
      deadline = iso(addWorkdays(endD, 5));
      month = `${estD.getMonth() + 1}月`;
    } else if (end && !tPlus) {
      notes.push("未识别到 T+1 或 T+2，成立日暂未推算");
    }

    const typeLine = (text.match(/产品类型：\s*([^\n，,、]+)/) || [])[1] || "";
    const strategy = (text.match(/投资策略：\s*([^\n，,、]+)/) || [])[1] || "";

    let investDept = "";
    let managers = "";
    const inv = text.match(/投资\s*([^\n：:]{0,8})：\s*([^\n]+)/);
    if (inv) {
      const key = inv[1].trim();
      investDept = DEPT[key] || key;
      managers = names(inv[2]).join("、");
      if (!DEPT[key] && key) notes.push(`投资部门按原文「${key}」暂记，请核对`);
    }

    let market = "";
    let clients = "";
    const mk = text.match(/(?:^|\n)\s*(机构|财富|产品|北京)[^\n]*/);
    if (mk) {
      market = MARKET[mk[1]] || mk[1];
      clients = names(mk[0].replace(mk[1], "")).join("、");
    }

    const pm = grab(text, ["产品经理"]);
    if (pm === "XXX" || pm === "xxx") notes.push("产品经理仍是 XXX，写入前需改成真名");

    let client = "";
    if (cat === "集合") client = "-";
    else if (cat === "单一") {
      client = grab(text, ["委托人", "客户名称", "客户"]) || "";
      if (!client) notes.push("单一产品未识别到委托人姓名");
    }

    const scaleRaw = grab(text, ["初始募集期及存续期规模上限", "规模上限", "规模"]);
    let scale = "";
    if (scaleRaw && !/不设/.test(scaleRaw)) {
      const n = scaleRaw.match(/[\d.]+/);
      if (n) scale = n[0];
    } else if (/不设规模上限/.test(text)) {
      notes.push("通知写明不设规模上限，成立规模需成立后补");
    }

    const row = {
      类型: cat,
      产品简称: shortName(full),
      发行第一天: start,
      发行最后一天: end,
      成立时间: establish,
      提交日期: "",
      备案截至时间: deadline,
      产品全称: full,
      月份: month,
      "规模（万元）": scale,
      产品类型: typeLine.trim(),
      投资部门: investDept,
      投资经理: managers,
      市场部门: market,
      客户经理: clients,
      委托人: client,
      代销机构: salesOrg(text),
      托管行: grab(text, ["托管人", "托管行"]),
      产品经理: pm,
      投资策略: strategy.trim(),
      产品代码: ((text.match(/产品代码\s*：?\s*([A-Za-z0-9]+)/) || [])[1] || ""),
      成立规则: tPlus ? `T+${tPlus}，按工作日` : "",
    };

    const missing = Object.entries(row)
      .filter(([k, v]) => !v && !["提交日期", "规模（万元）", "产品代码", "成立规则"].includes(k))
      .map(([k]) => k);

    return { row, notes, missing };
  }

  window.NoticeParser = { parseNotice };
})();
