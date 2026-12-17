/* 同心圈图：纯 SVG，无外部图表库 */
(function () {
  const CAT_COLOR = { 集合: "#1b6b7a", 单一: "#c17a3a" };
  const TYPE_COLOR = {
    固定收益类: "#3d7a55",
    权益类: "#c45c4a",
    混合类: "#3f5f8a",
    期货和衍生品类: "#7a5d96",
    终止: "#9a4545",
    清算: "#4d6d7a",
  };

  function polar(cx, cy, r, a) {
    const rad = ((a - 90) * Math.PI) / 180;
    return [cx + r * Math.cos(rad), cy + r * Math.sin(rad)];
  }

  function arcPath(cx, cy, r0, r1, a0, a1) {
    const sweep = a1 - a0;
    if (sweep <= 0.05) return "";
    const large = sweep > 180 ? 1 : 0;
    const [x0, y0] = polar(cx, cy, r1, a0);
    const [x1, y1] = polar(cx, cy, r1, a1);
    const [x2, y2] = polar(cx, cy, r0, a1);
    const [x3, y3] = polar(cx, cy, r0, a0);
    if (sweep >= 359.9) {
      return [
        `M ${cx} ${cy - r1}`,
        `A ${r1} ${r1} 0 1 1 ${cx - 0.01} ${cy - r1}`,
        `M ${cx} ${cy - r0}`,
        `A ${r0} ${r0} 0 1 0 ${cx - 0.01} ${cy - r0}`,
        "Z",
      ].join(" ");
    }
    return [
      `M ${x0} ${y0}`,
      `A ${r1} ${r1} 0 ${large} 1 ${x1} ${y1}`,
      `L ${x2} ${y2}`,
      `A ${r0} ${r0} 0 ${large} 0 ${x3} ${y3}`,
      "Z",
    ].join(" ");
  }

  function colorOf(label) {
    return CAT_COLOR[label] || TYPE_COLOR[label] || "#8a8175";
  }

  function fmt(n, unit) {
    const x = Number(n) || 0;
    const s = Number.isInteger(x) ? String(x) : x.toFixed(2);
    return unit ? `${s}${unit}` : s;
  }

  function ringSlices(items) {
    const total = items.reduce((s, it) => s + (Number(it.value) || 0), 0);
    return { total, items: items.filter((it) => (Number(it.value) || 0) > 0) };
  }

  function drawRing(svg, cx, cy, r0, r1, items, unit) {
    const { total, items: live } = ringSlices(items);
    if (!total || !live.length) {
      const p = document.createElementNS("http://www.w3.org/2000/svg", "circle");
      p.setAttribute("cx", cx);
      p.setAttribute("cy", cy);
      p.setAttribute("r", (r0 + r1) / 2);
      p.setAttribute("fill", "none");
      p.setAttribute("stroke", "#e4ddd0");
      p.setAttribute("stroke-width", String(r1 - r0));
      svg.appendChild(p);
      return;
    }
    let angle = 0;
    for (const it of live) {
      const sweep = (Number(it.value) / total) * 360;
      const path = document.createElementNS("http://www.w3.org/2000/svg", "path");
      path.setAttribute("d", arcPath(cx, cy, r0, r1, angle, angle + sweep));
      path.setAttribute("fill", colorOf(it.label));
      path.setAttribute("stroke", "#fffdf8");
      path.setAttribute("stroke-width", "1.5");
      const title = document.createElementNS("http://www.w3.org/2000/svg", "title");
      title.textContent = `${it.label} ${fmt(it.value, unit)}`;
      path.appendChild(title);
      svg.appendChild(path);
      angle += sweep;
    }
  }

  function legendHtml(rings) {
    return rings
      .map((ring) => {
        const bits = ring.items
          .filter((it) => (Number(it.value) || 0) > 0)
          .map(
            (it) =>
              `<span class="lg"><i style="background:${colorOf(it.label)}"></i>${it.label} ${fmt(it.value, ring.unit)}</span>`
          )
          .join("");
        return `<div class="lg-row"><b>${ring.name}</b>${bits || "<span class='lg muted'>无</span>"}</div>`;
      })
      .join("");
  }

  function drawSunburst(host, rings, centerText) {
    host.innerHTML = "";
    const wrap = document.createElement("div");
    wrap.className = "chart-wrap";

    const size = 220;
    const cx = size / 2;
    const cy = size / 2;
    const svg = document.createElementNS("http://www.w3.org/2000/svg", "svg");
    svg.setAttribute("viewBox", `0 0 ${size} ${size}`);
    svg.setAttribute("width", "100%");
    svg.setAttribute("height", "220");
    svg.setAttribute("role", "img");

    const n = rings.length;
    // rings[0] 最内圈；半径由内到外
    const bands =
      n === 3
        ? [
            [28, 50],
            [52, 76],
            [78, 104],
          ]
        : [
            [30, 60],
            [62, 104],
          ];

    for (let i = n - 1; i >= 0; i--) {
      const [r0, r1] = bands[i];
      drawRing(svg, cx, cy, r0, r1, rings[i].items, rings[i].unit);
    }

    const hole = document.createElementNS("http://www.w3.org/2000/svg", "circle");
    hole.setAttribute("cx", cx);
    hole.setAttribute("cy", cy);
    hole.setAttribute("r", n === 3 ? 26 : 28);
    hole.setAttribute("fill", "#fffdf8");
    svg.appendChild(hole);

    const text = document.createElementNS("http://www.w3.org/2000/svg", "text");
    text.setAttribute("x", cx);
    text.setAttribute("y", cy + 4);
    text.setAttribute("text-anchor", "middle");
    text.setAttribute("class", "chart-center");
    text.textContent = centerText || "";
    svg.appendChild(text);

    wrap.appendChild(svg);
    const legend = document.createElement("div");
    legend.className = "chart-legend";
    legend.innerHTML = legendHtml(rings);
    wrap.appendChild(legend);
    host.appendChild(wrap);
  }

  function sumBy(rows, key, valueKey) {
    const map = {};
    for (const r of rows) {
      const k = r[key];
      map[k] = (map[k] || 0) + (Number(r[valueKey]) || 0);
    }
    return map;
  }

  function renderEstablishChart(host, data) {
    const byCat = sumBy(data.rows, "category", "count");
    const byType = sumBy(data.rows, "product_type", "count");
    const scaleByType = sumBy(data.rows, "product_type", "scale");
    drawSunburst(
      host,
      [
        {
          name: "分类数量",
          unit: "只",
          items: [
            { label: "集合", value: byCat["集合"] || 0 },
            { label: "单一", value: byCat["单一"] || 0 },
          ],
        },
        {
          name: "类型数量",
          unit: "只",
          items: ["固定收益类", "权益类", "混合类", "期货和衍生品类"].map((t) => ({
            label: t,
            value: byType[t] || 0,
          })),
        },
        {
          name: "类型规模",
          unit: "万",
          items: ["固定收益类", "权益类", "混合类", "期货和衍生品类"].map((t) => ({
            label: t,
            value: scaleByType[t] || 0,
          })),
        },
      ],
      `${data.total_count}只`
    );
  }

  function renderTypeChart(host, data, center) {
    const byCat = sumBy(data.rows, "category", "count");
    const byType = sumBy(data.rows, "product_type", "count");
    drawSunburst(
      host,
      [
        {
          name: "分类数量",
          unit: "只",
          items: [
            { label: "集合", value: byCat["集合"] || 0 },
            { label: "单一", value: byCat["单一"] || 0 },
          ],
        },
        {
          name: "类型数量",
          unit: "只",
          items: ["固定收益类", "权益类", "混合类", "期货和衍生品类"].map((t) => ({
            label: t,
            value: byType[t] || 0,
          })),
        },
      ],
      center
    );
  }

  function renderEndingChart(host, data) {
    const byCat = sumBy(data.rows, "category", "count");
    const byKind = sumBy(data.rows, "kind", "count");
    drawSunburst(
      host,
      [
        {
          name: "分类数量",
          unit: "只",
          items: [
            { label: "集合", value: byCat["集合"] || 0 },
            { label: "单一", value: byCat["单一"] || 0 },
          ],
        },
        {
          name: "终止/清算",
          unit: "只",
          items: [
            { label: "终止", value: byKind["终止"] || 0 },
            { label: "清算", value: byKind["清算"] || 0 },
          ],
        },
      ],
      `${data.total_count}只`
    );
  }

  window.BeianCharts = { renderEstablishChart, renderTypeChart, renderEndingChart };
})();
