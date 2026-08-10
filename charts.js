// Small, dependency-free SVG chart helpers.
// Follows: single axis, thin marks, rounded column caps, hairline grid, hover tooltip.

const SVG_NS = "http://www.w3.org/2000/svg";

function svgEl(tag, attrs = {}) {
  const el = document.createElementNS(SVG_NS, tag);
  for (const [k, v] of Object.entries(attrs)) el.setAttribute(k, v);
  return el;
}

function fmtNum(n) {
  if (n === null || n === undefined || Number.isNaN(n)) return "-";
  return Math.round(n).toLocaleString("ja-JP");
}

function niceMax(value) {
  if (value <= 0) return 10;
  const exp = Math.floor(Math.log10(value));
  const base = Math.pow(10, exp);
  const steps = [1, 2, 2.5, 5, 10];
  for (const s of steps) {
    if (value <= s * base) return s * base;
  }
  return 10 * base;
}

function roundedTopBarPath(x, y, w, h, r) {
  const rr = Math.max(0, Math.min(r, w / 2, h));
  if (h <= 0) return "";
  return `M ${x},${y + rr}
          Q ${x},${y} ${x + rr},${y}
          L ${x + w - rr},${y}
          Q ${x + w},${y} ${x + w},${y + rr}
          L ${x + w},${y + h}
          L ${x},${y + h} Z`;
}

const tooltipEl = document.getElementById("tooltip");

function showTooltip(evt, html) {
  tooltipEl.innerHTML = html;
  tooltipEl.classList.remove("hidden");
  moveTooltip(evt);
}
function moveTooltip(evt) {
  tooltipEl.style.left = evt.clientX + "px";
  tooltipEl.style.top = evt.clientY + "px";
}
function hideTooltip() {
  tooltipEl.classList.add("hidden");
}

/**
 * Vertical column chart, single series.
 * items: [{label, value, note}]
 */
function renderBarChart(container, items, opts = {}) {
  container.innerHTML = "";
  const color = opts.color || "var(--series-1)";
  const W = opts.width || 720;
  const H = opts.height || 260;
  const margin = { top: 18, right: 12, bottom: 30, left: 54 };
  const plotW = W - margin.left - margin.right;
  const plotH = H - margin.top - margin.bottom;

  const maxVal = niceMax(Math.max(1, ...items.map((d) => d.value || 0)));
  const tickCount = 4;

  const svg = svgEl("svg", {
    viewBox: `0 0 ${W} ${H}`,
    class: "svg-chart",
    role: "img",
    "aria-label": opts.ariaLabel || "bar chart",
  });

  // gridlines + y ticks
  for (let i = 0; i <= tickCount; i++) {
    const val = (maxVal / tickCount) * i;
    const y = margin.top + plotH - (val / maxVal) * plotH;
    svg.appendChild(
      svgEl("line", {
        x1: margin.left, x2: margin.left + plotW, y1: y, y2: y,
        stroke: "var(--grid)", "stroke-width": 1,
      })
    );
    const label = svgEl("text", {
      x: margin.left - 8, y: y + 4, "text-anchor": "end",
      fill: "var(--text-muted)", "font-size": 11,
    });
    label.textContent = fmtNum(val);
    svg.appendChild(label);
  }

  // baseline
  svg.appendChild(
    svgEl("line", {
      x1: margin.left, x2: margin.left + plotW,
      y1: margin.top + plotH, y2: margin.top + plotH,
      stroke: "var(--baseline)", "stroke-width": 1,
    })
  );

  const slot = plotW / items.length;
  const barW = Math.min(24, slot * 0.55);

  items.forEach((d, i) => {
    const x = margin.left + i * slot + (slot - barW) / 2;
    const h = maxVal > 0 ? (d.value / maxVal) * plotH : 0;
    const y = margin.top + plotH - h;

    const group = svgEl("g", { style: "cursor:pointer" });
    const hit = svgEl("rect", {
      x: margin.left + i * slot, y: margin.top,
      width: slot, height: plotH, fill: "transparent",
    });
    const bar = svgEl("path", {
      d: roundedTopBarPath(x, y, barW, Math.max(h, 0), 4),
      fill: color,
    });
    group.appendChild(hit);
    group.appendChild(bar);

    group.addEventListener("mousemove", (evt) => {
      showTooltip(evt, `<b>${d.label}</b><br>${fmtNum(d.value)}${opts.unit || ""}${d.note ? "<br>" + d.note : ""}`);
    });
    group.addEventListener("mouseleave", hideTooltip);

    svg.appendChild(group);

    const label = svgEl("text", {
      x: margin.left + i * slot + slot / 2, y: margin.top + plotH + 18,
      "text-anchor": "middle", fill: "var(--text-muted)", "font-size": 11,
    });
    label.textContent = d.label;
    svg.appendChild(label);
  });

  container.appendChild(svg);
}

/**
 * Line chart, single series, with cumulative-style end label.
 * items: [{label, value}]
 */
function renderLineChart(container, items, opts = {}) {
  container.innerHTML = "";
  const color = opts.color || "var(--series-1)";
  const W = opts.width || 720;
  const H = opts.height || 260;
  const margin = { top: 18, right: 56, bottom: 30, left: 54 };
  const plotW = W - margin.left - margin.right;
  const plotH = H - margin.top - margin.bottom;

  const maxVal = niceMax(Math.max(1, ...items.map((d) => d.value || 0)));
  const tickCount = 4;

  const svg = svgEl("svg", {
    viewBox: `0 0 ${W} ${H}`,
    class: "svg-chart",
    role: "img",
    "aria-label": opts.ariaLabel || "line chart",
  });

  for (let i = 0; i <= tickCount; i++) {
    const val = (maxVal / tickCount) * i;
    const y = margin.top + plotH - (val / maxVal) * plotH;
    svg.appendChild(
      svgEl("line", {
        x1: margin.left, x2: margin.left + plotW, y1: y, y2: y,
        stroke: "var(--grid)", "stroke-width": 1,
      })
    );
    const label = svgEl("text", {
      x: margin.left - 8, y: y + 4, "text-anchor": "end",
      fill: "var(--text-muted)", "font-size": 11,
    });
    label.textContent = fmtNum(val);
    svg.appendChild(label);
  }
  svg.appendChild(
    svgEl("line", {
      x1: margin.left, x2: margin.left + plotW,
      y1: margin.top + plotH, y2: margin.top + plotH,
      stroke: "var(--baseline)", "stroke-width": 1,
    })
  );

  const stepX = items.length > 1 ? plotW / (items.length - 1) : 0;
  const points = items.map((d, i) => ({
    x: margin.left + i * stepX,
    y: margin.top + plotH - (maxVal > 0 ? (d.value / maxVal) * plotH : 0),
    ...d,
  }));

  const pathD = points.map((p, i) => `${i === 0 ? "M" : "L"} ${p.x},${p.y}`).join(" ");
  svg.appendChild(svgEl("path", { d: pathD, fill: "none", stroke: color, "stroke-width": 2, "stroke-linejoin": "round", "stroke-linecap": "round" }));

  points.forEach((p, i) => {
    const group = svgEl("g", { style: "cursor:pointer" });
    const hit = svgEl("circle", { cx: p.x, cy: p.y, r: 14, fill: "transparent" });
    const ring = svgEl("circle", { cx: p.x, cy: p.y, r: 5, fill: "var(--surface-1)" });
    const dot = svgEl("circle", { cx: p.x, cy: p.y, r: 4, fill: color });
    group.appendChild(hit);
    group.appendChild(ring);
    group.appendChild(dot);
    group.addEventListener("mousemove", (evt) => {
      showTooltip(evt, `<b>${p.label}</b><br>${fmtNum(p.value)}${opts.unit || ""}`);
    });
    group.addEventListener("mouseleave", hideTooltip);
    svg.appendChild(group);

    const label = svgEl("text", {
      x: p.x, y: margin.top + plotH + 18,
      "text-anchor": "middle", fill: "var(--text-muted)", "font-size": 11,
    });
    label.textContent = p.label;
    svg.appendChild(label);
  });

  if (points.length) {
    const last = points[points.length - 1];
    const endLabel = svgEl("text", {
      x: last.x + 8, y: last.y + 4,
      fill: "var(--text-primary)", "font-size": 12, "font-weight": 700,
    });
    endLabel.textContent = fmtNum(last.value);
    svg.appendChild(endLabel);
  }

  container.appendChild(svg);
}

/**
 * Horizontal ranking bars, single hue (magnitude comparison, not identity).
 * items: [{label, value}]
 */
function renderHBarRanking(container, items, opts = {}) {
  container.innerHTML = "";
  const maxVal = Math.max(1, ...items.map((d) => d.value || 0));
  items.forEach((d, i) => {
    const row = document.createElement("div");
    row.className = "rank-row";
    const pct = Math.max(2, (d.value / maxVal) * 100);
    row.innerHTML = `
      <span class="rank-idx">${i + 1}</span>
      <span class="rank-name" title="${d.label}">${d.label}</span>
      <span class="rank-bar-track"><span class="rank-bar-fill" style="width:${pct}%"></span></span>
      <span class="rank-value">${fmtNum(d.value)}${opts.unit || ""}</span>
    `;
    container.appendChild(row);
  });
}

/**
 * Grouped/categorical vertical bars for course breakdown.
 * items: [{label, value, color}]
 */
function renderCategoricalBarChart(container, items, opts = {}) {
  renderBarChartMultiColor(container, items, opts);
}

function renderBarChartMultiColor(container, items, opts = {}) {
  container.innerHTML = "";
  const W = opts.width || 720;
  const H = opts.height || 260;
  const margin = { top: 18, right: 12, bottom: 40, left: 54 };
  const plotW = W - margin.left - margin.right;
  const plotH = H - margin.top - margin.bottom;

  const maxVal = niceMax(Math.max(1, ...items.map((d) => d.value || 0)));
  const tickCount = 4;

  const svg = svgEl("svg", {
    viewBox: `0 0 ${W} ${H}`,
    class: "svg-chart",
    role: "img",
    "aria-label": opts.ariaLabel || "bar chart",
  });

  for (let i = 0; i <= tickCount; i++) {
    const val = (maxVal / tickCount) * i;
    const y = margin.top + plotH - (val / maxVal) * plotH;
    svg.appendChild(svgEl("line", { x1: margin.left, x2: margin.left + plotW, y1: y, y2: y, stroke: "var(--grid)", "stroke-width": 1 }));
    const label = svgEl("text", { x: margin.left - 8, y: y + 4, "text-anchor": "end", fill: "var(--text-muted)", "font-size": 11 });
    label.textContent = fmtNum(val);
    svg.appendChild(label);
  }
  svg.appendChild(svgEl("line", { x1: margin.left, x2: margin.left + plotW, y1: margin.top + plotH, y2: margin.top + plotH, stroke: "var(--baseline)", "stroke-width": 1 }));

  const slot = plotW / items.length;
  const barW = Math.min(28, slot * 0.55);

  items.forEach((d, i) => {
    const x = margin.left + i * slot + (slot - barW) / 2;
    const h = maxVal > 0 ? (d.value / maxVal) * plotH : 0;
    const y = margin.top + plotH - h;

    const group = svgEl("g", { style: "cursor:pointer" });
    const hit = svgEl("rect", { x: margin.left + i * slot, y: margin.top, width: slot, height: plotH, fill: "transparent" });
    const bar = svgEl("path", { d: roundedTopBarPath(x, y, barW, Math.max(h, 0), 4), fill: d.color });
    group.appendChild(hit);
    group.appendChild(bar);
    group.addEventListener("mousemove", (evt) => {
      showTooltip(evt, `<b>${d.label}</b><br>${fmtNum(d.value)}${opts.unit || ""}`);
    });
    group.addEventListener("mouseleave", hideTooltip);
    svg.appendChild(group);

    const label = svgEl("text", {
      x: margin.left + i * slot + slot / 2, y: margin.top + plotH + 18,
      "text-anchor": "middle", fill: "var(--text-muted)", "font-size": 11,
    });
    label.textContent = d.label;
    svg.appendChild(label);
  });

  container.appendChild(svg);
}
