const fileInput = document.getElementById("fileInput");
const fileNameEl = document.getElementById("fileName");
const errorBanner = document.getElementById("errorBanner");
const emptyState = document.getElementById("emptyState");
const dashboard = document.getElementById("dashboard");
const summaryRow = document.getElementById("summaryRow");
const facilityListEl = document.getElementById("facilityList");
const facilityDetailEl = document.getElementById("facilityDetail");
const compareContentEl = document.getElementById("compareContent");
const monthlyContentEl = document.getElementById("monthlyContent");
const debugContentEl = document.getElementById("debugContent");
const filterBar = document.getElementById("filterBar");
const yearFromSelect = document.getElementById("yearFromSelect");
const yearToSelect = document.getElementById("yearToSelect");
const yearResetBtn = document.getElementById("yearResetBtn");
const facilitySearchInput = document.getElementById("facilitySearchInput");
const themeToggle = document.getElementById("themeToggle");

// --- dark mode toggle -------------------------------------------------
const THEME_KEY = "parkAnalyticsTheme";

function systemPrefersDark() {
  return window.matchMedia && window.matchMedia("(prefers-color-scheme: dark)").matches;
}

function applyTheme(isDark, persist) {
  document.documentElement.setAttribute("data-theme", isDark ? "dark" : "light");
  themeToggle.checked = isDark;
  if (persist) localStorage.setItem(THEME_KEY, isDark ? "dark" : "light");
}

(function initTheme() {
  const saved = localStorage.getItem(THEME_KEY);
  const isDark = saved ? saved === "dark" : systemPrefersDark();
  applyTheme(isDark, false);
})();

themeToggle.addEventListener("change", () => {
  applyTheme(themeToggle.checked, true);
});

const state = {
  parsed: null,
  index: null,
  activeFacility: null,
  yearRange: null,
  monthlyCompare: { facility: null, month: 4 },
  facilitySearch: "",
};

facilitySearchInput.addEventListener("input", () => {
  state.facilitySearch = facilitySearchInput.value;
  renderFacilityList();
});

const COURSE_COLOR_SLOTS = [
  "var(--series-1)", "var(--series-2)", "var(--series-3)", "var(--series-4)",
  "var(--series-5)", "var(--series-6)", "var(--series-7)", "var(--series-8)",
];
const courseColorMap = new Map();
function getCourseColor(code) {
  if (!courseColorMap.has(code)) {
    const idx = courseColorMap.size % COURSE_COLOR_SLOTS.length;
    courseColorMap.set(code, COURSE_COLOR_SLOTS[idx]);
  }
  return courseColorMap.get(code);
}

function showError(msg) {
  errorBanner.textContent = msg;
  errorBanner.classList.remove("hidden");
}

// --- year range filter ----------------------------------------------------
function allYearLabels() {
  return state.index.sortedYears.map((y) => y.yearLabel);
}

function getFilteredYearLabels() {
  const labels = allYearLabels();
  if (!state.yearRange) return labels;
  const fromIdx = labels.indexOf(state.yearRange.from);
  const toIdx = labels.indexOf(state.yearRange.to);
  if (fromIdx === -1 || toIdx === -1) return labels;
  return labels.slice(fromIdx, toIdx + 1);
}

function initYearFilter() {
  const labels = allYearLabels();
  const optionsHtml = labels.map((l) => `<option value="${l}">${l}</option>`).join("");
  yearFromSelect.innerHTML = optionsHtml;
  yearToSelect.innerHTML = optionsHtml;
  yearFromSelect.value = labels[0];
  yearToSelect.value = labels[labels.length - 1];
  state.yearRange = { from: labels[0], to: labels[labels.length - 1] };
  filterBar.classList.toggle("hidden", labels.length < 2);
}

function ensureActiveFacilityValid() {
  const filtered = getFilteredYearLabels();
  const rec = state.activeFacility ? state.index.facilityMap.get(state.activeFacility) : null;
  const hasData = rec && Array.from(rec.years.keys()).some((l) => filtered.includes(l));
  if (hasData) return;
  const candidate = Array.from(state.index.facilityMap.values()).find((r) =>
    Array.from(r.years.keys()).some((l) => filtered.includes(l))
  );
  state.activeFacility = candidate ? candidate.name : null;
}

function onYearRangeChange() {
  const labels = allYearLabels();
  let fromIdx = labels.indexOf(yearFromSelect.value);
  let toIdx = labels.indexOf(yearToSelect.value);
  if (fromIdx > toIdx) {
    toIdx = fromIdx;
    yearToSelect.value = labels[toIdx];
  }
  state.yearRange = { from: labels[fromIdx], to: labels[toIdx] };
  ensureActiveFacilityValid();
  renderAll();
}

yearFromSelect.addEventListener("change", onYearRangeChange);
yearToSelect.addEventListener("change", onYearRangeChange);
yearResetBtn.addEventListener("click", () => {
  const labels = allYearLabels();
  yearFromSelect.value = labels[0];
  yearToSelect.value = labels[labels.length - 1];
  onYearRangeChange();
});

// --- tabs -------------------------------------------------------------
document.querySelectorAll(".tab-btn").forEach((btn) => {
  btn.addEventListener("click", () => {
    document.querySelectorAll(".tab-btn").forEach((b) => b.classList.remove("active"));
    document.querySelectorAll(".tab-panel").forEach((p) => p.classList.add("hidden"));
    btn.classList.add("active");
    document.getElementById(btn.dataset.tab + "Tab").classList.remove("hidden");
  });
});

// --- file upload --------------------------------------------------------
fileInput.addEventListener("change", async (e) => {
  const file = e.target.files[0];
  if (!file) return;
  fileNameEl.textContent = file.name;
  errorBanner.classList.add("hidden");
  courseColorMap.clear();

  try {
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf, { type: "array", cellDates: false });
    const parsed = parseWorkbook(wb);
    if (parsed.years.length === 0) {
      throw new Error("年度シートを検出できませんでした。シート構成をご確認ください。");
    }
    state.parsed = parsed;
    state.index = buildFacilityIndex(parsed.years);
    const firstFacility = state.index.sortedYears[0]?.facilities[0]?.name || null;
    state.activeFacility = firstFacility;
    initYearFilter();

    renderAll();
    emptyState.classList.add("hidden");
    dashboard.classList.remove("hidden");
  } catch (err) {
    showError("解析中にエラーが発生しました: " + err.message);
    console.error(err);
  }
});

// --- render orchestration ------------------------------------------------
function renderAll() {
  renderSummary();
  renderFacilityList();
  if (state.activeFacility) {
    renderFacilityDetail(state.activeFacility);
  } else {
    facilityDetailEl.innerHTML = `<p style="color:var(--text-muted);">選択した年度範囲にデータのある施設がありません。</p>`;
  }
  renderCompareTab();
  renderMonthlyTab();
  renderDebugTab();
}

function renderSummary() {
  const { facilityMap, sortedYears } = state.index;
  const filtered = getFilteredYearLabels();
  let grandTotal = 0;
  let facilitiesInRange = 0;
  facilityMap.forEach((rec) => {
    let has = false;
    rec.years.forEach((y, label) => {
      if (filtered.includes(label)) {
        grandTotal += y.subtotal?.totalPeople || 0;
        has = true;
      }
    });
    if (has) facilitiesInRange++;
  });

  summaryRow.innerHTML = `
    <div class="stat-tile"><div class="label">検出した年度(全体)</div><div class="value">${sortedYears.length}</div></div>
    <div class="stat-tile"><div class="label">表示中の年度</div><div class="value">${filtered.length}</div></div>
    <div class="stat-tile"><div class="label">施設数(表示中)</div><div class="value">${facilitiesInRange} <span style="font-size:0.9rem;color:var(--text-muted);">/ ${facilityMap.size}</span></div></div>
    <div class="stat-tile"><div class="label">累計来場者数(表示中の年度)</div><div class="value">${fmtNum(grandTotal)}</div></div>
  `;
}

function renderFacilityList() {
  const { facilityMap } = state.index;
  const filtered = getFilteredYearLabels();
  const query = state.facilitySearch.trim().toLowerCase();
  facilityListEl.innerHTML = "";

  const matched = Array.from(facilityMap.values())
    .sort((a, b) => (a.no ?? 0) - (b.no ?? 0))
    .filter((rec) => !query || rec.name.toLowerCase().includes(query));

  matched.forEach((rec) => {
    const years = Array.from(rec.years.values()).filter((y) => filtered.includes(y.yearLabel));
    if (years.length === 0) return;
    const total = years.reduce((s, y) => s + (y.subtotal?.totalPeople || 0), 0);
    const btn = document.createElement("button");
    btn.className = "facility-item" + (rec.name === state.activeFacility ? " active" : "");
    btn.innerHTML = `<span class="name">${rec.name}</span><span class="meta">累計 ${fmtNum(total)}人 / ${years.length}年度分</span>`;
    btn.addEventListener("click", () => {
      state.activeFacility = rec.name;
      renderFacilityList();
      renderFacilityDetail(rec.name);
    });
    facilityListEl.appendChild(btn);
  });

  if (facilityListEl.children.length === 0) {
    const msg = query
      ? `「${state.facilitySearch}」に一致する施設が見つかりません。`
      : "選択した年度範囲にデータのある施設がありません。";
    facilityListEl.innerHTML = `<div class="facility-empty">${msg}</div>`;
  }
}

function deltaBadge(yoy) {
  if (yoy === null || yoy === undefined) {
    return `<span class="delta flat">前年データなし</span>`;
  }
  const flatish = Math.abs(yoy) < 0.05;
  const up = yoy > 0;
  const cls = flatish ? "flat" : up ? "up" : "down";
  const arrow = flatish ? "→" : up ? "▲" : "▼";
  return `<span class="delta ${cls}">${arrow} ${up ? "+" : ""}${yoy.toFixed(1)}%(前年比)</span>`;
}

function renderFacilityDetail(name) {
  const rec = state.index.facilityMap.get(name);
  facilityDetailEl.innerHTML = "";
  if (!rec) return;

  const filtered = getFilteredYearLabels();
  const yearList = Array.from(rec.years.values()).filter((y) => filtered.includes(y.yearLabel));
  if (yearList.length === 0) {
    facilityDetailEl.innerHTML = `<p style="color:var(--text-muted);">選択した年度範囲(${state.yearRange.from} 〜 ${state.yearRange.to})には ${rec.name} のデータがありません。</p>`;
    return;
  }
  const cumulativePeople = yearList.reduce((s, y) => s + (y.subtotal?.totalPeople || 0), 0);
  const latest = yearList[yearList.length - 1];
  const prev = yearList[yearList.length - 2];
  const latestPeople = latest?.subtotal?.totalPeople ?? null;
  const prevPeople = prev?.subtotal?.totalPeople ?? null;
  const latestYoy = latestPeople != null && prevPeople ? ((latestPeople - prevPeople) / prevPeople) * 100 : null;

  const header = document.createElement("div");
  header.innerHTML = `
    <div class="detail-header">
      <div>
        <h2>${rec.name}</h2>
        <div class="sub">${yearList.length}年度分のデータ(${yearList[0].yearLabel} 〜 ${latest.yearLabel})</div>
      </div>
      <div style="text-align:right;">
        <div class="hero-label">累計来場者数(全期間)</div>
        <div class="hero-figure">${fmtNum(cumulativePeople)}<span style="font-size:0.9rem;font-weight:600;"> 人</span></div>
        ${deltaBadge(latestYoy)}
      </div>
    </div>
    <div class="stat-mini-row">
      <div class="stat-mini"><div class="label">${latest.yearLabel} 来場者数</div><div class="value">${fmtNum(latestPeople)}</div></div>
      <div class="stat-mini"><div class="label">${latest.yearLabel} 平均集客数(人/日)</div><div class="value">${latest.subtotal?.avgPerDay != null ? latest.subtotal.avgPerDay.toFixed(1) : "-"}</div></div>
      <div class="stat-mini"><div class="label">対象年度数</div><div class="value">${yearList.length}</div></div>
      <div class="stat-mini"><div class="label">${latest.yearLabel} コース数</div><div class="value">${latest.courses.length}</div></div>
    </div>
  `;
  facilityDetailEl.appendChild(header);

  // --- 年度別来場者数 ---
  const block1 = document.createElement("div");
  block1.className = "chart-block";
  block1.innerHTML = `<div class="chart-block-header"><h3>年度別来場者数</h3></div><div class="chart-holder"></div>`;
  facilityDetailEl.appendChild(block1);
  renderBarChart(
    block1.querySelector(".chart-holder"),
    yearList.map((y) => ({ label: y.yearLabel, value: y.subtotal?.totalPeople || 0 })),
    { color: "var(--series-1)", unit: "人", ariaLabel: "年度別来場者数" }
  );

  // --- 累積来場者数推移 ---
  const block2 = document.createElement("div");
  block2.className = "chart-block";
  block2.innerHTML = `<div class="chart-block-header"><h3>累積来場者数推移</h3></div><div class="chart-holder"></div>`;
  facilityDetailEl.appendChild(block2);
  let running = 0;
  const cumulativeItems = yearList.map((y) => {
    running += y.subtotal?.totalPeople || 0;
    return { label: y.yearLabel, value: running };
  });
  renderLineChart(block2.querySelector(".chart-holder"), cumulativeItems, { color: "var(--series-1)", unit: "人", ariaLabel: "累積来場者数推移" });

  // --- 月別内訳(年度選択) ---
  const block3 = document.createElement("div");
  block3.className = "chart-block";
  const yearOptions = yearList.map((y) => `<option value="${y.yearLabel}">${y.yearLabel}</option>`).join("");
  block3.innerHTML = `
    <div class="chart-block-header">
      <h3>月別来場者数</h3>
      <div class="chart-controls">
        <select class="monthYearSelect">${yearOptions}</select>
      </div>
    </div>
    <div class="chart-holder"></div>
  `;
  facilityDetailEl.appendChild(block3);
  const monthSelect = block3.querySelector(".monthYearSelect");
  monthSelect.value = latest.yearLabel;
  const drawMonthly = () => {
    const y = rec.years.get(monthSelect.value);
    const items = FISCAL_MONTH_ORDER.map((m) => {
      const mm = y.subtotal?.months?.[m];
      return {
        label: `${m}月`,
        value: mm?.people ?? 0,
        note: mm?.days != null ? `営業日数: ${mm.days}日` : "",
      };
    });
    renderBarChart(block3.querySelector(".chart-holder"), items, { color: "var(--series-1)", unit: "人", ariaLabel: "月別来場者数" });
  };
  monthSelect.addEventListener("change", drawMonthly);
  drawMonthly();

  // --- コース別内訳(年度選択) ---
  const block4 = document.createElement("div");
  block4.className = "chart-block";
  block4.innerHTML = `
    <div class="chart-block-header">
      <h3>コース別内訳</h3>
      <div class="chart-controls">
        <select class="courseYearSelect">${yearOptions}</select>
      </div>
    </div>
    <div class="chart-holder"></div>
    <div class="chart-legend courseLegend"></div>
  `;
  facilityDetailEl.appendChild(block4);
  const courseSelect = block4.querySelector(".courseYearSelect");
  courseSelect.value = latest.yearLabel;
  const drawCourses = () => {
    const y = rec.years.get(courseSelect.value);
    const courses = y.courses.length ? y.courses : [];
    if (!courses.length) {
      block4.querySelector(".chart-holder").innerHTML = `<p style="color:var(--text-muted);font-size:0.85rem;">この年度にはコース別の内訳データがありません。</p>`;
      block4.querySelector(".courseLegend").innerHTML = "";
      return;
    }
    const items = courses.map((c) => ({ label: c.code, value: c.totalPeople || 0, color: getCourseColor(c.code) }));
    renderBarChartMultiColor(block4.querySelector(".chart-holder"), items, { unit: "人", ariaLabel: "コース別内訳" });
    block4.querySelector(".courseLegend").innerHTML = items
      .map((it) => `<span class="legend-item"><span class="legend-swatch" style="background:${it.color}"></span>${it.label}</span>`)
      .join("");
  };
  courseSelect.addEventListener("change", drawCourses);
  drawCourses();

  // --- table view ---
  const tableBlock = document.createElement("div");
  tableBlock.className = "chart-block";
  tableBlock.innerHTML = `
    <div class="table-toggle-row">
      <button class="table-toggle">表で見る(年度 x 月別)</button>
      <button class="btn btn-ghost btn-sm csv-btn">CSVダウンロード</button>
    </div>
    <div class="data-table-wrap hidden"></div>
  `;
  const toggleBtn = tableBlock.querySelector(".table-toggle");
  const csvBtn = tableBlock.querySelector(".csv-btn");
  const tableWrap = tableBlock.querySelector(".data-table-wrap");
  toggleBtn.addEventListener("click", () => {
    tableWrap.classList.toggle("hidden");
    if (!tableWrap.dataset.built) {
      tableWrap.innerHTML = buildMonthlyTableHTML(yearList);
      tableWrap.dataset.built = "1";
    }
  });
  csvBtn.addEventListener("click", () => {
    downloadCSV(`${sanitizeFilename(rec.name)}_年度別月別来場者数.csv`, monthlyTableCSVRows(yearList));
  });
  facilityDetailEl.appendChild(tableBlock);
}

// --- CSV export -------------------------------------------------------------
function sanitizeFilename(name) {
  return name.replace(/[\\/:*?"<>|]/g, "_");
}

function csvEscape(value) {
  const str = value === null || value === undefined ? "" : String(value);
  if (/[",\r\n]/.test(str)) return '"' + str.replace(/"/g, '""') + '"';
  return str;
}

function rowsToCSV(rows) {
  return rows.map((row) => row.map(csvEscape).join(",")).join("\r\n");
}

function downloadCSV(filename, rows) {
  const csv = rowsToCSV(rows);
  const blob = new Blob(["﻿" + csv], { type: "text/csv;charset=utf-8;" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function monthlyTableCSVRows(yearList) {
  const header = ["年度", ...FISCAL_MONTH_ORDER.map((m) => `${m}月`), "合計"];
  const body = yearList.map((y) => {
    const row = [y.yearLabel];
    FISCAL_MONTH_ORDER.forEach((m) => {
      const mm = y.subtotal?.months?.[m];
      row.push(mm && mm.people != null ? mm.people : "");
    });
    row.push(y.subtotal?.totalPeople != null ? y.subtotal.totalPeople : "");
    return row;
  });
  return [header, ...body];
}

function monthlyCompareCSVRows(years, month) {
  const header = ["年度", `${month}月 来場者数`, "営業日数", "平均集客数(人/日)"];
  const body = years.map((y) => {
    const mm = y.subtotal?.months?.[month];
    const people = mm?.people ?? "";
    const days = mm?.days ?? "";
    const avg = mm?.people != null && mm?.days ? +(mm.people / mm.days).toFixed(1) : "";
    return [y.yearLabel, people, days, avg];
  });
  return [header, ...body];
}

function buildMonthlyTableHTML(yearList) {
  let html = '<table class="data-table"><thead><tr><th>年度</th>' +
    FISCAL_MONTH_ORDER.map((m) => `<th>${m}月</th>`).join("") +
    "<th>合計</th></tr></thead><tbody>";
  yearList.forEach((y) => {
    html += `<tr><td>${y.yearLabel}</td>`;
    FISCAL_MONTH_ORDER.forEach((m) => {
      const mm = y.subtotal?.months?.[m];
      html += `<td>${mm && mm.people != null ? fmtNum(mm.people) : "-"}</td>`;
    });
    html += `<td>${y.subtotal?.totalPeople != null ? fmtNum(y.subtotal.totalPeople) : "-"}</td></tr>`;
  });
  html += "</tbody></table>";
  return html;
}

// --- compare tab ----------------------------------------------------------
function renderCompareTab() {
  const { facilityMap } = state.index;
  const filtered = getFilteredYearLabels();

  const ranking = Array.from(facilityMap.values())
    .map((rec) => {
      const years = Array.from(rec.years.values()).filter((y) => filtered.includes(y.yearLabel));
      const total = years.reduce((s, y) => s + (y.subtotal?.totalPeople || 0), 0);
      return { label: rec.name, value: total, hasData: years.length > 0 };
    })
    .filter((r) => r.hasData)
    .sort((a, b) => b.value - a.value);

  compareContentEl.innerHTML = `
    <div class="chart-block">
      <div class="chart-block-header"><h3>来場者数ランキング(${state.yearRange.from} 〜 ${state.yearRange.to})</h3></div>
      <div class="rankHolder"></div>
    </div>
    <div class="chart-block">
      <div class="chart-block-header"><h3>施設 x 年度 来場者数マトリクス</h3></div>
      <div class="data-table-wrap"></div>
    </div>
  `;
  renderHBarRanking(compareContentEl.querySelector(".rankHolder"), ranking, { unit: "人" });

  let html = '<table class="data-table"><thead><tr><th>施設名</th>' +
    filtered.map((label) => `<th>${label}</th>`).join("") +
    "<th>合計</th></tr></thead><tbody>";
  Array.from(facilityMap.values())
    .sort((a, b) => (a.no ?? 0) - (b.no ?? 0))
    .forEach((rec) => {
      const hasAny = filtered.some((label) => rec.years.has(label));
      if (!hasAny) return;
      let total = 0;
      html += `<tr><td>${rec.name}</td>`;
      filtered.forEach((label) => {
        const yy = rec.years.get(label);
        const v = yy?.subtotal?.totalPeople ?? null;
        if (v != null) total += v;
        html += `<td>${v != null ? fmtNum(v) : "-"}</td>`;
      });
      html += `<td>${fmtNum(total)}</td></tr>`;
    });
  html += "</tbody></table>";
  compareContentEl.querySelector(".data-table-wrap").innerHTML = html;
}

// --- monthly compare tab ---------------------------------------------------
function renderMonthlyTab() {
  const { facilityMap } = state.index;
  const filtered = getFilteredYearLabels();

  const facilityOptions = Array.from(facilityMap.values())
    .filter((rec) => Array.from(rec.years.keys()).some((l) => filtered.includes(l)))
    .sort((a, b) => (a.no ?? 0) - (b.no ?? 0));

  if (facilityOptions.length === 0) {
    monthlyContentEl.innerHTML = `<p style="color:var(--text-muted);">選択した年度範囲にデータのある施設がありません。</p>`;
    return;
  }

  if (!state.monthlyCompare.facility || !facilityOptions.some((f) => f.name === state.monthlyCompare.facility)) {
    state.monthlyCompare.facility = facilityOptions[0].name;
  }

  const facilityOptionsHtml = facilityOptions
    .map((f) => `<option value="${f.name}" ${f.name === state.monthlyCompare.facility ? "selected" : ""}>${f.name}</option>`)
    .join("");
  const monthOptionsHtml = FISCAL_MONTH_ORDER
    .map((m) => `<option value="${m}" ${m === state.monthlyCompare.month ? "selected" : ""}>${m}月</option>`)
    .join("");

  monthlyContentEl.innerHTML = `
    <div class="chart-block">
      <div class="chart-block-header">
        <h3>月別比較(年度をまたいで同じ月を比較)</h3>
        <div class="chart-controls">
          <select class="monthlyFacilitySelect">${facilityOptionsHtml}</select>
          <select class="monthlyMonthSelect">${monthOptionsHtml}</select>
        </div>
      </div>
      <div class="stat-mini-row monthlyStatRow"></div>
      <div class="chart-holder monthlyChartHolder"></div>
      <div class="table-toggle-row">
        <button class="table-toggle monthlyTableToggle">表で見る</button>
        <button class="btn btn-ghost btn-sm monthlyCsvBtn">CSVダウンロード</button>
      </div>
      <div class="data-table-wrap hidden monthlyTableWrap"></div>
    </div>
  `;

  const facilitySelect = monthlyContentEl.querySelector(".monthlyFacilitySelect");
  const monthSelect = monthlyContentEl.querySelector(".monthlyMonthSelect");
  const statRow = monthlyContentEl.querySelector(".monthlyStatRow");
  const chartHolder = monthlyContentEl.querySelector(".monthlyChartHolder");
  const tableToggle = monthlyContentEl.querySelector(".monthlyTableToggle");
  const tableWrap = monthlyContentEl.querySelector(".monthlyTableWrap");
  const csvBtn = monthlyContentEl.querySelector(".monthlyCsvBtn");

  function draw() {
    const facilityName = facilitySelect.value;
    const month = Number(monthSelect.value);
    state.monthlyCompare = { facility: facilityName, month };

    const rec = facilityMap.get(facilityName);
    const years = Array.from(rec.years.values()).filter((y) => filtered.includes(y.yearLabel));

    const items = years.map((y) => {
      const mm = y.subtotal?.months?.[month];
      return {
        label: y.yearLabel,
        value: mm?.people ?? 0,
        note: mm?.days != null ? `営業日数: ${mm.days}日` : "データなし",
      };
    });

    const peopleVals = years
      .map((y) => y.subtotal?.months?.[month]?.people)
      .filter((v) => v != null);
    const avg = peopleVals.length ? peopleVals.reduce((a, b) => a + b, 0) / peopleVals.length : null;

    let bestYear = null;
    let bestVal = -Infinity;
    years.forEach((y) => {
      const v = y.subtotal?.months?.[month]?.people;
      if (v != null && v > bestVal) { bestVal = v; bestYear = y.yearLabel; }
    });

    const withData = years.filter((y) => y.subtotal?.months?.[month]?.people != null);
    let yoyHtml = deltaBadge(null);
    if (withData.length >= 2) {
      const last = withData[withData.length - 1];
      const prev = withData[withData.length - 2];
      const lastVal = last.subtotal.months[month].people;
      const prevVal = prev.subtotal.months[month].people;
      const yoy = prevVal ? ((lastVal - prevVal) / prevVal) * 100 : null;
      yoyHtml = deltaBadge(yoy);
    }

    statRow.innerHTML = `
      <div class="stat-mini"><div class="label">対象年度数</div><div class="value">${years.length}</div></div>
      <div class="stat-mini"><div class="label">${month}月 平均来場者数</div><div class="value">${avg != null ? fmtNum(avg) : "-"}</div></div>
      <div class="stat-mini"><div class="label">最多年度</div><div class="value">${bestYear ? `${bestYear} (${fmtNum(bestVal)})` : "-"}</div></div>
      <div class="stat-mini"><div class="label">直近の前年比</div><div class="value" style="font-size:1rem;">${yoyHtml}</div></div>
    `;

    renderBarChart(chartHolder, items, {
      color: "var(--series-1)",
      unit: "人",
      ariaLabel: `${facilityName} ${month}月 年度比較`,
    });

    tableWrap.innerHTML = buildMonthlyCompareTableHTML(years, month);
  }

  facilitySelect.addEventListener("change", draw);
  monthSelect.addEventListener("change", draw);
  tableToggle.addEventListener("click", () => tableWrap.classList.toggle("hidden"));
  csvBtn.addEventListener("click", () => {
    const facilityName = facilitySelect.value;
    const month = Number(monthSelect.value);
    const rec = facilityMap.get(facilityName);
    const years = Array.from(rec.years.values()).filter((y) => filtered.includes(y.yearLabel));
    downloadCSV(`${sanitizeFilename(facilityName)}_${month}月_年度比較.csv`, monthlyCompareCSVRows(years, month));
  });

  draw();
}

function buildMonthlyCompareTableHTML(years, month) {
  let html = `<table class="data-table"><thead><tr><th>年度</th><th>${month}月 来場者数</th><th>営業日数</th><th>平均集客数(人/日)</th></tr></thead><tbody>`;
  years.forEach((y) => {
    const mm = y.subtotal?.months?.[month];
    const people = mm?.people ?? null;
    const days = mm?.days ?? null;
    const avg = people != null && days ? (people / days).toFixed(1) : "-";
    html += `<tr><td>${y.yearLabel}</td><td>${people != null ? fmtNum(people) : "-"}</td><td>${days != null ? fmtNum(days) : "-"}</td><td>${avg}</td></tr>`;
  });
  html += "</tbody></table>";
  return html;
}

// --- debug tab -------------------------------------------------------------
function renderDebugTab() {
  const { years, warnings } = state.parsed;
  let html = "";
  if (warnings.length) {
    html += `<div class="chart-block"><h3>警告</h3><div class="debug-pre">${warnings.join("\n")}</div></div>`;
  }
  years.forEach((y) => {
    const sheetTotal = y.facilities.reduce((s, f) => s + (f.subtotal?.totalPeople || 0), 0);
    const facilityLines = y.facilities
      .map((f) => `${f.no ?? "-"}: ${f.name} → ${f.subtotal?.totalPeople != null ? fmtNum(f.subtotal.totalPeople) : "-"}人 (コース${f.courses.length}件)`)
      .join("\n");
    html += `<div class="chart-block">
      <h3>シート「${y.sheetName}」 → ${y.yearLabel}</h3>
      <p style="color:var(--text-secondary);font-size:0.82rem;margin-bottom:0.4rem;">検出施設数: ${y.facilities.length} / シート合計: ${fmtNum(sheetTotal)}人</p>
      <div class="debug-pre">${facilityLines}</div>
      <p style="color:var(--text-secondary);font-size:0.82rem;margin:0.8rem 0 0.4rem;">列の判定結果</p>
      <div class="debug-pre">${y.columnDebug.map((d) => `col${d.col}: ${d.top} / ${d.sub || "(なし)"}  →  ${d.kind}`).join("\n")}</div>
    </div>`;
  });
  debugContentEl.innerHTML = html;
}
