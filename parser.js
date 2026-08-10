// Parses the workbook: one sheet per fiscal year, each facility as a
// "小計" (subtotal) row followed by its course-detail rows.

const FISCAL_MONTH_ORDER = [4, 5, 6, 7, 8, 9, 10, 11, 12, 1, 2, 3];

function cellStr(v) {
  return v === null || v === undefined ? "" : String(v).trim();
}

function forwardFillRow(row) {
  const out = [...row];
  let last = null;
  for (let i = 0; i < out.length; i++) {
    if (cellStr(out[i]) !== "") last = out[i];
    else out[i] = last;
  }
  return out;
}

function findHeaderRowIndex(rows) {
  const limit = Math.min(rows.length, 10);
  for (let r = 0; r < limit; r++) {
    const row = rows[r] || [];
    const texts = row.map(cellStr);
    const hasPark = texts.some((t) => t.includes("パーク名"));
    const hasCourse = texts.some((t) => t.includes("コース区分"));
    if (hasPark && hasCourse) return r;
  }
  return -1;
}

function buildColumnMap(headerRow1Raw, headerRow2) {
  const headerRow1 = forwardFillRow(headerRow1Raw);
  const map = {
    noCol: headerRow1Raw.findIndex((c) => cellStr(c).toUpperCase() === "NO"),
    parkCol: headerRow1Raw.findIndex((c) => cellStr(c).includes("パーク名")),
    courseCol: headerRow1Raw.findIndex((c) => cellStr(c).includes("コース区分")),
    totalDaysCol: null,
    totalPeopleCol: null,
    avgPerDayCol: null,
    yoyCol: null,
    cumulativeCol: null,
    monthCols: {},
  };
  if (map.noCol < 0) map.noCol = 0;
  if (map.parkCol < 0) map.parkCol = 1;
  if (map.courseCol < 0) map.courseCol = 2;

  const detected = [];

  for (let j = map.courseCol + 1; j < headerRow1.length; j++) {
    const top = cellStr(headerRow1[j]);
    const sub = cellStr(headerRow2 ? headerRow2[j] : "");
    if (!top) continue;

    let kind = null;
    if (top.includes("合計")) {
      if (sub === "日数") { map.totalDaysCol = j; kind = "合計/日数"; }
      else if (sub === "人数") { map.totalPeopleCol = j; kind = "合計/人数"; }
    } else if (top.includes("平均")) {
      if (map.avgPerDayCol === null) { map.avgPerDayCol = j; kind = "平均集客数"; }
    } else if (top.includes("前年")) {
      if (map.yoyCol === null) { map.yoyCol = j; kind = "前年比"; }
    } else if (/^\d{1,2}月$/.test(top)) {
      const m = parseInt(top, 10);
      if (!map.monthCols[m]) map.monthCols[m] = { days: null, people: null };
      if (sub === "日数") { map.monthCols[m].days = j; kind = `${m}月/日数`; }
      else if (sub === "人数") { map.monthCols[m].people = j; kind = `${m}月/人数`; }
    } else if (top.includes("累計")) {
      if (map.cumulativeCol === null) { map.cumulativeCol = j; kind = "施設別累計"; }
    }

    detected.push({ col: j, top, sub, kind: kind || "(未分類)" });
  }

  return { map, detected };
}

function extractStats(row, colMap) {
  const num = (idx) => {
    if (idx === null || idx === undefined) return null;
    const v = row[idx];
    return typeof v === "number" ? v : null;
  };
  const months = {};
  for (const m of FISCAL_MONTH_ORDER) {
    const mc = colMap.monthCols[m];
    months[m] = mc ? { days: num(mc.days), people: num(mc.people) } : { days: null, people: null };
  }
  return {
    totalDays: num(colMap.totalDaysCol),
    totalPeople: num(colMap.totalPeopleCol),
    avgPerDay: num(colMap.avgPerDayCol),
    yoy: num(colMap.yoyCol),
    months,
  };
}

function sumStats(courses) {
  const months = {};
  for (const m of FISCAL_MONTH_ORDER) {
    let days = 0, people = 0, any = false;
    courses.forEach((c) => {
      const mm = c.months[m];
      if (mm) {
        if (mm.days != null) { days += mm.days; any = true; }
        if (mm.people != null) { people += mm.people; any = true; }
      }
    });
    months[m] = any ? { days, people } : { days: null, people: null };
  }
  const totalDays = courses.reduce((s, c) => s + (c.totalDays || 0), 0) || null;
  const totalPeople = courses.reduce((s, c) => s + (c.totalPeople || 0), 0) || null;
  return {
    totalDays,
    totalPeople,
    avgPerDay: totalDays ? totalPeople / totalDays : null,
    yoy: null,
    months,
  };
}

const GRAND_TOTAL_LABELS = new Set(["合計", "総合計", "全体合計", "総計", "計", "総数"]);

function isGrandTotalLabel(name) {
  return GRAND_TOTAL_LABELS.has(name.trim());
}

function extractYear(sheetName) {
  const m = sheetName.match(/(\d{4})/);
  return m ? parseInt(m[1], 10) : null;
}

function parseSheet(rows, sheetName) {
  const headerIdx = findHeaderRowIndex(rows);
  if (headerIdx < 0) {
    throw new Error('ヘッダー行(「パーク名」「コース区分」を含む行)が見つかりませんでした');
  }
  const { map: colMap, detected } = buildColumnMap(rows[headerIdx] || [], rows[headerIdx + 1] || []);
  const dataStart = headerIdx + 2;

  const facilities = [];
  let current = null;

  for (let r = dataStart; r < rows.length; r++) {
    const row = rows[r] || [];
    const allBlank = row.every((c) => cellStr(c) === "");
    if (allBlank) continue;

    const parkVal = cellStr(row[colMap.parkCol]);
    const courseVal = cellStr(row[colMap.courseCol]);
    const stats = extractStats(row, colMap);
    const isNewFacility = parkVal !== "";

    if (isNewFacility && isGrandTotalLabel(parkVal)) {
      // 総合計/全体合計などの集計行はここでスキップし、施設として数えない
      current = null;
      continue;
    }

    if (isNewFacility) {
      current = { no: row[colMap.noCol], name: parkVal, subtotal: null, courses: [] };
      facilities.push(current);
    }
    if (!current) continue;

    if (courseVal.includes("小計")) {
      current.subtotal = stats;
    } else if (courseVal) {
      current.courses.push({ code: courseVal, ...stats });
    } else if (isNewFacility) {
      current.subtotal = stats;
    }
  }

  facilities.forEach((f) => {
    if (!f.subtotal && f.courses.length) f.subtotal = sumStats(f.courses);
  });

  const nameCounts = {};
  facilities.forEach((f) => { nameCounts[f.name] = (nameCounts[f.name] || 0) + 1; });
  const duplicateNames = Object.entries(nameCounts)
    .filter(([, count]) => count > 1)
    .map(([name]) => name);

  const year = extractYear(sheetName);
  return {
    sheetName,
    year,
    yearLabel: year ? `${year}年度` : sheetName,
    facilities,
    duplicateNames,
    columnDebug: detected,
    headerIdx,
  };
}

function parseWorkbook(workbook) {
  const years = [];
  const warnings = [];
  workbook.SheetNames.forEach((sheetName) => {
    const sheet = workbook.Sheets[sheetName];
    const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true, defval: null });
    try {
      const parsed = parseSheet(rows, sheetName);
      if (parsed.facilities.length === 0) {
        warnings.push(`シート「${sheetName}」: 施設データが見つかりませんでした`);
      } else {
        years.push(parsed);
        if (parsed.duplicateNames.length) {
          warnings.push(
            `シート「${sheetName}」に同名の施設が複数あります: ${parsed.duplicateNames.join("、")}(集計が二重になっている可能性があります)`
          );
        }
      }
    } catch (err) {
      warnings.push(`シート「${sheetName}」の解析をスキップしました: ${err.message}`);
    }
  });
  return { years, warnings };
}

function buildFacilityIndex(yearsData) {
  const sortedYears = [...yearsData].sort((a, b) => {
    if (a.year != null && b.year != null) return a.year - b.year;
    return 0;
  });

  const facilityMap = new Map();
  sortedYears.forEach((entry) => {
    entry.facilities.forEach((f) => {
      if (!facilityMap.has(f.name)) {
        facilityMap.set(f.name, { name: f.name, no: f.no, years: new Map() });
      }
      const rec = facilityMap.get(f.name);
      rec.years.set(entry.yearLabel, {
        yearLabel: entry.yearLabel,
        year: entry.year,
        subtotal: f.subtotal,
        courses: f.courses,
      });
    });
  });

  return { facilityMap, sortedYears };
}
