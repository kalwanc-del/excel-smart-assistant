/* Task pane logic: reads the active sheet, runs the chosen analysis and writes the result to a new sheet. */
(function () {
  "use strict";
  const A = window.Analysis;
  const MAX_SHEET_NAME = 31;

  const state = {
    lang: "ar",
    data: null, // { sheetName, address, headers, rows, types, tableName }
  };

  // ---------- i18n ----------
  function t(key, vars) {
    let s = (window.I18N[state.lang] && window.I18N[state.lang][key]) || window.I18N.en[key] || key;
    if (vars) Object.keys(vars).forEach((k) => { s = s.split("{" + k + "}").join(vars[k]); });
    return s;
  }

  function applyLanguage() {
    document.documentElement.lang = state.lang;
    document.documentElement.dir = state.lang === "ar" ? "rtl" : "ltr";
    document.querySelectorAll("[data-i18n]").forEach((el) => { el.textContent = t(el.dataset.i18n); });
    document.getElementById("langBtn").textContent = t("switchLang");
    document.getElementById("aiBox").placeholder = t("aiSoon");
    if (state.data) renderData();
    fillSelects();
    updateAnalysisUI();
  }

  // ---------- UI helpers ----------
  const $ = (id) => document.getElementById(id);

  function setStatus(msg, kind) {
    const el = $("status");
    el.textContent = msg || "";
    el.className = "status" + (kind ? " " + kind : "");
  }

  function setBusy(busy) {
    $("runBtn").disabled = busy;
    $("loadBtn").disabled = busy;
    if (busy) setStatus(t("working"));
  }

  function typeLabel(type) {
    return t(type === "number" ? "tNumber" : type === "date" ? "tDate" : "tText");
  }

  function renderData() {
    const d = state.data;
    $("dataInfo").classList.remove("hidden");
    $("dataMeta").textContent = t("dataMeta", { sheet: d.sheetName, range: d.address.split("!").pop(), rows: d.rows.length });
    const list = $("columnList");
    list.innerHTML = "";
    d.headers.forEach((h, i) => {
      const li = document.createElement("li");
      const name = document.createElement("span");
      name.textContent = h;
      const badge = document.createElement("span");
      badge.className = "badge " + d.types[i];
      badge.textContent = typeLabel(d.types[i]);
      li.append(name, badge);
      list.appendChild(li);
    });
    $("analysisCard").classList.remove("disabled");
  }

  function fillSelects() {
    const d = state.data;
    document.querySelectorAll("select[data-cols]").forEach((sel) => {
      const prev = sel.value;
      sel.innerHTML = "";
      if (sel.dataset.none) sel.add(new Option(t("none"), ""));
      if (sel.dataset.count) sel.add(new Option(t("countRows"), "-1"));
      if (!d) return;
      const want = sel.dataset.cols;
      d.headers.forEach((h, i) => {
        const ty = d.types[i];
        if (want === "any" || ty === want) sel.add(new Option(h, String(i)));
      });
      if (sel.dataset.touched === "1" && Array.from(sel.options).some((o) => o.value === prev)) sel.value = prev;
      else if (sel.dataset.count && sel.options.length > 1) sel.selectedIndex = 1; // prefer first numeric column
    });
    // Sensible default for "group by": first text column.
    if (d) {
      const firstText = d.types.indexOf("text");
      if (firstText >= 0) {
        ["chartCategory", "pivotRows"].forEach((id) => { if ($(id).dataset.touched !== "1") $(id).value = String(firstText); });
      }
    }
    document.querySelectorAll("select[data-agg]").forEach((sel) => {
      const prev = sel.value || "sum";
      sel.innerHTML = "";
      [["sum", "agSum"], ["average", "agAverage"], ["count", "agCount"], ["max", "agMax"], ["min", "agMin"]]
        .forEach(([v, k]) => sel.add(new Option(t(k), v)));
      sel.value = prev;
    });
  }

  function currentAnalysis() {
    return document.querySelector("input[name=analysis]:checked").value;
  }

  function updateAnalysisUI() {
    const a = currentAnalysis();
    document.querySelectorAll(".options").forEach((el) => el.classList.toggle("active", el.dataset.for === a));
    const hints = { summary: "hSummary", chart: "hChart", pivot: "hPivot", trend: "hTrend" };
    $("analysisHint").textContent = t(hints[a]);
  }

  // ---------- Excel: read data ----------
  async function loadData() {
    setBusy(true);
    try {
      await Excel.run(async (ctx) => {
        const sheet = ctx.workbook.worksheets.getActiveWorksheet();
        sheet.load("name");
        const tables = sheet.tables;
        tables.load("items/name");
        await ctx.sync();

        let range, tableName = null;
        if (tables.items.length) {
          tableName = tables.items[0].name;
          range = tables.items[0].getRange();
        } else {
          range = sheet.getUsedRangeOrNullObject(true);
        }
        range.load(["values", "numberFormat", "address", "rowCount", "columnCount"]);
        await ctx.sync();

        if (range.isNullObject || range.rowCount < 2) throw new UserError(t("noData"));

        const values = range.values;
        const headers = values[0].map((h, i) => (A.isBlank(h) ? (state.lang === "ar" ? "عمود " : "Column ") + (i + 1) : String(h).trim()));
        const rows = values.slice(1).filter((r) => r.some((v) => !A.isBlank(v)));
        if (!rows.length) throw new UserError(t("noData"));
        const firstFormats = range.numberFormat[1];
        const types = A.detectTypes(rows, firstFormats, range.columnCount);
        const rawHeaders = values[0].map((h) => (A.isBlank(h) ? "" : String(h).trim()));

        state.data = { sheetName: sheet.name, address: range.address, headers, rawHeaders, rows, types, tableName };
      });
      renderData();
      fillSelects();
      setStatus(t("loaded", { rows: state.data.rows.length, cols: state.data.headers.length }), "ok");
    } catch (e) {
      handleError(e);
    } finally {
      setBusy(false);
    }
  }

  // ---------- Excel: output helpers ----------
  async function addResultSheet(ctx, base) {
    const sheets = ctx.workbook.worksheets;
    sheets.load("items/name");
    await ctx.sync();
    const names = new Set(sheets.items.map((s) => s.name.toLowerCase()));
    let n = 1, name;
    do {
      const suffix = " " + n;
      name = base.slice(0, MAX_SHEET_NAME - suffix.length) + suffix;
      n++;
    } while (names.has(name.toLowerCase()));
    const sheet = sheets.add(name);
    sheet.activate();
    return { sheet, name };
  }

  function styleHeader(range) {
    range.format.fill.color = "#107C41";
    range.format.font.color = "#FFFFFF";
    range.format.font.bold = true;
  }

  function aggLabel(agg) {
    return t({ sum: "agSum", average: "agAverage", count: "agCount", max: "agMax", min: "agMin" }[agg]);
  }

  // ---------- Analyses ----------
  async function runSummary(ctx) {
    const d = state.data;
    const { sheet, name } = await addResultSheet(ctx, t("shSummary"));
    const head = ["colName", "colType", "mCount", "mBlank", "mUnique", "mSum", "mAvg", "mMin", "mMax", "mMedian", "mStd"].map((k) => t(k));
    const out = [head];
    d.headers.forEach((h, i) => {
      const s = A.columnStats(d.rows, i, d.types[i]);
      out.push([h, typeLabel(d.types[i]), s.count, s.blank, s.unique, s.sum, s.avg, s.min, s.max, s.median, s.std].map((v) => (v === null ? "" : v)));
    });
    sheet.getRange("A1").values = [[t("summaryTitle", { sheet: d.sheetName })]];
    sheet.getRange("A1").format.font.bold = true;
    sheet.getRange("A1").format.font.size = 14;
    const range = sheet.getRange("A3").getResizedRange(out.length - 1, head.length - 1);
    range.values = out;
    styleHeader(range.getRow(0));
    const body = sheet.getRange("F4").getResizedRange(out.length - 2, 5);
    body.numberFormat = out.slice(1).map(() => Array(6).fill("#,##0.00"));
    // Dates: show min/max/median as dates.
    d.types.forEach((ty, i) => {
      if (ty === "date") sheet.getRange("H" + (4 + i) + ":J" + (4 + i)).numberFormat = [["yyyy-mm-dd", "yyyy-mm-dd", "yyyy-mm-dd"]];
    });
    range.format.autofitColumns();
    return name;
  }

  async function writeTableAndChart(ctx, base, header, pairs, chartType, title, valueFormat) {
    const { sheet, name } = await addResultSheet(ctx, base);
    const data = [header].concat(pairs);
    const range = sheet.getRange("A1").getResizedRange(data.length - 1, 1);
    range.values = data;
    styleHeader(range.getRow(0));
    sheet.getRange("B2").getResizedRange(pairs.length - 1, 0).numberFormat = pairs.map(() => [valueFormat || "#,##0.00"]);
    range.format.autofitColumns();
    const chart = sheet.charts.add(chartType, range, Excel.ChartSeriesBy.columns);
    chart.title.text = title;
    chart.setPosition("D2", "L20");
    if (chartType === "Pie" || chartType === "Doughnut") {
      chart.legend.position = "Right";
      chart.dataLabels.showPercentage = true;
      chart.dataLabels.showValue = false;
    } else {
      chart.legend.visible = false;
    }
    return name;
  }

  async function runChart(ctx) {
    const d = state.data;
    const catIdx = Number($("chartCategory").value);
    const valIdx = Number($("chartValue").value);
    const agg = $("chartAgg").value;
    const top = Number($("chartTop").value);
    const chartType = $("chartType").value;
    const valueName = valIdx < 0 ? t("countRows") : d.headers[valIdx];
    let pairs = A.groupBy(d.rows, catIdx, valIdx, agg, d.types[catIdx] === "date" ? (v) => A.periodKey(v, "day") : null);
    pairs = chartType === "Line" ? pairs.sort((a, b) => (a[0] < b[0] ? -1 : 1)) : A.topN(pairs, top, t("other"), valIdx < 0 ? "count" : agg);
    const header = [d.headers[catIdx], valIdx < 0 ? t("agCount") : aggLabel(agg) + " - " + valueName];
    const title = t("chartTitle", { agg: valIdx < 0 ? t("agCount") : aggLabel(agg), value: valueName, cat: d.headers[catIdx] });
    return writeTableAndChart(ctx, t("shChart"), header, pairs, chartType, title, valIdx < 0 || agg === "count" ? "#,##0" : null);
  }

  async function runTrend(ctx) {
    const d = state.data;
    if (d.types.indexOf("date") < 0) throw new UserError(t("noDate"));
    const dateIdx = Number($("trendDate").value);
    const valIdx = Number($("trendValue").value);
    const agg = $("trendAgg").value;
    const period = $("trendPeriod").value;
    const periodName = t({ month: "pMonth", quarter: "pQuarter", year: "pYear", day: "pDay" }[period]);
    const valueName = valIdx < 0 ? t("countRows") : d.headers[valIdx];
    const pairs = A.trend(d.rows, dateIdx, valIdx, agg, period);
    const header = [d.headers[dateIdx], valIdx < 0 ? t("agCount") : aggLabel(agg) + " - " + valueName];
    const title = t("trendTitle", { agg: valIdx < 0 ? t("agCount") : aggLabel(agg), value: valueName, period: periodName });
    return writeTableAndChart(ctx, t("shTrend"), header, pairs, "Line", title, valIdx < 0 || agg === "count" ? "#,##0" : null);
  }

  async function runPivot(ctx) {
    const d = state.data;
    const raw = d.rawHeaders;
    if (raw.some((h) => !h) || new Set(raw.map((h) => h.toLowerCase())).size !== raw.length) throw new UserError(t("badHeaders"));
    const rowIdx = Number($("pivotRows").value);
    const colVal = $("pivotCols").value;
    const colIdx = colVal === "" ? -1 : Number(colVal);
    const valIdx = Number($("pivotValue").value);
    const agg = $("pivotAgg").value;
    if (colIdx === rowIdx) throw new UserError(t("sameField"));

    const { sheet, name } = await addResultSheet(ctx, t("shPivot"));
    const src = d.tableName
      ? ctx.workbook.tables.getItem(d.tableName)
      : ctx.workbook.worksheets.getItem(d.sheetName).getRange(d.address.split("!").pop());
    const pt = sheet.pivotTables.add("SmartPivot_" + Date.now(), src, sheet.getRange("A3"));
    pt.rowHierarchies.add(pt.hierarchies.getItem(raw[rowIdx]));
    if (colIdx >= 0) pt.columnHierarchies.add(pt.hierarchies.getItem(raw[colIdx]));
    const dh = pt.dataHierarchies.add(pt.hierarchies.getItem(raw[valIdx]));
    dh.summarizeBy = { sum: "Sum", average: "Average", count: "Count", max: "Max", min: "Min" }[agg];
    dh.numberFormat = agg === "count" ? "#,##0" : "#,##0.00";
    sheet.getRange("A1").values = [[aggLabel(agg) + " - " + d.headers[valIdx]]];
    sheet.getRange("A1").format.font.bold = true;
    sheet.getRange("A1").format.font.size = 14;
    return name;
  }

  async function run() {
    if (!state.data) return setStatus(t("loadFirst"), "error");
    const a = currentAnalysis();
    if ((a === "pivot") && state.data.types.indexOf("number") < 0) return setStatus(t("noNumber"), "error");
    setBusy(true);
    try {
      let sheetName;
      await Excel.run(async (ctx) => {
        if (a === "summary") sheetName = await runSummary(ctx);
        else if (a === "chart") sheetName = await runChart(ctx);
        else if (a === "pivot") sheetName = await runPivot(ctx);
        else if (a === "trend") sheetName = await runTrend(ctx);
        await ctx.sync();
      });
      setStatus(t("done", { sheet: sheetName }), "ok");
    } catch (e) {
      handleError(e);
    } finally {
      setBusy(false);
    }
  }

  // ---------- Errors ----------
  function UserError(msg) { this.message = msg; this.user = true; }

  function handleError(e) {
    console.error(e);
    setStatus(e && e.user ? e.message : t("error", { msg: (e && (e.message || e.code)) || String(e) }), "error");
  }

  // ---------- Boot ----------
  function wire() {
    $("langBtn").addEventListener("click", () => {
      state.lang = state.lang === "ar" ? "en" : "ar";
      try { localStorage.setItem("smartAssistantLang", state.lang); } catch (_) {}
      applyLanguage();
    });
    $("loadBtn").addEventListener("click", loadData);
    $("runBtn").addEventListener("click", run);
    document.querySelectorAll("select[data-cols]").forEach((sel) =>
      sel.addEventListener("change", () => { sel.dataset.touched = "1"; }));
    document.querySelectorAll("input[name=analysis]").forEach((r) => r.addEventListener("change", updateAnalysisUI));
  }

  function pickLanguage() {
    let saved = null;
    try { saved = localStorage.getItem("smartAssistantLang"); } catch (_) {}
    if (saved) return saved;
    const office = window.Office && Office.context && Office.context.displayLanguage;
    return office && !/^ar/i.test(office) ? "en" : "ar";
  }

  function boot(inOffice) {
    state.lang = pickLanguage();
    wire();
    applyLanguage();
    if (!inOffice) setStatus(t("officeMissing"), "error");
  }

  if (window.Office) {
    Office.onReady((info) => boot(info.host === Office.HostType.Excel));
  } else {
    document.addEventListener("DOMContentLoaded", () => boot(false));
  }

  // Exposed for testing.
  window.__SmartAssistant = { state, t };
})();
