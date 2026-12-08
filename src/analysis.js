/* Pure data helpers (no Excel calls), so they can be tested outside Excel. */
(function (root) {
  "use strict";

  function isBlank(v) {
    return v === null || v === undefined || (typeof v === "string" && v.trim() === "");
  }

  // Excel number formats that represent dates, e.g. "m/d/yyyy", "dd-mmm-yy", "yyyy-mm-dd h:mm".
  function isDateFormat(fmt) {
    if (typeof fmt !== "string" || fmt === "General" || fmt === "@") return false;
    const f = fmt.replace(/"[^"]*"/g, "").replace(/\[[^\]]*\]/g, "").toLowerCase();
    return /[dy]/.test(f) || (/m/.test(f) && !/[0#]/.test(f) && /[\/\-.]/.test(f));
  }

  // Excel serial date (1900 system) -> JS Date in UTC.
  function serialToDate(serial) {
    return new Date(Math.round((serial - 25569) * 86400000));
  }

  function detectTypes(rows, firstFormats, colCount) {
    const types = [];
    for (let c = 0; c < colCount; c++) {
      let nums = 0, other = 0;
      for (let r = 0; r < rows.length; r++) {
        const v = rows[r][c];
        if (isBlank(v)) continue;
        if (typeof v === "number") nums++;
        else other++;
      }
      if (nums > 0 && other === 0) {
        types.push(isDateFormat(firstFormats ? firstFormats[c] : null) ? "date" : "number");
      } else {
        types.push("text");
      }
    }
    return types;
  }

  function median(sorted) {
    if (!sorted.length) return null;
    const m = Math.floor(sorted.length / 2);
    return sorted.length % 2 ? sorted[m] : (sorted[m - 1] + sorted[m]) / 2;
  }

  function columnStats(rows, c, type) {
    let count = 0, blank = 0;
    const distinct = new Set();
    const nums = [];
    for (const row of rows) {
      const v = row[c];
      if (isBlank(v)) { blank++; continue; }
      count++;
      distinct.add(typeof v === "string" ? v.trim() : v);
      if (typeof v === "number") nums.push(v);
    }
    const s = { count, blank, unique: distinct.size, sum: null, avg: null, min: null, max: null, median: null, std: null };
    if (type !== "text" && nums.length) {
      nums.sort((a, b) => a - b);
      const sum = nums.reduce((a, b) => a + b, 0);
      const avg = sum / nums.length;
      s.min = nums[0];
      s.max = nums[nums.length - 1];
      s.median = median(nums);
      if (type === "number") {
        s.sum = sum;
        s.avg = avg;
        s.std = nums.length > 1
          ? Math.sqrt(nums.reduce((a, b) => a + (b - avg) * (b - avg), 0) / (nums.length - 1))
          : 0;
      }
    }
    return s;
  }

  function newAcc() { return { sum: 0, n: 0, min: Infinity, max: -Infinity, rows: 0 }; }
  function addAcc(acc, v) {
    acc.rows++;
    if (typeof v === "number") {
      acc.sum += v; acc.n++;
      if (v < acc.min) acc.min = v;
      if (v > acc.max) acc.max = v;
    }
  }
  function finishAcc(acc, agg, countOnly) {
    if (countOnly) return acc.rows;
    switch (agg) {
      case "sum": return acc.sum;
      case "average": return acc.n ? acc.sum / acc.n : 0;
      case "count": return acc.n;
      case "max": return acc.n ? acc.max : 0;
      case "min": return acc.n ? acc.min : 0;
      default: return acc.sum;
    }
  }

  // valIdx = -1 means "count rows".
  function groupBy(rows, catIdx, valIdx, agg, keyFn) {
    const map = new Map();
    for (const row of rows) {
      const raw = row[catIdx];
      if (isBlank(raw)) continue;
      const key = keyFn ? keyFn(raw) : (typeof raw === "string" ? raw.trim() : raw);
      if (key === null) continue;
      if (!map.has(key)) map.set(key, newAcc());
      addAcc(map.get(key), valIdx < 0 ? 1 : row[valIdx]);
    }
    return Array.from(map, ([k, acc]) => [k, finishAcc(acc, agg, valIdx < 0)]);
  }

  // Sort descending and keep top n, folding the rest into "Other" (sum/count only).
  function topN(pairs, n, otherLabel, agg) {
    const sorted = pairs.slice().sort((a, b) => b[1] - a[1]);
    if (!n || sorted.length <= n) return sorted;
    const head = sorted.slice(0, n);
    if (agg === "sum" || agg === "count") {
      const rest = sorted.slice(n).reduce((a, p) => a + p[1], 0);
      head.push([otherLabel, rest]);
    }
    return head;
  }

  function pad(n) { return n < 10 ? "0" + n : "" + n; }

  function periodKey(serial, period) {
    if (typeof serial !== "number") return null;
    const d = serialToDate(serial);
    const y = d.getUTCFullYear(), m = d.getUTCMonth() + 1;
    switch (period) {
      case "year": return "" + y;
      case "quarter": return y + "-Q" + (Math.floor((m - 1) / 3) + 1);
      case "day": return y + "-" + pad(m) + "-" + pad(d.getUTCDate());
      default: return y + "-" + pad(m);
    }
  }

  function trend(rows, dateIdx, valIdx, agg, period) {
    return groupBy(rows, dateIdx, valIdx, agg, (v) => periodKey(v, period))
      .sort((a, b) => (a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : 0));
  }

  const api = { isBlank, isDateFormat, serialToDate, detectTypes, columnStats, groupBy, topN, periodKey, trend };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.Analysis = api;
})(this);
