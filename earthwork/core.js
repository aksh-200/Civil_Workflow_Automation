/* Earthwork core logic – no DOM here, so it can be tested in Node as well as the browser. */
(function (root) {
  "use strict";

  // Excel-style ROUND: values are trimmed to 15 significant digits, then rounded half away from zero.
  function xround(x, d) {
    if (!isFinite(x)) return x;
    const f = Math.pow(10, d);
    const s = x < 0 ? -1 : 1;
    const v = Number(Math.abs(x).toPrecision(15));
    return (s * Math.round(Number((v * f).toPrecision(15)))) / f;
  }

  const isNum = (v) => typeof v === "number" && isFinite(v);

  /**
   * rows: array of [PT, E, N, GL] (raw sheet rows after the header; null/"" = empty cell)
   * Splits into sections at empty rows. Returns { sections, rawRows, warnings }.
   */
  function parseSections(rows) {
    const sections = [];
    const warnings = [];
    let cur = null;
    rows.forEach((r, i) => {
      const excelRow = i + 2;
      const cells = [0, 1, 2, 3, 4].map((k) => (r && r[k] !== undefined ? r[k] : null));
      const empty = cells.every((v) => v === null || v === "");
      if (empty) { cur = null; return; }
      const [pt, e, n, gl, fl] = cells;
      if (!isNum(e) || !isNum(n) || !isNum(gl) || !isNum(fl)) {
        const bad = [["E", e], ["N", n], ["GL", gl], ["FL", fl]].filter((x) => !isNum(x[1])).map((x) => x[0]);
        warnings.push("Row " + excelRow + ": missing or non-numeric value in " + bad.join(", ") + ".");
        return;
      }
      if (!cur) { cur = { no: sections.length + 1, pts: [] }; sections.push(cur); }
      cur.pts.push({ pt, e, n, gl, fl });
    });
    return { sections, warnings };
  }

  /**
   * Builds the full calculated model (values) and the cell layout used for formulas.
   * opts: { fl, rate, cumPerBrass }
   */
  function buildModel(sections, opts) {
    let r = 2; // Area sheet data starts at row 2
    const areaRows = []; // {kind:'pt'|'sum', ...}
    const secInfo = [];

    sections.forEach((sec) => {
      const first = r;
      let prev = null;
      sec.pts.forEach((p, idx) => {
        const depth = p.fl - p.gl;
        let avg = null, width = 0, area;
        if (idx === 0) {
          width = 0;
          area = xround(width * depth, 2);
        } else {
          avg = xround((prev.depth + depth) * 0.5, 2);
          width = prev.e - p.e;
          area = avg > 0 ? xround(width * avg, 2) : 0;
        }
        const row = { kind: "pt", row: r, sec: sec.no, first: idx === 0, e: p.e, n: p.n, gl: p.gl, fl: p.fl, depth, avg, width, area };
        areaRows.push(row);
        prev = row;
        r++;
      });
      const last = r - 1;
      const total = areaRows.filter((x) => x.kind === "pt" && x.sec === sec.no).reduce((a, x) => a + x.area, 0);
      areaRows.push({ kind: "sum", row: r, from: first, to: last, total });
      secInfo.push({ no: sec.no, first, last, sumRow: r, n: sec.pts[0].n, total, count: sec.pts.length });
      r++;
    });

    // qty: sections with at least 2 points (a single point has no width, so no area)
    const qtyRows = [];
    let qr = 3;
    let prevQ = null;
    secInfo.filter((s) => s.count >= 2).forEach((s) => {
      const q = { row: qr, n: s.n, area: s.total, secNo: s.no, firstRow: s.first, sumRow: s.sumRow, mean: null, length: null, qty: null };
      if (prevQ) {
        q.mean = xround((prevQ.area + q.area) * 0.5, 2);
        q.length = q.n - prevQ.n;
        q.qty = xround(q.length * q.mean, 2);
      }
      qtyRows.push(q);
      prevQ = q;
      qr++;
    });
    const totalCum = qtyRows.reduce((a, q) => a + (q.qty || 0), 0);
    const brass = totalCum / opts.cumPerBrass;
    const totalPrice = brass * opts.rate;

    const fls = areaRows.filter((x) => x.kind === "pt").map((x) => x.fl);
    const flMin = Math.min.apply(null, fls), flMax = Math.max.apply(null, fls);
    const flUniform = flMin === flMax;
    const flText = flUniform ? flMin.toFixed(3) : flMin.toFixed(3) + " – " + flMax.toFixed(3);
    return { flMin, flMax, flUniform, flText, opts, areaRows, secInfo, qtyRows, totals: { totalCum, brass, totalPrice }, qtyLastRow: qr - 1 };
  }

  /** Writes the workbook (with live formulas) using an ExcelJS module. */
  function buildWorkbook(ExcelJS, sections, model) {
    const wb = new ExcelJS.Workbook();
    wb.calcProperties = { fullCalcOnLoad: true };
    const FONT = { name: "Arial", size: 10 };
    const BOLD = { name: "Arial", size: 10, bold: true };
    const BLUE = { name: "Arial", size: 10, color: { argb: "FF0000FF" } };
    const HEAD_FILL = { type: "pattern", pattern: "solid", fgColor: { argb: "FFD9E1F2" } };
    const INPUT_FILL = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFFF00" } };
    const thin = { style: "thin", color: { argb: "FF7F7F7F" } };
    const BOX = { top: thin, left: thin, bottom: thin, right: thin };
    const SUM_FILL = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF2F2F2" } };
    const COLS = (a, b) => { const o = []; for (let c = a.charCodeAt(0); c <= b.charCodeAt(0); c++) o.push(String.fromCharCode(c)); return o; };
    const boxRange = (ws, c1, c2, r1, r2) => { for (let r = r1; r <= r2; r++) COLS(c1, c2).forEach((c) => (ws.getCell(c + r).border = BOX)); };

    const styleHeader = (row) => row.eachCell((c) => {
      c.font = BOLD; c.fill = HEAD_FILL; c.alignment = { horizontal: "center" };
      c.border = { top: thin, bottom: thin, left: thin, right: thin };
    });

    // ---------- Ground Elevation (raw data, same layout as input) ----------
    const g = wb.addWorksheet("Ground Elevation");
    g.addRow(["PT", "E", "N", "GL", "FL"]);
    styleHeader(g.getRow(1));
    sections.forEach((sec, i) => {
      if (i > 0) g.addRow([]);
      sec.pts.forEach((p) => g.addRow([p.pt, p.e, p.n, p.gl, p.fl]));
    });
    g.eachRow((row, n) => { if (n > 1) row.eachCell((c) => (c.font = FONT)); });
    {
      let r = 2;
      sections.forEach((sec, i) => {
        if (i > 0) r++; // blank separator row stays unbordered
        boxRange(g, "A", "E", r, r + sec.pts.length - 1);
        r += sec.pts.length;
      });
    }
    g.columns.forEach((c) => (c.width = 14));
    g.views = [{ state: "frozen", ySplit: 1 }];

    // ---------- Area ----------
    const a = wb.addWorksheet("Area");
    a.addRow(["Section No", "E", "N", "GL", "FL", "Depth", "Average Depth", "Width", "Area"]);
    styleHeader(a.getRow(1));
    model.areaRows.forEach((x) => {
      const r = x.row;
      if (x.kind === "pt") {
        a.getCell("A" + r).value = x.sec;
        a.getCell("B" + r).value = x.e;
        a.getCell("C" + r).value = x.n;
        a.getCell("D" + r).value = x.gl;
        a.getCell("E" + r).value = x.fl;
        a.getCell("F" + r).value = { formula: "E" + r + "-D" + r, result: x.depth };
        if (x.first) {
          a.getCell("H" + r).value = 0;
          a.getCell("I" + r).value = { formula: "ROUND(H" + r + "*F" + r + ",2)", result: x.area };
        } else {
          a.getCell("G" + r).value = { formula: "ROUND((F" + (r - 1) + "+F" + r + ")*0.5,2)", result: x.avg };
          a.getCell("H" + r).value = { formula: "B" + (r - 1) + "-B" + r, result: x.width };
          a.getCell("I" + r).value = { formula: "IF(G" + r + ">0,ROUND(H" + r + "*G" + r + ",2),0)", result: x.area };
        }
        ["A", "B", "C", "D", "E", "F", "G", "H", "I"].forEach((c) => (a.getCell(c + r).font = FONT));
        a.getCell("D" + r).numFmt = "0.000";
        a.getCell("E" + r).numFmt = "0.000";
        a.getCell("F" + r).numFmt = "0.000";
        a.getCell("G" + r).numFmt = "0.00";
        a.getCell("H" + r).numFmt = "0.00";
        a.getCell("I" + r).numFmt = "0.00";
      } else {
        const f = x.from === x.to ? "SUM(I" + x.from + ")" : "SUM(I" + x.from + ":I" + x.to + ")";
        const c = a.getCell("I" + r);
        c.value = { formula: f, result: x.total };
        c.font = BOLD; c.numFmt = "0.00";
        c.border = { top: thin, bottom: { style: "double", color: { argb: "FF999999" } } };
        a.getCell("H" + r).value = "Section total";
        a.getCell("H" + r).font = { name: "Arial", size: 9, italic: true };
        a.getCell("H" + r).alignment = { horizontal: "right" };
      }
    });
    model.areaRows.forEach((x) => {
      boxRange(a, "A", "I", x.row, x.row);
      if (x.kind === "sum") COLS("A", "I").forEach((c) => (a.getCell(c + x.row).fill = SUM_FILL));
      else a.getCell("A" + x.row).alignment = { horizontal: "center" };
    });
    [12, 13, 14, 11, 11, 11, 15, 11, 12].forEach((w, i) => (a.getColumn(i + 1).width = w));
    a.views = [{ state: "frozen", ySplit: 1 }];

    // ---------- qty ----------
    const q = wb.addWorksheet("qty");
    q.getCell("A1").value = model.flUniform
      ? { formula: '"Earthwork Qty For FL = "&TEXT(Area!$E$2,"0.000")', result: "Earthwork Qty For FL = " + model.flText }
      : "Earthwork Qty (FL varies by point, see Area sheet)";
    q.getCell("A1").font = { name: "Arial", size: 12, bold: true };
    q.addRow(["N", "Area", "Mean Area", "Length", "Qty"]);
    styleHeader(q.getRow(2));
    model.qtyRows.forEach((x, i) => {
      const r = x.row;
      q.getCell("A" + r).value = { formula: "Area!C" + x.firstRow, result: x.n };
      q.getCell("B" + r).value = { formula: "Area!I" + x.sumRow, result: x.area };
      if (i > 0) {
        q.getCell("C" + r).value = { formula: "ROUND((B" + (r - 1) + "+B" + r + ")*0.5,2)", result: x.mean };
        q.getCell("D" + r).value = { formula: "A" + r + "-A" + (r - 1), result: x.length };
        q.getCell("E" + r).value = { formula: "ROUND(D" + r + "*C" + r + ",2)", result: x.qty };
      }
      ["A", "B", "C", "D", "E"].forEach((c) => (q.getCell(c + r).font = FONT));
      ["B", "C", "E"].forEach((c) => (q.getCell(c + r).numFmt = "0.00"));
      q.getCell("D" + r).numFmt = "0.000";
    });
    const last = model.qtyLastRow;
    const t = last + 2; // one blank row after the table
    const T = model.totals;
    const put = (r, label, cell, fmt, input) => {
      q.getCell("C" + r).value = label; q.getCell("C" + r).font = BOLD;
      q.getCell("C" + r).alignment = { horizontal: "right" };
      const e = q.getCell("E" + r);
      e.value = cell; e.numFmt = fmt;
      e.font = input ? BLUE : BOLD;
      if (input) e.fill = INPUT_FILL;
    };
    put(t, "Qty in Cum =", { formula: "SUM(E4:E" + last + ")", result: T.totalCum }, "#,##0.00");
    put(t + 1, "Cum per Brass =", model.opts.cumPerBrass, "0.00", true);
    put(t + 2, "Qty in Brass =", { formula: "E" + t + "/E" + (t + 1), result: T.brass }, "#,##0.00");
    put(t + 3, "Rate Per Brass (₹) =", model.opts.rate, "#,##0.00", true);
    put(t + 4, "Total Brass Price (₹) =", { formula: "E" + (t + 2) + "*E" + (t + 3), result: T.totalPrice }, "#,##0.00");
    boxRange(q, "A", "E", 2, last);
    boxRange(q, "C", "E", t, t + 4);
    for (let r = t; r <= t + 4; r++) q.mergeCells("C" + r + ":D" + r);
    [t, t + 2, t + 4].forEach((r) => COLS("C", "E").forEach((c) => (q.getCell(c + r).fill = SUM_FILL)));
    q.getCell("G" + (t + 1)).value = "Yellow cells are inputs (Cum per Brass and brass rate).";
    q.getCell("G" + (t + 1)).font = { name: "Arial", size: 9, italic: true };
    [16, 12, 22, 12, 16].forEach((w, i) => (q.getColumn(i + 1).width = w));
    q.views = [{ state: "frozen", ySplit: 2 }];

    return wb;
  }

  /** Reads the raw sheet by header names (PT, E, N, GL, FL) from row 1; data from row 2. */
  function cellVal(row, col) {
    let v = row.getCell(col).value;
    if (v && typeof v === "object") {
      if ("result" in v) v = v.result;
      else if (v.richText) v = v.richText.map((t) => t.text).join("");
    }
    return v === undefined ? null : v;
  }
  function readRaw(ws) {
    const idx = {};
    const head = ws.getRow(1);
    const maxC = Math.max(ws.columnCount, 12);
    for (let col = 1; col <= maxC; col++) {
      const k = String(cellVal(head, col) === null ? "" : cellVal(head, col)).trim().toLowerCase();
      if (["pt", "e", "n", "gl", "fl"].indexOf(k) >= 0 && !(k in idx)) idx[k] = col;
    }
    const missing = ["e", "n", "gl", "fl"].filter((k) => !(k in idx)).map((k) => k.toUpperCase());
    const rows = [];
    if (!missing.length) {
      for (let r = 2; r <= ws.rowCount; r++) {
        const row = ws.getRow(r);
        rows.push(["pt", "e", "n", "gl", "fl"].map((k) => {
          if (!(k in idx)) return null;
          let v = cellVal(row, idx[k]);
          if (typeof v === "string") {
            const t = v.trim();
            v = t === "" ? null : isFinite(Number(t)) ? Number(t) : t;
          }
          return v;
        }));
      }
    }
    return { rows, missing };
  }

  const api = { xround, parseSections, buildModel, buildWorkbook, readRaw };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.EarthworkCore = api;
})(typeof window !== "undefined" ? window : this);
