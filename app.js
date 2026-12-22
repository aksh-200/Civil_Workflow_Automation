(function () {
  "use strict";
  const C = window.EarthworkCore;
  const $ = (id) => document.getElementById(id);
  const state = { file: null, sections: null, model: null, fileName: "" };

  const fmt = (v, d) => (v === null || v === undefined ? "" : Number(v).toLocaleString("en-US", { minimumFractionDigits: d, maximumFractionDigits: d, useGrouping: false }));

  // ---------- dialog ----------
  const dlg = $("uploadDialog");
  function openDialog() { dlg.hidden = false; $("errorBox").hidden = true; }
  function closeDialog() { dlg.hidden = true; }

  const drop = $("dropZone");
  const fileInput = $("fileInput");
  drop.addEventListener("click", () => fileInput.click());
  drop.addEventListener("keydown", (e) => { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); fileInput.click(); } });
  ["dragenter", "dragover"].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.add("over"); }));
  ["dragleave", "drop"].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.remove("over"); }));
  drop.addEventListener("drop", (e) => { if (e.dataTransfer.files.length) setFile(e.dataTransfer.files[0]); });
  fileInput.addEventListener("change", () => { if (fileInput.files.length) setFile(fileInput.files[0]); });

  function setFile(f) {
    state.file = f;
    $("fileName").textContent = f.name;
    drop.classList.add("has-file");
    validate();
  }
  function num(id) { const v = parseFloat($(id).value); return isFinite(v) ? v : NaN; }
  function validate() {
    $("generateBtn").disabled = !(state.file && isFinite(num("flInput")) && num("rateInput") >= 0 && num("convInput") > 0);
  }
  ["flInput", "rateInput", "convInput"].forEach((id) => $(id).addEventListener("input", validate));

  function showError(msg) { const b = $("errorBox"); b.textContent = msg; b.hidden = false; }

  $("generateBtn").addEventListener("click", async () => {
    const btn = $("generateBtn");
    btn.disabled = true; btn.textContent = "Generating…";
    try {
      const buf = await state.file.arrayBuffer();
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.load(buf);
      const ws = wb.getWorksheet("Ground Elevation") || wb.worksheets[0];
      if (!ws) throw new Error("No sheet found in the uploaded file.");
      const { sections, warnings } = C.parseSections(C.readRawRows(ws));
      if (!sections.length) throw new Error("No numeric data found. Expected columns PT, E, N, GL starting at row 2.");
      state.sections = sections; state.fl = num("flInput"); state.rate = num("rateInput"); state.conv = num("convInput");
      state.fileName = state.file.name; state.warnings = warnings;
      state.sheetUsed = ws.name;
      closeDialog();
      render();
    } catch (err) {
      console.error(err);
      showError("Could not read this file: " + (err && err.message ? err.message : err));
    } finally {
      btn.textContent = "Generate sheets"; validate();
    }
  });

  // ---------- results (editable) ----------
  const inr = (v) => Number(v).toLocaleString("en-IN", { maximumFractionDigits: 2, minimumFractionDigits: 2 });
  function table(headers, rowsHtml) {
    return '<div class="tablewrap"><table><thead><tr>' + headers.map((h) => "<th>" + h + "</th>").join("") + "</tr></thead><tbody>" + rowsHtml + "</tbody></table></div>";
  }
  const cellInput = (s, i, f, v) => '<input class="cell" inputmode="decimal" data-s="' + s + '" data-i="' + i + '" data-f="' + f + '" value="' + v + '" aria-label="' + f.toUpperCase() + '">';

  function recompute() {
    state.model = C.buildModel(state.sections, { fl: state.fl, rate: state.rate, cumPerBrass: state.conv });
  }

  function render() {
    recompute();
    const m = state.model;
    $("welcome").hidden = true;
    $("results").hidden = false;
    $("flEdit").value = state.fl; $("rateEdit").value = state.rate; $("convEdit").value = state.conv;
    ["flEdit", "rateEdit", "convEdit"].forEach((id) => $(id).classList.remove("invalid"));

    const w = $("warnings");
    if (state.warnings && state.warnings.length) { w.hidden = false; w.textContent = state.warnings.join(" "); } else w.hidden = true;

    // Area (E, N, GL editable)
    let ar = "", si = -1, pi = 0;
    m.areaRows.forEach((x) => {
      if (x.kind === "pt") {
        if (x.first) { si++; pi = 0; }
        ar += "<tr><td>" + x.sec + "</td><td>" + cellInput(si, pi, "e", x.e) + "</td><td>" + cellInput(si, pi, "n", x.n) + "</td><td>" + cellInput(si, pi, "gl", x.gl) +
          '</td><td id="A' + x.row + '_fl"></td><td id="A' + x.row + '_depth"></td><td id="A' + x.row + '_avg"></td><td id="A' + x.row + '_width"></td><td id="A' + x.row + '_area"></td></tr>';
        pi++;
      } else {
        ar += '<tr class="sum"><td colspan="8">Section total</td><td id="A' + x.row + '_sum"></td></tr>';
      }
    });
    $("areaTable").innerHTML = table(["Section No", "E", "N", "GL", "FL", "Depth", "Average Depth", "Width", "Area"], ar);

    // qty (calculated, driven by the Area data and the inputs bar)
    let qr = "";
    m.qtyRows.forEach((x) => {
      qr += '<tr><td id="Q' + x.row + '_n"></td><td id="Q' + x.row + '_area"></td><td id="Q' + x.row + '_mean"></td><td id="Q' + x.row + '_length"></td><td id="Q' + x.row + '_qty"></td></tr>';
    });
    $("qtyTable").innerHTML =
      '<h3 class="qtytitle" id="qtyTitle"></h3>' + table(["N", "Area", "Mean Area", "Length", "Qty"], qr) +
      '<div class="totals">' +
      '<div><span>Qty in Cum</span><strong id="t_cum"></strong></div>' +
      '<div><span>Cum per Brass</span><strong id="t_conv"></strong></div>' +
      '<div><span>Qty in Brass</span><strong id="t_brass"></strong></div>' +
      '<div><span>Rate per Brass (₹)</span><strong id="t_rate"></strong></div>' +
      '<div class="grand"><span>Total Brass Price (₹)</span><strong id="t_price"></strong></div></div>';

    // raw (editable too)
    let rr = "";
    state.sections.forEach((sec, i) => {
      if (i > 0) rr += '<tr class="gap"><td colspan="4"></td></tr>';
      sec.pts.forEach((p, j) => { rr += "<tr><td>" + (p.pt === null ? "" : p.pt) + "</td><td>" + cellInput(i, j, "e", p.e) + "</td><td>" + cellInput(i, j, "n", p.n) + "</td><td>" + cellInput(i, j, "gl", p.gl) + "</td></tr>"; });
    });
    $("rawTable").innerHTML = table(["PT", "E", "N", "GL"], rr);

    patch();
    showTab("qty");
  }

  // Updates only the calculated cells, so the cell being typed in keeps focus.
  function patch() {
    const m = state.model, T = m.totals;
    const set = (id, txt) => { const el = document.getElementById(id); if (el) el.textContent = txt; };
    m.areaRows.forEach((x) => {
      if (x.kind === "pt") {
        const p = "A" + x.row + "_";
        set(p + "fl", fmt(m.FL, 3)); set(p + "depth", fmt(x.depth, 3));
        set(p + "avg", x.avg === null ? "" : fmt(x.avg, 2));
        set(p + "width", fmt(x.width, 2)); set(p + "area", fmt(x.area, 2));
      } else set("A" + x.row + "_sum", fmt(x.total, 2));
    });
    m.qtyRows.forEach((x) => {
      const p = "Q" + x.row + "_";
      set(p + "n", x.n); set(p + "area", fmt(x.area, 2)); set(p + "mean", x.mean === null ? "" : fmt(x.mean, 2));
      set(p + "length", x.length === null ? "" : fmt(x.length, 3)); set(p + "qty", x.qty === null ? "" : fmt(x.qty, 2));
    });
    set("qtyTitle", "Earthwork Qty For FL = " + fmt(m.FL, 3));
    set("t_cum", fmt(T.totalCum, 2)); set("t_conv", fmt(m.opts.cumPerBrass, 2)); set("t_brass", fmt(T.brass, 2));
    set("t_rate", fmt(m.opts.rate, 2)); set("t_price", inr(T.totalPrice));
    $("stats").innerHTML = [
      ["Sections", state.sections.length], ["FL", fmt(m.FL, 3)], ["Qty (Cum)", fmt(T.totalCum, 2)],
      ["Qty (Brass)", fmt(T.brass, 2)], ["Total price (₹)", inr(T.totalPrice)]
    ].map((s) => '<div class="stat"><span>' + s[0] + "</span><strong>" + s[1] + "</strong></div>").join("");
  }

  // Edits in E / N / GL cells (Area and Ground Elevation tabs stay in sync)
  document.addEventListener("input", (e) => {
    const el = e.target;
    if (!el.classList || !el.classList.contains("cell")) return;
    const v = el.value.trim() === "" ? NaN : Number(el.value);
    if (!isFinite(v)) { el.classList.add("invalid"); return; }
    el.classList.remove("invalid");
    const s = +el.dataset.s, i = +el.dataset.i, f = el.dataset.f;
    state.sections[s].pts[i][f] = v;
    document.querySelectorAll('.cell[data-s="' + s + '"][data-i="' + i + '"][data-f="' + f + '"]').forEach((o) => { if (o !== el) { o.value = el.value; o.classList.remove("invalid"); } });
    recompute(); patch();
  });
  // Enter moves down the same column
  document.addEventListener("keydown", (e) => {
    const el = e.target;
    if (e.key !== "Enter" || !el.classList || !el.classList.contains("cell")) return;
    e.preventDefault();
    const list = Array.from(el.closest("table").querySelectorAll('.cell[data-f="' + el.dataset.f + '"]'));
    const nxt = list[list.indexOf(el) + (e.shiftKey ? -1 : 1)];
    if (nxt) { nxt.focus(); nxt.select(); }
  });
  document.addEventListener("focusin", (e) => { if (e.target.classList && e.target.classList.contains("cell")) e.target.select(); });

  // FL / rate / conversion inputs bar
  [["flEdit", "fl", false], ["rateEdit", "rate", true], ["convEdit", "conv", true]].forEach(([id, key, nonNeg]) => {
    $(id).addEventListener("input", () => {
      const v = Number($(id).value);
      const ok = $(id).value.trim() !== "" && isFinite(v) && (key === "conv" ? v > 0 : nonNeg ? v >= 0 : true);
      $(id).classList.toggle("invalid", !ok);
      if (!ok) return;
      state[key] = v; recompute(); patch();
    });
  });

  function showTab(name) {
    document.querySelectorAll(".tab").forEach((t) => t.setAttribute("aria-selected", t.dataset.tab === name ? "true" : "false"));
    ["qty", "area", "raw"].forEach((n) => { $("panel-" + n).hidden = n !== name; });
  }
  document.querySelectorAll(".tab").forEach((t) => t.addEventListener("click", () => showTab(t.dataset.tab)));

  // ---------- download ----------
  $("downloadBtn").addEventListener("click", async () => {
    const btn = $("downloadBtn");
    btn.disabled = true;
    try {
      recompute();
      const wb = C.buildWorkbook(ExcelJS, state.sections, state.model);
      const out = await wb.xlsx.writeBuffer();
      const blob = new Blob([out], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
      const base = state.fileName.replace(/\.xlsx?$/i, "") || "Earthwork";
      const a = document.createElement("a");
      a.href = URL.createObjectURL(blob);
      a.download = base + "_Earthwork_Output.xlsx";
      document.body.appendChild(a); a.click(); a.remove();
      setTimeout(() => URL.revokeObjectURL(a.href), 2000);
    } catch (err) {
      console.error(err); alert("Could not create the Excel file: " + err.message);
    } finally { btn.disabled = false; }
  });

  $("newFileBtn").addEventListener("click", openDialog);
  $("openBtn").addEventListener("click", openDialog);
  $("cancelBtn").addEventListener("click", () => { if (state.model) closeDialog(); });
  document.addEventListener("keydown", (e) => { if (e.key === "Escape" && state.model) closeDialog(); });

  // Browsers only allow a file picker after a click, so the dialog opens on load and the
  // person clicks inside it to choose the file.
  openDialog();
  validate();
})();
