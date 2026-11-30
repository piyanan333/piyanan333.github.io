/* Builds the wind report workbook (same 12 sheets, layout and native Excel charts as the
   original Excel report) from a station object produced by engine.js / wind-data.json.
   Cells and styles: ExcelJS. Charts: chart XML written into the package with JSZip.
   Browser: WindXlsx.build(ExcelJS, JSZip, st, info) -> Promise<Uint8Array>. Node: module.exports. */
(function (root) {
  const NAVY = "FF0D366B", GREY = "FF52514E", TILE = "FFF3F6FB", WHITE = "FFFFFFFF", BAND = "FFEAF1FA";
  const SECT = ["N", "NNE", "NE", "ENE", "E", "ESE", "SE", "SSE", "S", "SSW", "SW", "WSW", "W", "WNW", "NW", "NNW"];
  const CLASSES = ["0.5–2.1", "2.1–3.6", "3.6–5.7", "5.7–8.8", "≥8.8"];
  const MON = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
  const COL = n => { let s = ""; n++; while (n) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
  const xd = s => { if (!s) return null; const [d, t] = String(s).split(" "); const [y, m, dd] = d.split("-").map(Number); const [h, mi] = (t || "00:00").split(":").map(Number); return new Date(Date.UTC(y, m - 1, dd, h, mi)); };
  const enDay = s => { const [y, m, d] = s.slice(0, 10).split("-").map(Number); return `${d} ${MON[m - 1]} ${y}`; };
  const isNum = v => typeof v === "number" && isFinite(v);
  const esc = s => String(s).replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));

  function build(ExcelJS, JSZip, st, info) {
    const wb = new ExcelJS.Workbook();
    wb.creator = "piyanan333.github.io"; wb.created = new Date();
    const charts = {}; // sheetName -> [{type, title, at:[col,row], size:[w,h], series:[...], cat fmt, yTitle}]
    const [FROM, TO] = st.range;
    const period = `${enDay(FROM)} – ${enDay(TO)}`;
    const name = info.nameEn, wmo = info.wmo, icao = st.icao;
    const idTxt = icao ? `WMO ${wmo} · ICAO ${icao}` : `WMO ${wmo}`;
    const src = info.source; // text: where the data came from

    const font = (o = {}) => Object.assign({ name: "Arial", size: 10 }, o);
    function sheet(title, tab, widths) {
      const ws = wb.addWorksheet(title, { properties: { tabColor: { argb: tab } }, views: [{ showGridLines: true }] });
      (widths || []).forEach((w, i) => { if (w) ws.getColumn(i + 1).width = w; });
      return ws;
    }
    function heading(ws, text, note, merge) {
      const c = ws.getCell("A1"); c.value = text; c.font = font({ size: 14, bold: true, color: { argb: NAVY } });
      if (note) { const n = ws.getCell("A2"); n.value = note; n.font = font({ size: 9, color: { argb: GREY } }); }
      if (merge) ws.mergeCells(merge);
    }
    function header(ws, r, c, labels, opts = {}) {
      labels.forEach((l, i) => {
        const cell = ws.getCell(r, c + i); cell.value = l;
        cell.font = font({ size: opts.size || 10, bold: true, color: { argb: WHITE } });
        cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: NAVY } };
        cell.alignment = { vertical: "middle", wrapText: true, horizontal: i === 0 ? "left" : "center" };
      });
      if (opts.height) ws.getRow(r).height = opts.height;
    }
    function rows(ws, r, c, data, fmts = [], opts = {}) {
      data.forEach((row, i) => row.forEach((v, j) => {
        if (v == null) return;
        const cell = ws.getCell(r + i, c + j);
        cell.value = v;
        if (fmts[j]) cell.numFmt = fmts[j];
        if (opts.font) cell.font = opts.font;
      }));
      return r + data.length;
    }
    function bold(ws, r, c, n) { for (let j = 0; j < n; j++) { const cell = ws.getCell(r, c + j); cell.font = font({ bold: true }); cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: BAND } }; } }
    function note(ws, r, c, text, size = 9) { const cell = ws.getCell(r, c); cell.value = text; cell.font = font({ size, color: { argb: GREY } }); return r + 1; }
    function section(ws, r, c, text) { const cell = ws.getCell(r, c); cell.value = text; cell.font = font({ size: 11, bold: true, color: { argb: NAVY } }); return r + 1; }
    const ref = (ws, c0, r0, c1, r1) => `'${ws.name}'!$${COL(c0)}$${r0}:$${COL(c1)}$${r1}`;
    const addChart = (ws, ch) => { (charts[ws.name] = charts[ws.name] || []).push(ch); };
    const dash = v => v == null ? "–" : v;

    // ================================================================ Station
    {
      const ws = sheet("Station", NAVY, [40, 58, 60]);
      ws.mergeCells("A1:C1");
      const c = ws.getCell("A1"); c.value = `${name.toUpperCase()} (${idTxt}) — station information and wind data ${period}`;
      c.font = font({ size: 15, bold: true, color: { argb: WHITE } }); c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: NAVY } };
      ws.getRow(1).height = 28; c.alignment = { vertical: "middle" };
      note(ws, 2, 1, `Built by piyanan333.github.io from ${src}. Tables are values (the original workbook used live formulas); rules on the Settings sheet.`);
      let r = section(ws, 4, 1, "Station facts");
      header(ws, r, 1, ["Item", "Value", "Source"]); r++;
      r = rows(ws, r, 1, st.facts.map(f => [f[0], /^\d{4}-\d\d-\d\d$/.test(f[1] || "") ? xd(f[1]) : f[1], f[2]]));
      for (let i = 5; i < r; i++) { const v = ws.getCell(i, 2); if (v.value instanceof Date) v.numFmt = "d mmm yyyy"; ws.getCell(i, 3).font = font({ size: 9, color: { argb: GREY } }); ws.getCell(i, 2).alignment = { horizontal: "left" }; }
      r = section(ws, r + 1, 1, "Wind in this period (observed hours only)");
      header(ws, r, 1, ["Item", "Value", "Note"]); r++;
      const p0 = r;
      r = rows(ws, r, 1, st.period.map(p => [p[0], /Period/.test(p[0]) ? xd(String(p[1]).length > 10 ? p[1] : p[1] + " 00:00") : p[1], p[2]]));
      for (let i = p0; i < r; i++) {
        const k = ws.getCell(i, 1).value, v = ws.getCell(i, 2);
        v.alignment = { horizontal: "left" }; ws.getCell(i, 3).font = font({ size: 9, color: { argb: GREY } });
        if (v.value instanceof Date) v.numFmt = "d mmm yyyy hh:mm"; else if (/share|coverage/i.test(k)) v.numFmt = "0.0%"; else if (/\(m\/s\)|\(km\/h\)/.test(k)) v.numFmt = "0.00";
      }
    }

    // ================================================================ Hourly
    const H = st.hourly, NH = H.length;
    {
      const ws = sheet("Hourly", "FF2A78D6", [17, 17, 11, 15, 11, 15, 10, 13, 11, 10, 10, 9, 12, 12, 11, 13, 11, 13, 11, 14, 13, 15, 8, 11, 11, 12, 13, 12, 12, 12, 13]);
      heading(ws, `Hourly wind — ${name} (${idTxt})`, `Source: ${src}. Times converted from UTC to local time (UTC+7). Measured values only in columns A:Z; model fill in AA:AE for reference.`);
      const g = (c, t) => { const cell = ws.getCell(3, c); cell.value = t; cell.font = font({ size: 9, bold: true, color: { argb: NAVY } }); };
      g(1, "WIND"); g(15, "TEMPERATURE · HUMIDITY · PRESSURE · PRECIPITATION (as delivered by Meteostat)"); g(24, "Helper columns: observed-only values"); g(27, "MODEL FILL (MET Norway via Meteostat): reference only, NOT used in any statistic");
      header(ws, 4, 1, ["Local time (UTC+7)", "UTC time", "Wind dir (° from)", "Dir source", "Wind speed (km/h)", "Speed source", "Gust (Meteostat value *)", "Gust source",
        "Wind speed (m/s)", "Status", "Sector (16)", "Sector (8)", "Speed class (m/s)", "Date (local)", "Temperature (°C)", "Temp source", "Rel. humidity (%)", "RH source",
        "Pressure (hPa)", "Pressure source", "Precipitation (mm) * Meteostat incl. model", "Precip source", "Hour (local)", "Temp observed (°C)", "RH observed (%)",
        "Pressure observed (hPa)", "Wind speed MODEL (km/h)", "Wind dir MODEL (°)", "Temp MODEL (°C)", "RH MODEL (%)", "Pressure MODEL (hPa)"], { height: 42 });
      const data = H.map(h => { const r = h.slice(); r[0] = xd(h[0]); r[1] = xd(h[1]); r[13] = xd(h[13]); return r; });
      const f = []; f[0] = "yyyy-mm-dd hh:mm"; f[1] = "yyyy-mm-dd hh:mm"; f[8] = "0.00"; f[13] = "yyyy-mm-dd";
      rows(ws, 5, 1, data, f);
      ws.views = [{ state: "frozen", xSplit: 1, ySplit: 4 }];
      ws.autoFilter = { from: "A4", to: "AE4" };
    }

    // ================================================================ Daily
    {
      const ws = sheet("Daily", "FF2A78D6", [17, 11, 11, 11, 9, 9, 12, 12, 12, 12, 13, 12, 11, 3, 3]);
      heading(ws, `Daily wind summary — ${name}`, "Observed hours only (OBS + CALM + VRB). Blank = no observed hour that day. Prevailing = most frequent 16-point sector among observed hours (helper counts in columns P:AE).");
      header(ws, 4, 1, ["Date (local)", "Hours", "Observed h", "Missing h", "Calm h", "VRB h", "Mean speed (m/s)", "Max speed (m/s)", "Mean speed (km/h)", "Max speed (km/h)", "Max gust (Meteostat value *)", "Prevailing from", "Prevailing share"], { height: 42 });
      const D = st.daily.map(d => [xd(d[0]), ...d.slice(1)]);
      const end = rows(ws, 5, 1, D, ["ddd dd mmm yyyy", null, null, null, null, null, "0.00", "0.00", "0.0", "0.0", null, null, "0%"]) - 1;
      // helper: sector counts per day
      const c3 = ws.getCell(3, 16); c3.value = "Helper: observed hours per 16-point sector (OBS only)"; c3.font = font({ size: 9, bold: true, color: { argb: NAVY } });
      header(ws, 4, 16, SECT);
      const byDay = new Map(st.daily.map(d => [d[0], SECT.map(() => 0)]));
      H.forEach(h => { if (h[9] === "OBS") byDay.get(h[0].slice(0, 10))[SECT.indexOf(h[10])]++; });
      rows(ws, 5, 16, st.daily.map(d => byDay.get(d[0])));
      for (let j = 16; j < 32; j++) ws.getColumn(j).width = 6;
      ws.views = [{ state: "frozen", xSplit: 1, ySplit: 4 }];
      addChart(ws, { type: "bar", title: "Daily mean and max hourly wind speed (m/s), observed hours", at: [0, end + 3], size: [12, 18], yTitle: "m/s", catFmt: "dd mmm",
        series: [{ name: "Mean speed (m/s)", cat: ref(ws, 0, 5, 0, end), val: ref(ws, 6, 5, 6, end), color: "2A78D6" }, { name: "Max speed (m/s)", cat: ref(ws, 0, 5, 0, end), val: ref(ws, 7, 5, 7, end), color: "EB6834" }] });
      // helper for the hourly chart
      const hc = 33; // AH
      const c9 = ws.getCell(9, hc + 1); c9.value = "Helper: hourly wind speed for the chart"; c9.font = font({ size: 9, bold: true, color: { argb: NAVY } });
      header(ws, 9, hc + 1, ["Local time", "Measured (m/s)", "Model fill (m/s)"]);
      rows(ws, 10, hc + 1, H.map(h => [xd(h[0]), h[9] !== "MISSING" ? h[8] : null, h[9] === "MISSING" && isNum(h[26]) ? h[26] / 3.6 : null]), ["yyyy-mm-dd hh:mm", "0.00", "0.00"]);
      ws.getColumn(hc + 1).width = 17;
      addChart(ws, { type: "line", title: "Hourly wind speed (m/s): measured vs model fill", at: [0, end + 22], size: [12, 18], yTitle: "m/s", catFmt: "dd mmm", hourly: NH,
        series: [{ name: `Measured (${info.obsLabel})`, cat: ref(ws, hc, 10, hc, 9 + NH), val: ref(ws, hc + 1, 10, hc + 1, 9 + NH), color: "2A78D6" },
          { name: "Model fill via Meteostat (MET Norway / DWD MOSMIX, not measured)", cat: ref(ws, hc, 10, hc, 9 + NH), val: ref(ws, hc + 2, 10, hc + 2, 9 + NH), color: "8C8C8C", dash: "dash" }] });
    }

    // ================================================================ Wind Direction
    {
      const ws = sheet("Wind Direction", "FF2A78D6", [22, 13, 10, 14, 15, 15, 16]);
      heading(ws, `Wind direction frequency — ${name}`, "Share of observed hours (OBS + CALM + VRB = 100%). Direction is where the wind blows FROM. Hours without a measurement are excluded.");
      header(ws, 4, 1, ["Sector (16)", "Centre (°)", "Hours", "% of observed h", "Mean speed (m/s)", "Max speed (m/s)", "Mean speed (km/h)"], { height: 30 });
      const fm = [null, "0.0", null, "0.0%", "0.00", "0.00", "0.0"];
      let r = rows(ws, 5, 1, st.dir16, fm);
      const obs = st.summary.observed;
      rows(ws, r, 1, [["Total observed", null, obs, obs ? 1 : 0]], fm); bold(ws, r, 1, 7); r++;
      r = rows(ws, r, 1, [["Hours without measurement", null, st.summary.hours - obs], ["Check: hours in period", null, st.summary.hours]]);
      r = rows(ws, r + 1, 1, [["Prevailing sector", st.summary.prevailing], ["Prevailing share", st.summary.prev_share]], [null, "0.0%"]);
      r = section(ws, r + 1, 1, "8-point summary");
      header(ws, r, 1, ["Sector (8)", "Centre (°)", "Hours", "% of observed h", "Mean speed (m/s)"]); r++;
      r = rows(ws, r, 1, st.dir8, [null, "0", null, "0.0%", "0.00"]);
      rows(ws, r, 1, [["Total observed", null, obs, obs ? 1 : 0]], [null, null, null, "0%"]); bold(ws, r, 1, 5);
      addChart(ws, { type: "bar", title: "Wind direction frequency, % of observed hours (16 sectors)", at: [8, 3], size: [10, 20], yTitle: "% of observed hours", yFmt: "0%", strCat: true,
        series: [{ name: "% of observed h", cat: ref(ws, 0, 5, 0, 20), val: ref(ws, 3, 5, 3, 20), color: "2A78D6" }] });
    }

    // ================================================================ Wind Rose
    {
      const ws = sheet("Wind Rose", "FF2A78D6", [16, 11, 11, 11, 11, 11, 11]);
      heading(ws, `Wind rose table — ${name}, ${period}`, "Joint frequency of direction (16 sectors, FROM) and hourly wind speed class (m/s). Percentages are of all observed hours, so CALM and VRB are included in the 100%.");
      let r = section(ws, 4, 1, "A. Hours");
      header(ws, r, 1, ["Sector", ...CLASSES, "Total"]); r++;
      const a0 = r; r = rows(ws, r, 1, st.rose_hours); bold(ws, r - 1, 1, 7);
      r = section(ws, r + 1, 1, "B. % of observed hours");
      header(ws, r, 1, ["Sector", ...CLASSES, "Total"]); r++;
      r = rows(ws, r, 1, st.rose_pct, [null, "0.0%", "0.0%", "0.0%", "0.0%", "0.0%", "0.0%"]); bold(ws, r - 1, 1, 7);
      r = section(ws, r + 1, 1, "C. Cumulative % (feeds the radar chart; each band = one speed class)");
      header(ws, r, 1, ["Sector", ...CLASSES]); r++;
      const c0 = r, obs = st.summary.observed;
      r = rows(ws, r, 1, st.rose.map((cnt, i) => { let cum = 0; return [SECT[i], ...cnt.map(v => (cum += v) / (obs || 1))]; }), [null, "0.0%", "0.0%", "0.0%", "0.0%", "0.0%"]);
      const colors = ["C4E2E3", "86C1C4", "4A9CA2", "1D7480", "0B4A54"];
      addChart(ws, { type: "radar", title: "Wind rose (% of observed hours)", at: [8, 3], size: [10, 24], yFmt: "0%",
        series: [4, 3, 2, 1, 0].map(k => ({ name: CLASSES[k] + " m/s", cat: ref(ws, 0, c0, 0, c0 + 15), val: ref(ws, k + 1, c0, k + 1, c0 + 15), color: colors[k] })) });
    }

    // ================================================================ Temperature / Humidity / Pressure
    function climateSheet(key, title, tab, unit, iObs, iModel, kfmt) {
      const C = st[key], ws = sheet(title, tab, [2, 15, 10, 10, 10, 10, 10, 3]);
      heading(ws, null);
      const t = ws.getCell("B1"); t.value = `${title} — ${name} (${idTxt})`; t.font = font({ size: 14, bold: true, color: { argb: NAVY } });
      const n2 = ws.getCell("B2"); n2.value = `Observed hourly values, ${period}, local time (UTC+7). Source: ${src}. Hours without a measurement left blank.`; n2.font = font({ size: 9, color: { argb: GREY } });
      const kc = [2, 4, 6, 9, 11]; // B D F I K
      C.kpi.labels.forEach((l, i) => {
        const c = kc[i];
        const lab = ws.getCell(4, c); lab.value = l; lab.font = font({ size: 8, bold: true, color: { argb: GREY } });
        const v = ws.getCell(5, c); v.value = C.kpi.values[i]; v.font = font({ size: 18, bold: true, color: { argb: "FF0B0B0B" } });
        v.fill = { type: "pattern", pattern: "solid", fgColor: { argb: TILE } }; v.numFmt = /HOURS/.test(l) ? "0" : kfmt;
        const n = ws.getCell(6, c); n.value = C.kpi.notes[i]; n.font = font({ size: 8, color: { argb: GREY } });
      });
      ws.views = [{ state: "frozen", ySplit: 3 }];
      let r = section(ws, 8, 2, "Daily summary (observed hours)");
      header(ws, 9, 2, ["Date", "Observed h", `Mean (${unit})`, `Min (${unit})`, `Max (${unit})`, `Range (${unit})`], { height: 30 });
      const nf = unit === "%" ? "0" : "0.0";
      r = rows(ws, 10, 2, C.daily.map(d => [xd(d[0]), ...d.slice(1)]), ["dd mmm yyyy", null, nf, nf, nf, nf]);
      rows(ws, r + 1, 2, [["Whole period", ...C.whole.slice(1)]], [null, null, nf, nf, nf, nf]); bold(ws, r + 1, 2, 6);
      note(ws, r + 2, 6, key === "hum" ? "mean daily range" : "mean daily range");
      r = section(ws, r + 5, 2, "By hour of day (observed hours, local time)");
      header(ws, r, 2, ["Hour", "Observed h", `Mean (${unit})`, `Min (${unit})`, `Max (${unit})`, `Range (${unit})`]); r++;
      r = rows(ws, r, 2, C.byhour, [null, null, nf, nf, nf, nf]);
      r = section(ws, r + 1, 2, "Notes and sources");
      C.notes.forEach(n => { r = note(ws, r, 2, "•  " + n); });
      // chart helpers S:V (daily) and AA:AC (hourly)
      const hd = (c, txt) => { const x = ws.getCell(8, c); x.value = txt; x.font = font({ size: 9, bold: true, color: { argb: NAVY } }); };
      hd(19, "Chart helper: daily (observed)"); header(ws, 9, 19, ["Date", "Daily mean", "Daily max", "Daily min"]);
      const nd = C.daily.length;
      rows(ws, 10, 19, C.daily.map(d => [xd(d[0]), d[2], d[4], d[3]]), ["dd mmm yyyy", nf, nf, nf]);
      hd(27, "Chart helper: hourly"); header(ws, 9, 27, ["Local time", "Measured", "Model fill"]);
      rows(ws, 10, 27, H.map(h => [xd(h[0]), h[iObs], h[iObs] == null ? h[iModel] : null]), ["yyyy-mm-dd hh:mm", nf, nf]);
      [19, 27].forEach(c => { ws.getColumn(c).width = 16; });
      addChart(ws, { type: "line", title: `Daily ${title.toLowerCase()} (${unit}), observed`, at: [8, 8], size: [10, 19], yTitle: unit, catFmt: "dd mmm",
        series: [{ name: "Daily mean", cat: ref(ws, 18, 10, 18, 9 + nd), val: ref(ws, 19, 10, 19, 9 + nd), color: "2A78D6" },
          { name: "Daily max", cat: ref(ws, 18, 10, 18, 9 + nd), val: ref(ws, 20, 10, 20, 9 + nd), color: "EB6834" },
          { name: "Daily min", cat: ref(ws, 18, 10, 18, 9 + nd), val: ref(ws, 21, 10, 21, 9 + nd), color: "1BAF7A" }] });
      addChart(ws, { type: "line", title: `Hourly ${title.toLowerCase()} — measured vs model fill (actual dates)`, at: [8, 28], size: [10, 19], yTitle: unit, catFmt: "dd mmm", hourly: NH,
        series: [{ name: `Measured (${info.obsLabel})`, cat: ref(ws, 26, 10, 26, 9 + NH), val: ref(ws, 27, 10, 27, 9 + NH), color: "2A78D6" },
          { name: "Model fill via Meteostat (MET Norway / DWD MOSMIX, not measured)", cat: ref(ws, 26, 10, 26, 9 + NH), val: ref(ws, 28, 10, 28, 9 + NH), color: "8C8C8C", dash: "dash" }] });
    }
    climateSheet("temp", "Temperature", "FFEB6834", "°C", 23, 28, '0.0" °C"');
    climateSheet("hum", "Humidity", "FF1BAF7A", "%", 24, 29, '0" %"');
    climateSheet("pres", "Pressure", "FF6250D6", "hPa", 25, 30, '0.0" hPa"');

    // ================================================================ Rainfall
    {
      const R = st.rain, ws = sheet("Rainfall", "FF5598E7", [2, 15, 12, 12, 14, 12, 12, 3]);
      const t = ws.getCell("B1"); t.value = `Rainfall (Meteostat) — ${name} (${idTxt})`; t.font = font({ size: 14, bold: true, color: { argb: NAVY } });
      const n2 = ws.getCell("B2"); n2.value = "Daily precipitation exactly as Meteostat delivers it (sum of hourly values per local day, UTC+7). Mostly model estimates (MET Norway), NOT measurements — see note."; n2.font = font({ size: 9, color: { argb: GREY } });
      const kc = [2, 4, 6, 9, 11];
      R.kpi.labels.forEach((l, i) => {
        const c = kc[i];
        const lab = ws.getCell(4, c); lab.value = l; lab.font = font({ size: 8, bold: true, color: { argb: GREY } });
        const v = ws.getCell(5, c); v.value = R.kpi.values[i]; v.font = font({ size: 18, bold: true, color: { argb: "FF0B0B0B" } });
        v.fill = { type: "pattern", pattern: "solid", fgColor: { argb: TILE } }; v.numFmt = /DAYS/.test(l) ? "0" : (isNum(R.kpi.values[i]) ? '0.0" mm"' : "@");
        const n = ws.getCell(6, c); n.value = R.kpi.notes[i]; n.font = font({ size: 8, color: { argb: GREY } });
      });
      const nb = ws.getCell("B8"); nb.value = "NOTE: " + R.note; nb.font = font({ size: 10, bold: true, color: { argb: "FFA4302A" } }); ws.mergeCells("B8:P8"); nb.alignment = { wrapText: true, vertical: "top" }; ws.getRow(8).height = 42;
      ws.views = [{ state: "frozen", ySplit: 3 }];
      section(ws, 10, 2, "Daily rainfall (Meteostat)");
      header(ws, 11, 2, ["Date", "Total (mm)", "Max hourly (mm)", "Rain hours (≥ 0.1 mm)", "Obs. reports", "Cumulative (mm)"], { height: 30 });
      let r = rows(ws, 12, 2, R.daily.map(d => [xd(d[0]), ...d.slice(1)]), ["dd mmm yyyy", "0.0", "0.0", null, null, "0.0"]);
      rows(ws, r + 1, 2, [["Whole period", ...R.whole.slice(1)]], [null, "0.0", "0.0", null, null, "0.0"]); bold(ws, r + 1, 2, 6);
      r = section(ws, r + 4, 2, "Notes and sources");
      R.notes.forEach(n => { r = note(ws, r, 2, "•  " + n); });
      if (R.reports.length) {
        r = section(ws, r + 2, 2, "Measured precipitation reports, non-zero");
        header(ws, r, 2, ["Local time", "UTC time", "Amount (mm)", "Source"]); r++;
        rows(ws, r, 2, R.reports.map(x => [xd(x[0]), xd(x[1]), x[2], x[3]]), ["yyyy-mm-dd hh:mm", "yyyy-mm-dd hh:mm", "0.0"]);
      }
      // helpers S:W
      const hd = ws.getCell(10, 19); hd.value = "Chart helper: daily rainfall by source"; hd.font = font({ size: 9, bold: true, color: { argb: NAVY } });
      header(ws, 11, 19, ["Date", "Total", "Cumulative", "Model (mm)", "Measured reports (mm)"]);
      const byDay = new Map(R.daily.map(d => [d[0], [0, 0]]));
      H.forEach(h => { if (isNum(h[20])) byDay.get(h[0].slice(0, 10))[/forecast|model/i.test(h[21] || "") ? 0 : 1] += h[20]; });
      const nd = R.daily.length;
      rows(ws, 12, 19, R.daily.map(d => [xd(d[0]), d[1], d[5], byDay.get(d[0])[0], byDay.get(d[0])[1]]), ["dd mmm yyyy", "0.0", "0.0", "0.0", "0.0"]);
      ws.getColumn(19).width = 14;
      addChart(ws, { type: "bar", title: "Daily rainfall by source (mm)", at: [8, 10], size: [10, 19], yTitle: "mm", catFmt: "dd mmm", stacked: true,
        series: [{ name: "Model estimate (MET Norway, not measured)", cat: ref(ws, 18, 12, 18, 11 + nd), val: ref(ws, 21, 12, 21, 11 + nd), color: "9CC3EE" },
          { name: "Measured reports", cat: ref(ws, 18, 12, 18, 11 + nd), val: ref(ws, 22, 12, 22, 11 + nd), color: "0D366B" }] });
      addChart(ws, { type: "line", title: "Cumulative rainfall (Meteostat, mostly model estimate)", at: [8, 30], size: [10, 19], yTitle: "mm", catFmt: "dd mmm",
        series: [{ name: "Cumulative (Meteostat)", cat: ref(ws, 18, 12, 18, 11 + nd), val: ref(ws, 20, 12, 20, 11 + nd), color: "5598E7" }] });
    }

    // ================================================================ Data Coverage
    {
      const C = st.coverage, ws = sheet("Data Coverage", "FF898781", [17, 8, 12, 12, 12, 12, 8, 8, 8, 10, 12, 3, 20, 13]);
      heading(ws, `Data coverage and sources — ${name}`, "How many hours each day carry a measured value and how many have none (left blank).");
      header(ws, 4, 1, ["Date (local)", "Hours", "Speed measured", "Speed missing", "Direction measured", "Direction missing", "OBS", "CALM", "VRB", "MISSING", "Measured share"], { height: 30 });
      let r = rows(ws, 5, 1, C.daily.map(d => [xd(d[0]), ...d.slice(1)]), ["ddd dd mmm yyyy", null, null, null, null, null, null, null, null, null, "0%"]);
      rows(ws, r + 1, 1, [["Whole period", ...C.whole.slice(1)]], [null, null, null, null, null, null, null, null, null, null, "0.0%"]); bold(ws, r + 1, 1, 11);
      const t = ws.getCell(3, 13); t.value = "Coverage by parameter (whole period)"; t.font = font({ size: 10, bold: true, color: { argb: NAVY } });
      header(ws, 4, 13, ["Parameter", "Measured h"]);
      rows(ws, 5, 13, C.params);
      note(ws, 12, 13, "Missing = no measured value; Meteostat's model fill was removed.");
      r = section(ws, r + 4, 1, "Sources and notes");
      C.notes.forEach(n => { r = note(ws, r, 1, "• " + n); });
      ws.views = [{ state: "frozen", xSplit: 1, ySplit: 4 }];
    }

    // ================================================================ Data Reliability
    {
      const R = st.reliability, ws = sheet("Data Reliability", NAVY, [2, 20, 26, 11, 10, 24, 22, 11, 46]);
      const t = ws.getCell("B1"); t.value = `Data reliability — ${name} (${idTxt})`; t.font = font({ size: 14, bold: true, color: { argb: NAVY } });
      note(ws, 2, 2, "How far each parameter can be trusted. Rule: hours without a measured value are left blank. Ratings follow the scale in section B (coverage based).");
      section(ws, 4, 2, "A. Reliability by parameter");
      header(ws, 5, 2, ["Parameter", "Source in this file", "Measured hours", "Coverage", "Resolution of these data", "WMO required uncertainty [1]", "Rating", "Main limitation"], { size: 9, height: 30 });
      const fills = { High: "FFDCEFE3", Medium: "FFFBEFD9", Low: "FFF6DCD9", None: "FFF6DCD9" };
      const rel = R.rows.filter(x => ["High", "Medium", "Low", "None"].includes(x[6]));
      let r = rows(ws, 6, 2, rel, [null, null, null, "0%"]);
      rel.forEach((x, i) => { const c = ws.getCell(6 + i, 8); c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: fills[x[6]] } }; c.font = font({ bold: true }); for (const k of [3, 9]) ws.getCell(6 + i, k).alignment = { wrapText: true, vertical: "top" }; });
      r = section(ws, r + 1, 2, "B. Rating scale");
      R.scale.forEach(s => { ws.getCell(r, 2).value = s[0]; ws.getCell(r, 2).fill = { type: "pattern", pattern: "solid", fgColor: { argb: fills[s[0]] } }; ws.getCell(r, 3).value = s[1]; ws.mergeCells(r, 3, r, 9); r++; });
      r = section(ws, r + 1, 2, "C. Known issues");
      R.issues.forEach(n => { const c = ws.getCell(r, 2); c.value = "•  " + n; c.alignment = { wrapText: true, vertical: "top" }; ws.mergeCells(r, 2, r, 9); ws.getRow(r).height = 30; r++; });
      r = section(ws, r + 1, 2, "D. References");
      R.refs.forEach(x => { ws.getCell(r, 2).value = x[0]; const c = ws.getCell(r, 3); c.value = x[2] ? { text: x[1], hyperlink: x[2] } : x[1]; c.alignment = { wrapText: true }; ws.mergeCells(r, 3, r, 9); ws.getRow(r).height = 28; r++; });
      ws.views = [{ state: "frozen", ySplit: 3 }];
    }

    // ================================================================ Settings
    {
      const S = st.settings, ws = sheet("Settings", "FF898781", [20, 18, 16, 3, 14, 60]);
      heading(ws, "Settings and lookup lists", "Rules used for every sheet in this file (values; the original workbook let you edit them).");
      ws.getCell("A3").value = "Calm threshold (m/s)"; ws.getCell("B3").value = S.calm[0]; ws.getCell("C3").value = S.calm[1]; ws.getCell("C3").font = font({ size: 9, color: { argb: GREY } });
      header(ws, 5, 1, ["Speed class #", "Lower bound (m/s)", "Class label"]);
      rows(ws, 6, 1, S.classes); note(ws, 11, 1, S.class_note || "");
      header(ws, 13, 1, ["16-point sector", "Centre (°)"]); rows(ws, 14, 1, SECT.map((s, i) => [s, i * 22.5]));
      header(ws, 13, 5, ["8-point sector", "Centre (°)"]); rows(ws, 14, 5, ["N", "NE", "E", "SE", "S", "SW", "W", "NW"].map((s, i) => [s, i * 45]));
      header(ws, 31, 1, ["Status code", "Meaning"]); let r = rows(ws, 32, 1, S.status);
      for (let i = 32; i < r; i++) ws.mergeCells(i, 2, i, 6);
      header(ws, r + 2, 1, ["Data source code", "Meaning"]); const r2 = rows(ws, r + 3, 1, S.sources);
      for (let i = r + 3; i < r2; i++) ws.mergeCells(i, 2, i, 6);
    }

    if (info.noCharts) return wb.xlsx.writeBuffer().then(b => new Uint8Array(b));
    return wb.xlsx.writeBuffer().then(buf => addCharts(JSZip, buf, wb, charts));
  }

  // ------------------------------------------------------------------ native charts
  function chartXml(ch) {
    const ser = ch.series.map((s, i) => {
      const fill = `<a:solidFill><a:srgbClr val="${s.color}"/></a:solidFill>`;
      const sp = ch.type === "line"
        ? `<c:spPr><a:ln w="15875" cap="rnd">${fill}${s.dash ? `<a:prstDash val="${s.dash}"/>` : ""}<a:round/></a:ln></c:spPr><c:marker><c:symbol val="none"/></c:marker>`
        : ch.type === "radar" ? `<c:spPr>${fill}<a:ln w="6350"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln></c:spPr><c:marker><c:symbol val="none"/></c:marker>`
        : `<c:spPr>${fill}</c:spPr><c:invertIfNegative val="0"/>`;
      const cat = ch.strCat || ch.type === "radar" ? `<c:cat><c:strRef><c:f>${esc(s.cat)}</c:f></c:strRef></c:cat>` : `<c:cat><c:numRef><c:f>${esc(s.cat)}</c:f></c:numRef></c:cat>`;
      return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:v>${esc(s.name)}</c:v></c:tx>${sp}${cat}<c:val><c:numRef><c:f>${esc(s.val)}</c:f></c:numRef></c:val>${ch.type === "line" ? '<c:smooth val="0"/>' : ""}</c:ser>`;
    }).join("");
    const rich = (t, sz, b) => `<c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${sz}" b="${b ? 1 : 0}"/></a:pPr><a:r><a:rPr lang="en-US" sz="${sz}" b="${b ? 1 : 0}"/><a:t>${esc(t)}</a:t></a:r></a:p></c:rich></c:tx>`;
    const axes = '<c:axId val="500100"/><c:axId val="500200"/>';
    let plot;
    if (ch.type === "bar") plot = `<c:barChart><c:barDir val="col"/><c:grouping val="${ch.stacked ? "stacked" : "clustered"}"/><c:varyColors val="0"/>${ser}<c:gapWidth val="${ch.stacked ? 40 : 80}"/>${ch.stacked ? '<c:overlap val="100"/>' : ""}${axes}</c:barChart>`;
    else if (ch.type === "line") plot = `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${ser}<c:marker val="1"/>${axes}</c:lineChart>`;
    else plot = `<c:radarChart><c:radarStyle val="filled"/><c:varyColors val="0"/>${ser}${axes}</c:radarChart>`;
    const skip = ch.hourly ? Math.max(24, Math.ceil(ch.hourly / 8 / 24) * 24) : 1;
    const txPr = '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="800"/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>';
    const catAx = `<c:catAx><c:axId val="500100"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/>${ch.catFmt && !ch.strCat ? `<c:numFmt formatCode="${ch.catFmt}" sourceLinked="0"/>` : ""}<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="${ch.type === "radar" ? "nextTo" : "low"}"/>${txPr}<c:crossAx val="500200"/><c:crosses val="autoZero"/><c:auto val="${ch.hourly ? 0 : 1}"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/>${ch.hourly ? `<c:tickLblSkip val="${skip}"/><c:tickMarkSkip val="${skip}"/>` : ""}<c:noMultiLvlLbl val="0"/></c:catAx>`;
    const valAx = `<c:valAx><c:axId val="500200"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/>${ch.type === "radar" ? "" : '<c:majorGridlines><c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="E1E0D9"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>'}${ch.yTitle ? `<c:title>${rich(ch.yTitle, 900, false)}<c:overlay val="0"/></c:title>` : ""}<c:numFmt formatCode="${ch.yFmt || "General"}" sourceLinked="${ch.yFmt ? 0 : 1}"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>${txPr}<c:crossAx val="500100"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>`;
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:roundedCorners val="0"/><c:chart><c:title>${rich(ch.title, 1100, true)}<c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/><c:plotArea><c:layout/>${plot}${catAx}${valAx}</c:plotArea><c:legend><c:legendPos val="b"/><c:overlay val="0"/>${txPr}</c:legend><c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>`;
  }

  async function addCharts(JSZip, buf, wb, charts) {
    const zip = await JSZip.loadAsync(buf);
    const ct = await zip.file("[Content_Types].xml").async("string");
    let ctAdd = "", chartNo = 0, drawNo = Object.keys(zip.files).filter(f => /^xl\/drawings\/drawing\d+\.xml$/.test(f)).length;
    const wbXml = await zip.file("xl/workbook.xml").async("string"), wbRels = await zip.file("xl/_rels/workbook.xml.rels").async("string");
    const sheetFile = nm => {
      const m = new RegExp(`<sheet [^>]*name="${nm.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}"[^>]*r:id="([^"]+)"`).exec(wbXml) || new RegExp(`<sheet [^>]*r:id="([^"]+)"[^>]*name="${nm}"`).exec(wbXml);
      const t = new RegExp(`Id="${m[1]}"[^>]*Target="([^"]+)"`).exec(wbRels) || new RegExp(`Target="([^"]+)"[^>]*Id="${m[1]}"`).exec(wbRels);
      return "xl/" + t[1].replace(/^\/?xl\//, "");
    };
    for (const [nm, list] of Object.entries(charts)) {
      const sf = sheetFile(nm), relsPath = sf.replace(/worksheets\//, "worksheets/_rels/") + ".rels";
      drawNo++;
      const anchors = list.map((ch, i) => {
        chartNo++;
        zip.file(`xl/charts/chart${chartNo}.xml`, chartXml(ch));
        ctAdd += `<Override PartName="/xl/charts/chart${chartNo}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`;
        const [c, r] = ch.at, [w, h] = ch.size;
        return { rel: `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart${chartNo}.xml"/>`,
          xml: `<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>${c}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>${c + w}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r + h}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${i + 2}" name="Chart ${i + 1}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId${i + 1}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>` };
      });
      zip.file(`xl/drawings/drawing${drawNo}.xml`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${anchors.map(a => a.xml).join("")}</xdr:wsDr>`);
      zip.file(`xl/drawings/_rels/drawing${drawNo}.xml.rels`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${anchors.map(a => a.rel).join("")}</Relationships>`);
      ctAdd += `<Override PartName="/xl/drawings/drawing${drawNo}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`;
      // sheet relationship + <drawing> element
      const rid = "rIdChartDrawing1";
      const relXml = zip.file(relsPath) ? await zip.file(relsPath).async("string")
        : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
      zip.file(relsPath, relXml.replace("</Relationships>", `<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing${drawNo}.xml"/></Relationships>`));
      let sx = await zip.file(sf).async("string");
      if (!/xmlns:r=/.test(sx.slice(0, 600))) sx = sx.replace("<worksheet ", '<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ');
      const tag = `<drawing r:id="${rid}"/>`;
      const before = ["<legacyDrawing", "<legacyDrawingHF", "<picture", "<oleObjects", "<controls", "<webPublishItems", "<tableParts", "<extLst", "</worksheet>"];
      const pos = Math.min(...before.map(t => sx.indexOf(t)).filter(i => i >= 0));
      sx = sx.slice(0, pos) + tag + sx.slice(pos);
      zip.file(sf, sx);
    }
    zip.file("[Content_Types].xml", ct.replace("</Types>", ctAdd + "</Types>"));
    return zip.generateAsync({ type: "uint8array", compression: "DEFLATE", compressionOptions: { level: 6 } });
  }

  const api = { build };
  if (typeof module !== "undefined" && module.exports) module.exports = api; else root.WindXlsx = api;
})(typeof window !== "undefined" ? window : globalThis);
