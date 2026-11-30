/* Wind/weather engine: fetches Meteostat hourly bulk files and rebuilds every table of
   the Excel wind report for any date range, with the same rules:
   - only measured values in tables and statistics (model sources are removed);
   - model values kept for dashed chart lines only;
   - rainfall shown as Meteostat delivers it (model + reports).
   Works in the browser (window.WindEngine) and in Node (module.exports) for testing. */
(function (root) {
  const SECT = ["N", "NNE", "NE", "ENE", "E", "ESE", "SE", "SSE", "S", "SSW", "SW", "WSW", "W", "WNW", "NW", "NNW"];
  const SECT8 = ["N", "NE", "E", "SE", "S", "SW", "W", "NW"];
  const EDGES = [0.5, 2.1, 3.6, 5.7, 8.8];
  const CLASS = ["0.5–2.1", "2.1–3.6", "3.6–5.7", "5.7–8.8", "≥8.8"];
  const CALM = 0.5;
  const UTC_OFF = 7 * 3600e3;
  const MODEL = new Set(["metno_forecast", "dwd_mosmix"]);
  const isModel = s => !!s && (MODEL.has(s) || /forecast|model|mosmix/i.test(s));
  const TH_M = ["ม.ค.", "ก.พ.", "มี.ค.", "เม.ย.", "พ.ค.", "มิ.ย.", "ก.ค.", "ส.ค.", "ก.ย.", "ต.ค.", "พ.ย.", "ธ.ค."];
  const TH_D = ["อา.", "จ.", "อ.", "พ.", "พฤ.", "ศ.", "ส."];

  const pad = n => String(n).padStart(2, "0");
  const fmt = ms => { const d = new Date(ms); return `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())} ${pad(d.getUTCHours())}:${pad(d.getUTCMinutes())}`; };
  const local = ms => fmt(ms + UTC_OFF);
  const thAt = s => { const [y, m, d] = s.slice(0, 10).split("-").map(Number); return `${d} ${TH_M[m - 1]} ${y + 543}, ${s.slice(11, 16)} น.`; };
  const thDay = s => { const [y, m, d] = s.slice(0, 10).split("-").map(Number); const wd = new Date(Date.UTC(y, m - 1, d)).getUTCDay(); return `${TH_D[wd]} ${d} ${TH_M[m - 1]} ${y + 543}`; };
  const sector16 = d => SECT[Math.floor(((d % 360) + 11.25) / 22.5) % 16];
  const sector8 = d => SECT8[Math.floor(((d % 360) + 22.5) / 45) % 8];
  const cls = v => { let k = 0; while (k < EDGES.length - 1 && v >= EDGES[k + 1]) k++; return k; };
  const mean = a => a.length ? a.reduce((x, y) => x + y, 0) / a.length : null;
  const num = v => (v === "" || v == null) ? null : Number(v);

  // ------------------------------------------------------------------ fetch
  function parseCSV(text) {
    const lines = text.split(/\r?\n/).filter(Boolean), head = lines[0].split(",");
    const ix = Object.fromEntries(head.map((h, i) => [h, i]));
    return lines.slice(1).map(l => {
      const c = l.split(","), g = k => ix[k] == null ? "" : c[ix[k]];
      return {
        t: Date.UTC(+g("year"), +g("month") - 1, +g("day"), +g("hour")),
        temp: num(g("temp")), temp_source: g("temp_source"), rhum: num(g("rhum")), rhum_source: g("rhum_source"),
        prcp: num(g("prcp")), prcp_source: g("prcp_source"), wdir: num(g("wdir")), wdir_source: g("wdir_source"),
        wspd: num(g("wspd")), wspd_source: g("wspd_source"), wpgt: num(g("wpgt")), wpgt_source: g("wpgt_source"),
        pres: num(g("pres")), pres_source: g("pres_source"),
      };
    });
  }

  async function fetchYear(wmo, year) {
    const url = `https://data.meteostat.net/hourly/${year}/${wmo}.csv.gz`;
    const r = await fetch(url, { cache: "no-cache" });
    if (r.status === 404) return [];
    if (!r.ok) throw new Error(`Meteostat ${year}: HTTP ${r.status}`);
    const buf = await r.arrayBuffer(), u8 = new Uint8Array(buf);
    let text;
    if (u8[0] === 0x1f && u8[1] === 0x8b) {
      if (typeof DecompressionStream === "undefined") throw new Error("เบราว์เซอร์นี้แตกไฟล์ gzip ไม่ได้ ลองใช้ Chrome, Edge, Firefox หรือ Safari รุ่นใหม่");
      text = await new Response(new Blob([buf]).stream().pipeThrough(new DecompressionStream("gzip"))).text();
    } else text = new TextDecoder().decode(u8);
    return parseCSV(text);
  }

  /* from/to are local dates "YYYY-MM-DD" (inclusive) */
  async function load(wmo, from, to, onProgress) {
    const t0 = Date.parse(from + "T00:00:00Z") - UTC_OFF, t1 = Date.parse(to + "T23:00:00Z") - UTC_OFF;
    const y0 = new Date(t0).getUTCFullYear(), y1 = new Date(t1).getUTCFullYear(), rows = [];
    for (let y = y0; y <= y1; y++) {
      if (onProgress) onProgress(y, y0, y1);
      for (const r of await fetchYear(wmo, y)) if (r.t >= t0 && r.t <= t1) rows.push(r);
    }
    return rows;
  }

  // ------------------------------------------------------------------ compute
  function compute(rows, from, to, meta) {
    meta = meta || {};
    const t0 = Date.parse(from + "T00:00:00Z") - UTC_OFF, t1 = Date.parse(to + "T23:00:00Z") - UTC_OFF;
    const byT = new Map(rows.map(r => [r.t, r]));
    const N = Math.round((t1 - t0) / 3600e3) + 1;
    const obsSrc = new Set(), removed = { wspd: 0, wdir: 0, temp: 0, rhum: 0, pres: 0 };
    const hourly = [], H = [];
    for (let i = 0; i < N; i++) {
      const t = t0 + i * 3600e3, r = byT.get(t) || {};
      const o = k => (r[k] != null && !isModel(r[k + "_source"])) ? r[k] : null;
      const m = k => (r[k] != null && isModel(r[k + "_source"])) ? r[k] : null;
      for (const k of Object.keys(removed)) if (m(k) != null) removed[k]++;
      const spd = o("wspd"), dir = o("wdir"), ms = spd == null ? null : spd / 3.6;
      let st = "MISSING";
      if (ms != null) st = ms < CALM ? "CALM" : (dir != null ? "OBS" : "VRB");
      if (spd != null) obsSrc.add(r.wspd_source);
      const s16 = st === "OBS" ? sector16(dir) : st;
      const s8 = st === "OBS" ? sector8(dir) : st;
      const c = st === "OBS" ? CLASS[cls(ms)] : st;
      const lt = local(t), gust = o("wpgt");
      const h = { t, lt, day: lt.slice(0, 10), hr: +lt.slice(11, 13), st, ms, spd, dir, s16, s8, k: st === "OBS" ? cls(ms) : null,
        temp: o("temp"), rhum: o("rhum"), pres: o("pres"),
        src: { temp: r.temp_source, rhum: r.rhum_source, pres: r.pres_source, dir: r.wdir_source }, prcp: r.prcp ?? null, prcpSrc: r.prcp_source || null, gust,
        mSpd: m("wspd"), mDir: m("wdir"), mTemp: m("temp"), mRhum: m("rhum"), mPres: m("pres") };
      H.push(h);
      hourly.push([lt, fmt(t), dir, dir != null ? r.wdir_source : null, spd, spd != null ? r.wspd_source : null, gust, gust != null ? r.wpgt_source : null,
        ms, st, s16, s8, c, lt.slice(0, 10), h.temp, h.temp != null ? r.temp_source : null, h.rhum, h.rhum != null ? r.rhum_source : null,
        h.pres, h.pres != null ? r.pres_source : null, h.prcp, h.prcpSrc, h.hr, h.temp, h.rhum, h.pres, h.mSpd, h.mDir, h.mTemp, h.mRhum, h.mPres]);
    }
    const days = [...new Set(H.map(h => h.day))];
    const ofDay = new Map(days.map(d => [d, []])); H.forEach(h => ofDay.get(h.day).push(h));
    const obsH = H.filter(h => h.st !== "MISSING"), obs = obsH.length;
    const dirH = H.filter(h => h.st === "OBS");

    // ---- wind summary
    const secCount = SECT.map(s => dirH.filter(h => h.s16 === s).length);
    const best = secCount.indexOf(Math.max(...secCount));
    const gusts = H.map(h => h.gust).filter(v => v != null);
    const summary = { observed: obs, hours: N, mean: mean(obsH.map(h => h.ms)), max: obs ? Math.max(...obsH.map(h => h.ms)) : null,
      prevailing: obs ? SECT[best] : null, prev_share: obs ? secCount[best] / obs : null,
      calm: obs ? obsH.filter(h => h.st === "CALM").length / obs : null, vrb: obs ? obsH.filter(h => h.st === "VRB").length / obs : null,
      gust: gusts.length ? Math.max(...gusts) : null };
    const rose = SECT.map(s => [0, 1, 2, 3, 4].map(k => dirH.filter(h => h.s16 === s && h.k === k).length));

    // ---- daily
    const daily = days.map(d => {
      const a = ofDay.get(d), o = a.filter(h => h.st !== "MISSING"), od = a.filter(h => h.st === "OBS");
      const cnt = SECT.map(s => od.filter(h => h.s16 === s).length), b = cnt.indexOf(Math.max(...cnt));
      const g = a.map(h => h.gust).filter(v => v != null);
      return [d, a.length, o.length, a.length - o.length, a.filter(h => h.st === "CALM").length, a.filter(h => h.st === "VRB").length,
        o.length ? mean(o.map(h => h.ms)) : null, o.length ? Math.max(...o.map(h => h.ms)) : null,
        o.length ? mean(o.map(h => h.spd)) : null, o.length ? Math.max(...o.map(h => h.spd)) : null,
        g.length ? Math.max(...g) : null, o.length ? SECT[b] : null, o.length ? cnt[b] / o.length : null];
    });

    // ---- direction tables
    const dirRow = (label, centre, list) => [label, centre, list.length, obs ? list.length / obs : 0,
      list.length ? mean(list.map(h => h.ms)) : null, list.length ? Math.max(...list.map(h => h.ms)) : null, list.length ? mean(list.map(h => h.spd)) : null];
    const dir16 = [...SECT.map((s, i) => dirRow(s, i * 22.5, dirH.filter(h => h.s16 === s))),
      dirRow("CALM", null, obsH.filter(h => h.st === "CALM")), dirRow("VRB (variable)", null, obsH.filter(h => h.st === "VRB"))];
    const dir8 = [...SECT8.map((s, i) => { const l = dirH.filter(h => h.s8 === s); return [s, i * 45, l.length, obs ? l.length / obs : 0, l.length ? mean(l.map(h => h.ms)) : null]; }),
      ["CALM + VRB", null, obsH.filter(h => h.st !== "OBS").length, obs ? obsH.filter(h => h.st !== "OBS").length / obs : 0, null]];
    const calmN = obsH.filter(h => h.st === "CALM").length, vrbN = obsH.filter(h => h.st === "VRB").length;
    const colTot = [0, 1, 2, 3, 4].map(k => dirH.filter(h => h.k === k).length);
    const rose_hours = [...SECT.map((s, i) => [s, ...rose[i], rose[i].reduce((a, b) => a + b, 0)]),
      ["CALM", null, null, null, null, null, calmN], ["VRB", null, null, null, null, null, vrbN], ["Total observed", ...colTot, obs]];
    const rose_pct = rose_hours.map(r => r[0] === "Total observed" ? [r[0], null, null, null, null, null, obs ? 1 : 0] : [r[0], ...r.slice(1).map(v => v == null ? null : (obs ? v / obs : 0))]);

    // ---- temperature / humidity / pressure
    function climate(key, label, kind) {
      const vals = H.filter(h => h[key] != null);
      const dRows = days.map(d => { const a = ofDay.get(d).map(h => h[key]).filter(v => v != null);
        return a.length ? [d, a.length, mean(a), Math.min(...a), Math.max(...a), Math.max(...a) - Math.min(...a)] : [d, 0, null, null, null, null]; });
      const withData = dRows.filter(r => r[1]);
      const meanRange = mean(withData.map(r => r[5])), meanMin = mean(withData.map(r => r[3]));
      const lo = vals.length ? vals.reduce((a, b) => b[key] < a[key] ? b : a) : null, hi = vals.length ? vals.reduce((a, b) => b[key] > a[key] ? b : a) : null;
      const third = kind === "min" ? ["MEAN DAILY MINIMUM", meanMin, "ค่าต่ำสุดของแต่ละวัน เฉลี่ยทุกวัน"] : ["MEAN DAILY RANGE", meanRange, "สูงสุด − ต่ำสุดรายวัน เฉลี่ยทุกวัน"];
      return {
        kpi: { labels: ["PERIOD MEAN", "LOWEST", "HIGHEST", third[0], "OBSERVED HOURS"],
          values: [mean(vals.map(h => h[key])), lo && lo[key], hi && hi[key], third[1], vals.length],
          notes: ["เฉลี่ยจากค่ารายชั่วโมงที่วัดจริง", lo ? "เมื่อ " + thAt(lo.lt) : "", hi ? "เมื่อ " + thAt(hi.lt) : "", third[2], `${(vals.length / N * 100).toFixed(1)}% ของ ${N} ชั่วโมง`] },
        daily: dRows,
        whole: ["Whole period", vals.length, mean(vals.map(h => h[key])), lo && lo[key], hi && hi[key], meanRange],
        byhour: Array.from({ length: 24 }, (_, hr) => { const a = H.filter(h => h.hr === hr && h[key] != null).map(h => h[key]);
          return a.length ? [hr, a.length, mean(a), Math.min(...a), Math.max(...a), Math.max(...a) - Math.min(...a)] : [hr, 0, null, null, null, null]; }),
        notes: [`ค่า${label}รายชั่วโมงที่วัดจริงจาก ${[...new Set(vals.map(h => h.src[key]))].join(", ") || "–"} ผ่าน Meteostat ชั่วโมงที่ไม่มีค่าวัดเว้นว่างและไม่นำมาคิด (ตัดค่าที่ Meteostat เติมจากแบบจำลองออก ${removed[key]} ชั่วโมง)`] };
    }
    const temp = climate("temp", "อุณหภูมิ"), hum = climate("rhum", "ความชื้นสัมพัทธ์", "min"), pres = climate("pres", "ความกดอากาศ");
    pres.notes.push("Meteostat รายงานความกดอากาศที่ปรับเป็นระดับน้ำทะเลปานกลาง (แบบ QNH ใน METAR / SYNOP) ไม่ใช่ความกดที่ระดับสถานี การขึ้นลงวันละสองรอบเป็นน้ำขึ้นน้ำลงของบรรยากาศ (atmospheric tide) ซึ่งปกติในเขตร้อน");

    // ---- rainfall (Meteostat values incl. model, as on meteostat.net)
    let cum = 0;
    const rDays = days.map(d => { const a = ofDay.get(d), v = a.map(h => h.prcp).filter(x => x != null);
      const tot = v.reduce((x, y) => x + y, 0); cum += tot;
      return [d, tot, v.length ? Math.max(...v) : null, a.filter(h => h.prcp != null && h.prcp >= 0.1).length, a.filter(h => h.prcp != null && !isModel(h.prcpSrc)).length, cum]; });
    const obsRain = H.filter(h => h.prcp != null && !isModel(h.prcpSrc)), modelRain = H.filter(h => h.prcp != null && isModel(h.prcpSrc));
    const wet = rDays.reduce((a, b) => b[1] > a[1] ? b : a, rDays[0]);
    const big = H.filter(h => h.prcp != null).reduce((a, b) => (a == null || b.prcp > a.prcp) ? b : a, null);
    const total = rDays.reduce((a, r) => a + r[1], 0);
    const dataType = obsRain.length && modelRain.length ? "MODEL + OBS" : (obsRain.length ? "OBS" : (modelRain.length ? "MODEL" : "–"));
    const rain = {
      kpi: { labels: ["TOTAL RAINFALL (METEOSTAT)", "WETTEST DAY", "RAIN DAYS (≥ 1 MM)", "LARGEST HOURLY VALUE", "DATA TYPE"],
        values: [total, wet ? wet[1] : null, rDays.filter(r => r[1] >= 1).length, big ? big.prcp : null, dataType],
        notes: [`${days.length} วัน · ส่วนใหญ่เป็นค่าประมาณจากแบบจำลอง`, wet ? thDay(wet[0]) : "", `จาก ${days.length} วัน`, big ? `${thAt(big.lt)} · ${big.prcpSrc}` : "",
          `แบบจำลอง ${modelRain.length} ชม. + รายงานวัดจริง ${obsRain.length} ครั้ง`] },
      daily: rDays, whole: ["Whole period", total, big ? big.prcp : null, rDays.reduce((a, r) => a + r[3], 0), obsRain.length, total],
      reports: obsRain.filter(h => h.prcp > 0).map(h => [h.lt, fmt(h.t), h.prcp, h.prcpSrc]),
      note: "Meteostat ไม่มีปริมาณฝนวัดจริงรายชั่วโมงสำหรับสถานีนี้ (METAR ไม่รายงานปริมาณฝน) ค่าในแท็บนี้คือค่าที่ meteostat.net แสดง ส่วนใหญ่มาจากแบบจำลองพยากรณ์ของ MET Norway" + (obsRain.length ? ` บวกรายงานฝนวัดจริง ${obsRain.length} ครั้งที่ไม่ระบุช่วงเวลาสะสม` : "") + " ใช้ดูรูปแบบฝนได้เท่านั้น ค่าฝนวัดจริงให้ใช้ข้อมูลทางการของกรมอุตุนิยมวิทยา",
      notes: ["ยอดรายวัน = ผลรวมค่าฝนรายชั่วโมงของ Meteostat ทุกแหล่งในวันนั้น (เวลาไทย) เหมือนที่ meteostat.net แสดง",
        "แท็บนี้เป็นที่เดียวที่ใช้ค่าจากแบบจำลอง แท็บอื่นเว้นว่างชั่วโมงที่ไม่มีค่าวัด"] };

    // ---- coverage
    const cDays = days.map(d => { const a = ofDay.get(d), sp = a.filter(h => h.spd != null).length, di = a.filter(h => h.dir != null).length;
      const c = s => a.filter(h => h.st === s).length;
      return [d, a.length, sp, a.length - sp, di, a.length - di, c("OBS"), c("CALM"), c("VRB"), c("MISSING"), sp / a.length]; });
    const sumCol = k => cDays.reduce((a, r) => a + r[k], 0);
    const coverage = { daily: cDays, whole: ["Whole period", N, sumCol(2), sumCol(3), sumCol(4), sumCol(5), sumCol(6), sumCol(7), sumCol(8), sumCol(9), sumCol(2) / N],
      params: [["Wind speed", sumCol(2)], ["Wind direction", sumCol(4)], ["Temperature", temp.whole[1]], ["Relative humidity", hum.whole[1]], ["Pressure", pres.whole[1]], ["Precipitation", obsRain.length]],
      notes: [`ข้อมูลรายชั่วโมงจาก Meteostat https://data.meteostat.net/hourly/<ปี>/${meta.wmo || ""}.csv.gz ดึงเมื่อ ${meta.fetched || "–"}`,
        `Meteostat ให้เวลาเป็น UTC หน้านี้บวก 7 ชั่วโมงเป็นเวลาไทย ช่วง ${from} 00:00 – ${to} 23:00 เวลาไทย = ${fmt(t0)} – ${fmt(t1)} UTC`,
        `ค่าลมที่วัดจริงในช่วงนี้มาจาก: ${[...obsSrc].join(", ") || "ไม่มี"} ชั่วโมงที่ไม่มีค่าวัดมีสถานะ MISSING และไม่นำมาคิด`,
        "ชั่วโมงที่มีความเร็วลมแต่ไม่มีทิศ คือ ลมเบาทิศไม่แน่นอน (VRB) นับเป็นชั่วโมงที่วัดได้แต่ไม่มีทิศ",
        `เกณฑ์ลมสงบ < ${CALM} m/s ช่วงความเร็ว ${EDGES.join(", ")} m/s`] };

    // ---- reliability (rule based on coverage; same scale as the workbook)
    const rate = (n, model) => model ? "Low" : (n === 0 ? "None" : (n / N >= 0.9 ? "High" : (n / N >= 0.5 ? "Medium" : "Low")));
    const srcOf = arr => [...new Set(arr)].filter(Boolean).join(", ") || "ไม่มี";
    const res = srcOf([...obsSrc]).includes("metar") ? "1 kt (≈ 0.5 m/s), 10-min mean" : "as reported (0.1 km/h in Meteostat)";
    const limit = n => n === N ? "ครบทุกชั่วโมง" : `ขาด ${N - n} ชั่วโมงจาก ${N}`;
    const rel = [
      ["Wind speed", srcOf([...obsSrc]), sumCol(2), sumCol(2) / N, res, "0.5 m/s (≤ 5 m/s); 10% (> 5 m/s)", rate(sumCol(2)), limit(sumCol(2))],
      ["Wind direction", srcOf(H.filter(h => h.dir != null).map(h => h.src.dir)), sumCol(4), sumCol(4) / N, "10° (METAR) / as reported", "5°", rate(sumCol(4)), limit(sumCol(4)) + " ลมสงบไม่มีทิศ"],
      ["Wind gust", gusts.length ? "Meteostat (wpgt)" : "none", gusts.length, gusts.length / N, gusts.length ? "as reported" : null, "10%", gusts.length ? "Low" : "None", gusts.length ? "มีเพียงบางชั่วโมง หน่วยใน Meteostat ระบุ km/h แต่อาจเป็น knot" : "ไม่มีค่าลมกระโชก"],
      ["Air temperature", srcOf(H.filter(h => h.temp != null).map(h => h.src.temp)), temp.whole[1], temp.whole[1] / N, "1 °C (METAR) / 0.1 °C", "0.1 K", rate(temp.whole[1]), limit(temp.whole[1])],
      ["Relative humidity", srcOf(H.filter(h => h.rhum != null).map(h => h.src.rhum)), hum.whole[1], hum.whole[1] / N, "1 %", "1 %", rate(hum.whole[1]), limit(hum.whole[1])],
      ["Pressure (sea level)", srcOf(H.filter(h => h.pres != null).map(h => h.src.pres)), pres.whole[1], pres.whole[1] / N, "1 hPa (METAR) / 0.1 hPa", "0.1 hPa", rate(pres.whole[1]), limit(pres.whole[1])],
      ["Rainfall", "Meteostat = MET Norway model" + (obsRain.length ? " + reports" : ""), obsRain.length, obsRain.length / N, "0.1 mm", "0.1 mm (≤ 5 mm); 2% (> 5 mm)", "Low", "ค่าส่วนใหญ่มาจากแบบจำลอง ไม่ใช่ค่าวัด"],
    ];
    const today = local(Date.now()).slice(0, 10);
    const issues = [
      `ชั่วโมงที่ไม่มีค่าวัดเว้นว่างในทุกตารางและไม่นำมาคิด ตัดค่าที่ Meteostat เติมจากแบบจำลองออกแล้ว: ความเร็วลม ${removed.wspd} ชม., ทิศลม ${removed.wdir} ชม., อุณหภูมิ ${removed.temp} ชม., ความชื้น ${removed.rhum} ชม., ความกดอากาศ ${removed.pres} ชม.`,
      `ช่วงข้อมูล ${from} ถึง ${to} (${days.length} วัน) ใช้อธิบายช่วงนี้เท่านั้น ค่าออกแบบต้องใช้ข้อมูลหลายปี`,
      ...(to >= today ? ["วันนี้ยังไม่จบ และ Meteostat อัปเดตข้อมูลวัดจริงช้ากว่าเวลาจริงเล็กน้อย ชั่วโมงล่าสุดอาจยังว่าง ลองดึงใหม่ภายหลัง"] : []),
      "ฝนเป็นข้อยกเว้นของกติกาเว้นว่าง แท็บฝนแสดงค่าของ Meteostat ตามที่ meteostat.net แสดง ซึ่งส่วนใหญ่เป็นค่าจากแบบจำลอง",
      "กราฟรายชั่วโมงแสดงค่าวัดจริงเป็นเส้นทึบ และค่าที่ Meteostat เติมจากแบบจำลองเป็นเส้นประ เพื่อเทียบกับ meteostat.net เท่านั้น",
      "ค่าทั้งหมดเป็นของตำแหน่งสถานี ไม่ใช่ของพื้นที่โครงการ ลมและฝนเปลี่ยนได้มากภายในไม่กี่กิโลเมตรตามชายฝั่งและภูมิประเทศ",
      ...(meta.stationIssues || []),
      "สถิติรายวันของวันที่มีชั่วโมงวัดจริงน้อย (ดูคอลัมน์จำนวนชั่วโมงวัดจริง) น่าเชื่อถือน้อยกว่า",
    ];

    return { summary, rose, hourly, daily, dir16, dir8, rose_hours, rose_pct, temp, hum, pres, rain, coverage,
      reliability: { rows: rel, scale: meta.scale || [], issues, refs: meta.refs || [] }, range: [from, to], live: true };
  }

  // ------------------------------------------------------------------ shared helpers for pages
  const STATION_NOTES = {
    "48565": ["ตำแหน่งสถานี: WMO OSCAR และ API ของกรมอุตุนิยมวิทยาให้พิกัด 8.1450 N, 98.3144 E ส่วน Meteostat ให้ 8.1167 N, 98.3167 E บนสนามบิน ค่าลมมาจาก METAR ของสนามบิน ตำแหน่งเครื่องวัดจริงยังไม่ได้ยืนยัน",
      "ลมกระโชก: Meteostat ระบุหน่วย km/h แต่ METAR รายงานลมกระโชกเมื่อแรงกว่าลมเฉลี่ยอย่างน้อย 10 kt และค่าที่พบเข้ากับหน่วย knot มากกว่า ตรวจ METAR ต้นฉบับก่อนใช้"],
    "48563": ["Meteostat ไม่ได้เชื่อมสถานี 48563 กับรหัสสนามบิน VTSG จึงไม่มี METAR ของกระบี่ ค่าวัดจริงทั้งหมดมาจาก GHCNh ซึ่งมาช้าและขาดเป็นช่วงๆ"],
  };
  function periodRows(R) {
    const s = R.summary;
    return [["Period start (local)", R.range[0], "เวลาไทย UTC+7"], ["Period end (local)", R.range[1] + " 23:00", "ชั่วโมงสุดท้ายของช่วง"],
      ["Hours in period", s.hours, ""], ["Observed hours", s.observed, "วัดได้ + ลมสงบ + VRB"],
      ["Hours without measurement (blank)", s.hours - s.observed, "เว้นว่างและไม่นำมาคิด ตัดค่าจากแบบจำลองออกแล้ว"],
      ["Observed coverage", s.observed / s.hours, ""], ["Mean wind speed (m/s)", s.mean, "เฉลี่ยจากชั่วโมงที่วัดจริง"],
      ["Mean wind speed (km/h)", s.mean == null ? null : s.mean * 3.6, ""], ["Max hourly wind speed (m/s)", s.max, ""],
      ["Max hourly wind speed (km/h)", s.max == null ? null : s.max * 3.6, ""],
      ["Max gust (Meteostat value *)", s.gust, s.gust == null ? "ไม่มีค่าลมกระโชกในช่วงนี้" : "Meteostat ระบุหน่วย km/h แต่อาจเป็น knot ตรวจ METAR ต้นฉบับก่อนใช้"],
      ["Prevailing direction (from)", s.prevailing, "ทิศที่พบบ่อยที่สุดใน 16 ทิศ"], ["Prevailing share", s.prev_share, "ของชั่วโมงที่วัดจริง"],
      ["Calm share", s.calm, "ความเร็ว < 0.5 m/s"], ["Variable (VRB) share", s.vrb, "ลมเบาที่ไม่มีทิศ"]];
  }
  /* stored station (from wind-data.json) + fresh Meteostat rows -> full station object */
  function station(base, rows, from, to, wmo, fetched) {
    const R = compute(rows, from, to, { wmo, fetched, scale: base.reliability.scale, refs: base.reliability.refs, stationIssues: STATION_NOTES[wmo] || [] });
    return Object.assign({}, base, R, { period: periodRows(R) });
  }
  const SRC_LABEL = { metar: "METAR", ghcnh: "GHCNh, NOAA", isd_lite: "ISD Lite, NOAA", synop: "SYNOP" };
  const obsLabel = st => { const s = new Set(st.hourly.map(h => h[5]).filter(Boolean)); return [...s].map(x => SRC_LABEL[x] || x).join(" + ") || "none"; };

  const api = { load, compute, parseCSV, SECT, isModel, local, UTC_OFF, STATION_NOTES, periodRows, station, obsLabel };
  if (typeof module !== "undefined" && module.exports) module.exports = api; else root.WindEngine = api;
})(typeof window !== "undefined" ? window : globalThis);
