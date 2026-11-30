/* Shared motion: staggered entry, count-up numbers, chart drawing, 3D tilt cards,
   and a wind-particle background on the welcome page. Pages call FX.enter(el)
   after they render new content. Nothing runs under prefers-reduced-motion. */
(() => {
  const reduce = window.matchMedia("(prefers-reduced-motion: reduce)").matches;
  const RISE = "nav.site, header > *, .hero > *, .panel, .tile, a.tool, a.ap, .notice, .note, footer, .tabs";
  const TILT = "a.tool, a.ap";

  function countUp(el) {
    const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
    let node;
    while ((node = walker.nextNode())) {
      const m = node.nodeValue.match(/\d[\d,]*(\.\d+)?/);
      if (!m) continue;
      const raw = m[0], target = parseFloat(raw.replace(/,/g, ""));
      if (!isFinite(target) || target === 0) return;
      const dec = m[1] ? m[1].length - 1 : 0, comma = raw.includes(","), before = node.nodeValue.slice(0, m.index), after = node.nodeValue.slice(m.index + raw.length);
      const fmt = v => comma ? v.toLocaleString("en-US", { minimumFractionDigits: dec, maximumFractionDigits: dec }) : v.toFixed(dec);
      const t0 = performance.now(), dur = 1100, n = node;
      const step = t => {
        const p = Math.min(1, (t - t0) / dur), e = 1 - Math.pow(1 - p, 4);
        n.nodeValue = before + fmt(target * e) + after;
        if (p < 1) requestAnimationFrame(step);
      };
      n.nodeValue = before + fmt(0) + after;
      requestAnimationFrame(step);
      return;
    }
  }

  function charts(root) {
    root.querySelectorAll("svg").forEach(svg => {
      if (svg.dataset.fx) return; svg.dataset.fx = "1";
      // line charts: draw solid and dashed series
      svg.querySelectorAll('path[fill="none"]').forEach((p, i) => {
        let len = 0; try { len = p.getTotalLength(); } catch (e) { return; }
        if (len < 200 || p.getAttribute("stroke-dasharray")) {
          if (p.getAttribute("stroke-dasharray")) { p.style.opacity = 0; p.style.transition = "opacity 1s 1.2s"; requestAnimationFrame(() => { p.style.opacity = 1; }); }
          return;
        }
        p.style.setProperty("--fx-len", len.toFixed(0)); p.style.setProperty("--fx-d", 250 + i * 150 + "ms"); p.classList.add("fx-draw");
      });
      // wind roses: petals grow out from the centre, sector by sector
      const vb = (svg.getAttribute("viewBox") || "").split(/\s+/).map(Number);
      const petals = [...svg.querySelectorAll("path")].filter(p => p.getAttribute("fill") && p.getAttribute("fill") !== "none" && /A/.test(p.getAttribute("d") || ""));
      if (petals.length && vb.length === 4) {
        const cx = vb[0] + vb[2] / 2, cy = vb[1] + vb[3] / 2;
        petals.forEach((p, i) => {
          const d = p.getAttribute("d"), m = d.match(/M\s*([-\d.]+),([-\d.]+)/);
          const ang = m ? Math.atan2(+m[1] - cx, cy - +m[2]) : 0;
          const order = ((ang + 2 * Math.PI) % (2 * Math.PI)) / (2 * Math.PI);
          p.style.transformOrigin = `${cx}px ${cy}px`;
          p.style.setProperty("--fx-d", (150 + order * 700 + (i % 5) * 40).toFixed(0) + "ms");
          p.classList.add("fx-petal");
        });
      }
      // bar charts
      svg.querySelectorAll("rect[rx]").forEach((r, i) => { r.style.setProperty("--fx-d", 150 + i * 18 + "ms"); r.classList.add("fx-bar"); });
    });
  }

  function tilt(el) {
    if (el.dataset.fxTilt) return; el.dataset.fxTilt = "1"; el.classList.add("fx-tilt");
    el.addEventListener("pointermove", e => {
      if (e.pointerType !== "mouse") return;
      const r = el.getBoundingClientRect(), x = (e.clientX - r.left) / r.width, y = (e.clientY - r.top) / r.height;
      el.classList.add("fx-hover");
      el.style.transform = `perspective(900px) rotateX(${(0.5 - y) * 8}deg) rotateY(${(x - 0.5) * 10}deg) translateY(-3px)`;
      el.style.setProperty("--fx-mx", x * 100 + "%"); el.style.setProperty("--fx-my", y * 100 + "%");
    });
    el.addEventListener("pointerleave", () => { el.classList.remove("fx-hover"); el.style.transform = ""; });
  }

  function enter(root) {
    if (!root || reduce) return;
    let i = 0;
    root.querySelectorAll(RISE).forEach(el => {
      if (el.dataset.fxIn) return; el.dataset.fxIn = "1";
      if (el.parentElement && el.parentElement.closest("[data-fx-in]") && el.parentElement.closest("[data-fx-in]") !== root && root.contains(el.parentElement.closest("[data-fx-in]"))) {
        el.style.setProperty("--fx-d", Math.min(i, 14) * 55 + 120 + "ms");
      } else el.style.setProperty("--fx-d", Math.min(i, 14) * 70 + "ms");
      el.classList.add("fx-rise"); i++;
    });
    root.querySelectorAll("h1").forEach(h => { if (!h.dataset.fxIn) { h.dataset.fxIn = "1"; h.classList.add("fx-wipe"); } });
    root.querySelectorAll(".tile .v, .fig .v, a.ap .line b").forEach(countUp);
    charts(root);
    root.querySelectorAll(TILT).forEach(tilt);
  }

  // ---------------------------------------------------------------- wind particles
  function wind() {
    const cv = document.createElement("canvas"); cv.className = "fx-wind"; cv.setAttribute("aria-hidden", "true");
    document.body.prepend(cv);
    const ctx = cv.getContext("2d");
    let W, H, dpr, parts = [], mouse = { x: -9999, y: -9999 }, run = true, t = 0;
    const col = () => getComputedStyle(document.documentElement).getPropertyValue("--accent").trim() || "#0e6b74";
    let color = col();
    const resize = () => {
      dpr = Math.min(2, window.devicePixelRatio || 1); W = innerWidth; H = innerHeight;
      cv.width = W * dpr; cv.height = H * dpr; ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
      const n = Math.round(Math.min(900, W * H / 1800));
      parts = Array.from({ length: n }, () => spawn(true));
    };
    const spawn = any => ({ x: any ? Math.random() * W : -10, y: Math.random() * H, a: 0, life: 200 + Math.random() * 400, s: .6 + Math.random() * .9 });
    // smooth flow field: a north-east monsoon that bends over time
    const field = (x, y) => {
      const a = Math.sin(x * .0026 + t * .0007) * .9 + Math.cos(y * .0031 - t * .0005) * .7 + Math.sin((x + y) * .0012 + t * .0003) * .5;
      return -0.18 + a * .55;
    };
    addEventListener("resize", resize);
    addEventListener("pointermove", e => { mouse.x = e.clientX; mouse.y = e.clientY; });
    addEventListener("pointerleave", () => { mouse.x = mouse.y = -9999; });
    document.addEventListener("visibilitychange", () => { run = !document.hidden; if (run) requestAnimationFrame(frame); });
    matchMedia("(prefers-color-scheme: dark)").addEventListener("change", () => { color = col(); });
    resize();
    function frame() {
      if (!run) return;
      t++;
      ctx.globalCompositeOperation = "destination-out"; ctx.fillStyle = "rgba(0,0,0,.08)"; ctx.fillRect(0, 0, W, H);
      ctx.globalCompositeOperation = "source-over"; ctx.strokeStyle = color; ctx.lineWidth = 1.1; ctx.globalAlpha = .55;
      ctx.beginPath();
      for (const p of parts) {
        const ang = field(p.x, p.y), sp = 1.6 * p.s;
        let vx = Math.cos(ang) * sp, vy = Math.sin(ang) * sp;
        const dx = p.x - mouse.x, dy = p.y - mouse.y, d2 = dx * dx + dy * dy;
        if (d2 < 16000) { const k = (1 - d2 / 16000) * 3.2 / Math.sqrt(d2 + 1); vx += dx * k; vy += dy * k; }
        const nx = p.x + vx, ny = p.y + vy;
        ctx.moveTo(p.x, p.y); ctx.lineTo(nx, ny);
        p.x = nx; p.y = ny; p.life--;
        if (p.life < 0 || p.x > W + 10 || p.y < -10 || p.y > H + 10 || p.x < -20) Object.assign(p, spawn(Math.random() < .5));
      }
      ctx.stroke(); ctx.globalAlpha = 1;
      requestAnimationFrame(frame);
    }
    requestAnimationFrame(frame);
  }

  window.FX = { enter };
  const boot = () => {
    if (reduce) return;
    if (document.body.dataset.fx === "wind") wind();
    enter(document.querySelector(".wrap") || document.body);
  };
  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", boot); else boot();
})();
