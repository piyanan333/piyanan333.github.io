/* Shared motion, charts only: a time series draws left to right, bars rise from the baseline,
   wind-rose sectors grow out from the centre. Pages call FX.enter(el) after they render new content.
   Nothing runs under prefers-reduced-motion. */
(() => {
  const reduce = window.matchMedia("(prefers-reduced-motion: reduce)").matches;

  function charts(root) {
    root.querySelectorAll("svg").forEach(svg => {
      if (svg.dataset.fx) return; svg.dataset.fx = "1";
      // line charts: draw the solid series; dashed (model) series just appear after it
      svg.querySelectorAll('path[fill="none"]').forEach(p => {
        let len = 0; try { len = p.getTotalLength(); } catch (e) { return; }
        if (len < 200 || p.getAttribute("stroke-dasharray")) return;
        p.style.setProperty("--fx-len", len.toFixed(0)); p.classList.add("fx-draw");
      });
      // wind roses: sectors grow out from the centre, clockwise from north
      const vb = (svg.getAttribute("viewBox") || "").split(/\s+/).map(Number);
      const petals = [...svg.querySelectorAll("path")].filter(p => p.getAttribute("fill") && p.getAttribute("fill") !== "none" && /A/.test(p.getAttribute("d") || ""));
      if (petals.length && vb.length === 4) {
        const cx = vb[0] + vb[2] / 2, cy = vb[1] + vb[3] / 2;
        petals.forEach(p => {
          const d = p.getAttribute("d"), m = d.match(/M\s*([-\d.]+),([-\d.]+)/);
          const ang = m ? Math.atan2(+m[1] - cx, cy - +m[2]) : 0;
          const order = ((ang + 2 * Math.PI) % (2 * Math.PI)) / (2 * Math.PI);
          p.style.transformOrigin = `${cx}px ${cy}px`;
          p.style.setProperty("--fx-d", (order * 350).toFixed(0) + "ms");
          p.classList.add("fx-petal");
        });
      }
      // bar charts
      svg.querySelectorAll("rect[rx]").forEach((r, i) => { r.style.setProperty("--fx-d", Math.min(i * 8, 400) + "ms"); r.classList.add("fx-bar"); });
    });
  }

  function enter(root) {
    if (!root || reduce) return;
    charts(root);
  }

  window.FX = { enter };
})();
