/* Amajing Sheet — penggambar grafik (canvas), tanpa library luar. */
(function (G) {
  'use strict';
  const SF = G.SheetFormat;
  const EN = () => !!(G.I18N && G.I18N.lang === 'en');

  const PALETTE = ['#0f766e', '#f59e0b', '#3b82f6', '#e11d48', '#8b5cf6', '#65a30d', '#0891b2', '#db2777', '#78716c', '#ea580c', '#4f46e5', '#ca8a04'];
  const FONT = '"Segoe UI", Calibri, Roboto, Arial, sans-serif';
  const TYPES = [
    { id: 'col', nama: 'Kolom' }, { id: 'colStack', nama: 'Kolom bertumpuk' }, { id: 'bar', nama: 'Batang' }, { id: 'barStack', nama: 'Batang bertumpuk' },
    { id: 'line', nama: 'Garis' }, { id: 'area', nama: 'Area' }, { id: 'pie', nama: 'Pai' }, { id: 'donut', nama: 'Donat' }, { id: 'scatter', nama: 'Sebar (XY)' },
  ];
  const ICONS = {
    col: '<path d="M4 20V10M9 20V5M14 20v-8M19 20V8" stroke-width="3.2"/>',
    colStack: '<path d="M6 20v-6M12 20v-9M18 20v-5" stroke-width="4"/><path d="M6 14v-5M12 11V5M18 15v-4" stroke-width="4" stroke-opacity=".45"/>',
    bar: '<path d="M4 5h10M4 10h15M4 15h7M4 20h12" stroke-width="3.2"/>',
    barStack: '<path d="M4 6h8M4 12h11M4 18h6" stroke-width="4"/><path d="M12 6h7M15 12h5M10 18h7" stroke-width="4" stroke-opacity=".45"/>',
    line: '<path d="M3 17l5-6 4 3 4-7 5 4"/>',
    area: '<path d="M3 19V14l5-5 4 3 4-6 5 4v9Z" fill="currentColor" fill-opacity=".3"/>',
    pie: '<circle cx="12" cy="12" r="8"/><path d="M12 4v8h8" />',
    donut: '<circle cx="12" cy="12" r="8"/><circle cx="12" cy="12" r="3.5"/><path d="M12 4v4.5"/>',
    scatter: '<circle cx="6" cy="16" r="1.6" fill="currentColor"/><circle cx="10" cy="11" r="1.6" fill="currentColor"/><circle cx="14" cy="13" r="1.6" fill="currentColor"/><circle cx="18" cy="6" r="1.6" fill="currentColor"/><circle cx="8" cy="7" r="1.6" fill="currentColor"/>',
  };
  const isPie = (t) => t === 'pie' || t === 'donut';
  const isBar = (t) => t === 'bar' || t === 'barStack';
  const isStack = (t) => t === 'colStack' || t === 'barStack';

  // ================= format angka =================
  const trimNum = (x, d) => { let s = x.toFixed(d); if (s.includes('.')) s = s.replace(/0+$/, '').replace(/\.$/, ''); return s.replace('.', ','); };
  function fmtShort(v, nf) {
    if (typeof v !== 'number' || !isFinite(v)) return '';
    nf = nf || '';
    if (nf.includes('%')) return SF.formatValue(v, nf.includes('.') ? '0.0%' : '0%').t;
    if (SF.isDateCode(nf)) return SF.formatValue(v, nf).t;
    const pre = /Rp/.test(nf) ? 'Rp ' : /\$/.test(nf) ? '$' : '';
    const a = Math.abs(v); const sg = v < 0 ? '-' : '';
    const U = EN() ? [[1e12, ' T'], [1e9, ' B'], [1e6, ' M'], [1e4, ' K']] : [[1e12, ' T'], [1e9, ' M'], [1e6, ' jt'], [1e4, ' rb']];
    for (const [b, u] of U) if (a >= b) { const n = a / b; return sg + pre + trimNum(n, n < 10 ? 2 : 1) + u; }
    if (a >= 1000) return sg + pre + SF.formatValue(a, '#,##0').t;
    return sg + pre + trimNum(a, a < 1 && a > 0 ? 3 : 2);
  }
  function fmtFull(v, nf) {
    if (typeof v !== 'number' || !isFinite(v)) return '';
    return SF.formatValue(v, nf && nf !== 'General' ? nf : '#,##0.##').t;
  }

  // ================= skala =================
  function niceStep(range, n) {
    const raw = range / Math.max(1, n); const p = Math.pow(10, Math.floor(Math.log10(raw))); const f = raw / p;
    return (f <= 1 ? 1 : f <= 2 ? 2 : f <= 2.5 ? 2.5 : f <= 5 ? 5 : 10) * p;
  }
  function niceScale(min, max, n, zero) {
    if (!isFinite(min) || !isFinite(max)) { min = 0; max = 1; }
    if (zero) { if (min > 0) min = 0; if (max < 0) max = 0; }
    else if (min > 0 && (max - min) / max >= 1 / 6) min = 0; // mirip Excel
    if (min === max) { if (min === 0) max = 1; else if (min > 0) min = 0; else max = 0; }
    const step = niceStep(max - min, n);
    const lo = Math.floor(min / step + 1e-9) * step; const hi = Math.ceil(max / step - 1e-9) * step;
    const ticks = []; for (let v = lo; v <= hi + step / 2; v += step) ticks.push(+v.toPrecision(12));
    return { lo, hi: hi === lo ? lo + step : hi, step, ticks };
  }

  // ================= util teks =================
  function ellipsis(ctx, s, max) {
    if (ctx.measureText(s).width <= max) return s;
    while (s.length > 1 && ctx.measureText(s + '…').width > max) s = s.slice(0, -1);
    return s + '…';
  }
  const colorOf = (d, i) => (d.colors && d.colors[i]) || PALETTE[i % PALETTE.length];

  /**
   * d: { type, title, legend:'b'|'r'|'t'|'none', labels, cats:[string], xs:[number]|null, series:[{name, vals:[]}], nf, colors:[], ptColors:[] }
   * Mengembalikan daftar area untuk tooltip.
   */
  function render(cv, d, W, H, dpr) {
    dpr = dpr || 1;
    const pw = Math.max(1, Math.round(W * dpr)); const ph = Math.max(1, Math.round(H * dpr));
    if (cv.width !== pw) cv.width = pw; if (cv.height !== ph) cv.height = ph;
    const ctx = cv.getContext('2d');
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    ctx.clearRect(0, 0, W, H); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, W, H);
    const hits = [];
    const sc = Math.max(0.75, Math.min(1.25, Math.min(W / 480, H / 290)));
    const fs = (n) => Math.round(n * sc * 10) / 10;
    let top = 10; let bottom = H - 8; let left = 10; let right = W - 12;

    // judul
    if (d.title) {
      ctx.font = '600 ' + fs(15) + 'px ' + FONT; ctx.fillStyle = '#1f2328'; ctx.textAlign = 'center'; ctx.textBaseline = 'top';
      ctx.fillText(ellipsis(ctx, d.title, W - 20), W / 2, top + 2); top += fs(15) + 12;
    } else top += 4;

    const series = (d.series || []).filter(Boolean);
    const pie = isPie(d.type);
    const n = pie ? (series[0] ? series[0].vals.length : 0) : Math.max(0, ...series.map((s) => s.vals.length), d.cats ? d.cats.length : 0);
    const hasNum = series.some((s) => s.vals.some((v) => typeof v === 'number' && isFinite(v)));
    if (!series.length || !n || !hasNum) {
      ctx.font = fs(13) + 'px ' + FONT; ctx.fillStyle = '#8a94a3'; ctx.textAlign = 'center'; ctx.textBaseline = 'middle';
      ctx.fillText(EN() ? 'No numbers in this chart data' : 'Tidak ada angka di data grafik ini', W / 2, (top + bottom) / 2);
      return hits;
    }
    const cat = (i) => (d.cats && d.cats[i] != null && d.cats[i] !== '' ? String(d.cats[i]) : String(i + 1));

    // legenda
    let legPos = d.legend || "auto"; if (legPos === "auto") legPos = pie || series.length > 1 ? "b" : "none";
    const legItems = legPos === 'none' ? [] : pie ? Array.from({ length: n }, (_, i) => [cat(i), (d.ptColors && d.ptColors[i]) || PALETTE[i % PALETTE.length]]) : series.map((s, i) => [s.name || (EN() ? 'Series ' : 'Seri ') + (i + 1), colorOf(d, i)]);
    if (legItems.length) {
      ctx.font = fs(12) + 'px ' + FONT; ctx.textBaseline = 'middle'; ctx.textAlign = 'left';
      const lh = fs(18); const sw = fs(10);
      const iw = legItems.map(([t]) => Math.min(ctx.measureText(t).width, 160 * sc) + sw + 6);
      if (legPos === 'r') {
        const w = Math.min(W * 0.4, Math.max(...iw) + 8); const tot = legItems.length * lh;
        let y = Math.max(top, (top + bottom) / 2 - tot / 2) + lh / 2; const x = W - 8 - w;
        legItems.forEach(([t, c]) => { if (y > bottom) return; ctx.fillStyle = c; ctx.fillRect(x, y - sw / 2, sw, sw); ctx.fillStyle = '#3d4450'; ctx.fillText(ellipsis(ctx, t, w - sw - 6), x + sw + 6, y); y += lh; });
        right = x - 10;
      } else {
        const lines = [[]]; let lw = 0; const maxW = W - 24;
        iw.forEach((w, i) => { if (lw + w > maxW && lines[lines.length - 1].length) { lines.push([]); lw = 0; } lines[lines.length - 1].push(i); lw += w + 14; });
        const shown = lines.slice(0, 3); const hgt = shown.length * lh;
        let y = legPos === 't' ? top + lh / 2 : bottom - hgt + lh / 2;
        for (const ln of shown) {
          const tw = ln.reduce((a, i) => a + iw[i], 0) + (ln.length - 1) * 14; let x = W / 2 - tw / 2;
          for (const i of ln) { const [t, c] = legItems[i]; ctx.fillStyle = c; ctx.fillRect(x, y - sw / 2, sw, sw); ctx.fillStyle = '#3d4450'; ctx.fillText(ellipsis(ctx, t, iw[i] - sw - 6), x + sw + 6, y); x += iw[i] + 14; }
          y += lh;
        }
        if (legPos === 't') top += hgt + 6; else bottom -= hgt + 6;
      }
    }

    const nfV = d.nf || '';
    if (pie) { drawPie(); return hits; }

    const bar = isBar(d.type); const stack = isStack(d.type); const scatter = d.type === 'scatter';
    // rentang nilai
    let vmin = Infinity; let vmax = -Infinity;
    if (stack) {
      for (let i = 0; i < n; i++) { let p = 0; let q = 0; for (const s of series) { const v = s.vals[i]; if (typeof v === 'number' && isFinite(v)) { if (v >= 0) p += v; else q += v; } } vmax = Math.max(vmax, p); vmin = Math.min(vmin, q); }
    } else for (const s of series) for (const v of s.vals) if (typeof v === 'number' && isFinite(v)) { if (v < vmin) vmin = v; if (v > vmax) vmax = v; }
    const zero = d.type !== 'line' && !scatter;
    ctx.font = fs(11.5) + 'px ' + FONT;
    const valLen = bar ? right - left : bottom - top;
    const vs = niceScale(vmin, vmax, Math.max(2, Math.floor(valLen / (bar ? 80 * sc : 42 * sc))), zero);

    // sumbu x untuk sebar
    let xs = null; let xsc = null;
    if (scatter) {
      xs = (d.xs && d.xs.some((x) => typeof x === 'number')) ? d.xs : Array.from({ length: n }, (_, i) => i + 1);
      const nums = xs.filter((x) => typeof x === 'number' && isFinite(x));
      xsc = niceScale(Math.min(...nums), Math.max(...nums), Math.max(2, Math.floor((right - left) / (80 * sc))), false);
    }

    // label sumbu
    const vLabels = vs.ticks.map((t) => fmtShort(t, nfV));
    let catLabelH = fs(18); let rot = false; let skip = 1; let wrap = null;
    if (bar) {
      const cw = Math.min((right - left) * 0.35, Math.max(...Array.from({ length: n }, (_, i) => ctx.measureText(cat(i)).width)) + 8);
      left += cw;
      const band = (bottom - catLabelH - top) / n; skip = Math.max(1, Math.ceil(fs(14) / band));
      bottom -= catLabelH;
    } else {
      const yw = Math.max(...vLabels.map((t) => ctx.measureText(t).width)) + 8;
      left += yw;
      if (scatter) { bottom -= catLabelH; } else {
        const band = (right - left) / n;
        const maxw = Math.max(...Array.from({ length: n }, (_, i) => ctx.measureText(cat(i)).width));
        if (maxw > band * 0.92) wrap = wrapAll(ctx, n, cat, band * 0.95);
        if (wrap) catLabelH = fs(32);
        else if (maxw > band * 0.92) {
          rot = true; const cap = Math.min(maxw, (bottom - top) * 0.45 / 0.71, 130 * sc);
          catLabelH = cap * 0.71 + fs(14); skip = Math.max(1, Math.ceil(fs(15) / band));
        }
        bottom -= catLabelH;
      }
    }
    if (right - left < 30 || bottom - top < 30) return hits;
    const pw2 = right - left; const ph2 = bottom - top;
    const vPos = (v) => (bar ? left + (v - vs.lo) / (vs.hi - vs.lo) * pw2 : bottom - (v - vs.lo) / (vs.hi - vs.lo) * ph2);
    const xPos = (x) => left + (x - xsc.lo) / (xsc.hi - xsc.lo) * pw2;

    // grid & label nilai
    ctx.lineWidth = 1; ctx.strokeStyle = '#e6e8ec'; ctx.fillStyle = '#5f6875'; ctx.font = fs(11.5) + 'px ' + FONT;
    vs.ticks.forEach((t, i) => {
      const p = Math.round(vPos(t)) + 0.5;
      ctx.beginPath(); if (bar) { ctx.moveTo(p, top); ctx.lineTo(p, bottom); } else { ctx.moveTo(left, p); ctx.lineTo(right, p); } ctx.stroke();
      if (bar) { ctx.textAlign = i === 0 ? 'left' : i === vs.ticks.length - 1 ? 'right' : 'center'; ctx.textBaseline = 'top'; ctx.fillText(vLabels[i], p, bottom + 5); }
      else { ctx.textAlign = 'right'; ctx.textBaseline = 'middle'; ctx.fillText(vLabels[i], left - 6, p); }
    });
    if (scatter) {
      xsc.ticks.forEach((t, i) => {
        const p = Math.round(xPos(t)) + 0.5; ctx.strokeStyle = '#eef0f3'; ctx.beginPath(); ctx.moveTo(p, top); ctx.lineTo(p, bottom); ctx.stroke();
        ctx.textAlign = i === 0 ? 'left' : i === xsc.ticks.length - 1 ? 'right' : 'center'; ctx.textBaseline = 'top'; ctx.fillText(fmtShort(t, d.nfX || ''), p, bottom + 5);
      });
    }
    // garis sumbu (nol)
    ctx.strokeStyle = '#9aa3ae';
    const z = Math.round(vPos(Math.max(vs.lo, Math.min(vs.hi, 0)))) + 0.5;
    ctx.beginPath(); if (bar) { ctx.moveTo(z, top); ctx.lineTo(z, bottom); } else { ctx.moveTo(left, z); ctx.lineTo(right, z); } ctx.stroke();

    // label kategori
    const band = (bar ? ph2 : pw2) / n;
    if (!scatter) {
      ctx.fillStyle = '#4b5563';
      for (let i = 0; i < n; i += skip) {
        const c = (bar ? top : left) + band * (i + 0.5);
        if (bar) { ctx.textAlign = 'right'; ctx.textBaseline = 'middle'; ctx.fillText(ellipsis(ctx, cat(i), left - 14), left - 6, c); }
        else if (wrap) { ctx.textAlign = 'center'; ctx.textBaseline = 'top'; wrap[i].forEach((t, j) => ctx.fillText(t, c, bottom + 5 + j * fs(14))); }
        else if (rot) { ctx.save(); ctx.translate(c + 3, bottom + 6); ctx.rotate(-Math.PI / 4); ctx.textAlign = 'right'; ctx.textBaseline = 'middle'; ctx.fillText(ellipsis(ctx, cat(i), (catLabelH - fs(14)) / 0.71), 0, 0); ctx.restore(); }
        else { ctx.textAlign = 'center'; ctx.textBaseline = 'top'; ctx.fillText(ellipsis(ctx, cat(i), band - 2), c, bottom + 5); }
      }
    }

    const lbl = [];
    const tip = (s, i, v) => (series.length > 1 || !d.title ? (s.name ? s.name + ' · ' : '') : '') + (scatter ? fmtShort(xs[i], d.nfX || '') : cat(i)) + ': ' + fmtFull(v, nfV);
    if (d.type === 'col' || d.type === 'colStack' || bar) {
      const grp = band * (series.length > 1 || stack ? 0.72 : 0.62); const bw = stack ? grp : grp / series.length;
      const posAcc = new Float64Array(n); const negAcc = new Float64Array(n);
      series.forEach((s, si) => {
        ctx.fillStyle = colorOf(d, si);
        for (let i = 0; i < n; i++) {
          const v = s.vals[i]; if (typeof v !== 'number' || !isFinite(v)) continue;
          let a; let b;
          if (stack) { const base = v >= 0 ? posAcc[i] : negAcc[i]; a = base; b = base + v; if (v >= 0) posAcc[i] = b; else negAcc[i] = b; } else { a = 0; b = v; }
          const p1 = vPos(Math.max(vs.lo, Math.min(vs.hi, a))); const p2 = vPos(Math.max(vs.lo, Math.min(vs.hi, b)));
          const o = (bar ? top : left) + band * i + (band - grp) / 2 + (stack ? 0 : bw * si);
          const pc = (d.ptColors && series.length === 1 && d.ptColors[i]) || null; if (pc) ctx.fillStyle = pc;
          let r;
          if (bar) r = { x: Math.min(p1, p2), y: o, w: Math.max(1, Math.abs(p2 - p1)), h: Math.max(1, bw - (stack ? 0 : 1)) };
          else r = { x: o, y: Math.min(p1, p2), w: Math.max(1, bw - (stack ? 0 : 1)), h: Math.max(1, Math.abs(p2 - p1)) };
          ctx.fillRect(r.x, r.y, r.w, r.h);
          if (pc) ctx.fillStyle = colorOf(d, si);
          hits.push({ k: 'r', ...r, t: tip(s, i, v) });
          if (d.labels) lbl.push(bar ? [stack ? r.x + r.w / 2 : (v >= 0 ? r.x + r.w + 4 : r.x - 4), r.y + r.h / 2, v, stack ? 'center' : v >= 0 ? 'left' : 'right', 'middle', stack] : [r.x + r.w / 2, stack ? r.y + r.h / 2 : v >= 0 ? r.y - 3 : r.y + r.h + 3, v, 'center', stack ? 'middle' : v >= 0 ? 'bottom' : 'top', stack]);
        }
      });
    } else if (d.type === 'line' || d.type === 'area') {
      const area = d.type === 'area';
      const base = vPos(Math.max(vs.lo, Math.min(vs.hi, 0)));
      series.forEach((s, si) => {
        const col = colorOf(d, si); const pts = [];
        for (let i = 0; i < n; i++) { const v = s.vals[i]; pts.push(typeof v === 'number' && isFinite(v) ? [left + band * (i + 0.5), vPos(v), v, i] : null); }
        const runs = []; let cur = []; for (const p of pts) { if (p) cur.push(p); else if (cur.length) { runs.push(cur); cur = []; } } if (cur.length) runs.push(cur);
        for (const run of runs) {
          if (area) { ctx.beginPath(); ctx.moveTo(run[0][0], base); for (const p of run) ctx.lineTo(p[0], p[1]); ctx.lineTo(run[run.length - 1][0], base); ctx.closePath(); ctx.globalAlpha = 0.28; ctx.fillStyle = col; ctx.fill(); ctx.globalAlpha = 1; }
          ctx.beginPath(); run.forEach((p, j) => (j ? ctx.lineTo(p[0], p[1]) : ctx.moveTo(p[0], p[1]))); ctx.strokeStyle = col; ctx.lineWidth = 2.4 * sc; ctx.lineJoin = 'round'; ctx.stroke();
        }
        for (const p of pts) {
          if (!p) continue;
          if (!area && n <= 60) { ctx.beginPath(); ctx.arc(p[0], p[1], 3.4 * sc, 0, 7); ctx.fillStyle = '#fff'; ctx.fill(); ctx.lineWidth = 2 * sc; ctx.strokeStyle = col; ctx.stroke(); }
          hits.push({ k: 'c', x: p[0], y: p[1], r: Math.max(7, band / 2), t: tip(s, p[3], p[2]) });
          if (d.labels) lbl.push([p[0], p[1] - 6, p[2], 'center', 'bottom']);
        }
      });
    } else if (scatter) {
      series.forEach((s, si) => {
        const col = colorOf(d, si);
        for (let i = 0; i < n; i++) {
          const v = s.vals[i]; const x = xs[i]; if (typeof v !== 'number' || typeof x !== 'number' || !isFinite(v) || !isFinite(x)) continue;
          const px = xPos(x); const py = vPos(v);
          ctx.beginPath(); ctx.arc(px, py, 4 * sc, 0, 7); ctx.fillStyle = col; ctx.fill();
          hits.push({ k: 'c', x: px, y: py, r: 7, t: tip(s, i, v) });
          if (d.labels) lbl.push([px, py - 6, v, 'center', 'bottom']);
        }
      });
    }
    // label nilai
    if (lbl.length) {
      ctx.font = '600 ' + fs(11) + 'px ' + FONT;
      for (const [x, y, v, al, bl, inside] of lbl) { ctx.textAlign = al; ctx.textBaseline = bl; const t = fmtShort(v, nfV); if (inside) { ctx.fillStyle = '#fff'; } else { ctx.lineWidth = 3; ctx.strokeStyle = 'rgba(255,255,255,.85)'; ctx.strokeText(t, x, y); ctx.fillStyle = '#1f2937'; } ctx.fillText(t, x, y); }
    }
    return hits;

    function drawPie() {
      const s = series[0]; const vals = s.vals.map((v) => (typeof v === 'number' && isFinite(v) && v > 0 ? v : 0));
      const tot = vals.reduce((a, b) => a + b, 0);
      const cx = (left + right) / 2; const cy = (top + bottom) / 2; const R = Math.max(10, Math.min(right - left, bottom - top) / 2 - 4);
      const r0 = d.type === 'donut' ? R * 0.55 : 0;
      if (!tot) { ctx.font = fs(13) + 'px ' + FONT; ctx.fillStyle = '#8a94a3'; ctx.textAlign = 'center'; ctx.fillText(EN() ? 'All values are zero / negative' : 'Semua nilai nol / negatif', cx, cy); return; }
      let a = -Math.PI / 2;
      vals.forEach((v, i) => {
        if (!v) return;
        const da = v / tot * Math.PI * 2; const col = (d.ptColors && d.ptColors[i]) || PALETTE[i % PALETTE.length];
        ctx.beginPath(); ctx.arc(cx, cy, R, a, a + da); if (r0) ctx.arc(cx, cy, r0, a + da, a, true); else ctx.lineTo(cx, cy); ctx.closePath();
        ctx.fillStyle = col; ctx.fill(); ctx.lineWidth = 1.5; ctx.strokeStyle = '#fff'; ctx.stroke();
        hits.push({ k: 'a', x: cx, y: cy, r0, r1: R, a0: a, a1: a + da, t: cat(i) + ': ' + fmtFull(s.vals[i], nfV) + ' (' + trimNum(v / tot * 100, 1) + '%)' });
        if (da > 0.32) {
          const m = a + da / 2; const rr = r0 ? (r0 + R) / 2 : R * 0.64;
          ctx.font = '600 ' + fs(12) + 'px ' + FONT; ctx.fillStyle = '#fff'; ctx.textAlign = 'center'; ctx.textBaseline = 'middle';
          const t = d.labels ? fmtShort(v, nfV) : trimNum(v / tot * 100, v / tot < 0.1 ? 1 : 0) + '%';
          ctx.fillText(t, cx + Math.cos(m) * rr, cy + Math.sin(m) * rr);
        }
        a += da;
      });
      if (r0) { ctx.font = '600 ' + fs(14) + 'px ' + FONT; ctx.fillStyle = '#1f2328'; ctx.textAlign = 'center'; ctx.textBaseline = 'middle'; ctx.fillText(fmtShort(tot, nfV), cx, cy); }
    }
  }

  /** pecah label jadi maksimal 2 baris; null bila tidak muat */
  function wrapAll(ctx, n, cat, max) {
    const out = [];
    for (let i = 0; i < n; i++) {
      const s = cat(i);
      if (ctx.measureText(s).width <= max) { out.push([s]); continue; }
      const w = s.split(/\s+/); if (w.length < 2) return null;
      let best = null;
      for (let k = 1; k < w.length; k++) { const a = w.slice(0, k).join(' '); const b = w.slice(k).join(' '); const m = Math.max(ctx.measureText(a).width, ctx.measureText(b).width); if (m <= max && (!best || m < best[2])) best = [a, b, m]; }
      if (!best) return null; out.push([best[0], best[1]]);
    }
    return out;
  }
  function hitTest(hits, x, y) {
    for (let i = hits.length - 1; i >= 0; i--) {
      const h = hits[i];
      if (h.k === 'r' && x >= h.x - 1 && x <= h.x + h.w + 1 && y >= h.y - 1 && y <= h.y + h.h + 1) return h;
      if (h.k === 'c' && Math.hypot(x - h.x, y - h.y) <= h.r) return h;
      if (h.k === 'a') {
        const dist = Math.hypot(x - h.x, y - h.y); if (dist > h.r1 || dist < h.r0) continue;
        let ang = Math.atan2(y - h.y, x - h.x); while (ang < h.a0) ang += Math.PI * 2; while (ang > h.a0 + Math.PI * 2) ang -= Math.PI * 2;
        if (ang <= h.a1) return h;
      }
    }
    return null;
  }

  G.SheetChart = { render, hitTest, TYPES, ICONS, PALETTE, fmtShort, fmtFull, niceScale, isPie, isBar, isStack };
})(typeof window !== 'undefined' ? window : globalThis);
