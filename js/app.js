/* Amajing Sheet — antarmuka: grid kanvas, edit, format, file, simpan otomatis. */
(function () {
  'use strict';
  const SF = window.SheetFormat; const FX = window.SheetFormula; const XL = window.SheetXlsx;
  const L = (id, en) => (window.I18N && window.I18N.lang === 'en' ? en : id);
  const HLP = () => (window.I18N && window.I18N.lang === 'en' ? FX.HELP_EN : FX.HELP);
  const { KEY, MAXR, MAXC } = FX;
  const $ = (id) => document.getElementById(id);

  const HH = 22; const DEF_W = 90; const DEF_H = 21;
  const FONT = '"Calibri", "Segoe UI", Roboto, Arial, sans-serif';
  const EMPTY = Object.freeze({});
  const REF_COLORS = ['#1a73e8', '#d93025', '#8e24aa', '#188038', '#e37400', '#00838f', '#c2185b'];
  const PALETTE = ['#000000', '#434343', '#666666', '#999999', '#b7b7b7', '#cccccc', '#d9d9d9', '#efefef', '#f3f3f3', '#ffffff',
    '#980000', '#ff0000', '#ff9900', '#ffff00', '#00ff00', '#00ffff', '#4a86e8', '#0000ff', '#9900ff', '#ff00ff',
    '#e6b8af', '#f4cccc', '#fce5cd', '#fff2cc', '#d9ead3', '#d0e0e3', '#c9daf8', '#cfe2f3', '#d9d2e9', '#ead1dc',
    '#dd7e6b', '#ea9999', '#f9cb9c', '#ffe599', '#b6d7a8', '#a2c4c9', '#a4c2f4', '#9fc5e8', '#b4a7d6', '#d5a6bd',
    '#a61c00', '#cc0000', '#e69138', '#f1c232', '#6aa84f', '#45818e', '#3c78d8', '#3d85c6', '#674ea7', '#a64d79',
    '#5b0f00', '#660000', '#783f04', '#7f6000', '#274e13', '#0c343d', '#1c4587', '#073763', '#20124d', '#4c1130'];

  // ================= elemen =================
  const scroller = $('scroller'); const spacer = $('spacer'); const canvas = $('grid'); const ctx = canvas.getContext('2d');
  const editor = $('editor'); const fInput = $('fInput'); const nameBox = $('nameBox'); const gridWrap = $('gridWrap');
  const acBox = $('ac'); const hintBox = $('hint'); const menuEl = $('menu');

  // ================= state =================
  let wb = null; let styleIdx = new Map(); let docId = null; let fileHandle = null;
  let si = 0; let sel = { ar: 0, ac: 0, er: 0, ec: 0 };
  let zoom = 1; let dpr = window.devicePixelRatio || 1;
  let geo = null; let edit = null; let clip = null; let fillPreview = null; let pointer = null;
  const undoStack = []; const redoStack = [];
  let dirty = false; let lastPrinted = 0;

  const engine = new FX.Engine({
    keys: (i) => (wb.sheets[i] ? wb.sheets[i].cells.keys() : []),
    cell: (i, r, c) => (wb.sheets[i] ? wb.sheets[i].cells.get(KEY(r, c)) : undefined),
    findSheet: (name) => wb.sheets.findIndex((s) => s.name.toLowerCase() === String(name).toLowerCase()),
    rowHidden: (i, r) => { const s = wb.sheets[i]; return !!(s && (s.rowHidden[r] || fhSet(s).has(r))); },
  });

  // ================= model =================
  function newSheet(name) { return { name, cells: new Map(), colW: {}, rowH: {}, colHidden: {}, rowHidden: {}, rowUser: {}, merges: [], freeze: { r: 0, c: 0 }, defW: DEF_W, defH: DEF_H, filter: null, fh: [], charts: [], cf: [], dv: [], notes: {} }; }
  function normSheet(s) {
    const d = newSheet(s.name || 'Sheet');
    for (const k of Object.keys(d)) if (s[k] !== undefined && s[k] !== null) d[k] = s[k];
    if (!(d.cells instanceof Map)) d.cells = new Map(d.cells);
    if (s.filter === null || s.filter === undefined) d.filter = null;
    if (!d.defW) d.defW = DEF_W; if (!d.defH) d.defH = DEF_H;
    if (s.sel) d._sel = s.sel;
    return d;
  }
  function newWorkbook() { return { name: 'Buku Kerja 1', sheets: [newSheet('Sheet1')], styles: [{}], active: 0 }; }
  function rebuildStyleIdx() { styleIdx = new Map(); wb.styles.forEach((st, i) => { if (i) styleIdx.set(styleKey(st), i); }); }
  function styleKey(st) { return JSON.stringify(Object.keys(st).sort().map((k) => [k, st[k]])); }
  function cleanStyle(st) { const o = {}; for (const k of Object.keys(st)) { const v = st[k]; if (v === undefined || v === null || v === false || v === 0 || v === '') continue; if (k === 'bd' && !Object.keys(v).length) continue; if (k === 'nf' && v === 'General') continue; if (k === 'fs' && v === 11) continue; o[k] = v; } return o; }
  function internIn(w, idx, st) { st = cleanStyle(st); if (!Object.keys(st).length) return 0; const k = styleKey(st); let i = idx.get(k); if (i === undefined) { i = w.styles.length; w.styles.push(st); idx.set(k, i); } return i; }
  const intern = (st) => internIn(wb, styleIdx, st);
  const styleOf = (cell) => (cell && cell.s ? wb.styles[cell.s] || EMPTY : EMPTY);
  const S = () => wb.sheets[si];
  const getCell = (sh, r, c) => sh.cells.get(KEY(r, c));
  function putCell(sh, r, c, cell) {
    const k = KEY(r, c);
    if (!cell || ((cell.v === null || cell.v === undefined || cell.v === '') && !cell.f && !cell.s)) sh.cells.delete(k);
    else { const o = {}; if (cell.f) { o.f = cell.f; } else if (cell.v !== null && cell.v !== undefined && cell.v !== '') o.v = cell.v; if (cell.s) o.s = cell.s; sh.cells.set(k, o); }
  }
  const hasContent = (cell) => !!(cell && (cell.f || (cell.v !== null && cell.v !== undefined && cell.v !== '')));
  function fhSet(sh) { if (sh._fhsSrc !== sh.fh) { sh._fhs = new Set(sh.fh || []); sh._fhsSrc = sh.fh; } return sh._fhs; }
  function mergeMap(sh) {
    if (sh._mmSrc !== sh.merges) { const m = new Map(); for (const g of sh.merges) for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) m.set(KEY(r, c), g); sh._mm = m; sh._mmSrc = sh.merges; }
    return sh._mm;
  }
  const mergeAt = (sh, r, c) => (sh.merges.length ? mergeMap(sh).get(KEY(r, c)) : undefined);

  // ================= undo =================
  function snapshot() {
    return {
      active: si, sel: { ...sel },
      sheets: wb.sheets.map((s) => ({ ...s, cells: new Map(s.cells), colW: { ...s.colW }, rowH: { ...s.rowH }, colHidden: { ...s.colHidden }, rowHidden: { ...s.rowHidden }, rowUser: { ...s.rowUser }, merges: s.merges.map((m) => ({ ...m })), freeze: { ...s.freeze }, filter: s.filter ? JSON.parse(JSON.stringify(s.filter)) : null, fh: (s.fh || []).slice(), cf: JSON.parse(JSON.stringify(s.cf || [])), dv: JSON.parse(JSON.stringify(s.dv || [])), notes: { ...(s.notes || {}) }, charts: (s.charts || []).map((c) => (c.kind === 'img' ? { ...c, a: { ...c.a } } : JSON.parse(JSON.stringify(c)))) })),
    };
  }
  function pushUndo() {
    undoStack.push(snapshot()); redoStack.length = 0;
    const big = wb.sheets.reduce((a, s) => a + s.cells.size, 0) > 60000;
    while (undoStack.length > (big ? 15 : 100)) undoStack.shift();
  }
  function restore(snap) { selChart = null; wb.sheets = snap.sheets; si = Math.min(snap.active, wb.sheets.length - 1); sel = snap.sel; changed(true); renderTabs(); }
  function undo() { if (edit) cancelEdit(); const s = undoStack.pop(); if (!s) return toast('Tidak ada yang bisa diurungkan'); redoStack.push(snapshot()); restore(s); }
  function redo() { if (edit) cancelEdit(); const s = redoStack.pop(); if (!s) return; undoStack.push(snapshot()); restore(s); }

  /** setelah data berubah */
  function changed(structure) {
    engine.invalidate();
    if (structure) buildGeo(); else ensureGeo();
    dirty = true; scheduleSave(); requestDraw(); updateUI();
  }

  // ================= geometri =================
  const colWidth = (sh, c) => (sh.colHidden[c] ? 0 : sh.colW[c] != null ? sh.colW[c] : sh.defW || DEF_W);
  const rowHeight = (sh, r) => (sh.rowHidden[r] || fhSet(sh).has(r) ? 0 : sh.rowH[r] != null ? sh.rowH[r] : sh.defH || DEF_H);
  function buildGeo() {
    const sh = S(); const b = engine.bounds(si);
    let chR = 0; let chC = 0; for (const ch of sh.charts || []) if (ch && ch.a) { chR = Math.max(chR, ch.a.r + Math.ceil((ch.a.dy + ch.h) / 15) + 20); chC = Math.max(chC, ch.a.c + Math.ceil((ch.a.dx + ch.w) / 40) + 4); }
    const nR = Math.min(MAXR, Math.max(sh._nR || 0, b.r + 101, 1000, sh.freeze.r + 50, sel.ar + 1, chR));
    const nC = Math.min(MAXC, Math.max(sh._nC || 0, b.c + 6, 26, sh.freeze.c + 10, sel.ac + 1, chC));
    sh._nR = nR; sh._nC = nC;
    const colX = new Float64Array(nC + 1); for (let c = 0; c < nC; c++) colX[c + 1] = colX[c] + colWidth(sh, c);
    const rowY = new Float64Array(nR + 1); for (let r = 0; r < nR; r++) rowY[r + 1] = rowY[r] + rowHeight(sh, r);
    ctx.font = '12px "Segoe UI", Arial'; const hw = Math.max(40, Math.ceil(ctx.measureText(String(nR)).width) + 16);
    geo = { sh, nR, nC, colX, rowY, hw, gen: engine.gen };
    spacer.style.width = Math.ceil((hw + colX[nC]) * zoom) + 'px';
    spacer.style.height = Math.ceil((HH + rowY[nR]) * zoom) + 'px';
  }
  function ensureGeo() { if (!geo || geo.sh !== S()) buildGeo(); else { const b = engine.bounds(si); if (b.r + 20 > geo.nR || b.c + 3 > geo.nC) buildGeo(); } }
  function grow(r, c) { const sh = S(); let g = false; if (r >= geo.nR - 5) { sh._nR = Math.min(MAXR, r + 500); g = true; } if (c >= geo.nC - 2) { sh._nC = Math.min(MAXC, c + 10); g = true; } if (g) buildGeo(); }
  function idxAt(arr, n, x) { let lo = 0; let hi = n - 1; while (lo < hi) { const m = (lo + hi + 1) >> 1; if (arr[m] <= x) lo = m; else hi = m - 1; } return lo; }
  function vp() {
    const sh = S(); const fr = Math.min(sh.freeze.r, geo.nR); const fc = Math.min(sh.freeze.c, geo.nC);
    return { W: scroller.clientWidth / zoom, H: scroller.clientHeight / zoom, sx: scroller.scrollLeft / zoom, sy: scroller.scrollTop / zoom, fr, fc, fw: geo.colX[fc], fh: geo.rowY[fr] };
  }
  const xOf = (c, v) => (c < v.fc ? geo.hw + geo.colX[c] : geo.hw + geo.colX[c] - v.sx);
  const yOf = (r, v) => (r < v.fr ? HH + geo.rowY[r] : HH + geo.rowY[r] - v.sy);
  function hitAt(clientX, clientY) {
    const rect = gridWrap.getBoundingClientRect();
    const lx = (clientX - rect.left) / zoom; const ly = (clientY - rect.top) / zoom;
    const v = vp();
    let c = -1; let r = -1;
    if (lx >= geo.hw) { const cx = lx - geo.hw < v.fw ? lx - geo.hw : lx - geo.hw + v.sx; c = idxAt(geo.colX, geo.nC, cx); }
    if (ly >= HH) { const cy = ly - HH < v.fh ? ly - HH : ly - HH + v.sy; r = idxAt(geo.rowY, geo.nR, cy); }
    const zone = c < 0 && r < 0 ? 'corner' : r < 0 ? 'col' : c < 0 ? 'row' : 'cell';
    return { zone, r, c, lx, ly, v };
  }
  function cellRect(r, c, v) { // logical, sudah memperhitungkan gabungan
    v = v || vp(); const m = mergeAt(S(), r, c);
    const r1 = m ? m.r1 : r; const c1 = m ? m.c1 : c; const r2 = m ? m.r2 : r; const c2 = m ? m.c2 : c;
    const x = xOf(c1, v); const y = yOf(r1, v);
    return { x, y, w: geo.colX[Math.min(c2 + 1, geo.nC)] - geo.colX[c1], h: geo.rowY[Math.min(r2 + 1, geo.nR)] - geo.rowY[r1] };
  }

  // ================= pilihan =================
  const clampR = (r) => Math.max(0, Math.min(r, geo ? geo.nR - 1 : MAXR - 1));
  function selRange() {
    let r1 = Math.min(sel.ar, sel.er); let r2 = Math.max(sel.ar, sel.er); let c1 = Math.min(sel.ac, sel.ec); let c2 = Math.max(sel.ac, sel.ec);
    const sh = S();
    if (sh.merges.length && !(r2 - r1 > 5000)) {
      let ch = true;
      while (ch) { ch = false; for (const m of sh.merges) { if (m.r1 <= r2 && m.r2 >= r1 && m.c1 <= c2 && m.c2 >= c1) { if (m.r1 < r1) { r1 = m.r1; ch = true; } if (m.r2 > r2) { r2 = m.r2; ch = true; } if (m.c1 < c1) { c1 = m.c1; ch = true; } if (m.c2 > c2) { c2 = m.c2; ch = true; } } } }
    }
    return { r1, c1, r2, c2 };
  }
  const isFullCols = (g) => g.r1 === 0 && g.r2 >= MAXR - 1;
  const isFullRows = (g) => g.c1 === 0 && g.c2 >= MAXC - 1;
  function effRange(g) { // batasi pilihan kolom/baris penuh ke area terpakai
    const b = engine.bounds(si);
    return { r1: g.r1, c1: g.c1, r2: g.r2 >= MAXR - 1 ? Math.max(g.r1, b.r) : g.r2, c2: g.c2 >= MAXC - 1 ? Math.max(g.c1, b.c) : g.c2 };
  }
  function setActive(r, c, keepScroll) {
    const m = mergeAt(S(), r, c); if (m) { r = m.r1; c = m.c1; }
    sel = { ar: r, ac: c, er: r, ec: c };
    grow(r, c);
    if (!keepScroll) scrollIntoView(r, c);
    selChanged();
  }
  function selChanged() { requestDraw(); updateUI(); }
  function scrollIntoView(r, c) {
    const v = vp();
    r = clampR(r); c = Math.max(0, Math.min(c, geo.nC - 1));
    if (r >= v.fr) {
      const top = geo.rowY[r]; const bot = geo.rowY[r + 1];
      const viewTop = v.fh + v.sy; const viewH = v.H - HH - v.fh;
      if (top < viewTop) scroller.scrollTop = (top - v.fh) * zoom;
      else if (bot > viewTop + viewH) scroller.scrollTop = Math.max(0, (bot - v.fh - viewH)) * zoom;
    }
    if (c >= v.fc) {
      const left = geo.colX[c]; const right = geo.colX[c + 1];
      const viewL = v.fw + v.sx; const viewW = v.W - geo.hw - v.fw;
      if (left < viewL) scroller.scrollLeft = (left - v.fw) * zoom;
      else if (right > viewL + viewW) scroller.scrollLeft = Math.max(0, Math.min(right - v.fw - viewW, left - v.fw)) * zoom;
    }
  }
  function step(r, c, dr, dc) {
    const sh = S();
    let nr = r + dr; let nc = c + dc;
    while (nr >= 0 && nr < geo.nR && dr && rowHeight(sh, nr) === 0) nr += dr;
    while (nc >= 0 && nc < geo.nC && dc && colWidth(sh, nc) === 0) nc += dc;
    if (nr < 0 || nr >= MAXR) nr = r; if (nc < 0 || nc >= MAXC) nc = c;
    return [nr, nc];
  }
  function moveActive(dr, dc, extend) {
    const sh = S();
    if (extend) {
      let [r, c] = step(sel.er, sel.ec, dr, dc);
      sel.er = r; sel.ec = c; grow(r, c); scrollIntoView(r, c); selChanged(); return;
    }
    let r = sel.ar; let c = sel.ac;
    const m = mergeAt(sh, r, c);
    if (m) { if (dr > 0) r = m.r2; if (dc > 0) c = m.c2; }
    [r, c] = step(r, c, dr, dc);
    setActive(r, c);
  }
  function jumpEdge(r, c, dr, dc) {
    const sh = S(); const b = engine.bounds(si);
    const filled = (rr, cc) => hasContent(sh.cells.get(KEY(rr, cc)));
    const inb = (rr, cc) => rr >= 0 && cc >= 0 && rr < geo.nR && cc < geo.nC;
    if (!inb(r + dr, c + dc)) return [r, c];
    if (filled(r, c) && filled(r + dr, c + dc)) { while (inb(r + dr, c + dc) && filled(r + dr, c + dc)) { r += dr; c += dc; } return [r, c]; }
    r += dr; c += dc;
    while (inb(r, c) && !filled(r, c)) {
      if ((dr > 0 && r > b.r) || (dc > 0 && c > b.c)) return dr ? [geo.nR - 1, c] : [r, geo.nC - 1];
      if (!inb(r + dr, c + dc)) break;
      r += dr; c += dc;
    }
    return [r, c];
  }
  function cycleInSel(dr, dc) {
    const g = selRange();
    if (g.r1 === g.r2 && g.c1 === g.c2) return false;
    if (isFullCols(g) || isFullRows(g)) return false;
    let r = sel.ar; let c = sel.ac;
    if (dr) { r += dr; if (r > g.r2) { r = g.r1; c = c + 1 > g.c2 ? g.c1 : c + 1; } else if (r < g.r1) { r = g.r2; c = c - 1 < g.c1 ? g.c2 : c - 1; } }
    else { c += dc; if (c > g.c2) { c = g.c1; r = r + 1 > g.r2 ? g.r1 : r + 1; } else if (c < g.c1) { c = g.c2; r = r - 1 < g.r1 ? g.r2 : r - 1; } }
    sel.ar = r; sel.ac = c; scrollIntoView(r, c); selChanged();
    return true;
  }

  // ================= gambar =================
  let drawQueued = false;
  function requestDraw() { if (!drawQueued) { drawQueued = true; requestAnimationFrame(() => { drawQueued = false; draw(); }); } }
  const fontPx = (st) => (st.fs || 11) * 4 / 3;
  const fontFor = (st) => (st.i ? 'italic ' : '') + (st.b ? 'bold ' : '') + fontPx(st).toFixed(2) + 'px ' + FONT;
  let warmState = { gen: -1, si: -1, row: -1 };
  function warm(maxRow) {
    if (warmState.gen === engine.gen && warmState.si === si && warmState.row >= maxRow) return;
    const sh = S();
    if (sh._fkGen !== engine.gen) { sh._fk = [...sh.cells].filter(([, c]) => c.f).map(([k]) => k).sort((a, b) => a - b); sh._fkGen = engine.gen; }
    for (const k of sh._fk) { const r = Math.floor(k / MAXC); if (r > maxRow) break; engine.value(si, r, k - r * MAXC); }
    warmState = { gen: engine.gen, si, row: maxRow };
  }

  function draw() {
    if (!geo) return;
    if (geo.gen !== engine.gen && geo.sh === S()) ensureGeo();
    dpr = window.devicePixelRatio || 1;
    const Wc = scroller.clientWidth; const Hc = scroller.clientHeight;
    if (canvas.width !== Math.round(Wc * dpr) || canvas.height !== Math.round(Hc * dpr)) {
      canvas.width = Math.round(Wc * dpr); canvas.height = Math.round(Hc * dpr);
      canvas.style.width = Wc + 'px'; canvas.style.height = Hc + 'px';
    }
    ctx.setTransform(dpr * zoom, 0, 0, dpr * zoom, 0, 0);
    const v = vp(); const { colX, rowY, nR, nC, hw } = geo;
    ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, v.W, v.H);
    const scC0 = Math.max(v.fc, idxAt(colX, nC, v.fw + v.sx)); const scC1 = Math.max(scC0, idxAt(colX, nC, v.sx + v.W - hw));
    const scR0 = Math.max(v.fr, idxAt(rowY, nR, v.fh + v.sy)); const scR1 = Math.max(scR0, idxAt(rowY, nR, v.sy + v.H - HH));
    warm(scR1);
    const regs = [{ r0: scR0, r1: scR1, c0: scC0, c1: scC1, ox: hw - v.sx, oy: HH - v.sy, x0: hw + v.fw, y0: HH + v.fh, x1: v.W, y1: v.H, minC: v.fc }];
    if (v.fr) regs.push({ r0: 0, r1: v.fr - 1, c0: scC0, c1: scC1, ox: hw - v.sx, oy: HH, x0: hw + v.fw, y0: HH, x1: v.W, y1: HH + v.fh, minC: v.fc });
    if (v.fc) regs.push({ r0: scR0, r1: scR1, c0: 0, c1: v.fc - 1, ox: hw, oy: HH - v.sy, x0: hw, y0: HH + v.fh, x1: hw + v.fw, y1: v.H, minC: 0 });
    if (v.fr && v.fc) regs.push({ r0: 0, r1: v.fr - 1, c0: 0, c1: v.fc - 1, ox: hw, oy: HH, x0: hw, y0: HH, x1: hw + v.fw, y1: HH + v.fh, minC: 0 });
    for (const g of regs) if (g.x1 > g.x0 && g.y1 > g.y0) drawRegion(g, v);
    drawHeaders(v, scC0, scC1, scR0, scR1);
    const px = 1 / (dpr * zoom);
    ctx.fillStyle = '#9aa5b1';
    if (v.fr) ctx.fillRect(0, HH + v.fh - px, v.W, 2 * px * Math.max(1, Math.round(dpr)));
    if (v.fc) ctx.fillRect(hw + v.fw - px, 0, 2 * px * Math.max(1, Math.round(dpr)), v.H);
    drawCharts(v);
    positionImgBar(v); positionDvBtn(); positionNotePop();
    if (edit) positionEditor();
  }

  function drawRegion(g, v) {
    const sh = S(); const { colX, rowY } = geo;
    const px = 1 / (dpr * zoom); const snap = (x) => (Math.round(x / px - 0.5) + 0.5) * px;
    ctx.save(); ctx.beginPath(); ctx.rect(g.x0, g.y0, g.x1 - g.x0, g.y1 - g.y0); ctx.clip();
    const X = (c) => g.ox + colX[c]; const Y = (r) => g.oy + rowY[r];
    // garis grid
    ctx.beginPath(); ctx.strokeStyle = '#e1e4e8'; ctx.lineWidth = px;
    const yTop = Y(g.r0); const yBot = Y(g.r1 + 1); const xL = X(g.c0); const xR = X(g.c1 + 1);
    for (let c = g.c0; c <= g.c1; c++) { if (colWidth(sh, c) === 0) continue; const x = snap(X(c + 1) - px); ctx.moveTo(x, yTop); ctx.lineTo(x, yBot); }
    for (let r = g.r0; r <= g.r1; r++) { if (rowHeight(sh, r) === 0) continue; const y = snap(Y(r + 1) - px); ctx.moveTo(xL, y); ctx.lineTo(xR, y); }
    ctx.stroke();
    const mm = sh.merges.length ? mergeMap(sh) : null;
    const texts = []; const bordered = []; const merges = new Set();
    const scanC0 = Math.max(g.minC, g.c0 - 12);
    for (let r = g.r0; r <= g.r1; r++) {
      const h = rowHeight(sh, r); if (!h) continue;
      for (let c = scanC0; c <= g.c1; c++) {
        const k = KEY(r, c);
        if (mm) { const m = mm.get(k); if (m) { merges.add(m); continue; } }
        const cell = sh.cells.get(k); if (!cell) continue;
        const w = colWidth(sh, c); if (!w) continue;
        const st = styleOf(cell);
        if (c >= g.c0) {
          if (st.bg) { ctx.fillStyle = st.bg; ctx.fillRect(X(c), Y(r), w, h); }
          if (st.bd) bordered.push([r, c, st.bd]);
        }
        if (hasContent(cell)) texts.push([r, c, cell, st]);
      }
    }
    for (const m of merges) {
      const cell = sh.cells.get(KEY(m.r1, m.c1)); const st = styleOf(cell);
      const x = X(m.c1); const y = Y(m.r1); const w = colX[Math.min(m.c2 + 1, geo.nC)] - colX[m.c1]; const h = rowY[Math.min(m.r2 + 1, geo.nR)] - rowY[m.r1];
      ctx.fillStyle = st.bg || '#fff'; ctx.fillRect(x, y, w, h);
      ctx.strokeStyle = '#e1e4e8'; ctx.lineWidth = px; ctx.strokeRect(snap(x - px), snap(y - px), w, h);
      if (hasContent(cell)) texts.push([m.r1, m.c1, cell, st, { x, y, w, h }]);
      if (st.bd) bordered.push([m.r1, m.c1, st.bd, { x, y, w, h }]);
    }
    // format bersyarat: isi warna / batang data, lalu warna teks
    if (sh.cf && sh.cf.length) {
      for (const t of texts) {
        const cf = cfFor(sh, t[0], t[1]); if (!cf) continue; const mr = t[4];
        const x = mr ? mr.x : X(t[1]); const y = mr ? mr.y : Y(t[0]); const w = mr ? mr.w : colWidth(sh, t[1]); const h = mr ? mr.h : rowHeight(sh, t[0]);
        if (cf.bg) { ctx.fillStyle = cf.bg; ctx.fillRect(x, y, w - px, h - px); }
        if (cf.bar) { const bw = Math.max(2, (w - 5) * cf.bar); const gr = ctx.createLinearGradient(x, 0, x + bw, 0); gr.addColorStop(0, cf.barColor); gr.addColorStop(1, cf.barColor + '55'); ctx.fillStyle = gr; ctx.fillRect(x + 2, y + 2, bw, h - 5); }
        if (cf.fc || cf.b || cf.bg) t[3] = { ...t[3], bg: cf.bg || t[3].bg, fc: cf.fc || t[3].fc, b: cf.b || t[3].b };
      }
    }
    // gambar: di bawah teks (semi transparan, garis sel tetap tampak) lalu gambar di dalam sel
    const imgs = sh.charts && sh.charts.length ? sheetImgs(sh) : [];
    const hasUnder = imgs.length ? paintUnder(imgs, X, Y, null) : false;
    if (imgs.length) paintCellImgs(sh, imgs, g);
    // teks
    let lastFont = '';
    for (const [r, c, cell, st, mr] of texts) {
      const val = engine.value(si, r, c);
      const fm = SF.formatValue(val, st.nf);
      if (fm.t === '') continue;
      const x = mr ? mr.x : X(c); const y = mr ? mr.y : Y(r); const w = mr ? mr.w : colWidth(sh, c); const h = mr ? mr.h : rowHeight(sh, r);
      const f = fontFor(st); if (f !== lastFont) { ctx.font = f; lastFont = f; }
      let text = fm.t; const al = st.al || fm.al || 'left';
      const isNum = typeof val === 'number';
      let clipL = x; let clipR = x + w;
      if (!st.wrap) {
        text = text.replace(/\r?\n/g, ' ');
        const tw = ctx.measureText(text).width;
        if (tw > w - 6) {
          if (isNum && !mr) { text = '#'.repeat(Math.max(1, Math.floor((w - 6) / ctx.measureText('#').width))); }
          else if (!mr) {
            const free = (cc) => cc >= 0 && cc < geo.nC && !hasContent(sh.cells.get(KEY(r, cc))) && !(mm && mm.get(KEY(r, cc)));
            const need = tw + 8;
            if (al === 'left' || al === 'center') { let cc = c + 1; while (clipR - x < need && free(cc) && cc < c + 40) { const ww = colWidth(sh, cc); const nst = styleOf(sh.cells.get(KEY(r, cc))); if (!nst.bg) { ctx.fillStyle = '#fff'; ctx.fillRect(clipR - px, y, ww + px - px, h - px); if (hasUnder) paintUnder(imgs, X, Y, { x: clipR - px, y, w: ww, h: h - px }); } clipR += ww; cc++; } }
            if (al === 'right' || al === 'center') { let cc = c - 1; while (clipR - clipL < need && free(cc) && cc >= g.minC && cc > c - 40) { const ww = colWidth(sh, cc); const nst = styleOf(sh.cells.get(KEY(r, cc))); if (!nst.bg) { ctx.fillStyle = '#fff'; ctx.fillRect(clipL - ww, y, ww, h - px); if (hasUnder) paintUnder(imgs, X, Y, { x: clipL - ww, y, w: ww, h: h - px }); } clipL -= ww; cc--; } }
          }
        }
      }
      ctx.save(); ctx.beginPath(); ctx.rect(clipL, y, clipR - clipL, h); ctx.clip();
      ctx.fillStyle = fm.color || st.fc || '#1f2328';
      const fpx = fontPx(st); const lh = fpx * 1.22;
      const lines = st.wrap ? wrapLines(text, w - 7) : [text];
      const totalH = lines.length * lh;
      const va = st.va || 'bottom';
      let ty = va === 'top' ? y + 3 : va === 'middle' ? y + (h - totalH) / 2 : y + h - totalH - 3;
      if (!st.wrap && va === 'bottom' && h < 24) ty = y + (h - totalH) / 2 + 0.5;
      ctx.textBaseline = 'top';
      for (const ln of lines) {
        const lw = ctx.measureText(ln).width;
        let tx;
        if (al === 'right') tx = (mr || isNum || st.wrap ? x + w : clipR) - 4 - lw;
        else if (al === 'center') tx = x + (w - lw) / 2;
        else tx = x + 4;
        ctx.fillText(ln, tx, ty + (lh - fpx) / 2);
        if (st.u || st.s) { ctx.fillRect(tx, st.u ? ty + (lh - fpx) / 2 + fpx * 0.98 : ty + lh / 2 + 0.5, lw, Math.max(px, fpx / 16)); }
        ty += lh;
      }
      ctx.restore();
    }
    // garis tepi
    if (bordered.length) {
      ctx.strokeStyle = '#1f2328';
      for (const [r, c, bd, mr] of bordered) {
        const x = mr ? mr.x : X(c); const y = mr ? mr.y : Y(r); const w = mr ? mr.w : colWidth(sh, c); const h = mr ? mr.h : rowHeight(sh, r);
        if (!w || !h) continue;
        const line = (x1, y1, x2, y2, t) => { ctx.lineWidth = px * (t === 2 ? 2 : 1) * Math.max(1, Math.round(dpr * zoom)); ctx.beginPath(); ctx.moveTo(x1, y1); ctx.lineTo(x2, y2); ctx.stroke(); };
        if (bd.t) line(x - px, snap(y - px), x + w, snap(y - px), bd.t);
        if (bd.b) line(x - px, snap(y + h - px), x + w, snap(y + h - px), bd.b);
        if (bd.l) line(snap(x - px), y - px, snap(x - px), y + h, bd.l);
        if (bd.r) line(snap(x + w - px), y - px, snap(x + w - px), y + h, bd.r);
      }
    }
    // tombol filter
    if (sh.filter && sh.filter.r >= g.r0 && sh.filter.r <= g.r1) {
      const f = sh.filter; const y = Y(f.r); const h = rowHeight(sh, f.r);
      for (let c = Math.max(f.c1, g.c0); c <= Math.min(f.c2, g.c1); c++) {
        const w = colWidth(sh, c); if (!w) continue;
        const bx = X(c) + w - 18; const by = y + Math.max(1, (h - 16) / 2);
        const active = f.crit && f.crit[c] && f.crit[c].length;
        ctx.fillStyle = active ? '#0f766e' : '#f1f3f4'; ctx.strokeStyle = active ? '#0f766e' : '#b8c0c8'; ctx.lineWidth = px;
        roundRect(bx, by, 16, 16, 3); ctx.fill(); ctx.stroke();
        ctx.fillStyle = active ? '#fff' : '#444';
        ctx.beginPath(); ctx.moveTo(bx + 4.5, by + 6.5); ctx.lineTo(bx + 11.5, by + 6.5); ctx.lineTo(bx + 8, by + 10.5); ctx.closePath(); ctx.fill();
      }
    }
    drawNoteMarks(sh, g, X, Y);
    drawOverlays(g, v, X, Y, px);
    ctx.restore();
  }
  function roundRect(x, y, w, h, r) { ctx.beginPath(); ctx.moveTo(x + r, y); ctx.arcTo(x + w, y, x + w, y + h, r); ctx.arcTo(x + w, y + h, x, y + h, r); ctx.arcTo(x, y + h, x, y, r); ctx.arcTo(x, y, x + w, y, r); ctx.closePath(); }
  function wrapLines(text, maxW) {
    const out = [];
    for (const para of String(text).split(/\r?\n/)) {
      const words = para.split(/(\s+)/); let line = '';
      for (const w of words) {
        const test = line + w;
        if (ctx.measureText(test).width <= maxW || !line) {
          if (!line && ctx.measureText(w).width > maxW) { // kata panjang dipecah
            let part = '';
            for (const ch of w) { if (ctx.measureText(part + ch).width > maxW && part) { out.push(part); part = ''; } part += ch; }
            line = part;
          } else line = test;
        } else { out.push(line.trimEnd()); line = w.trimStart(); }
      }
      out.push(line);
    }
    return out;
  }
  function rangeRect(r1, c1, r2, c2, X, Y) {
    r2 = Math.min(r2, geo.nR - 1); c2 = Math.min(c2, geo.nC - 1);
    return { x: X(c1), y: Y(r1), w: geo.colX[c2 + 1] - geo.colX[c1], h: geo.rowY[r2 + 1] - geo.rowY[r1] };
  }
  function drawOverlays(g, v, X, Y, px) {
    const lw = Math.max(1, Math.round(dpr * zoom)) * px;
    // ref berwarna saat mengetik rumus
    if (edit && isFormula(editText())) {
      const refs = FX.refsIn(editText()); const colors = new Map(); let ci = 0;
      for (const t of refs) {
        const sh = t.sheet != null ? wb.sheets.findIndex((s) => s.name.toLowerCase() === t.sheet.toLowerCase()) : edit.si;
        if (sh !== si) continue;
        const key = t.r1 + ':' + t.c1 + ':' + t.r2 + ':' + t.c2;
        if (!colors.has(key)) colors.set(key, REF_COLORS[ci++ % REF_COLORS.length]);
        const col = colors.get(key);
        const rr = rangeRect(t.r1, t.c1, t.r2, t.c2, X, Y);
        ctx.fillStyle = col + '14'; ctx.fillRect(rr.x, rr.y, rr.w, rr.h);
        ctx.strokeStyle = col; ctx.lineWidth = 2 * lw; ctx.setLineDash(edit.pointing ? [4 * lw, 2 * lw] : []); ctx.strokeRect(rr.x, rr.y, rr.w - px, rr.h - px); ctx.setLineDash([]);
      }
    }
    // pilihan
    const sr = selRange();
    const rr = rangeRect(sr.r1, sr.c1, sr.r2, sr.c2, X, Y);
    const ac = cellRect(sel.ar, sel.ac, v);
    const acX = X(mergeAt(S(), sel.ar, sel.ac) ? mergeAt(S(), sel.ar, sel.ac).c1 : sel.ac); const acY = Y(mergeAt(S(), sel.ar, sel.ac) ? mergeAt(S(), sel.ar, sel.ac).r1 : sel.ar);
    if (!(edit && edit.si === si && edit.pointing)) {
      ctx.fillStyle = 'rgba(15,118,110,0.10)';
      ctx.beginPath(); ctx.rect(rr.x, rr.y, rr.w, rr.h); ctx.rect(acX, acY, ac.w, ac.h); ctx.fill('evenodd');
      ctx.strokeStyle = '#0f766e'; ctx.lineWidth = 2 * lw;
      ctx.strokeRect(rr.x - px * 0.5, rr.y - px * 0.5, rr.w, rr.h);
      if (!edit && !isFullCols(sr) && !isFullRows(sr)) { ctx.fillStyle = '#fff'; ctx.fillRect(rr.x + rr.w - 5, rr.y + rr.h - 5, 9, 9); ctx.fillStyle = '#0f766e'; ctx.fillRect(rr.x + rr.w - 4, rr.y + rr.h - 4, 7, 7); }
    }
    // pratinjau isi seret
    if (fillPreview) {
      const f = fillPreview; const fr = rangeRect(f.r1, f.c1, f.r2, f.c2, X, Y);
      ctx.strokeStyle = '#555'; ctx.setLineDash([4, 3]); ctx.lineWidth = lw; ctx.strokeRect(fr.x, fr.y, fr.w, fr.h); ctx.setLineDash([]);
    }
    // area salin
    if (clip && clip.si === si && !clip.used) {
      const cr = rangeRect(clip.r1, clip.c1, clip.r2, clip.c2, X, Y);
      ctx.strokeStyle = '#0f766e'; ctx.setLineDash([5 * lw, 3 * lw]); ctx.lineWidth = 2 * lw; ctx.strokeRect(cr.x, cr.y, cr.w, cr.h); ctx.setLineDash([]);
    }
  }
  function drawHeaders(v, scC0, scC1, scR0, scR1) {
    const sh = S(); const { colX, rowY, hw } = geo; const px = 1 / (dpr * zoom);
    const sr = selRange(); const fullC = isFullCols(sr); const fullR = isFullRows(sr);
    ctx.font = '12px "Segoe UI", Arial, sans-serif'; ctx.textBaseline = 'middle'; ctx.textAlign = 'center';
    // kolom
    ctx.fillStyle = '#f8f9fa'; ctx.fillRect(0, 0, v.W, HH);
    const colRanges = []; if (v.fc) colRanges.push([0, v.fc - 1, hw, hw, hw + v.fw]); colRanges.push([scC0, scC1, hw - v.sx, hw + v.fw, v.W]);
    for (const [c0, c1, ox, x0, x1] of colRanges) {
      ctx.save(); ctx.beginPath(); ctx.rect(x0, 0, x1 - x0, HH); ctx.clip();
      for (let c = c0; c <= c1; c++) {
        const w = colWidth(sh, c); if (!w) continue; const x = ox + colX[c];
        const inSel = c >= sr.c1 && c <= sr.c2;
        if (inSel) { ctx.fillStyle = fullR || fullC ? '#b7ddd8' : '#d7ece9'; ctx.fillRect(x, 0, w, HH); ctx.fillStyle = '#0f766e'; ctx.fillRect(x, HH - 2, w, 2); }
        ctx.fillStyle = inSel ? '#0b5f58' : '#5f6368'; ctx.font = (inSel ? '600 ' : '') + '12px "Segoe UI", Arial, sans-serif';
        if (w > 12) ctx.fillText(FX.colName(c), x + w / 2, HH / 2 + 0.5);
        ctx.fillStyle = '#d5d9de'; ctx.fillRect(x + w - px, 0, px, HH);
      }
      ctx.restore();
    }
    // baris
    ctx.fillStyle = '#f8f9fa'; ctx.fillRect(0, HH, hw, v.H - HH);
    const rowRanges = []; if (v.fr) rowRanges.push([0, v.fr - 1, HH, HH, HH + v.fh]); rowRanges.push([scR0, scR1, HH - v.sy, HH + v.fh, v.H]);
    for (const [r0, r1, oy, y0, y1] of rowRanges) {
      ctx.save(); ctx.beginPath(); ctx.rect(0, y0, hw, y1 - y0); ctx.clip();
      for (let r = r0; r <= r1; r++) {
        const h = rowHeight(sh, r); if (!h) continue; const y = oy + rowY[r];
        const inSel = r >= sr.r1 && r <= sr.r2;
        if (inSel) { ctx.fillStyle = fullC || fullR ? '#b7ddd8' : '#d7ece9'; ctx.fillRect(0, y, hw, h); ctx.fillStyle = '#0f766e'; ctx.fillRect(hw - 2, y, 2, h); }
        ctx.fillStyle = inSel ? '#0b5f58' : (fhSet(sh).size && sh.filter && r > sh.filter.r && r <= sh.filter.r2 ? '#1a56db' : '#5f6368'); ctx.font = (inSel ? '600 ' : '') + '12px "Segoe UI", Arial, sans-serif';
        if (h > 10) ctx.fillText(String(r + 1), hw / 2, y + h / 2 + 0.5);
        ctx.fillStyle = '#d5d9de'; ctx.fillRect(0, y + h - px, hw, px);
      }
      ctx.restore();
    }
    ctx.fillStyle = '#eceff1'; ctx.fillRect(0, 0, hw, HH);
    ctx.fillStyle = '#b0b8c0'; ctx.beginPath(); ctx.moveTo(hw - 4, HH - 4); ctx.lineTo(hw - 4, HH - 12); ctx.lineTo(hw - 12, HH - 4); ctx.closePath(); ctx.fill();
    ctx.fillStyle = '#c8cdd2'; ctx.fillRect(0, HH - px, v.W, px); ctx.fillRect(hw - px, 0, px, v.H);
    ctx.textAlign = 'start';
  }

  // ================= nilai sel / input =================
  const isFormula = (t) => typeof t === 'string' && t.length > 1 && t[0] === '=';
  function rawText(cell) {
    if (!cell) return '';
    if (cell.f) return cell.f;
    const v = cell.v; const st = styleOf(cell);
    if (v === null || v === undefined) return '';
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    if (typeof v === 'number') {
      if (st.nf && SF.isDateCode(st.nf)) { const hasT = v % 1 !== 0; const hasD = v >= 1; return SF.formatValue(v, hasD ? (hasT ? 'dd/mm/yyyy hh:mm:ss' : 'dd/mm/yyyy') : 'hh:mm:ss').t; }
      if (st.nf && /%/.test(st.nf.replace(/"[^"]*"/g, ''))) return String(+(v * 100).toPrecision(12)).replace('.', ',') + '%';
      return String(+v.toPrecision(15)).replace('.', ',');
    }
    const s = String(v);
    if (s && (s[0] === '=' || typeof SF.parseInput(s).v !== 'string')) return "'" + s;
    return s;
  }
  function tidyFormula(text) {
    let f = text;
    // tutup kurung yang lupa
    let depth = 0; let q = false;
    for (const ch of f) { if (ch === '"') q = !q; else if (!q) { if (ch === '(') depth++; else if (ch === ')') depth--; } }
    if (q) f += '"';
    while (depth-- > 0) f += ')';
    f = FX.normalizeFormula(f);
    try {
      const toks = FX.tokenize(f.slice(1)); let out = ''; let pos = 0; const src = f.slice(1);
      for (const t of toks) { if (t.t === 'fn' || (t.t === 'bool')) { out += src.slice(pos, t.s) + src.slice(t.s, t.e).toUpperCase(); pos = t.e; } else if (t.t === 'ref') { const raw = src.slice(t.s, t.e); const bang = raw.lastIndexOf('!') + 1; out += src.slice(pos, t.s) + raw.slice(0, bang) + raw.slice(bang).toUpperCase(); pos = t.e; } }
      f = '=' + out + src.slice(pos);
    } catch (e) { /* biarkan */ }
    return f;
  }
  /** isi sel dari teks ketikan. return cell baru */
  function inputToCell(sh, r, c, text) {
    const old = getCell(sh, r, c); let s = old ? old.s || 0 : 0;
    if (text === '' || text === null || text === undefined) return s ? { s } : null;
    if (isFormula(text)) return { f: tidyFormula(text), s };
    const st = wb.styles[s] || EMPTY;
    if (st.nf === '@') return { v: String(text), s };
    const p = SF.parseInput(text);
    if (p.nf && (!st.nf || st.nf === 'General' || (SF.isDateCode(p.nf) !== SF.isDateCode(st.nf)))) s = intern({ ...st, nf: p.nf });
    return { v: p.v, s };
  }
  function setInput(sheetIdx, r, c, text) {
    const sh = wb.sheets[sheetIdx];
    putCell(sh, r, c, inputToCell(sh, r, c, text));
    const st = styleOf(getCell(sh, r, c));
    if (st.wrap || (st.fs && st.fs > 11) || String(text).includes('\n')) autoFitRows(sh, [r]);
  }

  // ================= penyunting =================
  const editText = () => (edit ? edit.text : '');
  function startEdit(initial, mode, src) {
    const sh = S(); const m = mergeAt(sh, sel.ar, sel.ac);
    const r = m ? m.r1 : sel.ar; const c = m ? m.c1 : sel.ac;
    const cell = getCell(sh, r, c);
    edit = { si, r, c, mode: mode || 'enter', orig: rawText(cell), text: initial != null ? initial : rawText(cell), src: src || 'cell', pointing: false, pointRef: null, acIdx: 0 };
    const st = styleOf(cell);
    editor.className = 'editor on' + (st.wrap ? ' wrap' : '');
    editor.style.fontFamily = FONT;
    editor.style.fontWeight = st.b ? '700' : '400'; editor.style.fontStyle = st.i ? 'italic' : 'normal';
    editor.style.color = st.fc || '#1f2328'; editor.style.background = st.bg || '#fff';
    editor.style.textAlign = st.al === 'center' ? 'center' : st.al === 'right' ? 'right' : 'left';
    editor.value = edit.text; fInput.value = edit.text;
    positionEditor();
    if (edit.src === 'cell') { editor.focus({ preventScroll: true }); const n = editor.value.length; editor.setSelectionRange(n, n); }
    onEditInput();
    requestDraw();
  }
  function positionEditor() {
    if (!edit) return;
    if (edit.si !== si) { editor.style.left = '-9999px'; return; }
    const v = vp(); const rc = cellRect(edit.r, edit.c, v);
    const st = styleOf(getCell(S(), edit.r, edit.c));
    const fpx = fontPx(st);
    editor.style.fontSize = (fpx * zoom) + 'px';
    const x = Math.max(rc.x, geo.hw); const y = Math.max(rc.y, HH);
    ctx.font = fontFor(st);
    const lines = edit.text.split('\n');
    let tw = 0; if (!st.wrap) for (const ln of lines) tw = Math.max(tw, ctx.measureText(ln).width);
    const maxW = v.W - x - 4;
    const w = st.wrap ? rc.w : Math.min(Math.max(rc.w, tw + 20), Math.max(rc.w, maxW));
    ctx.font = fontFor(st);
    const nLines = st.wrap ? wrapLines(edit.text, w - 8).length : lines.length;
    const h = Math.max(rc.h, nLines * fpx * 1.25 + 6);
    editor.style.left = (x * zoom - 1) + 'px'; editor.style.top = (y * zoom - 1) + 'px';
    editor.style.width = (w * zoom + 2) + 'px'; editor.style.height = (Math.min(h, v.H - y - 2) * zoom + 2) + 'px';
    editor.style.overflow = h > v.H - y - 2 ? 'auto' : 'hidden';
  }
  function setEditText(t, from) {
    edit.text = t;
    if (from !== 'cell') editor.value = t;
    if (from !== 'bar') fInput.value = t;
    onEditInput();
  }
  function onEditInput() {
    positionEditor(); autoSizeBar(); updateAC(); updateHint(); requestDraw();
  }
  function commitEdit(dr, dc) {
    if (!edit) return;
    if (edit.text !== edit.orig && !dvAllows(edit.si, edit.r, edit.c, edit.text)) { toast(L('Isian tidak ada di daftar pilihan sel ini. Pilih dari tombol ▾ atau Esc untuk batal.', 'That entry is not in the dropdown list for this cell. Pick from the ▾ button or press Esc to cancel.'), 4000); return; }
    const e = edit; edit = null;
    hideEditor();
    if (e.text !== e.orig) {
      pushUndo();
      setInput(e.si, e.r, e.c, e.text);
      if (si !== e.si) { switchSheet(e.si, true); }
      changed();
    } else if (si !== e.si) switchSheet(e.si, true);
    if (dr || dc) { if (!cycleInSel(dr, dc)) moveActive(dr, dc); }
    else selChanged();
  }
  function cancelEdit() {
    if (!edit) return;
    const e = edit; edit = null; hideEditor();
    if (si !== e.si) switchSheet(e.si, true);
    selChanged();
  }
  function hideEditor() {
    editor.className = 'editor'; editor.value = ''; editor.style.left = '-9999px';
    acBox.hidden = true; hintBox.hidden = true; fInput.classList.remove('tall');
    autoSizeBar();
    if (document.activeElement === fInput) focusGrid();
  }
  function focusGrid() { if (!isTouch) editor.focus({ preventScroll: true }); }
  function activeInput() { return edit && edit.src === 'bar' ? fInput : editor; }
  function autoSizeBar() { fInput.style.height = '28px'; if (fInput.scrollHeight > 30) { fInput.style.height = Math.min(120, fInput.scrollHeight) + 'px'; fInput.classList.add('tall'); } else fInput.classList.remove('tall'); }

  // --- saran fungsi ---
  const FN_NAMES = FX.fnNames();
  function acState() {
    if (!edit || !isFormula(edit.text)) return null;
    const el = activeInput(); const pos = el.selectionStart;
    const before = edit.text.slice(0, pos);
    let q = 0; for (const ch of before) if (ch === '"') q++;
    if (q % 2) return null;
    const m = before.match(/(^|[=(,;+\-*/^&<>\s:])([A-Za-z][A-Za-z0-9.]*)$/);
    if (!m) return null;
    const part = m[2].toUpperCase();
    const list = FN_NAMES.filter((n) => n.startsWith(part));
    list.sort((a, b) => (HLP()[b] ? 1 : 0) - (HLP()[a] ? 1 : 0) || a.length - b.length || a.localeCompare(b));
    if (!list.length || (list.length === 1 && list[0] === part && /\($/.test(edit.text.slice(pos, pos + 1)))) return null;
    return { start: pos - m[2].length, end: pos, list: list.slice(0, 12) };
  }
  function updateAC() {
    const s = acState();
    if (!s) { acBox.hidden = true; return; }
    if (edit.acIdx >= s.list.length) edit.acIdx = 0;
    acBox.innerHTML = s.list.map((n, i) => '<div data-i="' + i + '" class="' + (i === edit.acIdx ? 'on' : '') + '"><b>' + n + '</b><span>' + (HLP()[n] ? esc(HLP()[n][1]) : '') + '</span></div>').join('');
    placeFloat(acBox, true);
    acBox.hidden = false;
    acBox._s = s;
  }
  function acceptAC(i) {
    const s = acBox._s; if (!s) return;
    const name = s.list[i == null ? edit.acIdx : i];
    const t = edit.text; const after = t.slice(s.end);
    const ins = name + (after.startsWith('(') ? '' : '(');
    const nt = t.slice(0, s.start) + ins + after;
    const el = activeInput();
    setEditText(nt, null);
    const p = s.start + ins.length + (after.startsWith('(') ? 1 : 0);
    el.focus({ preventScroll: true }); el.setSelectionRange(p, p);
    acBox.hidden = true; updateHint();
  }
  acBox.addEventListener('mousedown', (e) => { e.preventDefault(); const d = e.target.closest('[data-i]'); if (d) acceptAC(+d.dataset.i); });
  function placeFloat(el, below) {
    const wr = gridWrap.getBoundingClientRect();
    let x; let y;
    if (edit && edit.src === 'bar') { const r = fInput.getBoundingClientRect(); x = r.left - wr.left; y = r.bottom - wr.top + 2; }
    else { const r = editor.getBoundingClientRect(); x = r.left - wr.left; y = (below ? r.bottom : r.bottom) - wr.top + 2; }
    el.style.left = Math.max(4, Math.min(x, wr.width - 290)) + 'px'; el.style.top = Math.max(0, y) + 'px';
  }
  function updateHint() {
    if (!edit || !isFormula(edit.text) || !acBox.hidden) { hintBox.hidden = true; return; }
    const pos = activeInput().selectionStart; const before = edit.text.slice(1, pos);
    // cari fungsi terdalam yang terbuka
    const stack = []; let q = false; let name = '';
    for (let i = 0; i < before.length; i++) {
      const ch = before[i];
      if (ch === '"') { q = !q; continue; } if (q) continue;
      if (ch === '(') { const m = before.slice(0, i).match(/([A-Za-z][A-Za-z0-9.]*)\s*$/); stack.push({ name: m ? m[1].toUpperCase() : '', arg: 0 }); }
      else if (ch === ')') stack.pop();
      else if ((ch === ',' || ch === ';') && stack.length) stack[stack.length - 1].arg++;
    }
    const top = stack[stack.length - 1];
    if (!top || !top.name || !FX.FN[top.name]) { hintBox.hidden = true; return; }
    name = top.name; const h = HLP()[name];
    const args = h ? h[0].split(/,\s*/) : ['…'];
    const argIdx = Math.min(top.arg, args.length - 1 + (args[args.length - 1] === '…' ? 0 : 0));
    let ai = top.arg; if (ai >= args.length) { const rep = args.findIndex((a) => a === '…'); ai = rep > 0 ? rep - 1 : args.length - 1; }
    hintBox.innerHTML = '<code>' + name + '(' + args.map((a, i) => (i === ai ? '<span class="cur">' + esc(a) + '</span>' : esc(a))).join(', ') + ')</code>' + (h ? '<small>' + esc(h[1]) + '</small>' : '');
    void argIdx;
    placeFloat(hintBox, true); hintBox.hidden = false;
  }

  // --- mode tunjuk (klik sel saat mengetik rumus) ---
  function canPoint() {
    if (!edit || !isFormula(edit.text)) return false;
    const el = activeInput(); const pos = el.selectionStart;
    if (edit.pointRef && edit.pointRef.end === pos) return true;
    const before = edit.text.slice(0, pos).replace(/\s+$/, '');
    return /[=(,;+\-*/^&<>:]$/.test(before);
  }
  function pointTo(r1, c1, r2, c2, kind) {
    const el = activeInput(); const pos = el.selectionStart;
    let start = pos; let end = el.selectionEnd;
    if (edit.pointRef && edit.pointRef.end === pos) { start = edit.pointRef.start; end = pos; }
    let ref = kind === 'col' ? FX.colName(Math.min(c1, c2)) + ':' + FX.colName(Math.max(c1, c2))
      : kind === 'row' ? (Math.min(r1, r2) + 1) + ':' + (Math.max(r1, r2) + 1)
        : FX.rangeAddr(Math.min(r1, r2), Math.min(c1, c2), Math.max(r1, r2), Math.max(c1, c2));
    if (si !== edit.si) ref = FX.quoteSheet(S().name) + '!' + ref;
    const t = edit.text.slice(0, start) + ref + edit.text.slice(end);
    edit.pointRef = { start, end: start + ref.length };
    edit.pointing = true;
    setEditText(t, null);
    el.focus({ preventScroll: true }); el.setSelectionRange(edit.pointRef.end, edit.pointRef.end);
  }

  // ================= operasi rentang =================
  function eachCellIn(g, fn, includeEmpty) {
    const sh = S(); const e = effRange(g);
    const area = (e.r2 - e.r1 + 1) * (e.c2 - e.c1 + 1);
    if (!includeEmpty || area > 400000) {
      for (const [k, cell] of [...sh.cells]) { const r = Math.floor(k / MAXC); const c = k - r * MAXC; if (r >= e.r1 && r <= e.r2 && c >= e.c1 && c <= e.c2) fn(r, c, cell); }
      return;
    }
    for (let r = e.r1; r <= e.r2; r++) for (let c = e.c1; c <= e.c2; c++) fn(r, c, getCell(sh, r, c));
  }
  function applyStyle(mut) {
    if (edit) commitEdit();
    pushUndo();
    const sh = S(); const g = selRange(); const rows = new Set();
    eachCellIn(g, (r, c, cell) => {
      const st = { ...styleOf(cell) }; mut(st, r, c);
      const s = intern(st);
      if ((cell ? cell.s || 0 : 0) === s) return;
      putCell(sh, r, c, { ...(cell || {}), s }); rows.add(r);
    }, true);
    return rows;
  }
  function activeStyle() { return styleOf(getCell(S(), sel.ar, sel.ac)); }
  function toggleStyle(k) { const on = !activeStyle()[k]; applyStyle((st) => { if (on) st[k] = 1; else delete st[k]; }); changed(); }
  function setNumFmt(nf) { applyStyle((st) => { if (!nf || nf === 'General') delete st.nf; else st.nf = nf; }); changed(); }
  function changeDecimals(d) {
    const sample = engine.value(si, sel.ar, sel.ac);
    const base = activeStyle().nf || 'General';
    const nf = SF.adjustDecimals(base, d, typeof sample === 'number' ? sample : 0);
    setNumFmt(nf);
  }
  function setAlign(al) { const cur = activeStyle().al; applyStyle((st) => { if (cur === al) delete st.al; else st.al = al; }); changed(); }
  function setFontSize(n) { const rows = applyStyle((st) => { st.fs = n; }); autoFitRows(S(), [...rows]); changed(true); }
  function setColor(k, col) { applyStyle((st) => { if (col) st[k] = col; else delete st[k]; }); changed(); if (col) { lastColors[k] = col; try { localStorage.setItem('amjsheet.colors', JSON.stringify(lastColors)); } catch (e) { /* abaikan */ } } updateColorBars(); }
  const lastColors = { fc: '#d93025', bg: '#fff2cc' };
  try { Object.assign(lastColors, JSON.parse(localStorage.getItem('amjsheet.colors') || '{}')); } catch (e) { /* abaikan */ }
  function setBorders(kind) {
    const g = selRange(); const e = effRange(g);
    applyStyle((st, r, c) => {
      const bd = { ...(st.bd || {}) };
      if (kind === 'none') { delete st.bd; return; }
      if (kind === 'all') { bd.t = bd.b = bd.l = bd.r = 1; }
      if (kind === 'outer' || kind === 'thick') { const w = kind === 'thick' ? 2 : 1; if (r === e.r1) bd.t = w; if (r === e.r2) bd.b = w; if (c === e.c1) bd.l = w; if (c === e.c2) bd.r = w; }
      if (kind === 'bottom' && r === e.r2) bd.b = 1;
      if (kind === 'top' && r === e.r1) bd.t = 1;
      if (kind === 'doubleBottom' && r === e.r2) bd.b = 2;
      st.bd = bd;
    });
    changed();
  }
  function toggleWrap() { const on = !activeStyle().wrap; const rows = applyStyle((st) => { if (on) st.wrap = 1; else delete st.wrap; }); autoFitRows(S(), [...rows]); changed(true); }
  function clearRange(what) {
    if (edit) cancelEdit();
    pushUndo(); const sh = S(); const g = selRange();
    eachCellIn(g, (r, c, cell) => {
      if (!cell) return;
      if (what === 'format') putCell(sh, r, c, { ...cell, s: 0 });
      else if (what === 'all') sh.cells.delete(KEY(r, c));
      else putCell(sh, r, c, { s: cell.s });
    });
    if (what !== 'contents') sh.merges = sh.merges.filter((m) => !(m.r1 >= g.r1 && m.r2 <= g.r2 && m.c1 >= g.c1 && m.c2 <= g.c2));
    if (what !== 'format') removeCellImgs(sh, g);
    changed(what !== 'contents');
  }
  function toggleMerge() {
    if (edit) commitEdit();
    const sh = S(); const g = selRange();
    const inside = sh.merges.filter((m) => m.r1 >= g.r1 && m.r2 <= g.r2 && m.c1 >= g.c1 && m.c2 <= g.c2);
    if (inside.length) { pushUndo(); sh.merges = sh.merges.filter((m) => !inside.includes(m)); changed(true); toast('Gabungan sel dilepas'); return; }
    if (g.r1 === g.r2 && g.c1 === g.c2) return toast('Pilih beberapa sel dulu untuk digabung');
    if (isFullCols(g) || isFullRows(g)) return toast('Tidak bisa menggabung satu kolom/baris penuh');
    let filled = 0; eachCellIn(g, (r, c, cell) => { if (hasContent(cell) && !(r === g.r1 && c === g.c1)) filled++; });
    const go = () => {
      pushUndo();
      eachCellIn(g, (r, c, cell) => { if (cell && !(r === g.r1 && c === g.c1)) putCell(sh, r, c, { s: cell.s }); });
      sh.merges = sh.merges.filter((m) => !(m.r1 <= g.r2 && m.r2 >= g.r1 && m.c1 <= g.c2 && m.c2 >= g.c1)).concat([{ ...g }]);
      const st = styleOf(getCell(sh, g.r1, g.c1));
      if (!st.al) putCell(sh, g.r1, g.c1, { ...(getCell(sh, g.r1, g.c1) || {}), s: intern({ ...st, al: 'center' }) });
      sel = { ar: g.r1, ac: g.c1, er: g.r2, ec: g.c2 };
      changed(true);
    };
    if (filled) confirmBox('Gabung sel', 'Hanya isi sel kiri-atas yang dipertahankan. Isi ' + filled + ' sel lainnya akan dihapus.', 'Gabung', go); else go();
  }

  function autoFitRows(sh, rows) {
    for (const r of rows) {
      if (sh.rowUser[r]) continue;
      let need = 0;
      for (const [k, cell] of sh.cells) {
        const rr = Math.floor(k / MAXC); if (rr !== r) continue;
        const c = k - rr * MAXC; const st = styleOf(cell);
        const fpx = fontPx(st);
        let lines = 1;
        if (hasContent(cell) && (st.wrap || String(cell.v || '').includes('\n'))) {
          ctx.font = fontFor(st);
          const t = SF.formatValue(engine.value(wb.sheets.indexOf(sh), r, c), st.nf).t;
          lines = st.wrap ? wrapLines(t, colWidth(sh, c) - 7).length : t.split('\n').length;
        }
        need = Math.max(need, Math.ceil(lines * fpx * 1.22 + 6));
      }
      if (need > (sh.defH || DEF_H)) sh.rowH[r] = need; else delete sh.rowH[r];
    }
  }

  // --- struktur: sisip/hapus baris & kolom ---
  function shiftStructure(sheetIdx, axis, at, delta) {
    const sh = wb.sheets[sheetIdx];
    const cells = new Map();
    for (const [k, cell] of sh.cells) {
      let r = Math.floor(k / MAXC); let c = k - r * MAXC;
      let p = axis === 'r' ? r : c;
      if (delta < 0 && p >= at && p < at - delta) continue;
      if (p >= at) p += delta;
      if (p < 0 || p >= (axis === 'r' ? MAXR : MAXC)) continue;
      if (axis === 'r') r = p; else c = p;
      cells.set(KEY(r, c), cell);
    }
    sh.cells = cells;
    for (const s2 of wb.sheets) {
      for (const [k, cell] of s2.cells) {
        if (!cell.f) continue;
        const nf = FX.structuralFormula(cell.f, s2.name, sh.name, axis, at, delta);
        if (nf !== cell.f) s2.cells.set(k, { ...cell, f: nf });
      }
    }
    const shiftObj = (o) => { const n = {}; for (const [k, v] of Object.entries(o)) { let p = +k; if (delta < 0 && p >= at && p < at - delta) continue; if (p >= at) p += delta; n[p] = v; } return n; };
    if (axis === 'r') { sh.rowH = shiftObj(sh.rowH); sh.rowHidden = shiftObj(sh.rowHidden); sh.rowUser = shiftObj(sh.rowUser); }
    else { sh.colW = shiftObj(sh.colW); sh.colHidden = shiftObj(sh.colHidden); }
    const adj = (a, b) => { // rentang [a,b] → baru atau null
      if (delta > 0) { if (a >= at) a += delta; if (b >= at) b += delta; return [a, b]; }
      const n = -delta; const end = at + n - 1;
      if (a >= at && b <= end) return null;
      if (a > end) a -= n; else if (a >= at) a = at;
      if (b > end) b -= n; else if (b >= at) b = at - 1;
      return b < a ? null : [a, b];
    };
    sh.merges = sh.merges.map((m) => { const k1 = axis === 'r' ? 'r1' : 'c1'; const k2 = axis === 'r' ? 'r2' : 'c2'; const x = adj(m[k1], m[k2]); if (!x) return null; const o = { ...m }; o[k1] = x[0]; o[k2] = x[1]; return o.r1 === o.r2 && o.c1 === o.c2 ? null : o; }).filter(Boolean);
    const fk = axis === 'r' ? 'r' : 'c';
    if (sh.freeze[fk] > at) sh.freeze[fk] = Math.max(at, sh.freeze[fk] + delta);
    if (sh.filter) {
      const f = sh.filter;
      if (axis === 'r') { const x = adj(f.r, f.r2); if (!x) { sh.filter = null; sh.fh = []; } else { f.r = x[0]; f.r2 = x[1]; sh.fh = (sh.fh || []).map((r) => (delta < 0 && r >= at && r < at - delta ? -1 : r >= at ? r + delta : r)).filter((r) => r >= 0); } }
      else { const x = adj(f.c1, f.c2); if (!x) { sh.filter = null; sh.fh = []; } else { const crit = {}; for (const [k, v] of Object.entries(f.crit || {})) { let p = +k; if (delta < 0 && p >= at && p < at - delta) continue; if (p >= at) p += delta; crit[p] = v; } f.c1 = x[0]; f.c2 = x[1]; f.crit = crit; } }
    }
    if (sh.charts && sh.charts.length) {
      const k = axis === 'r' ? 'r' : 'c'; const dk = axis === 'r' ? 'dy' : 'dx';
      sh.charts = sh.charts.map((ch) => { const a = { ...ch.a }; let p = a[k]; if (delta > 0) { if (p >= at) p += delta; } else if (p >= at && p < at - delta) { p = at; a[dk] = 0; } else if (p >= at) p += delta; a[k] = Math.max(0, p); return { ...ch, a }; });
    }
    for (const s2 of wb.sheets) if (s2.charts && s2.charts.length) s2.charts = s2.charts.map((ch) => mapChartRefs(ch, viaFormula((f) => FX.structuralFormula(f, s2.name, sh.name, axis, at, delta))));
    shiftRules(sh, axis, at, delta);
    mapDvRefs(viaFormula((f) => FX.structuralFormula(f, '', sh.name, axis, at, delta)));
    sh._nR = 0; sh._nC = 0;
  }
  function insertRows(below) {
    if (edit) commitEdit();
    const g = selRange(); const n = isFullCols(g) ? 1 : Math.min(1000, g.r2 - g.r1 + 1);
    pushUndo(); shiftStructure(si, 'r', below ? g.r2 + 1 : g.r1, n);
    if (below) sel = { ar: g.r2 + 1, ac: sel.ac, er: g.r2 + n, ec: sel.ec };
    changed(true); toast(n + ' baris disisipkan');
  }
  function insertCols(right) {
    if (edit) commitEdit();
    const g = selRange(); const n = isFullRows(g) ? 1 : Math.min(200, g.c2 - g.c1 + 1);
    pushUndo(); shiftStructure(si, 'c', right ? g.c2 + 1 : g.c1, n);
    if (right) sel = { ar: sel.ar, ac: g.c2 + 1, er: sel.er, ec: g.c2 + n };
    changed(true); toast(n + ' kolom disisipkan');
  }
  function deleteRows() {
    if (edit) cancelEdit();
    const g = effRange(selRange()); const n = g.r2 - g.r1 + 1;
    pushUndo(); shiftStructure(si, 'r', g.r1, -n); setActive(g.r1, sel.ac); changed(true); toast(n + ' baris dihapus');
  }
  function deleteCols() {
    if (edit) cancelEdit();
    const g = effRange(selRange()); const n = g.c2 - g.c1 + 1;
    pushUndo(); shiftStructure(si, 'c', g.c1, -n); setActive(sel.ar, g.c1); changed(true); toast(n + ' kolom dihapus');
  }
  function hideRowsCols(axis, hide) {
    const g = effRange(selRange()); pushUndo(); const sh = S();
    if (axis === 'r') { for (let r = g.r1; r <= g.r2; r++) { if (hide) sh.rowHidden[r] = 1; else delete sh.rowHidden[r]; } }
    else { for (let c = g.c1; c <= g.c2; c++) { if (hide) sh.colHidden[c] = 1; else delete sh.colHidden[c]; } }
    if (!hide && axis === 'r' && g.r1 > 0) delete sh.rowHidden[g.r1 - 1];
    changed(true);
  }

  // --- wilayah data ---
  function currentRegion(r, c) {
    const sh = S(); const b = engine.bounds(si);
    const has = (rr, cc) => rr >= 0 && cc >= 0 && hasContent(sh.cells.get(KEY(rr, cc)));
    let r1 = r; let r2 = r; let c1 = c; let c2 = c; let ch = true; let guard = 0;
    const rowHas = (rr, a, z) => { for (let cc = Math.max(0, a); cc <= z; cc++) if (has(rr, cc)) return true; return false; };
    const colHas = (cc, a, z) => { for (let rr = Math.max(0, a); rr <= z; rr++) if (has(rr, cc)) return true; return false; };
    while (ch && guard++ < 200000) {
      ch = false;
      if (r1 > 0 && rowHas(r1 - 1, c1 - 1, c2 + 1)) { r1--; ch = true; }
      if (r2 + 1 <= b.r && rowHas(r2 + 1, c1 - 1, c2 + 1)) { r2++; ch = true; }
      if (c1 > 0 && colHas(c1 - 1, r1 - 1, r2 + 1)) { c1--; ch = true; }
      if (c2 + 1 <= b.c && colHas(c2 + 1, r1 - 1, r2 + 1)) { c2++; ch = true; }
    }
    return { r1, c1, r2, c2 };
  }
  function looksLikeHeader(g, keyCol) {
    const sh = S();
    if (g.r2 <= g.r1) return false;
    let allText = true; let styled = false;
    for (let c = g.c1; c <= g.c2; c++) { const cell = getCell(sh, g.r1, c); const v = engine.value(si, g.r1, c); if (v !== null && typeof v !== 'string') allText = false; const st = styleOf(cell); if (st.b || st.bg) styled = true; }
    if (!allText) return false;
    if (styled) return true;
    for (let r = g.r1 + 1; r <= Math.min(g.r2, g.r1 + 30); r++) if (typeof engine.value(si, r, keyCol) === 'number') return true;
    return false;
  }

  // --- urut ---
  function sortRows(r1, r2, c1, c2, keyCol, asc) {
    const sh = S(); const rows = [];
    for (let r = r1; r <= r2; r++) { const cells = []; for (let c = c1; c <= c2; c++) cells.push(getCell(sh, r, c)); rows.push({ r, cells, key: engine.value(si, r, keyCol) }); }
    const coll = new Intl.Collator('id', { sensitivity: 'base', numeric: false });
    const rank = (v) => (v === null || v === '' ? 9 : typeof v === 'number' ? 1 : typeof v === 'string' ? 2 : typeof v === 'boolean' ? 3 : 4);
    rows.sort((a, b) => {
      const ra = rank(a.key); const rb = rank(b.key);
      if (ra === 9 || rb === 9) return ra - rb;
      let d = ra - rb;
      if (!d) d = ra === 1 ? a.key - b.key : ra === 2 ? coll.compare(a.key, b.key) : ra === 3 ? (a.key === b.key ? 0 : a.key ? 1 : -1) : 0;
      return asc ? d : -d;
    });
    for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) sh.cells.delete(KEY(r, c));
    rows.forEach((row, i) => {
      const nr = r1 + i;
      row.cells.forEach((cell, j) => { if (!cell) return; const n = cell.f ? { ...cell, f: FX.shiftFormula(cell.f, nr - row.r, 0) } : cell; sh.cells.set(KEY(nr, c1 + j), n); });
    });
  }
  function sortCmd(asc) {
    if (edit) commitEdit();
    const sh = S(); const g = selRange();
    let r1; let r2; let c1; let c2; let key = sel.ac; let header = false;
    if (sh.filter && sel.ac >= sh.filter.c1 && sel.ac <= sh.filter.c2 && sel.ar >= sh.filter.r && sel.ar <= sh.filter.r2) { r1 = sh.filter.r + 1; r2 = sh.filter.r2; c1 = sh.filter.c1; c2 = sh.filter.c2; }
    else if (g.r2 > g.r1 && !isFullCols(g)) { ({ r1, r2, c1, c2 } = g); if (isFullRows(g)) { c1 = 0; c2 = engine.bounds(si).c; } }
    else { const reg = isFullCols(g) ? { r1: 0, r2: engine.bounds(si).r, c1: g.c1, c2: g.c2 } : currentRegion(sel.ar, sel.ac); if (isFullCols(g)) { const rr = currentRegion(0, g.c1); reg.c1 = Math.min(reg.c1, rr.c1); reg.c2 = Math.max(reg.c2, rr.c2); } ({ r1, r2, c1, c2 } = reg); header = looksLikeHeader(reg, key); if (header) r1++; }
    if (r2 <= r1) return toast('Tidak ada data untuk diurutkan');
    if (sh.merges.some((m) => m.r1 <= r2 && m.r2 >= r1 && m.c1 <= c2 && m.c2 >= c1)) return toast('Lepas dulu sel yang digabung di area ini sebelum mengurutkan');
    pushUndo(); sortRows(r1, r2, c1, c2, key, asc);
    if (sh.filter) applyFilter(sh);
    changed(true);
    toast('Diurutkan ' + (asc ? 'A→Z' : 'Z→A') + ' menurut kolom ' + FX.colName(key) + (header ? ' (baris judul tidak ikut)' : ''));
  }

  // --- filter ---
  function displayText(sheetIdx, r, c) { const sh = wb.sheets[sheetIdx]; const t = SF.formatValue(engine.value(sheetIdx, r, c), styleOf(getCell(sh, r, c)).nf).t; return t === '' ? '(Kosong)' : t; }
  function applyFilter(sh) {
    const f = sh.filter; const sIdx = wb.sheets.indexOf(sh); const fh = [];
    const cols = Object.entries(f.crit || {}).filter(([, v]) => v && v.length).map(([c, v]) => [+c, new Set(v)]);
    if (cols.length) for (let r = f.r + 1; r <= f.r2; r++) if (cols.some(([c, set]) => set.has(displayText(sIdx, r, c)))) fh.push(r);
    sh.fh = fh;
  }
  function toggleFilter() {
    if (edit) commitEdit();
    const sh = S();
    if (sh.filter) { pushUndo(); sh.filter = null; sh.fh = []; changed(true); return toast('Filter dimatikan'); }
    const g = selRange(); let reg;
    if (g.r2 > g.r1 && !isFullCols(g)) reg = effRange(g);
    else { reg = currentRegion(sel.ar, sel.ac); if (reg.r1 === reg.r2) return toast('Pilih tabel data (dengan baris judul) dulu'); }
    pushUndo();
    sh.filter = { r: reg.r1, c1: reg.c1, c2: reg.c2, r2: Math.max(reg.r2, reg.r1 + 1), crit: {} }; sh.fh = [];
    changed(true); toast('Filter aktif — klik tombol ▾ di baris judul');
  }
  function openFilterPopup(c, clientX, clientY) {
    const sh = S(); const f = sh.filter;
    // perbarui batas bawah data
    const b = engine.bounds(si); let r2 = f.r2;
    for (let r = f.r2 + 1; r <= b.r; r++) { let any = false; for (let cc = f.c1; cc <= f.c2; cc++) if (hasContent(getCell(sh, r, cc))) any = true; if (!any) break; r2 = r; }
    const counts = new Map();
    for (let r = f.r + 1; r <= r2; r++) { const t = displayText(si, r, c); counts.set(t, (counts.get(t) || 0) + 1); }
    const excluded = new Set((f.crit && f.crit[c]) || []);
    const coll = new Intl.Collator('id', { numeric: true, sensitivity: 'base' });
    const items = [...counts.entries()].sort((a, b) => (a[0] === '(Kosong)') - (b[0] === '(Kosong)') || coll.compare(a[0], b[0]));
    menuEl.innerHTML = '<div class="fpop"><button data-a="asc">↑ Urutkan A→Z</button><button data-a="desc">↓ Urutkan Z→A</button><hr>' +
      '<div class="lbl">Tampilkan nilai di kolom ' + FX.colName(c) + '</div><input type="search" placeholder="Cari…" id="fpSearch">' +
      '<div class="list" id="fpList"><label><input type="checkbox" id="fpAll"> <b>(Pilih semua)</b></label>' +
      items.map(([t, n], i) => '<label data-t="' + esc(t.toLowerCase()) + '"><input type="checkbox" data-i="' + i + '"' + (excluded.has(t) ? '' : ' checked') + '> <span data-noi18n>' + esc(t.length > 60 ? t.slice(0, 60) + '…' : t) + '</span><small>' + n + '</small></label>').join('') +
      '</div><div class="row"><button class="btn" data-a="clear">Hapus filter kolom</button><button class="btn primary" data-a="ok">OK</button></div></div>';
    showMenuAt(clientX, clientY, true);
    const list = $('fpList'); const all = $('fpAll');
    const boxes = [...list.querySelectorAll('input[data-i]')];
    const syncAll = () => { const vis = boxes.filter((x) => !x.parentElement.hidden); all.checked = vis.every((x) => x.checked); all.indeterminate = !all.checked && vis.some((x) => x.checked); };
    syncAll();
    all.onchange = () => { boxes.forEach((x) => { if (!x.parentElement.hidden) x.checked = all.checked; }); };
    list.onchange = (e) => { if (e.target !== all) syncAll(); };
    $('fpSearch').oninput = (e) => { const q = e.target.value.toLowerCase(); boxes.forEach((x) => { x.parentElement.hidden = q && !x.parentElement.dataset.t.includes(q); }); syncAll(); };
    $('fpSearch').focus();
    menuEl.querySelector('.fpop').onclick = (e) => {
      const a = e.target.closest('[data-a]'); if (!a) return;
      const act = a.dataset.a;
      if (act === 'asc' || act === 'desc') { closeMenu(); sel = { ar: f.r + 1, ac: c, er: f.r + 1, ec: c }; f.r2 = r2; sortCmd(act === 'asc'); return; }
      pushUndo();
      f.r2 = r2;
      if (!f.crit) f.crit = {};
      if (act === 'clear') delete f.crit[c];
      else { const ex = boxes.filter((x) => !x.checked).map((x) => items[+x.dataset.i][0]); if (ex.length) f.crit[c] = ex; else delete f.crit[c]; }
      applyFilter(sh); closeMenu(); changed(true);
      const shown = r2 - f.r - sh.fh.length; toast(shown + ' dari ' + (r2 - f.r) + ' baris ditampilkan');
    };
  }

  // --- isi seret (fill handle) ---
  const SERIES = [
    ['Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu', 'Minggu'], ['Sen', 'Sel', 'Rab', 'Kam', 'Jum', 'Sab', 'Min'],
    SF.BULAN, SF.BLN, ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'],
    ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'], ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday'],
  ];
  function genSeries(cells, count, backward) {
    // cells: daftar sel sumber berurutan (arah maju). hasil: count sel baru menjauh dari sumber.
    const n = cells.length; const out = [];
    const vals = cells.map((c) => (c && !c.f ? c.v : undefined));
    const allNum = n && vals.every((v) => typeof v === 'number');
    const st0 = styleOf(cells[0]);
    if (allNum && (n > 1 || (st0.nf && SF.isDateCode(st0.nf)))) {
      const stepv = n > 1 ? (vals[n - 1] - vals[0]) / (n - 1) : 1;
      for (let k = 0; k < count; k++) {
        const src = cells[backward ? (n - 1 - (k % n) + n) % n : k % n];
        const v = backward ? vals[0] - stepv * (k + 1) : vals[n - 1] + stepv * (k + 1);
        out.push({ v: +v.toPrecision(15), s: src ? src.s : 0, srcIdx: -1 });
      }
      return out;
    }
    // daftar nama hari/bulan
    if (n && vals.every((v) => typeof v === 'string')) {
      for (const list of SERIES) {
        const low = list.map((x) => x.toLowerCase());
        const idx = vals.map((v) => low.indexOf(v.toLowerCase()));
        if (idx.every((i) => i >= 0)) {
          const stepv = n > 1 ? idx[n - 1] - idx[n - 2] || 1 : 1; const L = list.length;
          const caseOf = (v, w) => (v === v.toUpperCase() ? w.toUpperCase() : v === v.toLowerCase() ? w.toLowerCase() : w);
          for (let k = 0; k < count; k++) {
            const i = backward ? idx[0] - stepv * (k + 1) : idx[n - 1] + stepv * (k + 1);
            out.push({ v: caseOf(vals[0], list[((i % L) + L) % L]), s: cells[0] ? cells[0].s : 0 });
          }
          return out;
        }
      }
      // teks diakhiri angka: "Item 1"
      const m = vals.map((v) => v.match(/^(.*?)(\d+)$/));
      if (m.every((x) => x) && m.every((x) => x[1] === m[0][1])) {
        const nums = m.map((x) => +x[2]); const stepv = n > 1 ? (nums[n - 1] - nums[0]) / (n - 1) : 1; const pad = m[0][2].length;
        for (let k = 0; k < count; k++) {
          const v = backward ? nums[0] - stepv * (k + 1) : nums[n - 1] + stepv * (k + 1);
          out.push({ v: m[0][1] + (v < 0 ? '-' + String(Math.abs(Math.round(v))).padStart(pad, '0') : String(Math.round(v)).padStart(pad, '0')), s: cells[0] ? cells[0].s : 0 });
        }
        return out;
      }
    }
    for (let k = 0; k < count; k++) out.push({ copy: backward ? (n - 1 - (k % n)) : k % n });
    return out;
  }
  function doFill(src, dst) {
    const sh = S(); pushUndo();
    const vertical = dst.c1 === src.c1 && dst.c2 === src.c2;
    if (vertical) {
      const down = dst.r2 > src.r2; const count = down ? dst.r2 - src.r2 : src.r1 - dst.r1;
      for (let c = src.c1; c <= src.c2; c++) {
        const cells = []; for (let r = src.r1; r <= src.r2; r++) cells.push(getCell(sh, r, c));
        const res = genSeries(cells, count, !down);
        res.forEach((x, k) => {
          const tr = down ? src.r2 + 1 + k : src.r1 - 1 - k;
          if (x.copy !== undefined) { const sc = cells[x.copy]; const sr = src.r1 + x.copy; putCell(sh, tr, c, sc ? (sc.f ? { ...sc, f: FX.shiftFormula(sc.f, tr - sr, 0) } : sc) : null); }
          else putCell(sh, tr, c, { v: x.v, s: x.s });
        });
      }
    } else {
      const right = dst.c2 > src.c2; const count = right ? dst.c2 - src.c2 : src.c1 - dst.c1;
      for (let r = src.r1; r <= src.r2; r++) {
        const cells = []; for (let c = src.c1; c <= src.c2; c++) cells.push(getCell(sh, r, c));
        const res = genSeries(cells, count, !right);
        res.forEach((x, k) => {
          const tc = right ? src.c2 + 1 + k : src.c1 - 1 - k;
          if (x.copy !== undefined) { const sc = cells[x.copy]; const scc = src.c1 + x.copy; putCell(sh, r, tc, sc ? (sc.f ? { ...sc, f: FX.shiftFormula(sc.f, 0, tc - scc) } : sc) : null); }
          else putCell(sh, r, tc, { v: x.v, s: x.s });
        });
      }
    }
    sel = { ar: Math.min(src.r1, dst.r1), ac: Math.min(src.c1, dst.c1), er: Math.max(src.r2, dst.r2), ec: Math.max(src.c2, dst.c2) };
    changed();
  }
  function fillDownRight(dir) {
    if (edit) commitEdit();
    const g = effRange(selRange()); const sh = S();
    if (dir === 'down') { if (g.r1 === g.r2) { if (g.r1 === 0) return; g.r1--; } pushUndo(); for (let c = g.c1; c <= g.c2; c++) { const sc = getCell(sh, g.r1, c); for (let r = g.r1 + 1; r <= g.r2; r++) putCell(sh, r, c, sc ? (sc.f ? { ...sc, f: FX.shiftFormula(sc.f, r - g.r1, 0) } : sc) : null); } }
    else { if (g.c1 === g.c2) { if (g.c1 === 0) return; g.c1--; } pushUndo(); for (let r = g.r1; r <= g.r2; r++) { const sc = getCell(sh, r, g.c1); for (let c = g.c1 + 1; c <= g.c2; c++) putCell(sh, r, c, sc ? (sc.f ? { ...sc, f: FX.shiftFormula(sc.f, 0, c - g.c1) } : sc) : null); } }
    changed();
  }

  // --- papan klip ---
  function copySel(cut) {
    const g = effRange(selRange()); const sh = S();
    if ((g.r2 - g.r1 + 1) * (g.c2 - g.c1 + 1) > 2000000) { toast('Area terlalu besar untuk disalin'); return null; }
    const cells = []; const lines = [];
    for (let r = g.r1; r <= g.r2; r++) {
      const row = []; const tl = [];
      for (let c = g.c1; c <= g.c2; c++) { const cell = getCell(sh, r, c); row.push(cell ? { ...cell } : null); const v = engine.value(si, r, c); tl.push(v === null ? '' : SF.formatValue(v, styleOf(cell).nf).t.replace(/\t/g, ' ')); }
      cells.push(row); lines.push(tl.map((t) => (/[\n"]/.test(t) ? '"' + t.replace(/"/g, '""') + '"' : t)).join('\t'));
    }
    const text = lines.join('\r\n');
    const merges = sh.merges.filter((m) => m.r1 >= g.r1 && m.r2 <= g.r2 && m.c1 >= g.c1 && m.c2 <= g.c2).map((m) => ({ r1: m.r1 - g.r1, c1: m.c1 - g.c1, r2: m.r2 - g.r1, c2: m.c2 - g.c1 }));
    const widths = []; for (let c = g.c1; c <= g.c2; c++) widths.push(sh.colW[c]);
    clip = { si, ...g, cells, text, cut: !!cut, merges, widths, styles: wb.styles };
    requestDraw();
    return text;
  }
  function pasteInternal(cb, valuesOnly) {
    const sh = S(); const g = selRange();
    const h = cb.r2 - cb.r1 + 1; const w = cb.c2 - cb.c1 + 1;
    let th = h; let tw = w;
    const gh = g.r2 - g.r1 + 1; const gw = g.c2 - g.c1 + 1;
    if (!isFullCols(g) && !isFullRows(g) && gh % h === 0 && gw % w === 0) { th = gh; tw = gw; }
    pushUndo();
    const sameWb = cb.styles === wb.styles;
    for (let i = 0; i < th; i++) for (let j = 0; j < tw; j++) {
      const src = cb.cells[i % h][j % w]; const r = g.r1 + i; const c = g.c1 + j;
      if (!src) { putCell(sh, r, c, null); continue; }
      let s = src.s || 0; if (s && !sameWb) s = intern(cb.styles[s] || {});
      if (valuesOnly) { const v = cb.si != null && wb.sheets[cb.si] ? engine.value(cb.si, cb.r1 + (i % h), cb.c1 + (j % w)) : src.v; const old = getCell(sh, r, c); putCell(sh, r, c, { v: FX.isErr(v) ? v.code : v, s: old ? old.s : 0 }); continue; }
      const n = { ...src, s };
      if (n.f) n.f = cb.cut ? n.f : FX.shiftFormula(n.f, r - (cb.r1 + (i % h)), c - (cb.c1 + (j % w)));
      putCell(sh, r, c, n);
    }
    if (!valuesOnly) for (const m of cb.merges || []) for (let i = 0; i < th; i += h) for (let j = 0; j < tw; j += w) sh.merges = sh.merges.filter((x) => !(x.r1 <= g.r1 + i + m.r2 && x.r2 >= g.r1 + i + m.r1 && x.c1 <= g.c1 + j + m.c2 && x.c2 >= g.c1 + j + m.c1)).concat([{ r1: g.r1 + i + m.r1, c1: g.c1 + j + m.c1, r2: g.r1 + i + m.r2, c2: g.c1 + j + m.c2 }]);
    if (cb.cut && cb.si != null && wb.sheets[cb.si]) {
      const ssh = wb.sheets[cb.si];
      for (let r = cb.r1; r <= cb.r2; r++) for (let c = cb.c1; c <= cb.c2; c++) { const inside = cb.si === si && r >= g.r1 && r < g.r1 + th && c >= g.c1 && c < g.c1 + tw; if (!inside) ssh.cells.delete(KEY(r, c)); }
      clip = null;
    } else if (clip) clip.used = true;
    sel = { ar: g.r1, ac: g.c1, er: g.r1 + th - 1, ec: g.c1 + tw - 1 };
    changed(true);
  }
  function pasteText(text) {
    const rows = parseTsv(text);
    if (!rows.length) return;
    const sh = S(); const g = selRange();
    pushUndo();
    if (rows.length === 1 && rows[0].length === 1 && !(g.r1 === g.r2 && g.c1 === g.c2) && !isFullCols(g) && !isFullRows(g)) {
      eachCellIn(g, (r, c) => putCell(sh, r, c, inputToCell(sh, r, c, rows[0][0])), true);
    } else {
      rows.forEach((row, i) => row.forEach((t, j) => { const r = g.r1 + i; const c = g.c1 + j; if (r < MAXR && c < MAXC) putCell(sh, r, c, inputToCell(sh, r, c, t)); }));
      sel = { ar: g.r1, ac: g.c1, er: g.r1 + rows.length - 1, ec: g.c1 + Math.max(...rows.map((r) => r.length)) - 1 };
    }
    changed(true);
  }
  function parseTsv(text) {
    text = text.replace(/\r\n?/g, '\n'); if (text.endsWith('\n')) text = text.slice(0, -1);
    const rows = []; let row = []; let cur = ''; let q = false;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (q) { if (ch === '"') { if (text[i + 1] === '"') { cur += '"'; i++; } else q = false; } else cur += ch; continue; }
      if (ch === '"' && cur === '') { q = true; continue; }
      if (ch === '\t') { row.push(cur); cur = ''; continue; }
      if (ch === '\n') { row.push(cur); rows.push(row); row = []; cur = ''; continue; }
      cur += ch;
    }
    row.push(cur); rows.push(row);
    return rows;
  }
  let clipFallback = 0; let clipKeyAt = 0;
  document.addEventListener('copy', (e) => { clearTimeout(clipFallback); if (!gridFocused() || edit) return; const t = clip && Date.now() - clipKeyAt < 600 ? clip.text : copySel(false); if (t == null) return; e.clipboardData.setData('text/plain', t); e.preventDefault(); toast('Disalin'); });
  document.addEventListener('cut', (e) => { clearTimeout(clipFallback); if (!gridFocused() || edit) return; const t = clip && Date.now() - clipKeyAt < 600 ? clip.text : copySel(true); if (t == null) return; e.clipboardData.setData('text/plain', t); e.preventDefault(); toast('Dipotong — tempel di tujuan'); });
  document.addEventListener('paste', (e) => {
    clearTimeout(clipFallback);
    if (!gridFocused() || edit) return;
    e.preventDefault();
    const text = e.clipboardData.getData('text/plain');
    if (clip && (text === clip.text || (!text && clip))) pasteInternal(clip);
    else if (text) pasteText(text);
    else { const f = [...(e.clipboardData.files || [])].find((x) => /^image\//.test(x.type)); if (f) addImageFile(f); }
  });
  function gridFocused() { const a = document.activeElement; return a === editor || a === scroller || a === document.body || a === canvas; }
  async function menuPaste(valuesOnly) {
    let text = null;
    try { text = await Promise.race([navigator.clipboard.readText(), new Promise((res) => setTimeout(() => res(null), clip ? 400 : 8000))]); } catch (e) { /* izin ditolak */ }
    if (clip && (text === null || text === clip.text)) return pasteInternal(clip, valuesOnly);
    if (text) return pasteText(text);
    toast('Tekan Ctrl+V untuk menempel');
  }
  function menuCopy(cut) { const t = copySel(cut); if (t == null) return; try { navigator.clipboard.writeText(t).catch(() => {}); } catch (e) { /* abaikan */ } toast(cut ? 'Dipotong' : 'Disalin'); }

  // ================= jumlah otomatis =================
  function autoSum() {
    if (edit) commitEdit();
    const sh = S(); const g = selRange();
    const isNum = (r, c) => typeof engine.value(si, r, c) === 'number';
    if (g.r2 > g.r1 || g.c2 > g.c1) {
      if (isFullCols(g) || isFullRows(g)) return;
      pushUndo();
      if (g.r2 > g.r1) { for (let c = g.c1; c <= g.c2; c++) putCell(sh, g.r2 + 1, c, { f: '=SUM(' + FX.rangeAddr(g.r1, c, g.r2, c) + ')', s: (getCell(sh, g.r2 + 1, c) || {}).s }); }
      else putCell(sh, g.r1, g.c2 + 1, { f: '=SUM(' + FX.rangeAddr(g.r1, g.c1, g.r1, g.c2) + ')' });
      changed(); return;
    }
    let r = sel.ar - 1; const c = sel.ac;
    while (r >= 0 && !isNum(r, c) && r > sel.ar - 3 && !hasContent(getCell(sh, r, c))) r--;
    let end = r; while (r >= 0 && isNum(r, c)) r--;
    let txt;
    if (end >= 0 && end > r && isNum(end, c)) txt = '=SUM(' + FX.rangeAddr(r + 1, c, end, c) + ')';
    else {
      let cc = sel.ac - 1; const rr = sel.ar; while (cc >= 0 && isNum(rr, cc)) cc--;
      txt = cc < sel.ac - 1 ? '=SUM(' + FX.rangeAddr(rr, cc + 1, rr, sel.ac - 1) + ')' : '=SUM()';
    }
    startEdit(txt, 'edit');
    if (txt === '=SUM()') { editor.setSelectionRange(5, 5); }
  }

  // ================= bekukan =================
  function setFreeze(r, c) { pushUndo(); S().freeze = { r, c }; changed(true); scroller.scrollTop = 0; scroller.scrollLeft = 0; }

  // ================= cari & ganti =================
  let findState = { q: '', rep: '', mc: false, whole: false, formulas: false };
  function openFind(replace) {
    if (edit) commitEdit();
    modal('<h2>' + (replace ? 'Cari & ganti' : 'Cari') + '</h2><label>Cari</label><input type="text" id="fq" value="' + esc(findState.q) + '">' +
      '<label>Ganti dengan</label><input type="text" id="fr" value="' + esc(findState.rep) + '">' +
      '<label class="check"><input type="checkbox" id="fmc"' + (findState.mc ? ' checked' : '') + '> Bedakan huruf besar/kecil</label>' +
      '<label class="check"><input type="checkbox" id="fwh"' + (findState.whole ? ' checked' : '') + '> Seluruh isi sel harus sama</label>' +
      '<label class="check"><input type="checkbox" id="ffo"' + (findState.formulas ? ' checked' : '') + '> Cari di dalam rumus juga</label>' +
      '<p class="muted" id="fmsg" style="min-height:1.4em;color:#667085"></p>' +
      '<div class="row"><button class="btn" data-x="close">Tutup</button><button class="btn" data-x="all">Ganti semua</button><button class="btn" data-x="rep">Ganti</button><button class="btn primary" data-x="next">Cari berikutnya</button></div>', true);
    const q = $('fq'); q.focus(); q.select();
    const read = () => { findState = { q: q.value, rep: $('fr').value, mc: $('fmc').checked, whole: $('fwh').checked, formulas: $('ffo').checked }; };
    const matchText = (s) => { const a = findState.mc ? s : s.toLowerCase(); const b = findState.mc ? findState.q : findState.q.toLowerCase(); return findState.whole ? a === b : a.includes(b); };
    const cellText = (r, c, cell) => (findState.formulas && cell.f ? cell.f : SF.formatValue(engine.value(si, r, c), styleOf(cell).nf).t);
    const sorted = () => [...S().cells].filter(([, c]) => hasContent(c)).sort((a, b) => a[0] - b[0]);
    const next = () => {
      read(); if (!findState.q) return;
      const list = sorted(); const cur = KEY(sel.ar, sel.ac);
      let found = list.find(([k, c]) => k > cur && matchText(cellText(Math.floor(k / MAXC), k % MAXC, c)));
      if (!found) found = list.find(([k, c]) => matchText(cellText(Math.floor(k / MAXC), k % MAXC, c)));
      if (!found) { $('fmsg').textContent = 'Tidak ditemukan.'; return false; }
      setActive(Math.floor(found[0] / MAXC), found[0] % MAXC); $('fmsg').textContent = 'Ketemu di ' + FX.addr(sel.ar, sel.ac);
      return true;
    };
    const replaceIn = (cell) => {
      const src = cell.f ? cell.f : rawText(cell);
      const flags = findState.mc ? 'g' : 'gi';
      const re = new RegExp(findState.whole ? '^' + escRe(findState.q) + '$' : escRe(findState.q), flags);
      return src.replace(re, findState.rep.replace(/\$/g, '$$$$'));
    };
    $('modal').onclick = (e) => {
      const b = e.target.closest('[data-x]'); if (!b) return;
      const x = b.dataset.x;
      if (x === 'close') return closeModal();
      if (x === 'next') return next();
      read(); if (!findState.q) return;
      if (x === 'rep') {
        const cell = getCell(S(), sel.ar, sel.ac);
        if (cell && hasContent(cell) && matchText(cellText(sel.ar, sel.ac, cell))) { pushUndo(); setInput(si, sel.ar, sel.ac, replaceIn(cell)); changed(); }
        next(); return;
      }
      if (x === 'all') {
        const list = sorted().filter(([k, c]) => matchText(cellText(Math.floor(k / MAXC), k % MAXC, c)));
        if (!list.length) { $('fmsg').textContent = 'Tidak ditemukan.'; return; }
        pushUndo(); for (const [k, c] of list) setInput(si, Math.floor(k / MAXC), k % MAXC, replaceIn(c));
        changed(); $('fmsg').textContent = list.length + ' sel diganti.';
      }
    };
    q.onkeydown = (e) => { if (e.key === 'Enter') { e.preventDefault(); next(); } };
  }

  // ================= sheet =================
  function uniqueName(base) { let n = base; let i = 2; while (wb.sheets.some((s) => s.name.toLowerCase() === n.toLowerCase())) n = base + ' (' + i++ + ')'; return n; }
  function switchSheet(i, keepEdit) {
    if (i === si || !wb.sheets[i]) { renderTabs(); return; }
    if (edit && !keepEdit && !edit.pointing) commitEdit();
    selChart = null;
    const cur = S(); cur._sel = { ...sel }; cur._scroll = [scroller.scrollLeft, scroller.scrollTop];
    si = i; const sh = S();
    sel = sh._sel ? { ...sh._sel } : { ar: 0, ac: 0, er: 0, ec: 0 };
    buildGeo();
    const sc = sh._scroll || [0, 0]; scroller.scrollLeft = sc[0]; scroller.scrollTop = sc[1];
    renderTabs(); selChanged();
  }
  function addSheet() { if (edit) commitEdit(); pushUndo(); wb.sheets.push(newSheet(uniqueName('Sheet' + (wb.sheets.length + 1)))); changed(); switchSheet(wb.sheets.length - 1); }
  function renameSheet(i, name) {
    name = String(name).trim().replace(/[\\/?*[\]:]/g, '').slice(0, 31);
    const old = wb.sheets[i].name;
    if (!name || name === old) return renderTabs();
    if (wb.sheets.some((s, j) => j !== i && s.name.toLowerCase() === name.toLowerCase())) { toast('Nama sheet sudah dipakai'); return renderTabs(); }
    pushUndo();
    for (const s of wb.sheets) for (const [k, cell] of s.cells) if (cell.f) { const nf = FX.renameSheetInFormula(cell.f, old, name); if (nf !== cell.f) s.cells.set(k, { ...cell, f: nf }); }
    for (const s of wb.sheets) if (s.charts && s.charts.length) s.charts = s.charts.map((ch) => mapChartRefs(ch, viaFormula((f) => FX.renameSheetInFormula(f, old, name))));
    mapDvRefs(viaFormula((f) => FX.renameSheetInFormula(f, old, name)));
    wb.sheets[i].name = name; changed(); renderTabs();
  }
  function deleteSheet(i) {
    if (wb.sheets.length === 1) return toast('Minimal harus ada satu sheet');
    confirmBox('Hapus sheet', 'Hapus sheet "' + wb.sheets[i].name + '"? (Bisa dibatalkan dengan Urungkan)', 'Hapus', () => {
      pushUndo(); const old = wb.sheets[i].name;
      wb.sheets.splice(i, 1);
      for (const s of wb.sheets) for (const [k, cell] of s.cells) if (cell.f) { const nf = FX.renameSheetInFormula(cell.f, old, null); if (nf !== cell.f) s.cells.set(k, { ...cell, f: nf }); }
      for (const s of wb.sheets) if (s.charts && s.charts.length) s.charts = s.charts.map((ch) => mapChartRefs(ch, viaFormula((f) => FX.renameSheetInFormula(f, old, null))));
      si = Math.min(si, wb.sheets.length - 1); sel = S()._sel || { ar: 0, ac: 0, er: 0, ec: 0 }; changed(true); renderTabs();
    });
  }
  function duplicateSheet(i) {
    pushUndo(); const s = wb.sheets[i];
    const copy = { ...s, name: uniqueName(s.name + ' salinan'), cells: new Map(s.cells), colW: { ...s.colW }, rowH: { ...s.rowH }, colHidden: { ...s.colHidden }, rowHidden: { ...s.rowHidden }, rowUser: { ...s.rowUser }, merges: s.merges.map((m) => ({ ...m })), freeze: { ...s.freeze }, filter: s.filter ? JSON.parse(JSON.stringify(s.filter)) : null, fh: (s.fh || []).slice(), cf: JSON.parse(JSON.stringify(s.cf || [])), dv: JSON.parse(JSON.stringify(s.dv || [])), notes: { ...(s.notes || {}) } };
    copy.charts = (s.charts || []).map((ch) => ({ ...mapChartRefs(JSON.parse(JSON.stringify(ch)), viaFormula((f) => FX.renameSheetInFormula(f, s.name, copy.name))), id: chartId() }));
    wb.sheets.splice(i + 1, 0, copy); changed(); switchSheet(i + 1);
  }
  function moveSheet(i, d) { const j = i + d; if (j < 0 || j >= wb.sheets.length) return; pushUndo(); const [s] = wb.sheets.splice(i, 1); wb.sheets.splice(j, 0, s); if (si === i) si = j; else if (si === j) si = i; changed(); renderTabs(); }
  function renderTabs() {
    const tabs = $('tabs');
    tabs.innerHTML = wb.sheets.map((s, i) => '<button class="tab' + (i === si ? ' on' : '') + '" data-i="' + i + '">' + esc(s.name) + '</button>').join('');
    const on = tabs.querySelector('.on'); if (on) on.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  }
  let tabTap = { i: -1, t: 0 };
  $('tabs').addEventListener('click', (e) => {
    const b = e.target.closest('.tab'); if (!b || b.querySelector('input')) return;
    const i = +b.dataset.i; const now = Date.now();
    // klik dua kali (juga ketuk dua kali di HP) → ganti nama
    if (tabTap.i === i && now - tabTap.t < 450 && i === si) { tabTap = { i: -1, t: 0 }; if (edit) commitEdit(); startRenameTab(i); return; }
    tabTap = { i, t: now };
    if (edit && canPoint()) { switchSheet(i, true); return; }
    switchSheet(i);
  });
  $('tabs').addEventListener('contextmenu', (e) => {
    const b = e.target.closest('.tab'); if (!b) return; e.preventDefault();
    const i = +b.dataset.i; switchSheet(i);
    openMenu([
      ['Ganti nama', () => startRenameTab(i)], ['Duplikat', () => duplicateSheet(i)], ['Geser ke kiri', () => moveSheet(i, -1), i === 0], ['Geser ke kanan', () => moveSheet(i, 1), i === wb.sheets.length - 1], '-',
      ['Hapus sheet', () => deleteSheet(i), wb.sheets.length === 1],
    ], e.clientX, e.clientY);
  });
  function startRenameTab(i) {
    const b = $('tabs').querySelector('[data-i="' + i + '"]'); if (!b) return;
    b.innerHTML = '<input value="' + esc(wb.sheets[i].name) + '" maxlength="31">';
    const inp = b.querySelector('input'); inp.focus(); inp.select();
    let done = false;
    const fin = (ok) => { if (done) return; done = true; if (ok) renameSheet(i, inp.value); else renderTabs(); focusGrid(); };
    inp.onkeydown = (e) => { e.stopPropagation(); if (e.key === 'Enter') fin(true); if (e.key === 'Escape') fin(false); };
    inp.onblur = () => fin(true);
  }
  $('addSheet').onclick = addSheet;

  // ================= UI pembaruan =================
  function updateUI() {
    if (!geo) return;
    const g = selRange(); const sh = S();
    if (!edit) {
      const m = mergeAt(sh, sel.ar, sel.ac); const cell = getCell(sh, m ? m.r1 : sel.ar, m ? m.c1 : sel.ac);
      if (document.activeElement !== fInput) { fInput.value = rawText(cell); autoSizeBar(); }
    }
    if (document.activeElement !== nameBox) nameBox.value = pointer && pointer.mode === 'select' && (g.r2 > g.r1 || g.c2 > g.c1) ? (g.r2 - g.r1 + 1) + 'B × ' + (g.c2 - g.c1 + 1) + 'K' : (isFullCols(g) ? FX.colName(g.c1) + ':' + FX.colName(g.c2) : isFullRows(g) ? (g.r1 + 1) + ':' + (g.r2 + 1) : FX.rangeAddr(g.r1, g.c1, g.r2, g.c2));
    const st = activeStyle();
    document.querySelectorAll('#toolbar [data-cmd]').forEach((b) => {
      const k = b.dataset.cmd;
      const on = (k === 'bold' && st.b) || (k === 'italic' && st.i) || (k === 'underline' && st.u) || (k === 'strike' && st.s) || (k === 'alignLeft' && st.al === 'left') || (k === 'alignCenter' && st.al === 'center') || (k === 'alignRight' && st.al === 'right') || (k === 'wrap' && st.wrap) || (k === 'filter' && sh.filter) || (k === 'freeze' && (sh.freeze.r || sh.freeze.c)) || (k === 'merge' && mergeAt(sh, sel.ar, sel.ac));
      b.classList.toggle('on', !!on);
    });
    const fmtSel = $('selFmt'); const nf = st.nf || 'General';
    const opt = [...fmtSel.options].find((o) => o.value === nf);
    if (opt) fmtSel.value = nf; else { fmtSel.options[fmtSel.options.length - 1].textContent = 'Kustom: ' + nf.slice(0, 24); fmtSel.value = '__custom'; }
    if (document.activeElement !== $('selSize')) $('selSize').value = String(st.fs || 11);
    updateStatus(g);
  }
  let statusTimer = 0;
  function updateStatus(g) {
    clearTimeout(statusTimer);
    statusTimer = setTimeout(() => {
      const st = $('status');
      if (g.r1 === g.r2 && g.c1 === g.c2) { st.innerHTML = ''; return; }
      let sum = 0; let n = 0; let cnt = 0; let min = Infinity; let max = -Infinity;
      const e = effRange(g);
      const sh = S();
      const visit = (r, c) => { if (rowHeight(sh, r) === 0) return; const v = engine.value(si, r, c); if (v === null || v === '') return; cnt++; if (typeof v === 'number') { sum += v; n++; if (v < min) min = v; if (v > max) max = v; } };
      if ((e.r2 - e.r1 + 1) * (e.c2 - e.c1 + 1) > 300000) { for (const k of sh.cells.keys()) { const r = Math.floor(k / MAXC); const c = k - r * MAXC; if (r >= e.r1 && r <= e.r2 && c >= e.c1 && c <= e.c2) visit(r, c); } }
      else for (let r = e.r1; r <= e.r2; r++) for (let c = e.c1; c <= e.c2; c++) visit(r, c);
      const nf = activeStyle().nf;
      const f = (x) => SF.formatValue(+x.toPrecision(15), nf && !SF.isDateCode(nf) ? nf : '#,##0.##').t;
      st.innerHTML = n ? '<span>Jumlah: <b>' + f(sum) + '</b></span><span>Rata-rata: <b>' + f(sum / n) + '</b></span><span>Hitung: <b>' + cnt + '</b></span><span>Min: <b>' + f(min) + '</b></span><span>Maks: <b>' + f(max) + '</b></span>' : (cnt ? '<span>Hitung: <b>' + cnt + '</b></span>' : '');
    }, 60);
  }
  function updateColorBars() { $('barFc').style.background = lastColors.fc; $('barBg').style.background = lastColors.bg; }

  // ================= menu =================
  function openMenu(items, x, y, keep) {
    menuEl.innerHTML = items.map((it, i) => {
      if (it === '-') return '<hr>';
      if (typeof it === 'string') return '<div class="lbl">' + esc(it) + '</div>';
      return '<button data-i="' + i + '"' + (it[2] ? ' disabled' : '') + '>' + esc(it[0]) + (it[3] ? '<kbd>' + esc(it[3]) + '</kbd>' : '') + '</button>';
    }).join('');
    menuEl.onclick = (e) => { const b = e.target.closest('button[data-i]'); if (!b) return; const it = items[+b.dataset.i]; closeMenu(); it[1](); };
    showMenuAt(x, y, keep);
  }
  function showMenuAt(x, y) {
    menuEl.hidden = false;
    const r = menuEl.getBoundingClientRect();
    menuEl.style.left = Math.max(4, Math.min(x, innerWidth - r.width - 4)) + 'px';
    menuEl.style.top = Math.max(4, Math.min(y, innerHeight - r.height - 4)) + 'px';
    setTimeout(() => document.addEventListener('pointerdown', outside, true), 0);
  }
  function outside(e) { if (!menuEl.contains(e.target) && !e.target.closest('.menubar button') && !e.target.closest('#toolbar button')) closeMenu(); }
  function closeMenu() { menuEl.hidden = true; menuEl.innerHTML = ''; document.removeEventListener('pointerdown', outside, true); document.querySelectorAll('.menubar .open').forEach((b) => b.classList.remove('open')); }
  function paletteMenu(k, x, y) {
    menuEl.innerHTML = '<div class="lbl">' + (k === 'fc' ? 'Warna huruf' : 'Warna isi') + '</div><div class="palette">' + PALETTE.map((c) => '<i style="background:' + c + '" data-c="' + c + '"></i>').join('') + '</div><hr><button data-c="">' + (k === 'fc' ? 'Otomatis (hitam)' : 'Tanpa warna') + '</button>';
    menuEl.onclick = (e) => { const t = e.target.closest('[data-c]'); if (!t) return; closeMenu(); setColor(k, t.dataset.c || null); };
    showMenuAt(x, y);
  }

  const MENUS = {
    file: () => [
      ['Buku kerja baru', newDoc, false, 'Ctrl+Alt+N'], ['Buka file Excel / CSV…', openPicker, false, 'Ctrl+O'], ['Dokumen tersimpan…', docsDialog], '-',
      ['Simpan ke file .xlsx', () => saveXlsx(false), false, 'Ctrl+S'], ['Simpan sebagai…', () => saveXlsx(true)], ['Unduh CSV (sheet ini)', saveCsv], '-',
      ['Cetak / simpan PDF', printSheet, false, 'Ctrl+P'],
    ],
    edit: () => [
      ['Urungkan', undo, !undoStack.length, 'Ctrl+Z'], ['Ulangi', redo, !redoStack.length, 'Ctrl+Y'], '-',
      ['Potong', () => menuCopy(true), false, 'Ctrl+X'], ['Salin', () => menuCopy(false), false, 'Ctrl+C'], ['Tempel', () => menuPaste(false), false, 'Ctrl+V'], ['Tempel nilai saja', () => menuPaste(true), !clip], '-',
      ['Isi ke bawah', () => fillDownRight('down'), false, 'Ctrl+D'], ['Isi ke kanan', () => fillDownRight('right'), false, 'Ctrl+R'], '-',
      ['Hapus isi', () => clearRange('contents'), false, 'Delete'], ['Hapus format', () => clearRange('format')], ['Hapus semua', () => clearRange('all')], '-',
      ['Cari & ganti', () => openFind(true), false, 'Ctrl+H'],
    ],
    sisip: () => [
      ['Gambar…', insertImage], ['Grafik…', () => chartDialog()], [noteAt(S(), sel.ar, sel.ac) ? 'Edit catatan…' : 'Catatan…', () => noteDialog(), false, 'Shift+F2'], '-',
      ['Baris di atas', () => insertRows(false)], ['Baris di bawah', () => insertRows(true)], ['Kolom di kiri', () => insertCols(false)], ['Kolom di kanan', () => insertCols(true)], '-',
      ['Sheet baru', addSheet], ['Fungsi…', fnDialog], ['Tanggal hari ini', () => insertNow('date'), false, 'Ctrl+;'], ['Jam sekarang', () => insertNow('time'), false, 'Ctrl+Shift+;'],
    ],
    format: () => [
      ['Tebal', () => toggleStyle('b'), false, 'Ctrl+B'], ['Miring', () => toggleStyle('i'), false, 'Ctrl+I'], ['Garis bawah', () => toggleStyle('u'), false, 'Ctrl+U'], ['Coret', () => toggleStyle('s')], '-',
      ['Format angka kustom…', customFmtDialog], ['Garis tepi…', () => bordersMenu(innerWidth / 2 - 100, 140)], ['Gabung / lepas sel', toggleMerge], ['Bungkus teks', toggleWrap], '-',
      ['Format bersyarat…', cfDialog], ['Hapus format bersyarat di pilihan', clearCfSel, !(S().cf && S().cf.length)], '-',
      ['Lebar kolom…', () => sizeDialog('c')], ['Tinggi baris…', () => sizeDialog('r')], ['Sesuaikan lebar kolom otomatis', autoFitSelCols], '-',
      ['Sembunyikan baris', () => hideRowsCols('r', true)], ['Tampilkan baris', () => hideRowsCols('r', false)], ['Sembunyikan kolom', () => hideRowsCols('c', true)], ['Tampilkan kolom', () => hideRowsCols('c', false)], '-',
      ['Hapus format', () => clearRange('format')],
    ],
    data: () => [
      ['Urutkan A→Z / kecil→besar', () => sortCmd(true)], ['Urutkan Z→A / besar→kecil', () => sortCmd(false)], '-',
      [S().filter ? 'Matikan filter' : 'Pasang filter', toggleFilter], ['Hapus baris duplikat…', dedupeDialog], '-',
      ['Daftar pilihan (dropdown)…', dvDialog], ['Format bersyarat…', cfDialog], '-',
      ['Bekukan baris atas', () => setFreeze(1, 0)], ['Bekukan kolom pertama', () => setFreeze(0, 1)], ['Bekukan sampai sel aktif', () => setFreeze(sel.ar, sel.ac)], ['Lepas bekuan', () => setFreeze(0, 0), !(S().freeze.r || S().freeze.c)],
    ],
    bantuan: () => [['Bahasa / Language', () => { const r = document.querySelector('[data-menu="bantuan"]').getBoundingClientRect(); langMenu(r.left, r.bottom + 2); }], '-', ['Pintasan keyboard', keysDialog], ['Daftar fungsi', fnDialog], ['Tentang Amajing Sheet', aboutDialog]],
  };
  $('menubar').addEventListener('click', (e) => {
    const b = e.target.closest('button[data-menu]'); if (!b) return;
    if (b.classList.contains('open')) { closeMenu(); return; }
    if (edit) commitEdit();
    closeMenu(); b.classList.add('open');
    const r = b.getBoundingClientRect();
    openMenu(MENUS[b.dataset.menu](), r.left, r.bottom + 2);
  });
  function bordersMenu(x, y) {
    openMenu([['Semua garis', () => setBorders('all')], ['Garis luar', () => setBorders('outer')], ['Garis luar tebal', () => setBorders('thick')], ['Garis atas', () => setBorders('top')], ['Garis bawah', () => setBorders('bottom')], ['Garis bawah tebal', () => setBorders('doubleBottom')], '-', ['Tanpa garis', () => setBorders('none')]], x, y);
  }
  function freezeMenu(x, y) {
    openMenu([['Bekukan baris atas', () => setFreeze(1, 0)], ['Bekukan 2 baris atas', () => setFreeze(2, 0)], ['Bekukan kolom pertama', () => setFreeze(0, 1)], ['Bekukan sampai sel aktif (' + FX.addr(sel.ar, sel.ac) + ')', () => setFreeze(sel.ar, sel.ac)], '-', ['Lepas bekuan', () => setFreeze(0, 0)]], x, y);
  }
  function insertNow(kind) {
    const d = new Date();
    const t = kind === 'date' ? String(d.getDate()).padStart(2, '0') + '/' + String(d.getMonth() + 1).padStart(2, '0') + '/' + d.getFullYear() : String(d.getHours()).padStart(2, '0') + ':' + String(d.getMinutes()).padStart(2, '0');
    if (edit) { const el = activeInput(); const p = el.selectionStart; setEditText(edit.text.slice(0, p) + t + edit.text.slice(el.selectionEnd), null); el.setSelectionRange(p + t.length, p + t.length); return; }
    pushUndo(); setInput(si, sel.ar, sel.ac, t); changed();
  }

  // --- toolbar ---
  $('toolbar').addEventListener('mousedown', (e) => { if (e.target.closest('button')) e.preventDefault(); });
  $('toolbar').addEventListener('click', (e) => {
    const b = e.target.closest('button[data-cmd]'); if (!b) return;
    const r = b.getBoundingClientRect();
    const cmd = b.dataset.cmd;
    const map = {
      undo, redo, bold: () => toggleStyle('b'), italic: () => toggleStyle('i'), underline: () => toggleStyle('u'), strike: () => toggleStyle('s'),
      fmtRp: () => setNumFmt('"Rp "#,##0'), fmtPct: () => setNumFmt('0%'), decLess: () => changeDecimals(-1), decMore: () => changeDecimals(1),
      alignLeft: () => setAlign('left'), alignCenter: () => setAlign('center'), alignRight: () => setAlign('right'), wrap: toggleWrap, merge: toggleMerge,
      chart: () => chartDialog(), image: insertImage, autosum: autoSum, sortAsc: () => sortCmd(true), sortDesc: () => sortCmd(false), filter: toggleFilter, find: () => openFind(true),
      borders: () => bordersMenu(r.left, r.bottom + 4), freeze: () => freezeMenu(r.left, r.bottom + 4),
      fontColor: () => setColor('fc', lastColors.fc), fillColor: () => setColor('bg', lastColors.bg),
      fontColorMenu: () => { const s = b.parentNode.getBoundingClientRect(); paletteMenu('fc', s.left, s.bottom + 4); },
      fillColorMenu: () => { const s = b.parentNode.getBoundingClientRect(); paletteMenu('bg', s.left, s.bottom + 4); },
      sizeMenu: () => { const s = b.parentNode.getBoundingClientRect(); sizeMenu(s.left, s.bottom + 4); },
    };
    if (map[cmd]) map[cmd]();
    if (!['borders', 'freeze', 'fontColorMenu', 'fillColorMenu', 'sizeMenu', 'find', 'chart', 'image'].includes(cmd)) focusGrid();
  });
  $('selFmt').onchange = (e) => { if (e.target.value !== '__custom') setNumFmt(e.target.value); focusGrid(); };
  const SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72];
  function applySizeInput(back) {
    const inp = $('selSize'); const n = parseFloat(String(inp.value).replace(',', '.'));
    if (!isFinite(n) || n < 1 || n > 409) { toast('Ukuran huruf harus angka 1 sampai 409'); inp.value = String(activeStyle().fs || 11); return; }
    const v = Math.round(n * 2) / 2; inp.value = String(v);
    if (v !== (activeStyle().fs || 11)) setFontSize(v);
    if (back) focusGrid();
  }
  $('selSize').addEventListener('keydown', (e) => {
    e.stopPropagation();
    const inp = e.target;
    if (e.key === 'Enter') { e.preventDefault(); applySizeInput(true); }
    else if (e.key === 'Escape') { inp.value = String(activeStyle().fs || 11); focusGrid(); }
    else if (e.key === 'ArrowUp' || e.key === 'ArrowDown') {
      e.preventDefault(); const cur = parseFloat(String(inp.value).replace(',', '.')) || 11;
      const nx = e.key === 'ArrowUp' ? (SIZES.find((s) => s > cur) || Math.min(409, cur + 4)) : ([...SIZES].reverse().find((s) => s < cur) || Math.max(1, cur - 1));
      inp.value = String(nx); applySizeInput(false);
    }
  });
  $('selSize').addEventListener('focus', (e) => { if (edit) commitEdit(); setTimeout(() => e.target.select(), 0); });
  $('selSize').addEventListener('change', () => applySizeInput(false));
  function sizeMenu(x, y) {
    const cur = activeStyle().fs || 11;
    openMenu(SIZES.map((s) => [(s === cur ? '✓ ' : '') + s, () => { $('selSize').value = String(s); setFontSize(s); updateUI(); }]), x, y);
  }
  $('zoom').onchange = (e) => setZoom(+e.target.value);
  function setZoom(z) {
    const v = vp(); const topR = idxAt(geo.rowY, geo.nR, v.sy); const leftC = idxAt(geo.colX, geo.nC, v.sx);
    zoom = Math.max(0.3, Math.min(3, z)); $('zoom').value = String(zoom);
    if (!$('zoom').value) { const o = document.createElement('option'); o.value = String(zoom); o.textContent = Math.round(zoom * 100) + '%'; $('zoom').appendChild(o); $('zoom').value = String(zoom); }
    buildGeo(); scroller.scrollTop = geo.rowY[topR] * zoom; scroller.scrollLeft = geo.colX[leftC] * zoom; requestDraw();
    try { localStorage.setItem('amjsheet.zoom', String(zoom)); } catch (e) { /* abaikan */ }
  }

  // ================= dialog =================
  function esc(s) { return String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }
  function escRe(s) { return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }
  function modal(html, side) {
    const bg = $('modalBg'); $('modal').innerHTML = html; bg.hidden = false;
    bg.style.alignItems = side ? 'flex-start' : 'center'; bg.style.justifyContent = side ? 'flex-end' : 'center';
    bg.style.background = side ? 'transparent' : ''; bg.style.pointerEvents = side ? 'none' : ''; $('modal').style.pointerEvents = 'auto';
    $('modal').style.marginTop = side ? '90px' : ''; $('modal').style.maxWidth = side ? '380px' : '';
  }
  function closeModal() { $('modalBg').hidden = true; $('modal').innerHTML = ''; $('modal').onclick = null; focusGrid(); }
  $('modalBg').addEventListener('mousedown', (e) => { if (e.target === $('modalBg')) closeModal(); });
  document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && !$('modalBg').hidden) { closeModal(); e.preventDefault(); } }, true);
  function confirmBox(title, msg, okLabel, fn) {
    modal('<h2>' + esc(title) + '</h2><p>' + esc(msg) + '</p><div class="row"><button class="btn" data-x="no">Batal</button><button class="btn primary" data-x="ok">' + esc(okLabel) + '</button></div>');
    $('modal').onclick = (e) => { const b = e.target.closest('[data-x]'); if (!b) return; closeModal(); if (b.dataset.x === 'ok') fn(); };
    $('modal').querySelector('.primary').focus();
  }
  function fnDialog() {
    const names = FN_NAMES;
    modal('<h2>Sisipkan fungsi</h2><input type="search" id="fnq" placeholder="Cari fungsi, mis. jumlah, cari, tanggal…"><div class="fnlist" id="fnl"></div><div class="row"><button class="btn" data-x="close">Tutup</button></div>');
    const render = (q) => {
      q = q.toLowerCase();
      $('fnl').innerHTML = names.filter((n) => !q || n.toLowerCase().includes(q) || (HLP()[n] && HLP()[n][1].toLowerCase().includes(q)))
        .sort((a, b) => (HLP()[b] ? 1 : 0) - (HLP()[a] ? 1 : 0) || a.localeCompare(b))
        .map((n) => '<div data-n="' + n + '"><b>' + n + '(' + (HLP()[n] ? esc(HLP()[n][0]) : '…') + ')</b>' + (HLP()[n] ? '<small>' + esc(HLP()[n][1]) + '</small>' : '') + '</div>').join('');
    };
    render(''); $('fnq').oninput = (e) => render(e.target.value); $('fnq').focus();
    $('modal').onclick = (e) => {
      if (e.target.closest('[data-x]')) return closeModal();
      const d = e.target.closest('[data-n]'); if (!d) return;
      const n = d.dataset.n; closeModal();
      if (edit) { const el = activeInput(); const p = el.selectionStart; const ins = n + '('; setEditText(edit.text.slice(0, p) + ins + edit.text.slice(el.selectionEnd), null); el.focus(); el.setSelectionRange(p + ins.length, p + ins.length); }
      else startEdit('=' + n + '(', 'edit');
    };
  }
  function customFmtDialog() {
    const cur = activeStyle().nf || 'General';
    const sample = engine.value(si, sel.ar, sel.ac);
    modal('<h2>Format angka kustom</h2><label>Kode format (seperti di Excel)</label><input type="text" id="cf" value="' + esc(cur) + '"><p id="cfp" style="color:#667085">Contoh: <code>#,##0</code> · <code>"Rp "#,##0</code> · <code>0.00%</code> · <code>dd/mm/yyyy</code> · <code>#,##0;[Red]-#,##0</code></p><p>Pratinjau: <b id="cfv"></b></p><div class="row"><button class="btn" data-x="no">Batal</button><button class="btn primary" data-x="ok">Terapkan</button></div>');
    const upd = () => { try { $('cfv').textContent = SF.formatValue(sample === null ? 1234567.891 : sample, $('cf').value).t; } catch (e) { $('cfv').textContent = '?'; } };
    $('cf').oninput = upd; upd(); $('cf').focus();
    $('modal').onclick = (e) => { const b = e.target.closest('[data-x]'); if (!b) return; const v = $('cf').value.trim(); closeModal(); if (b.dataset.x === 'ok') setNumFmt(v || 'General'); };
  }
  function sizeDialog(axis) {
    const sh = S(); const cur = axis === 'c' ? colWidth(sh, sel.ac) : rowHeight(sh, sel.ar);
    modal('<h2>' + (axis === 'c' ? 'Lebar kolom' : 'Tinggi baris') + '</h2><label>Ukuran (piksel)</label><input type="text" id="sz" value="' + Math.round(cur) + '" inputmode="numeric"><div class="row"><button class="btn" data-x="no">Batal</button><button class="btn primary" data-x="ok">Terapkan</button></div>');
    $('sz').focus(); $('sz').select();
    $('modal').onclick = (e) => {
      const b = e.target.closest('[data-x]'); if (!b) return; const v = Math.round(+$('sz').value); closeModal();
      if (b.dataset.x !== 'ok' || !(v >= 0 && v < 2000)) return;
      pushUndo(); const g = effRange(selRange());
      if (axis === 'c') for (let c = g.c1; c <= g.c2; c++) sh.colW[c] = v; else for (let r = g.r1; r <= g.r2; r++) { sh.rowH[r] = v; sh.rowUser[r] = 1; }
      changed(true);
    };
  }
  function dedupeDialog() {
    if (edit) commitEdit();
    const g = selRange(); let reg = g.r2 > g.r1 && !isFullCols(g) ? effRange(g) : currentRegion(sel.ar, sel.ac);
    if (reg.r2 <= reg.r1) return toast('Pilih tabel datanya dulu');
    const hdr = looksLikeHeader(reg, reg.c1);
    modal('<h2>Hapus baris duplikat</h2><p>Area: <b>' + FX.rangeAddr(reg.r1, reg.c1, reg.r2, reg.c2) + '</b> (' + (reg.r2 - reg.r1 + 1) + ' baris)</p><label class="check"><input type="checkbox" id="dh"' + (hdr ? ' checked' : '') + '> Baris pertama adalah judul</label><label>Dianggap sama bila kolom ini sama</label><div id="dcols" style="max-height:180px;overflow:auto">' +
      Array.from({ length: reg.c2 - reg.c1 + 1 }, (_, j) => '<label class="check"><input type="checkbox" data-c="' + (reg.c1 + j) + '" checked> ' + L('Kolom ', 'Column ') + FX.colName(reg.c1 + j) + (hdr ? ' — ' + esc(displayText(si, reg.r1, reg.c1 + j)) : '') + '</label>').join('') +
      '</div><div class="row"><button class="btn" data-x="no">Batal</button><button class="btn primary" data-x="ok">Hapus duplikat</button></div>');
    $('modal').onclick = (e) => {
      const b = e.target.closest('[data-x]'); if (!b) return;
      const useHdr = $('dh').checked; const cols = [...$('dcols').querySelectorAll('input:checked')].map((x) => +x.dataset.c);
      closeModal(); if (b.dataset.x !== 'ok' || !cols.length) return;
      const sh = S(); const r0 = reg.r1 + (useHdr ? 1 : 0);
      const seen = new Set(); const keep = [];
      for (let r = r0; r <= reg.r2; r++) { const k = cols.map((c) => { const v = engine.value(si, r, c); return typeof v === 'string' ? 's' + v.trim().toLowerCase() : String(v); }).join('\u0001'); if (seen.has(k)) continue; seen.add(k); keep.push(r); }
      const removed = reg.r2 - r0 + 1 - keep.length;
      if (!removed) return toast('Tidak ada baris duplikat');
      pushUndo();
      const rows = keep.map((r) => { const a = []; for (let c = reg.c1; c <= reg.c2; c++) a.push(getCell(sh, r, c)); return { r, a }; });
      for (let r = r0; r <= reg.r2; r++) for (let c = reg.c1; c <= reg.c2; c++) sh.cells.delete(KEY(r, c));
      rows.forEach((row, i) => row.a.forEach((cell, j) => { if (cell) sh.cells.set(KEY(r0 + i, reg.c1 + j), cell.f ? { ...cell, f: FX.shiftFormula(cell.f, r0 + i - row.r, 0) } : cell); }));
      changed(true); toast(removed + ' baris duplikat dihapus, ' + keep.length + ' baris unik tersisa');
    };
  }
  function keysDialog() {
    const rows = [['Enter / Tab', 'Simpan isi & pindah ke bawah / kanan'], ['F2 / klik dua kali', 'Edit sel'], ['Alt+Enter', 'Baris baru di dalam sel'], ['Ctrl+Enter', 'Isi semua sel terpilih dengan teks yang sama'], ['Esc', 'Batal edit'],
      ['Ctrl+Panah', 'Lompat ke ujung data'], ['Shift+Panah', 'Perluas pilihan'], ['Ctrl+A', 'Pilih semua'], ['Ctrl+Spasi / Shift+Spasi', 'Pilih kolom / baris'],
      ['Ctrl+C / X / V', 'Salin / potong / tempel (bisa dari & ke Excel)'], ['Ctrl+Z / Ctrl+Y', 'Urungkan / ulangi'], ['Ctrl+D / Ctrl+R', 'Isi ke bawah / ke kanan'], ['Delete', 'Hapus isi'],
      ['Ctrl+B / I / U', 'Tebal / miring / garis bawah'], ['Alt+=', 'Jumlah otomatis'], ['Ctrl+;', 'Tanggal hari ini'], ['Ctrl+F / Ctrl+H', 'Cari / ganti'], ['Ctrl+S', 'Simpan .xlsx'], ['Ctrl+O', 'Buka file'], ['Ctrl+P', 'Cetak / PDF'],
      ['Ketik =', 'Mulai rumus. Klik sel lain untuk memasukkan alamatnya'], ['Seret kotak kecil di pojok pilihan', 'Isi seri: 1,2,3 · Senin, Selasa · Jan, Feb']];
    modal('<h2>Pintasan keyboard</h2><table class="kbd-table">' + rows.map(([a, b]) => '<tr><td>' + esc(a) + '</td><td>' + esc(b) + '</td></tr>').join('') + '</table><div class="row"><button class="btn primary" data-x="ok">Tutup</button></div>');
    $('modal').onclick = (e) => { if (e.target.closest('[data-x]')) closeModal(); };
  }
  function langMenu(x, y) {
    const cur = window.I18N ? I18N.lang : 'id';
    openMenu([[(cur === 'id' ? '✓ ' : '') + 'Bahasa Indonesia', () => setLang('id')], [(cur === 'en' ? '✓ ' : '') + 'English', () => setLang('en')]], x, y);
  }
  function setLang(l) {
    if (!window.I18N) return;
    I18N.set(l); updateLangLink();
    for (const o of chartEls.values()) o.ch = null; // gambar ulang grafik (teks di kanvas)
    renderTabs(); updateUI(); requestDraw();
    toast(l === 'en' ? 'Language: English' : 'Bahasa: Indonesia');
  }
  function updateLangLink() { const a = $('langLink'); if (a) a.textContent = window.I18N && I18N.lang === 'en' ? '🌐 Bahasa Indonesia' : '🌐 English'; }
  if ($('langLink')) { $('langLink').onclick = (e) => { e.preventDefault(); setLang(window.I18N && I18N.lang === 'en' ? 'id' : 'en'); }; updateLangLink(); }
  function aboutDialog() {
    if (window.I18N && I18N.lang === 'en') {
      modal('<h2>Amajing Sheet</h2><p>A free spreadsheet that runs in the browser, with no account and no internet needed after the first visit. Data is saved automatically on this device only.</p><p>Opens and saves Excel <b>.xlsx</b> and CSV files, with ' + FN_NAMES.length + ' formula functions (SUM, IF, VLOOKUP, XLOOKUP, SUMIFS, etc.), charts, pictures, Rupiah & Indonesian date formats, filter, sort, freeze panes and merged cells.</p><p style="color:#667085">Not supported yet: pivot tables, conditional formatting, macros. When an Excel file has these, they are not shown.</p><p>Made by Amajing Labs.</p><div class="row"><button class="btn primary" data-x="ok">Close</button></div>');
      $('modal').onclick = (e) => { if (e.target.closest('[data-x]')) closeModal(); };
      return;
    }
    modal('<h2>Amajing Sheet</h2><p>Spreadsheet gratis yang berjalan di browser, tanpa akun dan tanpa internet setelah dibuka sekali. Data tersimpan otomatis di perangkat ini saja.</p><p>Bisa membuka dan menyimpan file Excel <b>.xlsx</b> dan CSV, ' + FN_NAMES.length + ' fungsi rumus (SUM, IF, VLOOKUP, XLOOKUP, SUMIFS, dll.), grafik, gambar, format Rupiah & tanggal Indonesia, filter, urut, bekukan baris, gabung sel.</p><p style="color:#667085">Belum didukung: pivot table, format bersyarat, makro. Saat membuka file Excel, bagian itu tidak ikut tampil.</p><p>Dibuat oleh Amajing Labs.</p><div class="row"><button class="btn primary" data-x="ok">Tutup</button></div>');
    $('modal').onclick = (e) => { if (e.target.closest('[data-x]')) closeModal(); };
  }

  // ================= ukuran kolom otomatis =================
  function autoFitCol(c) {
    const sh = S(); let w = 0; let n = 0;
    for (const [k, cell] of sh.cells) {
      const r = Math.floor(k / MAXC); if (k - r * MAXC !== c || !hasContent(cell) || mergeAt(sh, r, c)) continue;
      if (++n > 20000) break;
      const st = styleOf(cell); ctx.font = fontFor(st);
      const t = SF.formatValue(engine.value(si, r, c), st.nf).t;
      if (st.wrap) continue;
      w = Math.max(w, ctx.measureText(t.split('\n')[0]).width + (sh.filter && r === sh.filter.r ? 22 : 0));
    }
    if (!n) return;
    sh.colW[c] = Math.min(600, Math.max(30, Math.ceil(w + 12)));
  }
  function autoFitSelCols() { const g = effRange(selRange()); pushUndo(); for (let c = g.c1; c <= g.c2; c++) autoFitCol(c); changed(true); }

  // ================= grafik =================
  const CH = window.SheetChart;
  let selChart = null; let chartSeq = 0; let cp = null;
  const chartId = () => 'g' + Date.now().toString(36) + (chartSeq++).toString(36);
  const chartLayer = document.createElement('div'); chartLayer.className = 'chart-layer'; gridWrap.insertBefore(chartLayer, editor);
  const panes = [0, 1, 2, 3].map(() => { const p = document.createElement('div'); p.className = 'chart-pane'; chartLayer.appendChild(p); return p; });
  const chartTip = document.createElement('div'); chartTip.className = 'chart-tip'; chartTip.hidden = true; document.body.appendChild(chartTip);
  const chartEls = new Map();
  const chartById = (id) => (S().charts || []).find((c) => c.id === id) || null;

  function absRef(sheetName, r1, c1, r2, c2) {
    const A = (r, c) => '$' + FX.colName(c) + '$' + (r + 1);
    return FX.quoteSheet(sheetName) + '!' + A(r1, c1) + (r1 === r2 && c1 === c2 ? '' : ':' + A(r2, c2));
  }
  function readRef(ref, defSi) {
    if (!ref) return null;
    let toks; try { toks = FX.tokenize(String(ref).trim().replace(/^=/, '')); } catch (e) { return null; }
    if (toks.length !== 1 || toks[0].t !== 'ref') return null;
    const t = toks[0]; const s = t.sheet != null ? engine.api.findSheet(t.sheet) : defSi;
    if (s == null || s < 0 || !wb.sheets[s]) return null;
    const b = engine.bounds(s);
    return { si: s, r1: t.r1, c1: t.c1, r2: Math.min(t.r2, Math.max(t.r1, b.r)), c2: Math.min(t.c2, Math.max(t.c1, b.c)) };
  }
  function refCells(g, all) {
    const out = []; const sh = wb.sheets[g.si];
    for (let r = g.r1; r <= g.r2 && out.length < 20000; r++) { if (!all && rowHeight(sh, r) === 0) continue; for (let c = g.c1; c <= g.c2; c++) { if (!all && colWidth(sh, c) === 0) continue; out.push([r, c]); } }
    return out;
  }
  const cNum = (s, r, c) => { const v = engine.value(s, r, c); return typeof v === 'number' && isFinite(v) ? v : null; };
  const cText = (s, r, c) => { const v = engine.value(s, r, c); if (v === null || v === undefined) return ''; if (FX.isErr(v)) return v.code; return SF.formatValue(v, styleOf(getCell(wb.sheets[s], r, c)).nf).t; };
  const cNf = (s, r, c) => styleOf(getCell(wb.sheets[s], r, c)).nf || '';

  /** data siap gambar / siap tulis ke xlsx */
  function chartData(ch, all) {
    const series = []; let cats = null; let xs = null; let nf = ''; let nfX = '';
    (ch.series || []).forEach((s) => {
      let vals; let valRef = null;
      const gv = readRef(s.val, si);
      if (gv) { const cs = refCells(gv, all); vals = cs.map(([r, c]) => cNum(gv.si, r, c)); valRef = s.val; if (!nf) { const p = cs.find(([r, c]) => cNum(gv.si, r, c) !== null); if (p) nf = cNf(gv.si, p[0], p[1]); } }
      else vals = (s.valLit || []).map((x) => (x == null || x === '' || isNaN(+x) ? null : +x));
      let name = s.txt || ''; let nameRef = null;
      const gn = readRef(s.tx, si); if (gn) { name = cText(gn.si, gn.r1, gn.c1); nameRef = s.tx; }
      let cv = null; let cn = null; let catRef = null; let catNum = false;
      const gc = readRef(s.cat, si);
      if (gc) { const cs = refCells(gc, all); cv = cs.map(([r, c]) => cText(gc.si, r, c)); cn = cs.map(([r, c]) => cNum(gc.si, r, c)); catRef = s.cat; catNum = cn.length > 0 && cn.every((x) => x !== null); if (!nfX && cs.length) nfX = cNf(gc.si, cs[0][0], cs[0][1]); }
      else if (s.catLit) { cv = s.catLit.map((x) => (x == null ? '' : String(x))); cn = s.catLit.map((x) => (x == null || x === '' || isNaN(+x) ? null : +x)); catNum = !!s.catNum; }
      if (!cats && cv) { cats = cv; xs = cn; }
      series.push({ name, nameRef, vals, valRef, catVals: cv ? (catNum ? cn : cv) : null, catRef, catNum });
    });
    const colors = series.map((_, i) => (ch.colors && ch.colors[i]) || CH.PALETTE[i % CH.PALETTE.length]);
    const n = series[0] ? series[0].vals.length : 0;
    const ptColors = CH.isPie(ch.type) ? Array.from({ length: n }, (_, i) => (ch.ptColors && ch.ptColors[i]) || CH.PALETTE[i % CH.PALETTE.length]) : (ch.ptColors || null);
    return { type: ch.type, title: ch.title, legend: ch.legend, labels: ch.labels, cats, xs, series, nf, nfX, colors, ptColors };
  }

  /** susun seri dari satu rentang, seperti Excel */
  function seriesFromRange(g, byRow, type) {
    const sh = wb.sheets[g.si];
    const isText = (r, c) => { const v = engine.value(g.si, r, c); return typeof v === 'string' && v !== ''; };
    const isDate = (r, c) => SF.isDateCode(cNf(g.si, r, c));
    const empty = (r, c) => { const v = engine.value(g.si, r, c); return v === null || v === undefined || v === ''; };
    if (byRow == null) byRow = (g.c2 - g.c1) > (g.r2 - g.r1);
    const L = byRow ? { a1: g.c1, a2: g.c2, b1: g.r1, b2: g.r2, at: (a, b) => [b, a] } : { a1: g.r1, a2: g.r2, b1: g.c1, b2: g.c2, at: (a, b) => [a, b] };
    let hdr = false;
    if (L.a2 > L.a1) for (let b = L.b1; b <= L.b2; b++) { const [r, c] = L.at(L.a1, b); if (isText(r, c)) { hdr = true; break; } }
    const d1 = hdr ? L.a1 + 1 : L.a1;
    let cat = false;
    if (L.b2 > L.b1) {
      if (type === 'scatter') cat = true;
      else { const [r0, c0] = L.at(L.a1, L.b1); if (hdr && empty(r0, c0)) cat = true; else for (let a = d1; a <= L.a2; a++) { const [r, c] = L.at(a, L.b1); if (isText(r, c) || isDate(r, c)) { cat = true; break; } } }
    }
    const ref = (a1, b1, a2, b2) => { const [r1, c1] = L.at(a1, b1); const [r2, c2] = L.at(a2, b2); return absRef(sh.name, Math.min(r1, r2), Math.min(c1, c2), Math.max(r1, r2), Math.max(c1, c2)); };
    const s1 = cat ? L.b1 + 1 : L.b1; const series = [];
    if (d1 <= L.a2) {
      for (let b = s1; b <= L.b2 && series.length < 40; b++) {
        const s = { val: ref(d1, b, L.a2, b) };
        if (hdr) s.tx = ref(L.a1, b, L.a1, b); else s.txt = 'Seri ' + (b - s1 + 1);
        if (cat) s.cat = ref(d1, L.b1, L.a2, L.b1);
        series.push(s);
      }
    }
    const [cr, cc] = L.at(d1, L.b1);
    return { series: series.filter(hasNumbers), byRow, dateCats: cat && isDate(cr, cc) };
  }
  function hasNumbers(s) { const g = readRef(s.val, si); if (!g) return false; for (const [r, c] of refCells(g, true)) if (cNum(g.si, r, c) !== null) return true; return false; }
  function splitAreas(txt) { const out = []; let q = false; let cur = ''; for (const ch of String(txt)) { if (ch === "'") q = !q; if (!q && (ch === ',' || ch === ';')) { out.push(cur); cur = ''; } else cur += ch; } out.push(cur); return out.map((x) => x.trim()).filter(Boolean); }
  /** beberapa area (mis. B1:B6, F1:F6) — dibaca per kolom */
  function seriesFromAreas(areas, type) {
    const cols = [];
    for (const g of areas) for (let c = g.c1; c <= g.c2; c++) cols.push({ si: g.si, c, r1: g.r1, r2: g.r2 });
    if (!cols.length) return { series: [], byRow: false };
    const val = (k, r) => engine.value(cols[k].si, r, cols[k].c);
    const isText = (k, r) => { const v = val(k, r); return typeof v === 'string' && v !== ''; };
    let hdr = false; for (let k = 0; k < cols.length; k++) if (cols[k].r2 > cols[k].r1 && isText(k, cols[k].r1)) { hdr = true; break; }
    const h = hdr ? 1 : 0;
    let cat = false;
    if (cols.length > 1) { const c0 = cols[0]; if (type === 'scatter') cat = true; else for (let r = c0.r1 + h; r <= c0.r2; r++) if (isText(0, r) || SF.isDateCode(cNf(c0.si, r, c0.c))) { cat = true; break; } }
    const R = (k, a, b) => absRef(wb.sheets[cols[k].si].name, a, cols[k].c, b, cols[k].c);
    const series = [];
    for (let k = cat ? 1 : 0; k < cols.length && series.length < 40; k++) {
      const c = cols[k]; if (c.r1 + h > c.r2) continue;
      const s = { val: R(k, c.r1 + h, c.r2) };
      if (hdr) s.tx = R(k, c.r1, c.r1); else s.txt = 'Seri ' + (series.length + 1);
      if (cat) s.cat = R(0, cols[0].r1 + h, cols[0].r2);
      series.push(s);
    }
    return { series: series.filter(hasNumbers), byRow: false };
  }

  // --- posisi ---
  const absX = (ch) => geo.colX[Math.min(ch.a.c, geo.nC)] + ch.a.dx;
  const absY = (ch) => geo.rowY[Math.min(ch.a.r, geo.nR)] + ch.a.dy;
  function setAbs(ch, x, y) {
    x = Math.max(0, x); y = Math.max(0, y);
    if (x + (ch.w || 0) > geo.colX[geo.nC] - 50 || y + (ch.h || 0) > geo.rowY[geo.nR] - 50) { const sh = S(); sh._nC = Math.min(MAXC, geo.nC + 10); sh._nR = Math.min(MAXR, geo.nR + 200); buildGeo(); }
    const c = idxAt(geo.colX, geo.nC, x); const r = idxAt(geo.rowY, geo.nR, y);
    ch.a = { c, dx: Math.round(x - geo.colX[c]), r, dy: Math.round(y - geo.rowY[r]) };
  }

  // --- gambar ---
  function makeChartEl(id, pic) {
    const el = document.createElement('div'); el.className = pic ? 'chart pic' : 'chart'; el.dataset.id = id;
    el.innerHTML = (pic ? '<img alt="" draggable="false">' : '<canvas></canvas>') + ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'].map((h) => '<i class="h" data-h="' + h + '"></i>').join('');
    return { el, cv: el.firstChild, ch: null };
  }
  function drawCharts(v) {
    const list = S().charts || []; const seen = new Set(); const hw = geo.hw;
    const pr = [[hw + v.fw, HH + v.fh, v.W - hw - v.fw, v.H - HH - v.fh], [hw, HH + v.fh, v.fw, v.H - HH - v.fh], [hw + v.fw, HH, v.W - hw - v.fw, v.fh], [hw, HH, v.fw, v.fh]];
    pr.forEach((p, i) => { const s = panes[i].style; s.left = p[0] * zoom + 'px'; s.top = p[1] * zoom + 'px'; s.width = Math.max(0, p[2]) * zoom + 'px'; s.height = Math.max(0, p[3]) * zoom + 'px'; });
    const dprZ = (window.devicePixelRatio || 1) * zoom;
    list.forEach((ch, idx) => {
      if (!ch || !ch.a) return;
      const pic = isImg(ch);
      if (pic && (ch.mode === 'cell' || (ch.mode === 'under' && selChart !== ch.id))) return;
      seen.add(ch.id);
      let o = chartEls.get(ch.id); if (!o) { o = makeChartEl(ch.id, pic); chartEls.set(ch.id, o); }
      const pi = (ch.a.r < v.fr ? 2 : 0) + (ch.a.c < v.fc ? 1 : 0);
      if (o.el.parentNode !== panes[pi]) panes[pi].appendChild(o.el);
      const p = pr[pi];
      const x = (Math.min(ch.a.c, geo.nC) < v.fc ? hw + geo.colX[ch.a.c] : hw + geo.colX[Math.min(ch.a.c, geo.nC)] - v.sx) + ch.a.dx - p[0];
      const y = (Math.min(ch.a.r, geo.nR) < v.fr ? HH + geo.rowY[ch.a.r] : HH + geo.rowY[Math.min(ch.a.r, geo.nR)] - v.sy) + ch.a.dy - p[1];
      const st = o.el.style;
      st.transform = 'translate(' + (x * zoom) + 'px,' + (y * zoom) + 'px)'; st.width = ch.w * zoom + 'px'; st.height = ch.h * zoom + 'px'; st.zIndex = idx + 1;
      o.el.classList.toggle('on', selChart === ch.id);
      if (pic) { o.el.classList.toggle('under', ch.mode === 'under'); if (o.src !== ch.src) { o.cv.src = ch.src; o.src = ch.src; } return; }
      const visible = x + ch.w > 0 && y + ch.h > 0 && x < p[2] && y < p[3];
      if (visible && (o.ch !== ch || o.gen !== engine.gen || o.w !== ch.w || o.h !== ch.h || o.z !== dprZ)) {
        try { o.hits = CH.render(o.cv, chartData(ch), ch.w, ch.h, dprZ); } catch (e) { console.error(e); o.hits = []; }
        o.ch = ch; o.gen = engine.gen; o.w = ch.w; o.h = ch.h; o.z = dprZ;
      }
    });
    for (const [id, o] of chartEls) if (!seen.has(id)) { o.el.remove(); chartEls.delete(id); }
  }
  function chartCanvas(ch, scale) {
    const cv = document.createElement('canvas'); CH.render(cv, chartData(ch), ch.w, ch.h, scale || 2); return cv;
  }

  // --- pilih / ubah ---
  function selectChart(id) { if (edit) commitEdit(); selChart = id; chartTip.hidden = true; focusGrid(); requestDraw(); }
  function deselectChart() { if (selChart) { selChart = null; requestDraw(); } }
  function deleteChart(id) { const was0 = chartById(id); pushUndo(); S().charts = (S().charts || []).filter((c) => c.id !== id); const was = was0; if (selChart === id) selChart = null; changed(); toast(isImg(was) ? 'Gambar dihapus' : 'Grafik dihapus'); }
  function duplicateChart(ch) {
    pushUndo(); const n = JSON.parse(JSON.stringify(ch)); n.id = chartId();
    S().charts.push(n); setAbs(n, absX(ch) + 24, absY(ch) + 24); selChart = n.id; changed();
  }
  function reorderChart(ch, front) { pushUndo(); const l = S().charts.filter((c) => c !== ch); if (front) l.push(ch); else l.unshift(ch); S().charts = l; changed(); }
  function downloadChart(ch) {
    chartCanvas(ch, 2).toBlob((b) => { if (b) download(b, (ch.title || 'Grafik').replace(/[\\/:*?"<>|]/g, '-') + '.png'); }, 'image/png');
  }
  function mapChartRefs(ch, fn) {
    const m = (x) => (x ? fn(x) : x);
    return { ...ch, src: m(ch.src), series: (ch.series || []).map((s) => ({ ...s, tx: m(s.tx), cat: m(s.cat), val: m(s.val) })) };
  }
  const viaFormula = (f) => (ref) => { const out = f('=' + ref); return out[0] === '=' ? out.slice(1) : out; };

  chartLayer.addEventListener('pointerdown', (e) => {
    const el = e.target.closest('.chart'); if (!el) return;
    const ch = chartById(el.dataset.id); if (!ch) return;
    e.preventDefault(); e.stopPropagation(); closeMenu(); chartTip.hidden = true;
    if (edit) commitEdit();
    const hnd = e.target.closest('.h');
    if (e.pointerType === 'touch' && selChart !== ch.id) cp = { mode: 'pan', id: ch.id, x: e.clientX, y: e.clientY, sl: scroller.scrollLeft, st: scroller.scrollTop };
    else {
      selectChart(ch.id);
      if (e.button !== 0) return;
      cp = { mode: hnd ? 'resize' : 'move', h: hnd ? hnd.dataset.h : '', id: ch.id, x: e.clientX, y: e.clientY, ax: absX(ch), ay: absY(ch), w: ch.w, h0: ch.h, snap: snapshot() };
    }
    window.addEventListener('pointermove', chartDrag); window.addEventListener('pointerup', chartUp, { once: true });
  });
  function chartDrag(e) {
    if (!cp) return;
    const dx = (e.clientX - cp.x) / zoom; const dy = (e.clientY - cp.y) / zoom;
    if (!cp.moved && Math.hypot(e.clientX - cp.x, e.clientY - cp.y) < 3) return;
    cp.moved = true;
    if (cp.mode === 'pan') { scroller.scrollLeft = cp.sl - (e.clientX - cp.x); scroller.scrollTop = cp.st - (e.clientY - cp.y); return; }
    const ch = chartById(cp.id); if (!ch) return;
    if (cp.mode === 'move') setAbs(ch, cp.ax + dx, cp.ay + dy);
    else {
      let x1 = cp.ax; let y1 = cp.ay; let x2 = cp.ax + cp.w; let y2 = cp.ay + cp.h0; const h = cp.h;
      const mw = isImg(ch) ? 16 : 80; const mh = isImg(ch) ? 16 : 60;
      if (h.includes('w')) x1 = Math.min(x2 - mw, Math.max(0, x1 + dx)); if (h.includes('e')) x2 = Math.max(x1 + mw, x2 + dx);
      if (h.includes('n')) y1 = Math.min(y2 - mh, Math.max(0, y1 + dy)); if (h.includes('s')) y2 = Math.max(y1 + mh, y2 + dy);
      if (isImg(ch) && h.length === 2) { const ratio = cp.h0 / cp.w; const nh = (x2 - x1) * ratio; if (h.includes('n')) y1 = y2 - nh; else y2 = y1 + nh; if (y1 < 0) { y1 = 0; } }
      ch.w = Math.round(x2 - x1); ch.h = Math.round(y2 - y1); setAbs(ch, x1, y1);
    }
    requestDraw();
  }
  function chartUp() {
    window.removeEventListener('pointermove', chartDrag);
    const p = cp; cp = null; if (!p) return;
    if (p.mode === 'pan') { if (!p.moved) selectChart(p.id); return; }
    if (p.moved) { undoStack.push(p.snap); redoStack.length = 0; dirty = true; scheduleSave(); requestDraw(); }
  }
  chartLayer.addEventListener('dblclick', (e) => { const el = e.target.closest('.chart'); const ch = el && chartById(el.dataset.id); if (ch) { e.preventDefault(); if (isImg(ch)) imageMenu(ch, e.clientX, e.clientY); else chartDialog(ch); } });
  chartLayer.addEventListener('contextmenu', (e) => {
    const el = e.target.closest('.chart'); const ch = el && chartById(el.dataset.id); if (!ch) return;
    e.preventDefault(); selectChart(ch.id);
    if (isImg(ch)) { imageMenu(ch, e.clientX, e.clientY); return; }
    openMenu([['Edit grafik…', () => chartDialog(ch), false, 'Enter'], ['Duplikat', () => duplicateChart(ch)], ['Unduh sebagai gambar (PNG)', () => downloadChart(ch)], '-',
      ['Bawa ke depan', () => reorderChart(ch, true)], ['Kirim ke belakang', () => reorderChart(ch, false)], '-', ['Hapus grafik', () => deleteChart(ch.id), false, 'Delete']], e.clientX, e.clientY);
  });
  chartLayer.addEventListener('pointermove', (e) => {
    if (cp || pointer || e.pointerType !== 'mouse') return;
    const el = e.target.closest('.chart'); const o = el && chartEls.get(el.dataset.id);
    if (!o || !o.hits || e.target.closest('.h')) { chartTip.hidden = true; return; }
    const rc = el.getBoundingClientRect(); const h = CH.hitTest(o.hits, (e.clientX - rc.left) / zoom, (e.clientY - rc.top) / zoom);
    if (!h) { chartTip.hidden = true; return; }
    chartTip.textContent = h.t; chartTip.hidden = false;
    const tw = chartTip.offsetWidth; chartTip.style.left = Math.min(innerWidth - tw - 6, e.clientX + 14) + 'px'; chartTip.style.top = Math.max(4, e.clientY - 34) + 'px';
  });
  chartLayer.addEventListener('pointerleave', () => { chartTip.hidden = true; }, true);
  scroller.addEventListener('pointerleave', () => { if (hoverCell) { hoverCell = null; positionNotePop(); } });
  chartLayer.addEventListener('wheel', (e) => {
    if (!e.target.closest('.chart')) return;
    e.preventDefault();
    if (e.ctrlKey) { setZoom(Math.round((zoom * (e.deltaY < 0 ? 1.1 : 0.9)) * 20) / 20); return; }
    const k = e.deltaMode === 1 ? 20 : 1;
    scroller.scrollTop += e.deltaY * k; scroller.scrollLeft += (e.deltaX || 0) * k;
  }, { passive: false });

  // --- dialog sisip / edit ---
  function chartDialog(ch) {
    if (edit) commitEdit();
    const isNew = !ch; const homeSi = si; const sheetName = S().name;
    const f = ch ? { type: ch.type || 'col', title: ch.title || '', legend: ch.legend || 'auto', labels: !!ch.labels, byRow: !!ch.byRow } : { type: 'col', title: '', legend: 'auto', labels: false, byRow: false };
    let srcText = ''; let place = null;
    const showRef = (ref) => { if (splitAreas(ref).length > 1) return splitAreas(ref).map(showRef).join(', '); const g = readRef(ref, homeSi); if (!g) return ref ? String(ref) : ''; return (g.si !== homeSi ? FX.quoteSheet(wb.sheets[g.si].name) + '!' : '') + FX.rangeAddr(g.r1, g.c1, g.r2, g.c2); };
    if (isNew) {
      const sr = selRange(); let r = effRange(sr);
      if (r.r1 === r.r2 && r.c1 === r.c2) {
        r = currentRegion(sr.r1, sr.c1);
        // buang baris "Total" di bawah (sel kategorinya kosong)
        if (r.r2 > r.r1 + 1 && !hasContent(getCell(S(), r.r2, r.c1))) { let tot = false; for (let c = r.c1; c <= r.c2; c++) { const v = engine.value(si, r.r2, c); if (typeof v === 'string' && /^(total|jumlah|grand total|sub ?total)\b/i.test(v.trim())) tot = true; } if (tot) r = { ...r, r2: r.r2 - 1 }; }
      }
      if (r.r1 === r.r2 && r.c1 === r.c2 && !hasContent(getCell(S(), r.r1, r.c1))) return toast('Pilih dulu data yang mau dibuat grafik, mis. kolom nama + kolom angka', 4000);
      const g = { si, ...r }; const res = seriesFromRange(g, null, 'col');
      f.byRow = res.byRow; srcText = FX.rangeAddr(r.r1, r.c1, r.r2, r.c2); place = r;
      if (res.dateCats && (res.byRow ? r.c2 - r.c1 : r.r2 - r.r1) > 10) f.type = 'line';
      if (res.series.length === 1 && res.series[0].tx) { const gn = readRef(res.series[0].tx, si); if (gn) f.title = cText(gn.si, gn.r1, gn.c1); }
    } else srcText = ch.src ? showRef(ch.src) : '';
    const types = CH.TYPES.map((t) => '<button type="button" data-t="' + t.id + '" title="' + esc(t.nama) + '"><svg viewBox="0 0 24 24">' + CH.ICONS[t.id] + '</svg><span>' + esc(t.nama) + '</span></button>').join('');
    modal('<h2>' + (isNew ? 'Sisipkan grafik' : 'Edit grafik') + '</h2><div class="ch-types">' + types + '</div><canvas class="ch-prev" id="chPrev"></canvas>' +
      '<label for="chTitle">Judul</label><input type="text" id="chTitle" maxlength="120" placeholder="(tanpa judul)">' +
      '<label for="chSrc">Data</label><div class="ch-row"><input type="text" id="chSrc" placeholder="' + (!isNew && !ch.src ? 'Dari file (' + (ch.series || []).length + ' seri) — isi untuk mengganti' : 'mis. A1:C7') + '"><button type="button" class="btn" data-x="pick" title="Pilih sel di lembar, lalu klik ini">Pakai pilihan</button></div>' +
      '<div class="ch-grid2"><div><label for="chBy">Seri diambil dari</label><select id="chBy"><option value="c">Kolom</option><option value="r">Baris</option></select></div><div><label for="chLeg">Legenda</label><select id="chLeg"><option value="auto">Otomatis</option><option value="b">Bawah</option><option value="r">Kanan</option><option value="t">Atas</option><option value="none">Sembunyikan</option></select></div></div>' +
      '<label class="check"><input type="checkbox" id="chLbl"> Tampilkan angka di grafik</label><p class="ch-note" id="chNote"></p>' +
      '<div class="row"><button class="btn" data-x="no">Batal</button><button class="btn primary" data-x="ok">' + (isNew ? 'Sisipkan' : 'Simpan') + '</button></div>', true);
    const M = $('modal');
    $('chTitle').value = f.title; $('chSrc').value = srcText; $('chBy').value = f.byRow ? 'r' : 'c'; $('chLeg').value = f.legend; $('chLbl').checked = f.labels;
    let titleTouched = !isNew;
    const build = () => {
      const out = { id: ch ? ch.id : 'preview', type: f.type, title: $('chTitle').value.trim(), legend: $('chLeg').value, labels: $('chLbl').checked, byRow: $('chBy').value === 'r', colors: ch ? ch.colors : null, ptColors: ch ? ch.ptColors : null };
      const txt = $('chSrc').value.trim(); let note = '';
      const parts = splitAreas(txt);
      if (parts.length > 1) {
        const gs = parts.map((p) => readRef(p, homeSi));
        if (gs.some((x) => !x)) { note = 'Alamat data tidak dikenal. Contoh: B1:B6, F1:F6'; out.series = []; out.src = null; }
        else { const res = seriesFromAreas(gs, out.type); out.series = res.series; out.src = gs.map((g) => absRef(wb.sheets[g.si].name, g.r1, g.c1, g.r2, g.c2)).join(','); if (!res.series.length) note = 'Tidak ada kolom angka di data ini.'; if (ch && ch.src !== out.src) { out.colors = null; out.ptColors = null; } }
      } else if (txt) {
        const g = readRef(txt, homeSi);
        if (!g) { note = 'Alamat data tidak dikenal. Contoh: A1:C7 atau Sheet2!B2:D10'; out.series = ch && !ch.src ? ch.series : []; out.src = ch ? ch.src : null; }
        else {
          const res = seriesFromRange(g, out.byRow, out.type); out.series = res.series; out.src = absRef(wb.sheets[g.si].name, g.r1, g.c1, g.r2, g.c2);
          if (!res.series.length) note = 'Tidak ada angka di rentang ini. Pilih kolom/baris yang berisi angka.';
          if (ch && ch.src !== out.src) { out.colors = null; out.ptColors = null; }
        }
      } else { out.series = ch ? ch.series : []; out.src = ch ? ch.src : null; if (isNew) note = 'Isi alamat data dulu.'; }
      if (CH.isPie(out.type) && out.series.length > 1) note = 'Grafik pai hanya memakai seri pertama (' + (chartData({ series: out.series.slice(0, 1) }).series[0].name || 'Seri 1') + ').';
      return { out, note };
    };
    const refresh = () => {
      M.querySelectorAll('.ch-types button').forEach((b) => b.classList.toggle('on', b.dataset.t === f.type));
      const { out, note } = build(); $('chNote').textContent = note;
      if (!titleTouched && isNew && out.series.length === 1 && out.series[0].tx) { const gn = readRef(out.series[0].tx, homeSi); if (gn) { $('chTitle').value = cText(gn.si, gn.r1, gn.c1); out.title = $('chTitle').value; } }
      const cv = $('chPrev'); const w = cv.clientWidth || 340; const h = cv.clientHeight || 200;
      CH.render(cv, chartData(out), w, h, window.devicePixelRatio || 1);
    };
    M.querySelector('.ch-types').onclick = (e) => { const b = e.target.closest('[data-t]'); if (!b) return; f.type = b.dataset.t; refresh(); };
    $('chTitle').oninput = () => { titleTouched = true; refresh(); };
    ['chSrc', 'chBy', 'chLeg', 'chLbl'].forEach((id) => { $(id).oninput = refresh; $(id).onchange = refresh; });
    M.onclick = (e) => {
      const b = e.target.closest('[data-x]'); if (!b) return;
      if (b.dataset.x === 'pick') { const g = effRange(selRange()); $('chSrc').value = (si !== homeSi ? FX.quoteSheet(S().name) + '!' : '') + FX.rangeAddr(g.r1, g.c1, g.r2, g.c2); refresh(); return; }
      if (b.dataset.x === 'no') { closeModal(); return; }
      const { out } = build();
      if (!out.series.length) { $('chNote').textContent = 'Belum ada data angka untuk grafik ini.'; return; }
      closeModal();
      if (si !== homeSi) switchSheet(homeSi);
      pushUndo();
      const sh = S(); if (!sh.charts) sh.charts = [];
      if (isNew) {
        out.id = chartId(); out.w = 480; out.h = 288;
        const v = vp(); const g = place;
        const L = v.sx + v.fw; const R = v.sx + v.W - geo.hw; const T = v.sy + v.fh;
        let x = geo.colX[Math.min(g.c2 + 1, geo.nC)] + 24; let y = geo.rowY[g.r1];
        if (x + out.w > R) { x = geo.colX[g.c1] + 8; y = geo.rowY[Math.min(g.r2 + 1, geo.nR)] + 24; } // tidak muat di kanan → di bawah data
        if (x < L) x = L + 16; if (y < T) y = T + 10;
        setAbs(out, x, y); sh.charts.push(out);
        const B = v.sy + v.H - HH;
        if (y + out.h > B) scroller.scrollTop = Math.max(0, (y + out.h - (v.H - HH) + 20)) * zoom;
        if (x + out.w > R && out.w < R - L) scroller.scrollLeft = Math.max(0, (x + out.w - (v.W - geo.hw) + 20)) * zoom;
      } else { out.a = { ...ch.a }; out.w = ch.w; out.h = ch.h; sh.charts = sh.charts.map((c) => (c.id === ch.id ? out : c)); }
      selChart = out.id; changed();
      toast(isNew ? 'Grafik disisipkan. Seret untuk memindah, tarik sudutnya untuk mengubah ukuran.' : 'Grafik diperbarui', isNew ? 4000 : 2000);
    };
    refresh();
  }

  // ================= gambar sisipan =================
  // disimpan di sh.charts dengan kind:'img' supaya ikut undo, geser baris/kolom, duplikat sheet, simpan otomatis
  const isImg = (o) => !!o && o.kind === 'img';
  const IMG_MODES = { cell: 'Di dalam sel', over: 'Di atas teks', under: 'Di bawah teks' };
  const UNDER_ALPHA = 0.5;
  const imgCache = new Map();
  function imgOf(src) {
    let im = imgCache.get(src);
    if (!im) { im = new Image(); im.onload = () => requestDraw(); im.src = src; imgCache.set(src, im); }
    return im.complete && im.naturalWidth ? im : null;
  }
  function fitIn(nw, nh, w, h, pad) {
    pad = pad || 0; const W = Math.max(1, w - pad * 2); const H = Math.max(1, h - pad * 2);
    const k = Math.min(W / nw, H / nh); const iw = nw * k; const ih = nh * k;
    return { x: (w - iw) / 2, y: (h - ih) / 2, w: iw, h: ih };
  }
  // ================= format bersyarat, daftar pilihan, catatan =================
  // sh.cf = [{ ranges:[{r1,c1,r2,c2}], type, v1, v2, fmt:{bg,fc,b}, colors:[], color }]  — urutan = prioritas
  // sh.dv = [{ ranges, list:[...] | src:'Sheet!$A$1:$A$5', strict }]   sh.notes = { KEY: 'teks' }
  function parseSqref(s) {
    const out = [];
    for (const p of String(s || '').replace(/\$/g, '').trim().split(/[\s,;]+/)) {
      let m = /^([A-Z]{1,3})(\d+)(?::([A-Z]{1,3})(\d+))?$/i.exec(p);
      if (m) { const r1 = +m[2] - 1; const c1 = FX.colIndex(m[1].toUpperCase()); const r2 = m[3] ? +m[4] - 1 : r1; const c2 = m[3] ? FX.colIndex(m[3].toUpperCase()) : c1; out.push({ r1: Math.min(r1, r2), c1: Math.min(c1, c2), r2: Math.max(r1, r2), c2: Math.max(c1, c2) }); continue; }
      m = /^([A-Z]{1,3}):([A-Z]{1,3})$/i.exec(p);
      if (m) { const a = FX.colIndex(m[1].toUpperCase()); const b = FX.colIndex(m[2].toUpperCase()); out.push({ r1: 0, c1: Math.min(a, b), r2: MAXR - 1, c2: Math.max(a, b) }); continue; }
      m = /^(\d+):(\d+)$/.exec(p);
      if (m) { out.push({ r1: Math.min(+m[1], +m[2]) - 1, c1: 0, r2: Math.max(+m[1], +m[2]) - 1, c2: MAXC - 1 }); continue; }
      return null;
    }
    return out.length ? out : null;
  }
  const sqrefText = (ranges) => ranges.map((g) => (g.r1 === 0 && g.r2 >= MAXR - 1 ? FX.colName(g.c1) + ':' + FX.colName(g.c2) : g.c1 === 0 && g.c2 >= MAXC - 1 ? (g.r1 + 1) + ':' + (g.r2 + 1) : FX.rangeAddr(g.r1, g.c1, g.r2, g.c2))).join(' ');
  const inRanges = (ranges, r, c) => ranges.some((g) => r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2);
  const overlaps = (a, b) => a.r1 <= b.r2 && a.r2 >= b.r1 && a.c1 <= b.c2 && a.c2 >= b.c1;
  const selRanges = () => { const g = selRange(); const e = isFullCols(g) || isFullRows(g) ? g : effRange(g); return [{ r1: e.r1, c1: e.c1, r2: e.r2, c2: e.c2 }]; };
  /** geser rentang aturan saat baris/kolom disisip/dihapus */
  function shiftRules(sh, axis, at, delta) {
    const k1 = axis === 'r' ? 'r1' : 'c1'; const k2 = axis === 'r' ? 'r2' : 'c2';
    const adjR = (g) => {
      let a = g[k1]; let b = g[k2];
      if (delta > 0) { if (a >= at) a += delta; if (b >= at) b += delta; }
      else { const n = -delta; const end = at + n - 1; if (a >= at && b <= end) return null; if (a > end) a -= n; else if (a >= at) a = at; if (b > end) b -= n; else if (b >= at) b = at - 1; if (b < a) return null; }
      const lim = (axis === 'r' ? MAXR : MAXC) - 1; const o = { ...g }; o[k1] = Math.min(a, lim); o[k2] = Math.min(b, lim); return o;
    };
    const fix = (list) => (list || []).map((x) => ({ ...x, ranges: x.ranges.map(adjR).filter(Boolean) })).filter((x) => x.ranges.length);
    sh.cf = fix(sh.cf); sh.dv = fix(sh.dv);
    if (sh.notes) {
      const n = {};
      for (const [k, t] of Object.entries(sh.notes)) { let r = Math.floor(+k / MAXC); let c = +k - r * MAXC; let p = axis === 'r' ? r : c; if (delta < 0 && p >= at && p < at - delta) continue; if (p >= at) p += delta; if (axis === 'r') r = p; else c = p; n[KEY(r, c)] = t; }
      sh.notes = n;
    }
  }
  function mapDvRefs(fn) { for (const s of wb.sheets) if (s.dv && s.dv.length) s.dv = s.dv.map((d) => (d.src ? { ...d, src: fn(d.src) } : d)).filter((d) => !d.src || !/#REF!/.test(d.src)); }

  // ---------- format bersyarat ----------
  const CF_FMT = {
    red: { bg: '#FFC7CE', fc: '#9C0006' }, yellow: { bg: '#FFEB9C', fc: '#9C5700' }, green: { bg: '#C6EFCE', fc: '#006100' },
    blue: { bg: '#DDEBF7', fc: '#1F4E78' }, redText: { fc: '#C00000' }, bold: { b: 1 },
  };
  const CF_FMT_NAMES = { red: 'Isi merah muda, teks merah tua', yellow: 'Isi kuning, teks kuning tua', green: 'Isi hijau, teks hijau tua', blue: 'Isi biru muda, teks biru tua', redText: 'Teks merah', bold: 'Teks tebal' };
  const CF_FMT_EN = { red: 'Light red fill, dark red text', yellow: 'Yellow fill, dark yellow text', green: 'Green fill, dark green text', blue: 'Light blue fill, dark blue text', redText: 'Red text', bold: 'Bold text' };
  const CF_SCALES = { scale3: ['#F8696B', '#FFEB84', '#63BE7B'], scale3r: ['#63BE7B', '#FFEB84', '#F8696B'], scale2: ['#FFFFFF', '#63BE7B'] };
  const CF_TYPES = [
    ['Sorot sel', [['gt', 'Lebih besar dari'], ['lt', 'Lebih kecil dari'], ['between', 'Di antara'], ['eq', 'Sama dengan'], ['text', 'Teks berisi'], ['dup', 'Nilai duplikat'], ['uniq', 'Nilai unik']]],
    ['Atas / bawah', [['top', 'N teratas'], ['bottom', 'N terbawah'], ['above', 'Di atas rata-rata'], ['below', 'Di bawah rata-rata']]],
    ['Warna & batang', [['scale3', 'Skala warna merah → kuning → hijau'], ['scale3r', 'Skala warna hijau → kuning → merah'], ['scale2', 'Skala warna putih → hijau'], ['bar', 'Batang data biru'], ['barg', 'Batang data hijau'], ['baro', 'Batang data oranye']]],
  ];
  const BAR_COLORS = { bar: '#638EC6', barg: '#63BE7B', baro: '#FFB628' };
  let cfCache = { key: '', stats: new Map() };
  function cfStats(rule) {
    const key = engine.gen + ':' + si;
    if (cfCache.key !== key) cfCache = { key, stats: new Map() };
    let s = cfCache.stats.get(rule); if (s) return s;
    const b = engine.bounds(si); const nums = []; const counts = new Map(); let seen = 0;
    for (const g of rule.ranges) {
      const r2 = Math.min(g.r2, b.r); const c2 = Math.min(g.c2, b.c);
      for (let r = g.r1; r <= r2 && seen < 300000; r++) for (let c = g.c1; c <= c2; c++) {
        seen++; const v = engine.value(si, r, c);
        if (v === null || v === undefined || v === '') continue;
        if (typeof v === 'number') nums.push(v);
        const k = typeof v === 'string' ? 's' + v.toLowerCase() : 'n' + String(v);
        counts.set(k, (counts.get(k) || 0) + 1);
      }
    }
    nums.sort((x, y) => x - y);
    const n = nums.length; const sum = nums.reduce((a, x) => a + x, 0);
    const N = Math.max(1, +rule.v1 || 10); const cnt = rule.pct ? Math.max(1, Math.floor(n * N / 100)) : N;
    s = { min: nums[0], max: nums[n - 1], mid: n ? (n % 2 ? nums[(n - 1) / 2] : (nums[n / 2 - 1] + nums[n / 2]) / 2) : 0, avg: n ? sum / n : 0, counts, top: n ? nums[Math.max(0, n - cnt)] : Infinity, bottom: n ? nums[Math.min(n - 1, cnt - 1)] : -Infinity };
    cfCache.stats.set(rule, s); return s;
  }
  const hex2rgb = (h) => { h = String(h).replace('#', ''); if (h.length === 8) h = h.slice(2); return [parseInt(h.slice(0, 2), 16), parseInt(h.slice(2, 4), 16), parseInt(h.slice(4, 6), 16)]; };
  const mix = (a, b, t) => { const x = hex2rgb(a); const y = hex2rgb(b); return '#' + x.map((v, i) => Math.round(v + (y[i] - v) * t).toString(16).padStart(2, '0')).join(''); };
  const numOrText = (x) => (x !== '' && x != null && !isNaN(+String(x).replace(',', '.')) ? +String(x).replace(',', '.') : String(x == null ? '' : x));
  function cfApply(rule, v) {
    if (v === null || v === undefined || v === '' || FX.isErr(v)) return null;
    const t = rule.type; const isNum = typeof v === 'number';
    const fmt = () => rule.fmt || CF_FMT.red;
    if (t === 'gt' || t === 'lt' || t === 'ge' || t === 'le' || t === 'between' || t === 'notBetween' || t === 'eq' || t === 'ne') {
      const a = numOrText(rule.v1); const b = numOrText(rule.v2);
      if (t === 'eq' || t === 'ne') { const same = typeof a === 'number' && isNum ? v === a : String(v).toLowerCase() === String(a).toLowerCase(); return (t === 'eq' ? same : !same) ? fmt() : null; }
      if (!isNum || typeof a !== 'number') return null;
      if (t === 'gt') return v > a ? fmt() : null; if (t === 'lt') return v < a ? fmt() : null;
      if (t === 'ge') return v >= a ? fmt() : null; if (t === 'le') return v <= a ? fmt() : null;
      if (typeof b !== 'number') return null; const lo = Math.min(a, b); const hi = Math.max(a, b); const inn = v >= lo && v <= hi;
      return (t === 'between' ? inn : !inn) ? fmt() : null;
    }
    if (t === 'text') { const q = String(rule.v1 || '').toLowerCase(); return q && String(v).toLowerCase().includes(q) ? fmt() : null; }
    const s = cfStats(rule);
    if (t === 'dup' || t === 'uniq') { const k = typeof v === 'string' ? 's' + v.toLowerCase() : 'n' + String(v); const c = s.counts.get(k) || 0; return (t === 'dup' ? c > 1 : c === 1) ? fmt() : null; }
    if (!isNum) return null;
    if (t === 'top') return v >= s.top ? fmt() : null;
    if (t === 'bottom') return v <= s.bottom ? fmt() : null;
    if (t === 'above') return v > s.avg ? fmt() : null;
    if (t === 'below') return v < s.avg ? fmt() : null;
    if (t === 'scale') {
      const cols = rule.colors || CF_SCALES.scale3; if (s.max === s.min) return { bg: cols[cols.length - 1] };
      if (cols.length >= 3) { if (v <= s.mid) return { bg: mix(cols[0], cols[1], s.mid === s.min ? 1 : (v - s.min) / (s.mid - s.min)) }; return { bg: mix(cols[1], cols[2], s.max === s.mid ? 1 : (v - s.mid) / (s.max - s.mid)) }; }
      return { bg: mix(cols[0], cols[1], (v - s.min) / (s.max - s.min)) };
    }
    if (t === 'bar') { const lo = Math.min(0, s.min); const span = s.max - lo; return { bar: span > 0 ? Math.max(0.03, (v - lo) / span) : 1, barColor: rule.color || BAR_COLORS.bar }; }
    return null;
  }
  /** gaya tambahan dari format bersyarat untuk sel (r,c) pada sheet aktif; aturan pertama yang cocok menang */
  function cfFor(sh, r, c) {
    if (!sh.cf || !sh.cf.length) return null;
    let out = null; let v; let got = false;
    for (const rule of sh.cf) {
      if (!inRanges(rule.ranges, r, c)) continue;
      if (!got) { v = engine.value(si, r, c); got = true; }
      const res = cfApply(rule, v); if (res) out = { ...res, ...(out || {}) };
    }
    return out;
  }
  function cfDescribe(rule) {
    const name = (k) => { for (const [, l] of CF_TYPES) for (const [id, txt] of l) if (id === k) return L(txt, CF_EN[txt] || txt); return k; };
    const t = rule.type;
    if (t === 'scale') return L('Skala warna', 'Color scale');
    if (t === 'bar') return L('Batang data', 'Data bar');
    const extra = { gt: ' ' + rule.v1, lt: ' ' + rule.v1, ge: ' ≥ ' + rule.v1, le: ' ≤ ' + rule.v1, eq: ' ' + rule.v1, ne: ' ≠ ' + rule.v1, between: ' ' + rule.v1 + ' – ' + rule.v2, notBetween: ' ∉ ' + rule.v1 + ' – ' + rule.v2, text: ' "' + rule.v1 + '"', top: ' (' + (rule.v1 || 10) + (rule.pct ? '%' : '') + ')', bottom: ' (' + (rule.v1 || 10) + (rule.pct ? '%' : '') + ')' }[t] || '';
    return ({ ge: L('Lebih besar/sama', 'Greater or equal'), le: L('Lebih kecil/sama', 'Less or equal'), ne: L('Tidak sama dengan', 'Not equal'), notBetween: L('Di luar', 'Not between') }[t] || name(t)) + extra;
  }
  const CF_EN = {
    'Sorot sel': 'Highlight cells', 'Lebih besar dari': 'Greater than', 'Lebih kecil dari': 'Less than', 'Di antara': 'Between', 'Sama dengan': 'Equal to', 'Teks berisi': 'Text contains', 'Nilai duplikat': 'Duplicate values', 'Nilai unik': 'Unique values',
    'Atas / bawah': 'Top / bottom', 'N teratas': 'Top N', 'N terbawah': 'Bottom N', 'Di atas rata-rata': 'Above average', 'Di bawah rata-rata': 'Below average',
    'Warna & batang': 'Colors & bars', 'Skala warna merah → kuning → hijau': 'Color scale red → yellow → green', 'Skala warna hijau → kuning → merah': 'Color scale green → yellow → red', 'Skala warna putih → hijau': 'Color scale white → green',
    'Batang data biru': 'Blue data bar', 'Batang data hijau': 'Green data bar', 'Batang data oranye': 'Orange data bar',
  };
  function cfDialog() {
    if (edit) commitEdit();
    const sh = S(); const target = selRanges();
    const types = CF_TYPES.map(([grp, l]) => '<optgroup label="' + esc(L(grp, CF_EN[grp])) + '">' + l.map(([id, txt]) => '<option value="' + id + '">' + esc(L(txt, CF_EN[txt])) + '</option>').join('') + '</optgroup>').join('');
    const fmts = Object.entries(CF_FMT_NAMES).map(([k, v]) => '<option value="' + k + '">' + esc(L(v, CF_FMT_EN[k])) + '</option>').join('');
    modal('<h2>Format bersyarat</h2><label for="cfRange">Berlaku untuk sel</label><input type="text" id="cfRange" value="' + esc(sqrefText(target)) + '">' +
      '<label for="cfType">Aturan</label><select id="cfType">' + types + '</select>' +
      '<div class="ch-grid2" id="cfVals"><div><label for="cfV1" id="cfL1">Nilai</label><input type="text" id="cfV1"></div><div id="cfV2w"><label for="cfV2">Sampai</label><input type="text" id="cfV2"></div></div>' +
      '<div id="cfFmtW"><label for="cfFmt">Format</label><select id="cfFmt">' + fmts + '</select></div>' +
      '<p class="cf-prev" id="cfPrev">Contoh 123</p>' +
      '<div class="row"><button class="btn primary" data-x="add">Tambah aturan</button></div>' +
      '<h3 class="cf-h">Aturan di sheet ini</h3><ul class="cf-list" id="cfList"></ul>' +
      '<div class="row"><button class="btn" data-x="close">Tutup</button></div>', true);
    const upd = () => {
      const t = $('cfType').value;
      const needV = ['gt', 'lt', 'between', 'eq', 'text', 'top', 'bottom'].includes(t);
      $('cfVals').style.display = needV ? '' : 'none'; $('cfV2w').style.display = t === 'between' ? '' : 'none';
      $('cfL1').textContent = t === 'text' ? L('Teks', 'Text') : t === 'top' || t === 'bottom' ? L('Jumlah (N)', 'Count (N)') : t === 'between' ? L('Dari', 'From') : L('Nilai', 'Value');
      if ((t === 'top' || t === 'bottom') && !$('cfV1').value) $('cfV1').value = '10';
      const fmtOn = !/^(scale|bar)/.test(t); $('cfFmtW').style.display = fmtOn ? '' : 'none';
      const p = $('cfPrev'); p.style.background = ''; p.style.color = ''; p.style.fontWeight = '';
      if (fmtOn) { const f = CF_FMT[$('cfFmt').value]; p.style.background = f.bg || '#fff'; p.style.color = f.fc || ''; p.style.fontWeight = f.b ? '700' : ''; p.textContent = L('Contoh 123', 'Sample 123'); }
      else if (CF_SCALES[t]) { p.style.background = 'linear-gradient(90deg,' + CF_SCALES[t].join(',') + ')'; p.textContent = ''; }
      else { p.style.background = 'linear-gradient(90deg,' + BAR_COLORS[t] + ' 65%, #fff 65%)'; p.textContent = ''; }
    };
    const list = () => {
      const rules = S().cf || [];
      $('cfList').innerHTML = rules.length ? rules.map((r, i) => {
        const f = r.type === 'scale' ? 'background:linear-gradient(90deg,' + (r.colors || CF_SCALES.scale3).join(',') + ')' : r.type === 'bar' ? 'background:linear-gradient(90deg,' + (r.color || BAR_COLORS.bar) + ' 65%,#fff 65%)' : 'background:' + ((r.fmt && r.fmt.bg) || '#fff') + ';color:' + ((r.fmt && r.fmt.fc) || 'inherit') + (r.fmt && r.fmt.b ? ';font-weight:700' : '');
        return '<li><i class="sw" style="' + f + '">' + (/^(scale|bar)$/.test(r.type) ? '' : 'A') + '</i><span><b>' + esc(cfDescribe(r)) + '</b><small data-noi18n>' + esc(sqrefText(r.ranges)) + '</small></span>' +
          '<button data-up="' + i + '" title="Naikkan prioritas"' + (i ? '' : ' disabled') + '>↑</button><button data-del="' + i + '" title="Hapus aturan">🗑</button></li>';
      }).join('') : '<li class="empty">' + L('Belum ada aturan.', 'No rules yet.') + '</li>';
    };
    $('cfType').onchange = upd; $('cfFmt').onchange = upd; upd(); list();
    $('modal').onclick = (e) => {
      const del = e.target.closest('[data-del]'); const up = e.target.closest('[data-up]');
      if (del) { pushUndo(); S().cf.splice(+del.dataset.del, 1); changed(); list(); return; }
      if (up) { const i = +up.dataset.up; pushUndo(); const a = S().cf; [a[i - 1], a[i]] = [a[i], a[i - 1]]; changed(); list(); return; }
      const b = e.target.closest('[data-x]'); if (!b) return;
      if (b.dataset.x === 'close') { closeModal(); return; }
      const ranges = parseSqref($('cfRange').value); if (!ranges) { toast(L('Alamat sel tidak dikenal. Contoh: B2:B20', 'Unknown cell address. Example: B2:B20')); return; }
      const t = $('cfType').value; const v1 = $('cfV1').value.trim(); const v2 = $('cfV2').value.trim();
      if (['gt', 'lt', 'between', 'eq', 'text'].includes(t) && v1 === '') { toast(L('Isi nilainya dulu', 'Enter a value first')); return; }
      if (t === 'between' && v2 === '') { toast(L('Isi nilai "sampai" dulu', 'Enter the "to" value first')); return; }
      let rule;
      if (CF_SCALES[t]) rule = { ranges, type: 'scale', colors: CF_SCALES[t].slice() };
      else if (BAR_COLORS[t]) rule = { ranges, type: 'bar', color: BAR_COLORS[t] };
      else rule = { ranges, type: t, v1: t === 'top' || t === 'bottom' ? String(Math.max(1, parseInt(v1, 10) || 10)) : v1, v2, fmt: { ...CF_FMT[$('cfFmt').value] } };
      pushUndo(); if (!S().cf) S().cf = []; S().cf.unshift(rule); changed(); list();
      toast(L('Aturan ditambahkan', 'Rule added'));
    };
  }
  function clearCfSel() {
    const t = selRanges()[0]; const sh = S(); if (!sh.cf || !sh.cf.length) return toast(L('Tidak ada format bersyarat di sini', 'No conditional formatting here'));
    pushUndo(); sh.cf = sh.cf.map((r) => ({ ...r, ranges: r.ranges.filter((g) => !overlaps(g, t)) })).filter((r) => r.ranges.length); changed();
    toast(L('Format bersyarat di pilihan dihapus', 'Conditional formatting cleared from the selection'));
  }

  // ---------- daftar pilihan (dropdown) ----------
  function dvAt(sh, r, c) { const m = mergeAt(sh, r, c); const rr = m ? m.r1 : r; const cc = m ? m.c1 : c; return (sh.dv || []).find((d) => inRanges(d.ranges, rr, cc)) || null; }
  function dvOptions(d, sheetIdx) {
    if (d.list) return d.list;
    const g = readRef(d.src, sheetIdx == null ? si : sheetIdx); if (!g) return [];
    const out = []; const seen = new Set();
    for (const [r, c] of refCells(g, true)) { const t = cText(g.si, r, c); if (t !== '' && !seen.has(t.toLowerCase())) { seen.add(t.toLowerCase()); out.push(t); } if (out.length >= 500) break; }
    return out;
  }
  function dvAllows(sheetIdx, r, c, text) {
    const d = dvAt(wb.sheets[sheetIdx], r, c); if (!d || d.strict === false) return true;
    const t = String(text).trim().toLowerCase(); if (!t) return true;
    return dvOptions(d, sheetIdx).some((o) => String(o).trim().toLowerCase() === t);
  }
  const dvBtn = document.createElement('button'); dvBtn.className = 'dv-btn'; dvBtn.hidden = true; dvBtn.title = 'Pilih dari daftar (Alt+↓)';
  dvBtn.innerHTML = '<svg viewBox="0 0 24 24"><path d="m7 10 5 5 5-5"/></svg>'; gridWrap.appendChild(dvBtn);
  dvBtn.addEventListener('pointerdown', (e) => { e.preventDefault(); e.stopPropagation(); });
  dvBtn.addEventListener('click', () => openDvMenu());
  function openDvMenu() {
    const sh = S(); const m = mergeAt(sh, sel.ar, sel.ac); const r = m ? m.r1 : sel.ar; const c = m ? m.c1 : sel.ac;
    const d = dvAt(sh, r, c); if (!d) return;
    if (edit) commitEdit();
    const opts = dvOptions(d); const cur = displayText(si, r, c);
    const rc = dvBtn.getBoundingClientRect(); const box = cellScreenRect(r, c);
    const wr = gridWrap.getBoundingClientRect();
    const items = opts.length ? opts.map((o) => [(String(o) === cur ? '✓ ' : '') + o, () => { pushUndo(); setInput(si, r, c, String(o)); changed(); focusGrid(); }]) : [[L('(daftar kosong)', '(empty list)'), () => {}, true]];
    items.push('-', [L('Kosongkan sel', 'Clear cell'), () => { pushUndo(); setInput(si, r, c, ''); changed(); focusGrid(); }, !cur]);
    menuEl.classList.add('dv-menu'); menuEl.setAttribute('data-noi18n', '');
    openMenu(items, box ? wr.left + box.x : rc.left, (box ? wr.top + box.y + box.h : rc.bottom) + 2);
    const clean = () => { menuEl.classList.remove('dv-menu'); menuEl.removeAttribute('data-noi18n'); };
    setTimeout(() => { const ob = new MutationObserver(() => { if (menuEl.hidden) { clean(); ob.disconnect(); } }); ob.observe(menuEl, { attributes: true, attributeFilter: ['hidden'] }); }, 0);
  }
  /** posisi sel di layar (piksel relatif gridWrap), atau null bila tidak tampak */
  function cellScreenRect(r, c) {
    if (!geo) return null; const v = vp(); const b = cellBox(S(), r, c);
    const x = (b.c1 < v.fc ? geo.hw + geo.colX[b.c1] : geo.hw + b.x - v.sx); const y = (b.r1 < v.fr ? HH + geo.rowY[b.r1] : HH + b.y - v.sy);
    return { x: x * zoom, y: y * zoom, w: b.w * zoom, h: b.h * zoom };
  }
  function positionDvBtn() {
    const sh = S(); const d = !edit && geo && !selChart ? dvAt(sh, sel.ar, sel.ac) : null;
    if (!d) { dvBtn.hidden = true; return; }
    const m = mergeAt(sh, sel.ar, sel.ac); const rc = cellScreenRect(m ? m.r1 : sel.ar, m ? m.c1 : sel.ac);
    if (!rc || rc.x + rc.w < geo.hw * zoom || rc.y + rc.h < HH * zoom) { dvBtn.hidden = true; return; }
    const s = Math.max(18, Math.min(24, rc.h - 2));
    dvBtn.style.width = s + 'px'; dvBtn.style.height = s + 'px';
    dvBtn.style.left = (rc.x + rc.w + 2) + 'px'; dvBtn.style.top = (rc.y + (rc.h - s) / 2) + 'px'; dvBtn.hidden = false;
  }
  function dvDialog() {
    if (edit) commitEdit();
    const sh = S(); const target = selRanges(); const cur = dvAt(sh, sel.ar, sel.ac);
    const curTxt = cur ? (cur.list ? cur.list.join(', ') : '=' + cur.src) : '';
    modal('<h2>Daftar pilihan (dropdown)</h2><label for="dvRange">Untuk sel</label><input type="text" id="dvRange" value="' + esc(sqrefText(cur && cur.ranges.some((g) => overlaps(g, target[0])) ? cur.ranges : target)) + '">' +
      '<label for="dvSrc">Pilihan, dipisah koma — atau alamat sumber, mis. =$F$2:$F$10</label><input type="text" id="dvSrc" value="' + esc(curTxt) + '" placeholder="Ya, Tidak, Mungkin">' +
      '<label class="check"><input type="checkbox" id="dvStrict"' + (!cur || cur.strict !== false ? ' checked' : '') + '> Tolak isian yang tidak ada di daftar</label>' +
      '<div class="row">' + (cur ? '<button class="btn" data-x="del">Hapus daftar</button>' : '') + '<button class="btn" data-x="no">Batal</button><button class="btn primary" data-x="ok">Terapkan</button></div>');
    $('dvSrc').focus();
    $('modal').onclick = (e) => {
      const b = e.target.closest('[data-x]'); if (!b) return;
      if (b.dataset.x === 'no') { closeModal(); return; }
      const ranges = parseSqref($('dvRange').value); if (!ranges) { toast(L('Alamat sel tidak dikenal. Contoh: B2:B20', 'Unknown cell address. Example: B2:B20')); return; }
      const strip = (list) => (list || []).map((d) => ({ ...d, ranges: d.ranges.filter((g) => !ranges.some((n) => g.r1 >= n.r1 && g.r2 <= n.r2 && g.c1 >= n.c1 && g.c2 <= n.c2)) })).filter((d) => d.ranges.length);
      if (b.dataset.x === 'del') { pushUndo(); S().dv = (S().dv || []).filter((d) => !d.ranges.some((g) => ranges.some((n) => overlaps(g, n)))); changed(); closeModal(); toast(L('Daftar pilihan dihapus', 'Dropdown list removed')); return; }
      const raw = $('dvSrc').value.trim(); if (!raw) { toast(L('Isi pilihannya dulu', 'Enter the choices first')); return; }
      const d = { ranges, strict: $('dvStrict').checked };
      if (raw[0] === '=') {
        const g = readRef(raw.slice(1), si); if (!g) { toast(L('Alamat sumber tidak dikenal. Contoh: =$F$2:$F$10', 'Unknown source address. Example: =$F$2:$F$10')); return; }
        d.src = absRef(wb.sheets[g.si].name, g.r1, g.c1, g.r2, g.c2);
      } else d.list = splitList(raw);
      if (d.list && !d.list.length) { toast(L('Isi pilihannya dulu', 'Enter the choices first')); return; }
      pushUndo(); const s2 = S(); s2.dv = [d, ...strip(s2.dv)]; changed(); closeModal();
      toast(L('Daftar pilihan dipasang. Klik tombol ▾ di samping sel.', 'Dropdown list added. Click the ▾ button next to the cell.'), 3500);
    };
  }
  function splitList(raw) { const out = []; let q = false; let cur = ''; for (const ch of raw) { if (ch === '"') { q = !q; continue; } if (!q && (ch === ',' || ch === ';' || ch === '\n')) { out.push(cur); cur = ''; } else cur += ch; } out.push(cur); return out.map((x) => x.trim()).filter(Boolean).slice(0, 500); }

  // ---------- catatan ----------
  function noteKey(sh, r, c) { const m = mergeAt(sh, r, c); return KEY(m ? m.r1 : r, m ? m.c1 : c); }
  const noteAt = (sh, r, c) => (sh.notes ? sh.notes[noteKey(sh, r, c)] : undefined);
  function noteDialog(r, c) {
    if (edit) commitEdit();
    const sh = S(); if (r == null) { r = sel.ar; c = sel.ac; }
    const k = noteKey(sh, r, c); const cur = (sh.notes && sh.notes[k]) || '';
    const rr = Math.floor(k / MAXC); const cc = k - rr * MAXC;
    modal('<h2>' + (cur ? L('Edit catatan', 'Edit note') : L('Sisipkan catatan', 'Insert note')) + ' — <span data-noi18n>' + FX.addr(rr, cc) + '</span></h2><textarea id="noteTx" class="note-tx" rows="5" maxlength="2000"></textarea>' +
      '<div class="row">' + (cur ? '<button class="btn" data-x="del">Hapus catatan</button>' : '') + '<button class="btn" data-x="no">Batal</button><button class="btn primary" data-x="ok">Simpan</button></div>');
    const tx = $('noteTx'); tx.value = cur; tx.focus();
    tx.onkeydown = (e) => { if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); $('modal').querySelector('[data-x=ok]').click(); } };
    $('modal').onclick = (e) => {
      const b = e.target.closest('[data-x]'); if (!b) return;
      if (b.dataset.x === 'no') { closeModal(); return; }
      const txt = b.dataset.x === 'del' ? '' : tx.value.replace(/\s+$/, '');
      pushUndo(); const s2 = S(); if (!s2.notes) s2.notes = {};
      if (txt) s2.notes[k] = txt; else delete s2.notes[k];
      changed(); closeModal();
    };
  }
  function deleteNote(r, c) { const sh = S(); const k = noteKey(sh, r, c); if (!sh.notes || !sh.notes[k]) return; pushUndo(); delete sh.notes[k]; changed(); }
  const notePop = document.createElement('div'); notePop.className = 'note-pop'; notePop.hidden = true; notePop.setAttribute('data-noi18n', ''); gridWrap.appendChild(notePop);
  let hoverCell = null;
  function positionNotePop() {
    const sh = S(); let r = null; let c = null;
    if (hoverCell && noteAt(sh, hoverCell.r, hoverCell.c)) { r = hoverCell.r; c = hoverCell.c; }
    else if (!edit && !selChart && !pointer && noteAt(sh, sel.ar, sel.ac)) { r = sel.ar; c = sel.ac; }
    if (r == null || !menuEl.hidden) { notePop.hidden = true; return; }
    const m = mergeAt(sh, r, c); const rc = cellScreenRect(m ? m.r1 : r, m ? m.c1 : c);
    if (!rc) { notePop.hidden = true; return; }
    const t = noteAt(sh, r, c); if (notePop.textContent !== t) notePop.textContent = t;
    notePop.hidden = false;
    const W = gridWrap.clientWidth; const H = gridWrap.clientHeight; const pw = notePop.offsetWidth; const ph = notePop.offsetHeight;
    let x = rc.x + rc.w + 8; if (x + pw > W - 4) x = Math.max(4, rc.x - pw - 8);
    let y = rc.y; if (y + ph > H - 4) y = Math.max(HH * zoom, H - ph - 4);
    notePop.style.left = x + 'px'; notePop.style.top = y + 'px';
  }
  function drawNoteMarks(sh, g, X, Y) {
    if (!sh.notes) return;
    ctx.fillStyle = '#d93025';
    for (const k of Object.keys(sh.notes)) {
      const r = Math.floor(+k / MAXC); const c = +k - r * MAXC;
      if (r < g.r0 || r > g.r1 + 1 || c < g.c0 - 1 || c > g.c1 + 1) continue;
      if (rowHeight(sh, r) === 0 || colWidth(sh, c) === 0) continue;
      const b = cellBox(sh, r, c); const x = g.ox + b.x + b.w; const y = g.oy + b.y; const s = 6;
      ctx.beginPath(); ctx.moveTo(x - s - 1, y); ctx.lineTo(x - 1, y); ctx.lineTo(x - 1, y + s); ctx.closePath(); ctx.fill();
    }
  }

  function cellBox(sh, r, c) {
    const m = mergeAt(sh, r, c); const r1 = m ? m.r1 : r; const c1 = m ? m.c1 : c; const r2 = m ? m.r2 : r; const c2 = m ? m.c2 : c;
    return { r1, c1, x: geo.colX[Math.min(c1, geo.nC)], y: geo.rowY[Math.min(r1, geo.nR)], w: geo.colX[Math.min(c2 + 1, geo.nC)] - geo.colX[Math.min(c1, geo.nC)], h: geo.rowY[Math.min(r2 + 1, geo.nR)] - geo.rowY[Math.min(r1, geo.nR)] };
  }
  const sheetImgs = (sh) => (sh.charts || []).filter(isImg);
  /** gambar "di dalam sel" pada sel (r,c), memperhitungkan sel gabungan */
  function cellImgAt(sh, r, c) {
    const m = mergeAt(sh, r, c); const r1 = m ? m.r1 : r; const c1 = m ? m.c1 : c;
    return sheetImgs(sh).find((o) => o.mode === 'cell' && o.a.r === r1 && o.a.c === c1) || null;
  }
  /** dipanggil drawRegion: gambar di bawah teks (semi transparan) */
  function paintUnder(imgs, X, Y, clipRect) {
    let any = false;
    for (const o of imgs) {
      if (o.mode !== 'under') continue; const im = imgOf(o.src); if (!im) continue;
      if (!any && clipRect) { ctx.save(); ctx.beginPath(); ctx.rect(clipRect.x, clipRect.y, clipRect.w, clipRect.h); ctx.clip(); }
      any = true; ctx.globalAlpha = UNDER_ALPHA;
      ctx.drawImage(im, X(Math.min(o.a.c, geo.nC)) + o.a.dx, Y(Math.min(o.a.r, geo.nR)) + o.a.dy, o.w, o.h);
      ctx.globalAlpha = 1;
    }
    if (any && clipRect) ctx.restore();
    return any;
  }
  function paintCellImgs(sh, imgs, g) {
    for (const o of imgs) {
      if (o.mode !== 'cell') continue;
      if (rowHeight(sh, o.a.r) === 0 || colWidth(sh, o.a.c) === 0) continue;
      const im = imgOf(o.src); if (!im) continue;
      const b = cellBox(sh, o.a.r, o.a.c); const f = fitIn(im.naturalWidth, im.naturalHeight, b.w, b.h, 2);
      ctx.drawImage(im, g.ox + b.x + f.x, g.oy + b.y + f.y, f.w, f.h);
    }
  }

  // --- sisip ---
  function insertImage() {
    if (edit) commitEdit();
    const inp = document.createElement('input'); inp.type = 'file'; inp.accept = 'image/png,image/jpeg,image/gif,image/webp,image/bmp,image/svg+xml';
    inp.onchange = () => { const f = inp.files && inp.files[0]; if (f) addImageFile(f); };
    inp.click();
  }
  const readDataUrl = (blob) => new Promise((res, rej) => { const fr = new FileReader(); fr.onload = () => res(fr.result); fr.onerror = rej; fr.readAsDataURL(blob); });
  async function loadImageFile(file) {
    const url = URL.createObjectURL(file);
    try {
      const im = new Image(); im.src = url; await im.decode();
      let w = im.naturalWidth || 300; let h = im.naturalHeight || 200;
      const MAX = 1600; const k = Math.min(1, MAX / Math.max(w, h));
      if (k === 1 && file.size < 1500000 && /^image\/(png|jpeg)$/.test(file.type)) return { src: await readDataUrl(file), nw: w, nh: h };
      w = Math.max(1, Math.round(w * k)); h = Math.max(1, Math.round(h * k));
      const cv = document.createElement('canvas'); cv.width = w; cv.height = h; const c2 = cv.getContext('2d');
      const jpg = file.type === 'image/jpeg' || file.type === 'image/bmp';
      if (jpg) { c2.fillStyle = '#fff'; c2.fillRect(0, 0, w, h); }
      c2.drawImage(im, 0, 0, w, h);
      return { src: cv.toDataURL(jpg ? 'image/jpeg' : 'image/png', 0.88), nw: w, nh: h };
    } finally { URL.revokeObjectURL(url); }
  }
  async function addImageFile(file, mode) {
    if (!file || !/^image\//.test(file.type)) return toast('File ini bukan gambar');
    let d; try { d = await loadImageFile(file); } catch (e) { return toast('Gambar tidak bisa dibaca'); }
    return addImage(d.src, d.nw, d.nh, mode || 'over', file.name);
  }
  function addImage(src, nw, nh, mode, name) {
    if (edit) commitEdit();
    pushUndo(); const sh = S(); if (!sh.charts) sh.charts = [];
    const k = Math.min(1, 360 / nw, 260 / nh);
    const o = { id: chartId(), kind: 'img', name: name || 'Gambar', src, nw, nh, mode: 'over', w: Math.max(16, Math.round(nw * k)), h: Math.max(16, Math.round(nh * k)) };
    const ar = mergeAt(sh, sel.ar, sel.ac) ? mergeAt(sh, sel.ar, sel.ac).r1 : sel.ar; const ac = mergeAt(sh, sel.ar, sel.ac) ? mergeAt(sh, sel.ar, sel.ac).c1 : sel.ac;
    o.a = { r: ar, c: ac, dx: 0, dy: 0 };
    sh.charts.push(o);
    if (mode === 'cell') { o.mode = 'cell'; sh.charts = sh.charts.filter((x) => !(isImg(x) && x !== o && x.mode === 'cell' && x.a.r === ar && x.a.c === ac)); selChart = null; }
    else { o.mode = mode || 'over'; selChart = o.id; }
    changed(); focusGrid();
    toast('Gambar disisipkan. Atur posisinya lewat tombol di atas gambar.', 3500);
    return o;
  }

  // --- atur ---
  function setImgMode(o, m) {
    if (!o || o.mode === m) return;
    pushUndo(); const sh = S();
    if (m === 'cell') {
      // pakai sel di pojok kiri atas gambar
      const x = absX(o) + Math.min(8, o.w / 2); const y = absY(o) + Math.min(8, o.h / 2);
      const c = idxAt(geo.colX, geo.nC, x); const r = idxAt(geo.rowY, geo.nR, y);
      const mm = mergeAt(sh, r, c); const r1 = mm ? mm.r1 : r; const c1 = mm ? mm.c1 : c;
      o.fw = o.w; o.fh = o.h; o.a = { r: r1, c: c1, dx: 0, dy: 0 }; o.mode = 'cell';
      sh.charts = sh.charts.filter((x) => !(isImg(x) && x !== o && x.mode === 'cell' && x.a.r === r1 && x.a.c === c1));
      selChart = null; setActive(r1, c1); selChanged();
      toast('Gambar sekarang di dalam sel ' + FX.addr(r1, c1) + ' dan ikut ukuran sel');
    } else {
      if (o.mode === 'cell') {
        const im = imgOf(o.src); const nw = (im && im.naturalWidth) || o.nw || 200; const nh = (im && im.naturalHeight) || o.nh || 150;
        if (o.fw && o.fh) { o.w = o.fw; o.h = o.fh; } else { const k = Math.min(1, 360 / nw, 260 / nh); o.w = Math.round(nw * k); o.h = Math.round(nh * k); }
      }
      o.mode = m; selChart = o.id;
    }
    changed();
  }
  function resetImgSize(o) {
    const im = imgOf(o.src); const nw = (im && im.naturalWidth) || o.nw; const nh = (im && im.naturalHeight) || o.nh; if (!nw || !nh) return;
    pushUndo(); const k = Math.min(1, 900 / nw, 700 / nh); o.w = Math.round(nw * k); o.h = Math.round(nh * k); changed();
  }
  function downloadImg(o) {
    fetch(o.src).then((r) => r.blob()).then((b) => download(b, String(o.name || 'gambar').replace(/\.[a-z0-9]+$/i, '').replace(/[\\/:*?"<>|]/g, '-') + '.' + ((b.type.split('/')[1] || 'png').replace('jpeg', 'jpg').replace('svg+xml', 'svg'))));
  }
  function imageMenuItems(o) {
    const items = ['Posisi gambar'];
    for (const m of ['cell', 'over', 'under']) items.push([(o.mode === m ? '✓  ' : '     ') + IMG_MODES[m], () => setImgMode(o, m)]);
    items.push('-');
    if (o.mode !== 'cell') items.push(['Ukuran asli', () => resetImgSize(o)], ['Duplikat', () => duplicateChart(o)], ['Bawa ke depan', () => reorderChart(o, true)], ['Kirim ke belakang', () => reorderChart(o, false)]);
    items.push(['Unduh gambar', () => downloadImg(o)], '-', ['Hapus gambar', () => deleteChart(o.id), false, 'Delete']);
    return items;
  }
  function imageMenu(o, x, y) { openMenu(imageMenuItems(o), x, y); }

  // --- bilah kecil di atas gambar terpilih / sel bergambar ---
  const imgBar = document.createElement('div'); imgBar.className = 'img-bar'; imgBar.hidden = true;
  imgBar.innerHTML = '<span class="ib-l">Posisi:</span>' + ['cell', 'over', 'under'].map((m) => '<button data-m="' + m + '">' + IMG_MODES[m] + '</button>').join('') +
    '<button data-m="more" title="Pilihan lain" class="ib-more">⋯</button>';
  gridWrap.appendChild(imgBar);
  imgBar.addEventListener('pointerdown', (e) => { e.preventDefault(); e.stopPropagation(); });
  imgBar.addEventListener('click', (e) => {
    const b = e.target.closest('button[data-m]'); if (!b) return;
    const o = imgBarTarget(); if (!o) return;
    if (b.dataset.m === 'more') { const r = b.getBoundingClientRect(); imageMenu(o, r.left, r.bottom + 4); return; }
    setImgMode(o, b.dataset.m);
  });
  function imgBarTarget() {
    if (selChart) { const o = chartById(selChart); return isImg(o) ? o : null; }
    if (edit || !geo) return null;
    return cellImgAt(S(), sel.ar, sel.ac);
  }
  function positionImgBar(v) {
    const o = imgBarTarget();
    if (!o) { imgBar.hidden = true; return; }
    let rect;
    if (o.mode === 'cell') {
      const b = cellBox(S(), o.a.r, o.a.c);
      const x = (b.c1 < v.fc ? geo.hw + geo.colX[b.c1] : geo.hw + b.x - v.sx); const y = (b.r1 < v.fr ? HH + geo.rowY[b.r1] : HH + b.y - v.sy);
      rect = { x: x * zoom, y: y * zoom, w: b.w * zoom, h: b.h * zoom };
    } else {
      const el = chartEls.get(o.id); if (!el || !el.el.isConnected) { imgBar.hidden = true; return; }
      const wr = gridWrap.getBoundingClientRect(); const r = el.el.getBoundingClientRect();
      rect = { x: r.left - wr.left, y: r.top - wr.top, w: r.width, h: r.height };
    }
    imgBar.querySelectorAll('button[data-m]').forEach((b) => b.classList.toggle('on', b.dataset.m === o.mode));
    imgBar.hidden = false;
    const bw = imgBar.offsetWidth; const bh = imgBar.offsetHeight; const W = gridWrap.clientWidth; const H = gridWrap.clientHeight;
    let top = rect.y - bh - 6; if (top < HH * zoom + 2) top = rect.y + rect.h + 6;
    if (top + bh > H - 4) top = Math.max(HH * zoom + 2, rect.y + 6);
    const left = Math.max(4, Math.min(W - bw - 4, rect.x));
    if (rect.x + rect.w < 0 || rect.y + rect.h < HH * zoom || rect.x > W || rect.y > H) { imgBar.hidden = true; return; }
    imgBar.style.left = left + 'px'; imgBar.style.top = top + 'px';
  }

  /** item menu klik kanan sel: gambar di sel ini / gambar di bawah teks yang menutupi sel ini */
  function imageItemsAtCell(r, c) {
    const sh = S(); const out = [];
    const ci = cellImgAt(sh, r, c);
    if (ci) out.push(...imageMenuItems(ci), '-');
    const cx = geo.colX[Math.min(c, geo.nC)]; const cy = geo.rowY[Math.min(r, geo.nR)]; const cw = colWidth(sh, c); const chh = rowHeight(sh, r);
    const under = sheetImgs(sh).filter((o) => o.mode === 'under' && absX(o) < cx + cw && absX(o) + o.w > cx && absY(o) < cy + chh && absY(o) + o.h > cy);
    if (under.length) { const o = under[under.length - 1]; out.push(['Pilih gambar di bawah teks', () => selectChart(o.id)], '-'); }
    return out;
  }
  function removeCellImgs(sh, g) {
    const before = (sh.charts || []).length;
    sh.charts = (sh.charts || []).filter((o) => !(isImg(o) && o.mode === 'cell' && o.a.r >= g.r1 && o.a.r <= g.r2 && o.a.c >= g.c1 && o.a.c <= g.c2));
    return sh.charts.length !== before;
  }

  // ================= mouse / sentuh =================
  const isTouch = matchMedia('(pointer: coarse)').matches && !matchMedia('(pointer: fine)').matches;
  let lastTap = { t: 0, r: -1, c: -1 };
  function filterBtnHit(h) {
    const sh = S(); const f = sh.filter;
    if (!f || h.zone !== 'cell' || h.r !== f.r || h.c < f.c1 || h.c > f.c2) return false;
    const x = xOf(h.c, h.v) + colWidth(sh, h.c);
    return h.lx >= x - 20 && h.lx <= x;
  }
  function fillHandleHit(h) {
    if (edit || h.zone !== 'cell') return false;
    const g = selRange(); if (isFullCols(g) || isFullRows(g)) return false;
    const x = xOf(Math.min(g.c2, geo.nC - 1) + 1, h.v) - (g.c2 + 1 > h.v.fc - 1 ? 0 : 0); const y = yOf(Math.min(g.r2, geo.nR - 1) + 1, h.v);
    return Math.abs(h.lx - x) <= 5 && Math.abs(h.ly - y) <= 5;
  }
  function resizeHit(h) {
    if (h.zone === 'col') {
      const x0 = xOf(h.c, h.v); const x1 = x0 + colWidth(S(), h.c);
      if (Math.abs(h.lx - x1) <= 4) return { axis: 'c', i: h.c };
      if (Math.abs(h.lx - x0) <= 4 && h.c > 0) { let c = h.c - 1; while (c > 0 && colWidth(S(), c) === 0) c--; return { axis: 'c', i: c }; }
    }
    if (h.zone === 'row') {
      const y0 = yOf(h.r, h.v); const y1 = y0 + rowHeight(S(), h.r);
      if (Math.abs(h.ly - y1) <= 3) return { axis: 'r', i: h.r };
      if (Math.abs(h.ly - y0) <= 3 && h.r > 0) { let r = h.r - 1; while (r > 0 && rowHeight(S(), r) === 0) r--; return { axis: 'r', i: r }; }
    }
    return null;
  }
  scroller.addEventListener('pointermove', (e) => {
    if (pointer || e.pointerType !== 'mouse') return;
    const h = hitAt(e.clientX, e.clientY); const rz = resizeHit(h);
    const hc = h.zone === 'cell' ? { r: h.r, c: h.c } : null; if ((hc && hc.r) !== (hoverCell && hoverCell.r) || (hc && hc.c) !== (hoverCell && hoverCell.c)) { hoverCell = hc; positionNotePop(); }
    scroller.className = 'scroller' + (rz ? (rz.axis === 'c' ? ' resize-col' : ' resize-row') : fillHandleHit(h) ? ' fill-cursor' : h.zone === 'cell' ? ' cell-cursor' : '');
  });
  scroller.addEventListener('pointerdown', (e) => {
    deselectChart();
    if (e.pointerType === 'touch') { pointer = { mode: 'touch', x: e.clientX, y: e.clientY, t: Date.now() }; return; }
    if (e.button !== 0) return;
    closeMenu();
    const h = hitAt(e.clientX, e.clientY);
    const rz = resizeHit(h);
    e.preventDefault();
    if (rz) { pointer = { mode: 'resize', ...rz, start: rz.axis === 'c' ? e.clientX : e.clientY, orig: rz.axis === 'c' ? colWidth(S(), rz.i) : rowHeight(S(), rz.i), snap: snapshot() }; capture(e); return; }
    if (edit && h.zone !== 'corner' && canPoint()) {
      const kind = h.zone === 'cell' ? null : h.zone;
      pointer = { mode: 'point', r: h.r, c: h.c, kind }; pointTo(h.r, h.c, h.r, h.c, kind); capture(e); return;
    }
    if (edit) { if (edit.si !== si) { /* klik di sheet lain bukan saat menunjuk */ } commitEdit(); }
    if (filterBtnHit(h)) { openFilterPopup(h.c, e.clientX, e.clientY + 4); return; }
    if (fillHandleHit(h)) { pointer = { mode: 'fill', src: selRange() }; capture(e); return; }
    focusGrid();
    if (clip && clip.used) { clip = null; }
    if (h.zone === 'corner') { sel = { ar: 0, ac: 0, er: MAXR - 1, ec: MAXC - 1 }; selChanged(); return; }
    if (h.zone === 'col') {
      if (e.shiftKey) { sel.er = MAXR - 1; sel.ec = h.c; sel.ar = 0; } else sel = { ar: 0, ac: h.c, er: MAXR - 1, ec: h.c };
      pointer = { mode: 'cols' }; capture(e); selChanged(); return;
    }
    if (h.zone === 'row') {
      if (e.shiftKey) { sel.ec = MAXC - 1; sel.er = h.r; sel.ac = 0; } else sel = { ar: h.r, ac: 0, er: h.r, ec: MAXC - 1 };
      pointer = { mode: 'rows' }; capture(e); selChanged(); return;
    }
    if (e.shiftKey) { sel.er = h.r; sel.ec = h.c; selChanged(); }
    else setActive(h.r, h.c, true);
    pointer = { mode: 'select' }; capture(e);
  });
  function capture(e) {
    window.addEventListener('pointermove', onDrag);
    window.addEventListener('pointerup', onUp, { once: true });
    pointer.lastX = e.clientX; pointer.lastY = e.clientY;
    startAutoScroll();
  }
  function onDrag(e) {
    if (!pointer) return;
    pointer.lastX = e.clientX; pointer.lastY = e.clientY;
    dragTo(e.clientX, e.clientY);
  }
  function dragTo(x, y) {
    const h = hitAt(x, y); const sh = S();
    const r = Math.max(0, h.r < 0 ? (h.ly < HH ? Math.max(0, idxAt(geo.rowY, geo.nR, h.v.sy + h.v.fh) - 1) : 0) : h.r);
    const c = Math.max(0, h.c < 0 ? (h.lx < geo.hw ? Math.max(0, idxAt(geo.colX, geo.nC, h.v.sx + h.v.fw) - 1) : 0) : h.c);
    switch (pointer.mode) {
      case 'resize': {
        const d = ((pointer.axis === 'c' ? x : y) - pointer.start) / zoom;
        const nv = Math.max(pointer.axis === 'c' ? 4 : 6, Math.round(pointer.orig + d));
        if (pointer.axis === 'c') { const g = selRange(); const multi = isFullCols(g) && pointer.i >= g.c1 && pointer.i <= g.c2; if (multi) for (let k = g.c1; k <= g.c2; k++) sh.colW[k] = nv; else sh.colW[pointer.i] = nv; }
        else { const g = selRange(); const multi = isFullRows(g) && pointer.i >= g.r1 && pointer.i <= g.r2; if (multi) for (let k = g.r1; k <= g.r2; k++) { sh.rowH[k] = nv; sh.rowUser[k] = 1; } else { sh.rowH[pointer.i] = nv; sh.rowUser[pointer.i] = 1; } }
        pointer.moved = true;
        buildGeo(); requestDraw(); break;
      }
      case 'select': if (sel.er !== r || sel.ec !== c) { sel.er = r; sel.ec = c; grow(r, c); selChanged(); } break;
      case 'cols': if (sel.ec !== c) { sel.ec = c; selChanged(); } break;
      case 'rows': if (sel.er !== r) { sel.er = r; selChanged(); } break;
      case 'point': pointTo(pointer.r, pointer.c, r, c, pointer.kind); break;
      case 'fill': {
        const s = pointer.src; let t = null;
        const dDown = r - s.r2; const dUp = s.r1 - r; const dRight = c - s.c2; const dLeft = s.c1 - c;
        const best = Math.max(dDown, dUp, dRight, dLeft);
        if (best > 0) {
          if (best === dDown) t = { r1: s.r1, c1: s.c1, r2: r, c2: s.c2 };
          else if (best === dUp) t = { r1: r, c1: s.c1, r2: s.r2, c2: s.c2 };
          else if (best === dRight) t = { r1: s.r1, c1: s.c1, r2: s.r2, c2: c };
          else t = { r1: s.r1, c1: c, r2: s.r2, c2: s.c2 };
        }
        fillPreview = t; grow(r, c); requestDraw(); break;
      }
    }
  }
  let autoTimer = 0;
  function startAutoScroll() {
    clearInterval(autoTimer);
    autoTimer = setInterval(() => {
      if (!pointer || pointer.mode === 'resize') return;
      const rect = scroller.getBoundingClientRect(); const x = pointer.lastX; const y = pointer.lastY;
      let dx = 0; let dy = 0;
      if (y > rect.bottom - 8) dy = Math.min(60, y - rect.bottom + 20); else if (y < rect.top + HH * zoom && pointer.mode !== 'cols') dy = -Math.min(60, rect.top + HH * zoom - y + 10);
      if (x > rect.right - 8) dx = Math.min(60, x - rect.right + 20); else if (x < rect.left + geo.hw * zoom && pointer.mode !== 'rows') dx = -Math.min(60, rect.left + geo.hw * zoom - x + 10);
      if (pointer.mode === 'cols') dy = 0; if (pointer.mode === 'rows') dx = 0;
      if (dx || dy) { scroller.scrollLeft += dx; scroller.scrollTop += dy; dragTo(Math.max(rect.left + 1, Math.min(x, rect.right - 2)), Math.max(rect.top + 1, Math.min(y, rect.bottom - 2))); }
    }, 50);
  }
  function onUp() {
    window.removeEventListener('pointermove', onDrag);
    clearInterval(autoTimer);
    const p = pointer; pointer = null;
    if (!p) return;
    if (p.mode === 'resize' && p.moved) { undoStack.push(p.snap); redoStack.length = 0; changed(true); }
    if (p.mode === 'fill' && fillPreview) { const t = fillPreview; fillPreview = null; doFill(p.src, t); }
    if (p.mode === 'point') { const el = activeInput(); el.focus({ preventScroll: true }); }
    fillPreview = null; updateUI(); requestDraw();
  }
  scroller.addEventListener('pointerup', (e) => {
    if (e.pointerType !== 'touch' || !pointer || pointer.mode !== 'touch') return;
    const p = pointer; pointer = null;
    if (Math.hypot(e.clientX - p.x, e.clientY - p.y) > 10 || Date.now() - p.t > 600) return;
    const h = hitAt(e.clientX, e.clientY);
    if (edit && h.zone === 'cell' && canPoint()) { pointTo(h.r, h.c, h.r, h.c); return; }
    if (edit) commitEdit();
    if (filterBtnHit(h)) { openFilterPopup(h.c, e.clientX, e.clientY + 4); return; }
    if (h.zone === 'col') { sel = { ar: 0, ac: h.c, er: MAXR - 1, ec: h.c }; selChanged(); return; }
    if (h.zone === 'row') { sel = { ar: h.r, ac: 0, er: h.r, ec: MAXC - 1 }; selChanged(); return; }
    if (h.zone !== 'cell') return;
    const now = Date.now();
    if (now - lastTap.t < 400 && lastTap.r === h.r && lastTap.c === h.c) { startEdit(null, 'edit'); editor.focus(); lastTap = { t: 0 }; return; }
    lastTap = { t: now, r: h.r, c: h.c };
    setActive(h.r, h.c, true);
  });
  scroller.addEventListener('dblclick', (e) => {
    const h = hitAt(e.clientX, e.clientY);
    const rz = resizeHit(h);
    if (rz) { pushUndo(); if (rz.axis === 'c') { const g = selRange(); if (isFullCols(g) && rz.i >= g.c1 && rz.i <= g.c2) for (let c = g.c1; c <= g.c2; c++) autoFitCol(c); else autoFitCol(rz.i); } else { delete S().rowH[rz.i]; delete S().rowUser[rz.i]; autoFitRows(S(), [rz.i]); } changed(true); return; }
    if (h.zone === 'cell' && !edit && !filterBtnHit(h)) { setActive(h.r, h.c, true); startEdit(null, 'edit'); }
  });
  scroller.addEventListener('contextmenu', (e) => {
    e.preventDefault(); if (edit) commitEdit();
    const h = hitAt(e.clientX, e.clientY); const g = selRange();
    const inside = h.r >= g.r1 && h.r <= g.r2 && h.c >= g.c1 && h.c <= g.c2;
    if (h.zone === 'col' && !(isFullCols(g) && inside)) sel = { ar: 0, ac: h.c, er: MAXR - 1, ec: h.c };
    else if (h.zone === 'row' && !(isFullRows(g) && inside)) sel = { ar: h.r, ac: 0, er: h.r, ec: MAXC - 1 };
    else if (h.zone === 'cell' && !inside) setActive(h.r, h.c, true);
    selChanged();
    const ng = selRange();
    const imgItems = h.zone === 'cell' ? imageItemsAtCell(h.r, h.c) : [];
    const common = [['Potong', () => menuCopy(true), false, 'Ctrl+X'], ['Salin', () => menuCopy(false), false, 'Ctrl+C'], ['Tempel', () => menuPaste(false), false, 'Ctrl+V'], ['Tempel nilai saja', () => menuPaste(true), !clip], '-'];
    let items;
    if (isFullCols(ng)) items = [...common, ['Sisipkan kolom di kiri', () => insertCols(false)], ['Sisipkan kolom di kanan', () => insertCols(true)], ['Hapus kolom', deleteCols], ['Kosongkan kolom', () => clearRange('contents')], '-', ['Lebar kolom…', () => sizeDialog('c')], ['Sesuaikan lebar otomatis', autoFitSelCols], ['Sembunyikan kolom', () => hideRowsCols('c', true)], ['Tampilkan kolom tersembunyi', () => hideRowsCols('c', false)], '-', ['Urutkan A→Z', () => sortCmd(true)], ['Urutkan Z→A', () => sortCmd(false)]];
    else if (isFullRows(ng)) items = [...common, ['Sisipkan baris di atas', () => insertRows(false)], ['Sisipkan baris di bawah', () => insertRows(true)], ['Hapus baris', deleteRows], ['Kosongkan baris', () => clearRange('contents')], '-', ['Tinggi baris…', () => sizeDialog('r')], ['Sembunyikan baris', () => hideRowsCols('r', true)], ['Tampilkan baris tersembunyi', () => hideRowsCols('r', false)]];
    else items = [...common, ['Sisipkan baris di atas', () => insertRows(false)], ['Sisipkan kolom di kiri', () => insertCols(false)], ['Hapus baris', deleteRows], ['Hapus kolom', deleteCols], '-', ['Hapus isi', () => clearRange('contents'), false, 'Delete'], ['Hapus format', () => clearRange('format')], '-', ['Urutkan A→Z', () => sortCmd(true)], ['Urutkan Z→A', () => sortCmd(false)], [S().filter ? 'Matikan filter' : 'Pasang filter', toggleFilter], ['Gabung / lepas sel', toggleMerge], ['Format angka kustom…', customFmtDialog]];
    if (h.zone === 'cell') { const hn = noteAt(S(), sel.ar, sel.ac); items.push('-', [hn ? 'Edit catatan…' : 'Sisipkan catatan…', () => noteDialog(), false, 'Shift+F2']); if (hn) items.push(['Hapus catatan', () => deleteNote(sel.ar, sel.ac)]); if (dvAt(S(), sel.ar, sel.ac)) items.push(['Pilih dari daftar', openDvMenu, false, 'Alt+↓']); }
    openMenu([...imgItems, ...items], e.clientX, e.clientY);
  });
  scroller.addEventListener('scroll', () => {
    requestDraw();
    const sh = S(); const v = vp();
    if (v.sy + v.H > geo.rowY[geo.nR] - 200 && geo.nR < MAXR) { sh._nR = Math.min(MAXR, geo.nR + 1000); buildGeo(); }
    if (v.sx + v.W > geo.colX[geo.nC] - 200 && geo.nC < MAXC) { sh._nC = Math.min(MAXC, geo.nC + 10); buildGeo(); }
    if (!acBox.hidden || !hintBox.hidden) { acBox.hidden = true; hintBox.hidden = true; }
  }, { passive: true });
  scroller.addEventListener('wheel', (e) => { if (e.ctrlKey) { e.preventDefault(); setZoom(Math.round((zoom * (e.deltaY < 0 ? 1.1 : 0.9)) * 20) / 20); } }, { passive: false });
  new ResizeObserver(() => { requestDraw(); }).observe(gridWrap);
  window.addEventListener('resize', requestDraw);

  // ================= keyboard =================
  editor.addEventListener('input', () => {
    if (selChart) deselectChart();
    if (!edit) { const t = editor.value; startEdit(t, 'enter'); return; }
    edit.pointRef = null; edit.pointing = false;
    setEditText(editor.value, 'cell');
  });
  editor.addEventListener('compositionstart', () => { if (!edit) startEdit('', 'enter'); });
  fInput.addEventListener('focus', () => {
    if (!edit) { startEdit(null, 'edit', 'bar'); }
    else edit.src = 'bar';
  });
  fInput.addEventListener('input', () => { if (!edit) startEdit(fInput.value, 'edit', 'bar'); edit.pointRef = null; edit.pointing = false; setEditText(fInput.value, 'bar'); });
  fInput.addEventListener('keydown', (e) => editKey(e, fInput));
  fInput.addEventListener('click', () => { if (edit) { edit.pointRef = null; updateHint(); } });
  editor.addEventListener('click', () => { if (edit) { edit.pointRef = null; edit.mode = 'edit'; updateHint(); } });
  editor.addEventListener('keydown', (e) => { if (edit) editKey(e, editor); else gridKey(e); });

  function editKey(e, el) {
    if (!edit) return;
    if (!acBox.hidden && acBox._s) {
      const n = acBox._s.list.length;
      if (e.key === 'ArrowDown') { e.preventDefault(); edit.acIdx = (edit.acIdx + 1) % n; updateAC(); return; }
      if (e.key === 'ArrowUp') { e.preventDefault(); edit.acIdx = (edit.acIdx - 1 + n) % n; updateAC(); return; }
      if (e.key === 'Tab' || (e.key === 'Enter' && !e.altKey)) { e.preventDefault(); acceptAC(); return; }
      if (e.key === 'Escape') { e.preventDefault(); acBox.hidden = true; return; }
    }
    if (e.key === 'Enter' && e.altKey) { e.preventDefault(); const p = el.selectionStart; setEditText(edit.text.slice(0, p) + '\n' + edit.text.slice(el.selectionEnd), null); el.setSelectionRange(p + 1, p + 1); return; }
    if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) {
      e.preventDefault(); const text = edit.text; const g = selRange(); const e0 = edit; edit = null; hideEditor();
      pushUndo(); const sh = wb.sheets[e0.si]; eachCellIn(g, (r, c) => putCell(sh, r, c, inputToCell(sh, r, c, text)), true); changed(); return;
    }
    if (e.key === 'Enter') { e.preventDefault(); commitEdit(e.shiftKey ? -1 : 1, 0); focusGrid(); return; }
    if (e.key === 'Tab') { e.preventDefault(); commitEdit(0, e.shiftKey ? -1 : 1); focusGrid(); return; }
    if (e.key === 'Escape') { e.preventDefault(); cancelEdit(); focusGrid(); return; }
    if (e.key === 'F2') { e.preventDefault(); edit.mode = edit.mode === 'enter' ? 'edit' : 'enter'; return; }
    if (e.key === 'F4' && isFormula(edit.text)) { e.preventDefault(); toggleAbs(el); return; }
    if (el === editor && edit.mode === 'enter' && !isFormula(edit.text) && e.key.startsWith('Arrow') && !e.shiftKey) {
      e.preventDefault(); const d = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] }[e.key];
      commitEdit(); moveActive(d[0], d[1]); return;
    }
    if (e.key.startsWith('Arrow') || e.key === 'Home' || e.key === 'End') setTimeout(() => { if (edit) { edit.pointRef = null; updateAC(); updateHint(); } }, 0);
    if ((e.ctrlKey || e.metaKey) && e.key === ';') { e.preventDefault(); insertNow(e.shiftKey ? 'time' : 'date'); }
  }
  function toggleAbs(el) {
    const pos = el.selectionStart; const refs = FX.refsIn(edit.text);
    const t = refs.find((x) => pos >= x.s && pos <= x.e); if (!t) return;
    const cyc = (a, b) => (a && b ? [false, true] : !a && b ? [true, false] : a && !b ? [false, false] : [true, true]); // $A$1 → A$1 → $A1 → A1
    const n = { ...t }; const [ac1, ar1] = cyc(t.ac1, t.ar1); n.ac1 = ac1; n.ar1 = ar1; n.ac2 = ac1; n.ar2 = ar1; n.s = undefined;
    const src = edit.text; const re = (function () { const p = t.sheet != null ? FX.quoteSheet(t.sheet) + '!' : ''; const A = (b) => (b ? '$' : ''); if (n.kind === 'cell') return p + A(n.ac1) + FX.colName(n.c1) + A(n.ar1) + (n.r1 + 1); if (n.kind === 'range') return p + A(n.ac1) + FX.colName(n.c1) + A(n.ar1) + (n.r1 + 1) + ':' + A(n.ac2) + FX.colName(n.c2) + A(n.ar2) + (n.r2 + 1); return src.slice(t.s, t.e); })();
    setEditText(src.slice(0, t.s) + re + src.slice(t.e), null);
    el.setSelectionRange(t.s + re.length, t.s + re.length);
  }

  function gridKey(e) {
    const ctrl = e.ctrlKey || e.metaKey; const k = e.key;
    if (!menuEl.hidden && k === 'Escape') { closeMenu(); return; }
    if (k === 'ArrowDown' && e.altKey && dvAt(S(), sel.ar, sel.ac)) { e.preventDefault(); openDvMenu(); return; }
    const nav = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] }[k];
    if (selChart) {
      const ch = chartById(selChart);
      if (!ch) selChart = null;
      else {
        if (k === 'Delete' || k === 'Backspace') { e.preventDefault(); deleteChart(ch.id); return; }
        if (k === 'Escape') { e.preventDefault(); deselectChart(); return; }
        if (k === 'Enter') { e.preventDefault(); if (isImg(ch)) { const o = chartEls.get(ch.id); const r = o ? o.el.getBoundingClientRect() : { left: 100, bottom: 100 }; imageMenu(ch, r.left, r.bottom + 4); } else chartDialog(ch); return; }
        if (nav && !ctrl) { e.preventDefault(); pushUndo(); const st = e.shiftKey ? 10 : 1; setAbs(ch, absX(ch) + nav[1] * st, absY(ch) + nav[0] * st); dirty = true; scheduleSave(); requestDraw(); return; }
      }
    }
    if (nav) {
      e.preventDefault();
      if (ctrl) { const [r, c] = jumpEdge(e.shiftKey ? sel.er : sel.ar, e.shiftKey ? sel.ec : sel.ac, nav[0], nav[1]); if (e.shiftKey) { sel.er = r; sel.ec = c; grow(r, c); scrollIntoView(r, c); selChanged(); } else setActive(r, c); }
      else moveActive(nav[0], nav[1], e.shiftKey);
      return;
    }
    if (k === 'Enter') { e.preventDefault(); if (!cycleInSel(e.shiftKey ? -1 : 1, 0)) moveActive(e.shiftKey ? -1 : 1, 0); return; }
    if (k === 'Tab') { e.preventDefault(); if (!cycleInSel(0, e.shiftKey ? -1 : 1)) moveActive(0, e.shiftKey ? -1 : 1); return; }
    if (k === 'PageDown' || k === 'PageUp') { e.preventDefault(); const v = vp(); const rows = Math.max(1, Math.floor((v.H - HH) / (S().defH || DEF_H)) - 1); const d = k === 'PageDown' ? rows : -rows; if (e.altKey) { moveActive(0, d > 0 ? 8 : -8, e.shiftKey); } else { const r = Math.max(0, (e.shiftKey ? sel.er : sel.ar) + d); scroller.scrollTop += d * (S().defH || DEF_H) * zoom; if (e.shiftKey) { sel.er = r; grow(r, 0); selChanged(); } else setActive(r, sel.ac, true); scrollIntoView(r, sel.ac); } return; }
    if (k === 'Home') { e.preventDefault(); if (ctrl) setActive(S().freeze.r, S().freeze.c); else if (e.shiftKey) { sel.ec = 0; scrollIntoView(sel.er, 0); selChanged(); } else setActive(sel.ar, 0); return; }
    if (k === 'End' && ctrl) { e.preventDefault(); const b = engine.bounds(si); setActive(Math.max(0, b.r), Math.max(0, b.c)); return; }
    if (k === 'F2' && e.shiftKey) { e.preventDefault(); noteDialog(); return; }
    if (k === 'F2') { e.preventDefault(); startEdit(null, 'edit'); return; }
    if (k === 'Delete') { e.preventDefault(); clearRange('contents'); return; }
    if (k === 'Backspace') { e.preventDefault(); startEdit('', 'enter'); return; }
    if (k === 'Escape') { if (clip) { clip = null; requestDraw(); } return; }
    if (e.altKey && (k === '=' || k === '+')) { e.preventDefault(); autoSum(); return; }
    if (ctrl && k === ' ') { e.preventDefault(); sel = { ar: 0, ac: sel.ac, er: MAXR - 1, ec: sel.ec }; selChanged(); return; }
    if (e.shiftKey && k === ' ' && !ctrl) { e.preventDefault(); sel = { ar: sel.ar, ac: 0, er: sel.er, ec: MAXC - 1 }; selChanged(); return; }
    if (ctrl) {
      const key = k.toLowerCase();
      // salin/tempel: biarkan event bawaan berjalan; cadangan bila event tidak datang
      if ((key === 'c' || key === 'x') && !e.altKey) { clearTimeout(clipFallback); clipKeyAt = Date.now(); const t = copySel(key === 'x'); if (t != null) clipFallback = setTimeout(() => { if (navigator.clipboard) navigator.clipboard.writeText(t).catch(() => {}); toast(key === 'x' ? 'Dipotong — tempel di tujuan' : 'Disalin'); }, 120); return; }
      if (key === 'v' && !e.altKey) { clearTimeout(clipFallback); if (e.shiftKey) { e.preventDefault(); menuPaste(true); return; } clipFallback = setTimeout(() => menuPaste(false), 120); return; }
      const act = {
        z: () => (e.shiftKey ? redo() : undo()), y: redo, b: () => toggleStyle('b'), i: () => toggleStyle('i'), u: () => toggleStyle('u'),
        a: () => { sel = { ar: 0, ac: 0, er: MAXR - 1, ec: MAXC - 1 }; selChanged(); }, d: () => fillDownRight('down'), r: () => fillDownRight('right'),
        f: () => openFind(false), h: () => openFind(true), s: () => saveXlsx(e.shiftKey), o: openPicker, p: printSheet, ';': () => insertNow(e.shiftKey ? 'time' : 'date'), ':': () => insertNow('time'),
        '5': () => toggleStyle('s'),
      }[key];
      if (act) { e.preventDefault(); act(); return; }
      if (key === 'n' && e.altKey) { e.preventDefault(); newDoc(); }
    }
  }
  document.addEventListener('keydown', (e) => {
    // pintasan global saat fokus di luar grid (mis. tombol toolbar)
    if (e.target === editor || e.target === fInput || e.target === nameBox || e.target.closest('.modal,.menu,input,textarea,select')) return;
    if (!$('modalBg').hidden) return;
    gridKey(e);
    if (!e.defaultPrevented && e.key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey) { focusGrid(); }
  });
  nameBox.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') { updateUI(); focusGrid(); return; }
    if (e.key !== 'Enter') return;
    e.preventDefault();
    const t = nameBox.value.trim(); let toks;
    try { toks = FX.tokenize(t); } catch (er) { toks = []; }
    if (toks.length === 1 && toks[0].t === 'ref') {
      const ref = toks[0];
      if (ref.sheet != null) { const i = wb.sheets.findIndex((s) => s.name.toLowerCase() === ref.sheet.toLowerCase()); if (i < 0) return toast('Sheet tidak ada'); switchSheet(i); }
      setActive(ref.r1, ref.c1);
      if (ref.kind !== 'cell') { sel.er = ref.r2; sel.ec = ref.c2; selChanged(); }
      focusGrid();
    } else toast('Alamat tidak dikenal. Contoh: B12 atau A1:D20');
  });
  nameBox.addEventListener('focus', () => nameBox.select());
  $('btnFx').onclick = fnDialog;

  // ================= simpan otomatis (IndexedDB) =================
  const DB = {
    db: null,
    open() {
      if (this.db) return Promise.resolve(this.db);
      return new Promise((res, rej) => {
        const rq = indexedDB.open('amajing-sheet', 1);
        rq.onupgradeneeded = () => rq.result.createObjectStore('docs', { keyPath: 'id' });
        rq.onsuccess = () => { this.db = rq.result; res(this.db); };
        rq.onerror = () => rej(rq.error);
      });
    },
    async tx(mode, fn) { const db = await this.open(); return new Promise((res, rej) => { const t = db.transaction('docs', mode); const st = t.objectStore('docs'); const out = fn(st); t.oncomplete = () => res(out && out.result !== undefined ? out.result : out); t.onerror = () => rej(t.error); }); },
    put(doc) { return this.tx('readwrite', (s) => s.put(doc)); },
    async get(id) { const db = await this.open(); return new Promise((res, rej) => { const rq = db.transaction('docs').objectStore('docs').get(id); rq.onsuccess = () => res(rq.result); rq.onerror = () => rej(rq.error); }); },
    async all() { const db = await this.open(); return new Promise((res, rej) => { const rq = db.transaction('docs').objectStore('docs').getAll(); rq.onsuccess = () => res(rq.result || []); rq.onerror = () => rej(rq.error); }); },
    del(id) { return this.tx('readwrite', (s) => s.delete(id)); },
  };
  function serialize() {
    return {
      v: 1, name: wb.name, active: si, styles: wb.styles,
      sheets: wb.sheets.map((s, i) => ({
        name: s.name, cells: [...s.cells].map(([k, c]) => [k, c.cv !== undefined && typeof c.cv === 'object' ? { ...c, cv: undefined } : c]), colW: s.colW, rowH: s.rowH, colHidden: s.colHidden, rowHidden: s.rowHidden, rowUser: s.rowUser,
        merges: s.merges, freeze: s.freeze, defW: s.defW, defH: s.defH, filter: s.filter, fh: s.fh, hidden: s.hidden, charts: s.charts || [], cf: s.cf || [], dv: s.dv || [], notes: s.notes || {}, sel: i === si ? sel : s._sel,
      })),
    };
  }
  let saveTimer = 0; let saving = false;
  function scheduleSave() {
    $('saveState').textContent = 'Menyimpan…'; $('saveState').classList.add('busy');
    clearTimeout(saveTimer); saveTimer = setTimeout(saveNow, 700);
  }
  async function saveNow() {
    if (saving) { scheduleSave(); return; }
    saving = true;
    try {
      wb.name = $('docName').value.trim() || 'Tanpa judul';
      const doc = { id: docId, name: wb.name, updated: Date.now(), data: serialize() };
      try { doc.handle = fileHandle || null; await DB.put(doc); } catch (e) { doc.handle = null; await DB.put(doc); }
      localStorage.setItem('amjsheet.last', docId);
      $('saveState').textContent = 'Tersimpan di perangkat'; $('saveState').classList.remove('busy');
      dirty = false;
    } catch (e) {
      console.error(e); $('saveState').textContent = 'Gagal menyimpan otomatis';
    }
    saving = false;
  }
  function loadDoc(doc) {
    const d = doc.data;
    wb = { name: d.name || doc.name, styles: d.styles && d.styles.length ? d.styles : [{}], sheets: d.sheets.map(normSheet), active: d.active || 0 };
    rebuildStyleIdx();
    docId = doc.id; fileHandle = doc.handle || null;
    $('docName').value = wb.name;
    si = Math.min(wb.active, wb.sheets.length - 1);
    sel = S()._sel ? { ...S()._sel } : { ar: 0, ac: 0, er: 0, ec: 0 };
    undoStack.length = 0; redoStack.length = 0; clip = null; selChart = null;
    engine.invalidate(); buildGeo(); scroller.scrollTop = 0; scroller.scrollLeft = 0;
    renderTabs(); requestDraw(); updateUI();
    document.title = wb.name + ' — Amajing Sheet';
  }
  function setWorkbook(nwb, name, handle) {
    wb = nwb; rebuildStyleIdx(); docId = uid(); fileHandle = handle || null;
    wb.name = name; $('docName').value = name; document.title = name + ' — Amajing Sheet';
    si = Math.min(wb.active || 0, wb.sheets.length - 1); sel = { ar: 0, ac: 0, er: 0, ec: 0 };
    undoStack.length = 0; redoStack.length = 0; clip = null; selChart = null;
    engine.invalidate(); buildGeo(); scroller.scrollTop = 0; scroller.scrollLeft = 0;
    renderTabs(); requestDraw(); updateUI(); scheduleSave();
  }
  const uid = () => (crypto.randomUUID ? crypto.randomUUID() : 'd' + Date.now().toString(36) + Math.random().toString(36).slice(2));
  async function newDoc() {
    if (edit) commitEdit();
    await saveNow();
    const n = await nextName();
    setWorkbook(newWorkbook(), n);
    toast('Buku kerja baru dibuat. Yang lama tetap ada di File → Dokumen tersimpan');
  }
  async function nextName() { let docs = []; try { docs = await DB.all(); } catch (e) { /* abaikan */ } let i = 1; while (docs.some((d) => d.name === 'Buku Kerja ' + i)) i++; return 'Buku Kerja ' + i; }
  $('docName').addEventListener('change', () => { wb.name = $('docName').value.trim() || 'Tanpa judul'; document.title = wb.name + ' — Amajing Sheet'; scheduleSave(); });
  $('docName').addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); focusGrid(); } });

  async function docsDialog() {
    if (edit) commitEdit();
    await saveNow();
    let docs = []; try { docs = await DB.all(); } catch (e) { /* abaikan */ }
    docs.sort((a, b) => b.updated - a.updated);
    const fmtD = (t) => new Date(t).toLocaleString('id-ID', { day: 'numeric', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' });
    modal('<h2>Dokumen tersimpan</h2><p style="color:#667085;font-size:13px">Tersimpan otomatis di browser perangkat ini. Untuk cadangan atau berbagi, simpan sebagai .xlsx.</p><ul class="doclist">' +
      docs.map((d) => '<li class="' + (d.id === docId ? 'cur' : '') + '" data-id="' + esc(d.id) + '"><div class="nm" data-a="open"><b><span data-noi18n>' + esc(d.name) + '</span>' + (d.id === docId ? ' (terbuka)' : '') + '</b><small>' + fmtD(d.updated) + ' · ' + d.data.sheets.length + ' sheet</small></div><button data-a="del" title="Hapus">🗑</button></li>').join('') +
      '</ul><div class="row"><button class="btn" data-x="close">Tutup</button><button class="btn primary" data-x="new">+ Buku kerja baru</button></div>');
    $('modal').onclick = async (e) => {
      const x = e.target.closest('[data-x]');
      if (x) { closeModal(); if (x.dataset.x === 'new') newDoc(); return; }
      const a = e.target.closest('[data-a]'); if (!a) return;
      const id = a.closest('li').dataset.id; const d = docs.find((z) => z.id === id);
      if (a.dataset.a === 'open') { closeModal(); if (id !== docId) { loadDoc(await DB.get(id)); localStorage.setItem('amjsheet.last', id); } return; }
      if (a.dataset.a === 'del') {
        closeModal();
        confirmBox('Hapus dokumen', 'Hapus "' + d.name + '" dari perangkat ini? Ini tidak bisa dibatalkan.', 'Hapus', async () => {
          await DB.del(id);
          if (id === docId) { const rest = (await DB.all()).sort((p, q) => q.updated - p.updated); if (rest.length) loadDoc(rest[0]); else setWorkbook(newWorkbook(), 'Buku Kerja 1'); }
          toast('Dokumen dihapus'); docsDialog();
        });
      }
    };
  }

  // ================= buka / simpan file =================
  async function openPicker() {
    if (edit) commitEdit();
    if (window.showOpenFilePicker && window.self === window.top) {
      try {
        const [h] = await window.showOpenFilePicker({ types: [{ description: 'Spreadsheet', accept: { 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx', '.xlsm'], 'text/csv': ['.csv', '.tsv', '.txt'] } }] });
        const f = await h.getFile(); return openFile(f, h);
      } catch (e) { if (e.name === 'AbortError') return; }
    }
    $('fileInput').click();
  }
  $('fileInput').onchange = (e) => { const f = e.target.files[0]; e.target.value = ''; if (f) openFile(f, null); };
  async function openFile(file, handle) {
    const name = file.name.replace(/\.(xlsx|xlsm|csv|tsv|txt)$/i, '');
    toast('Membuka ' + file.name + '…', 60000);
    try {
      await saveNow();
      const nwb = { name, sheets: [], styles: [{}], active: 0 }; let lost = 0;
      const idx = new Map();
      if (/\.(xlsx|xlsm)$/i.test(file.name) || file.type.includes('spreadsheetml')) {
        const res = await XL.readXlsx(await file.arrayBuffer(), (st) => internIn(nwb, idx, st));
        nwb.sheets = res.sheets.map(normSheet); nwb.active = res.active;
        nwb.sheets.forEach((s) => { s.charts = (s.charts || []).map((c) => (c.kind === 'img' ? { ...c, id: chartId() } : { legend: 'auto', ...c, id: chartId() })); });
        lost = res.sheets.reduce((a, s) => a + (s.lost || 0), 0);
      } else if (/\.xls$/i.test(file.name)) {
        throw new Error('File .xls (Excel lama) belum bisa dibuka. Di Excel, pilih Simpan Sebagai → .xlsx dulu.');
      } else {
        const text = await file.text(); const rows = XL.parseCsv(text);
        const sh = newSheet(name.slice(0, 31) || 'Sheet1');
        rows.forEach((row, r) => row.forEach((t, c) => { if (t === '') return; const p = t[0] === '=' && t.length > 1 ? { f: t } : SF.parseInput(t); const cell = {}; if (p.f) cell.f = p.f; else cell.v = p.v; if (p.nf) cell.s = internIn(nwb, idx, { nf: p.nf }); sh.cells.set(KEY(r, c), cell); }));
        nwb.sheets = [sh];
        handle = null;
      }
      setWorkbook(nwb, name, handle);
      // sesuaikan lebar kolom untuk CSV
      if (!/\.(xlsx|xlsm)$/i.test(file.name)) { const b = engine.bounds(0); for (let c = 0; c <= Math.min(b.c, 60); c++) autoFitCol(c); buildGeo(); requestDraw(); }
      const cellsN = wb.sheets.reduce((a, s) => a + s.cells.size, 0);
      const chN = wb.sheets.reduce((a, s) => a + (s.charts || []).filter((c) => !isImg(c)).length, 0);
      const imN = wb.sheets.reduce((a, s) => a + sheetImgs(s).length, 0);
      toast('Terbuka: ' + file.name + ' (' + wb.sheets.length + ' sheet, ' + cellsN.toLocaleString('id-ID') + ' sel' + (chN ? ', ' + chN + ' grafik' : '') + (imN ? ', ' + imN + ' gambar' : '') + ')' + (lost ? '. Perhatian: ' + lost + ' bentuk/objek di file ini tidak didukung dan tidak ikut tersimpan.' : ''), lost ? 9000 : 3000);
    } catch (e) {
      console.error(e); toast('Gagal membuka: ' + (e.message || e), 6000);
    }
  }
  async function verifyPerm(h) {
    try { if ((await h.queryPermission({ mode: 'readwrite' })) === 'granted') return true; return (await h.requestPermission({ mode: 'readwrite' })) === 'granted'; } catch (e) { return false; }
  }
  async function buildXlsx() {
    if (edit) commitEdit();
    return XL.writeXlsx({ sheets: wb.sheets, styles: wb.styles, active: si }, (s, r, c) => engine.value(s, r, c), { chartData: (s, ch) => chartData(ch, true) });
  }
  const XLSX_TYPE = { description: 'Buku kerja Excel', accept: { 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'] } };
  async function saveXlsx(saveAs) {
    const name = (wb.name || 'Buku Kerja').replace(/[\\/:*?"<>|]/g, '-');
    let blob;
    try { blob = await buildXlsx(); } catch (e) { console.error(e); return toast('Gagal membuat file: ' + e.message, 6000); }
    if (!saveAs && fileHandle && /\.xlsx$/i.test(fileHandle.name || '') && fileHandle.createWritable) {
      if (await verifyPerm(fileHandle)) {
        try { const w = await fileHandle.createWritable(); await w.write(blob); await w.close(); return toast('Tersimpan ke ' + fileHandle.name); } catch (e) { console.warn(e); }
      }
    }
    if (window.showSaveFilePicker && window.self === window.top) {
      try {
        const h = await window.showSaveFilePicker({ suggestedName: name + '.xlsx', types: [XLSX_TYPE] });
        const w = await h.createWritable(); await w.write(blob); await w.close();
        fileHandle = h; scheduleSave(); return toast('Tersimpan ke ' + h.name);
      } catch (e) { if (e.name === 'AbortError') return; console.warn(e); }
    }
    download(blob, name + '.xlsx'); toast('File ' + name + '.xlsx diunduh');
  }
  function saveCsv() {
    if (edit) commitEdit();
    const b = engine.bounds(si); const sh = S(); const rows = [];
    for (let r = 0; r <= b.r; r++) { const row = []; for (let c = 0; c <= b.c; c++) { const v = engine.value(si, r, c); row.push(v === null ? '' : typeof v === 'number' ? (SF.isDateCode(styleOf(getCell(sh, r, c)).nf || '') ? SF.formatValue(v, styleOf(getCell(sh, r, c)).nf).t : String(v)) : FX.isErr(v) ? v.code : FX.toStr(v)); } rows.push(row); }
    download(new Blob([XL.toCsv(rows)], { type: 'text/csv;charset=utf-8' }), (wb.name || 'data') + ' - ' + sh.name + '.csv');
  }
  function download(blob, name) {
    const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name;
    document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 4000);
  }
  $('btnSave').onclick = () => saveXlsx(false);

  // ================= cetak =================
  function printSheet() {
    if (edit) commitEdit();
    const sh = S(); const g = selRange(); let e = effRange(g);
    if (g.r1 === g.r2 && g.c1 === g.c2) { const b = engine.bounds(si); e = { r1: 0, c1: 0, r2: Math.max(0, b.r), c2: Math.max(0, b.c) }; }
    if ((e.r2 - e.r1 + 1) * (e.c2 - e.c1 + 1) > 300000) return toast('Area terlalu besar untuk dicetak. Pilih bagian yang mau dicetak dulu.');
    const covered = new Set(); let html = '<table><colgroup>';
    for (let c = e.c1; c <= e.c2; c++) html += '<col style="width:' + colWidth(sh, c) + 'px">';
    html += '</colgroup>';
    for (let r = e.r1; r <= e.r2; r++) {
      if (rowHeight(sh, r) === 0) continue;
      html += '<tr style="height:' + rowHeight(sh, r) + 'px">';
      for (let c = e.c1; c <= e.c2; c++) {
        if (covered.has(KEY(r, c)) || colWidth(sh, c) === 0) continue;
        const cell = getCell(sh, r, c); const st = styleOf(cell); const m = mergeAt(sh, r, c);
        let span = '';
        if (m && m.r1 === r && m.c1 === c) { span = ' rowspan="' + (Math.min(m.r2, e.r2) - r + 1) + '" colspan="' + (Math.min(m.c2, e.c2) - c + 1) + '"'; for (let rr = r; rr <= m.r2; rr++) for (let cc = c; cc <= m.c2; cc++) if (rr !== r || cc !== c) covered.add(KEY(rr, cc)); }
        const v = engine.value(si, r, c); const fm = SF.formatValue(v, st.nf);
        const css = [];
        if (st.b) css.push('font-weight:700'); if (st.i) css.push('font-style:italic'); if (st.u) css.push('text-decoration:underline'); if (st.s) css.push('text-decoration:line-through');
        if (st.fc || fm.color) css.push('color:' + (fm.color || st.fc)); if (st.bg) css.push('background:' + st.bg);
        css.push('text-align:' + (st.al || fm.al || 'left')); if (st.fs) css.push('font-size:' + st.fs + 'pt'); if (st.wrap) css.push('white-space:pre-wrap');
        if (st.va) css.push('vertical-align:' + st.va);
        if (st.bd) for (const [k, side] of [['t', 'top'], ['b', 'bottom'], ['l', 'left'], ['r', 'right']]) if (st.bd[k]) css.push('border-' + side + ':' + (st.bd[k] === 2 ? 2 : 1) + 'px solid #000');
        const pci = cellImgAt(sh, r, c); const pimg = pci && (!m || (m.r1 === r && m.c1 === c)) ? '<img class="ci" src="' + pci.src + '">' : '';
        if (pimg) css.push('position:relative');
        html += '<td' + span + ' style="' + css.join(';') + '">' + pimg + esc(fm.t) + '</td>';
      }
      html += '</tr>';
    }
    html += '</table>';
    // gambar & grafik melayang, diletakkan relatif terhadap area yang dicetak
    const px0 = (c) => { let x = 0; if (c >= e.c1) for (let k = e.c1; k < c; k++) x += colWidth(sh, k); else for (let k = c; k < e.c1; k++) x -= colWidth(sh, k); return x; };
    const py0 = (r) => { let y = 0; if (r >= e.r1) for (let k = e.r1; k < r; k++) y += rowHeight(sh, k); else for (let k = r; k < e.r1; k++) y -= rowHeight(sh, k); return y; };
    let objs = '';
    for (const ch of sh.charts || []) {
      if (!ch || !ch.a || (isImg(ch) && ch.mode === 'cell')) continue;
      const x = px0(ch.a.c) + ch.a.dx; const y = py0(ch.a.r) + ch.a.dy;
      try {
        const src = isImg(ch) ? ch.src : chartCanvas(ch, 2).toDataURL('image/png');
        objs += '<img class="po' + (isImg(ch) && ch.mode === 'under' ? ' pu' : '') + '" src="' + src + '" style="left:' + x + 'px;top:' + y + 'px;width:' + ch.w + 'px;height:' + ch.h + 'px">';
      } catch (er) { /* abaikan */ }
    }
    html = '<div class="pw">' + html + objs + '</div>';
    const doc = '<!DOCTYPE html><html><head><meta charset="utf-8"><title>' + esc(wb.name + ' - ' + sh.name) + '</title><style>@page{margin:12mm} body{font-family:Calibri,"Segoe UI",Arial,sans-serif;font-size:11pt;margin:0} table{border-collapse:collapse;table-layout:fixed} .pw{position:relative;display:inline-block} .po{position:absolute;z-index:2} .pu{z-index:0;opacity:.5} table{position:relative;z-index:1} img.ci{position:absolute;inset:2px;width:calc(100% - 4px);height:calc(100% - 4px);object-fit:contain} td{padding:1px 4px;white-space:nowrap;overflow:hidden;vertical-align:bottom;border:0.5px solid #e3e6ea}</style></head><body>' + html + '</body></html>';
    let fr = $('printFrame');
    if (!fr) { fr = document.createElement('iframe'); fr.id = 'printFrame'; fr.style.cssText = 'position:fixed;right:0;bottom:0;width:0;height:0;border:0'; document.body.appendChild(fr); }
    fr.srcdoc = doc;
    fr.onload = () => { try { fr.contentWindow.focus(); fr.contentWindow.print(); } catch (er) { toast('Browser memblokir cetak di sini'); } };
    lastPrinted = Date.now();
  }

  // ================= toast =================
  let toastTimer = 0;
  function toast(msg, ms) { const t = $('toast'); t.textContent = msg; t.hidden = false; clearTimeout(toastTimer); toastTimer = setTimeout(() => { t.hidden = true; }, ms || 2600); }

  // ================= seret & lepas file =================
  let dropEl = null;
  window.addEventListener('dragover', (e) => { if (![...e.dataTransfer.types].includes('Files')) return; e.preventDefault(); if (!dropEl) { dropEl = document.createElement('div'); dropEl.className = 'drop-hint'; dropEl.textContent = 'Lepas file .xlsx / .csv untuk membuka'; document.body.appendChild(dropEl); } });
  window.addEventListener('dragleave', (e) => { if (e.relatedTarget === null && dropEl) { dropEl.remove(); dropEl = null; } });
  window.addEventListener('drop', async (e) => {
    if (dropEl) { dropEl.remove(); dropEl = null; }
    const f = e.dataTransfer.files && e.dataTransfer.files[0]; if (!f) return; e.preventDefault();
    let h = null; try { const it = e.dataTransfer.items[0]; if (it && it.getAsFileSystemHandle) h = await it.getAsFileSystemHandle(); } catch (er) { /* abaikan */ }
    if (/^image\//.test(f.type)) { addImageFile(f); return; }
    openFile(f, h && h.kind === 'file' ? h : null);
  });

  // ================= PWA =================
  let installEvt = null;
  window.addEventListener('beforeinstallprompt', (e) => { e.preventDefault(); installEvt = e; document.querySelectorAll('[data-inst]').forEach((x) => { x.hidden = false; }); });
  $('installLink').onclick = async (e) => { e.preventDefault(); if (!installEvt) return; installEvt.prompt(); await installEvt.userChoice; installEvt = null; document.querySelectorAll('[data-inst]').forEach((x) => { x.hidden = true; }); };
  if ('serviceWorker' in navigator && location.protocol === 'https:') navigator.serviceWorker.register('sw.js').catch(() => {});
  if ('launchQueue' in window) {
    window.launchQueue.setConsumer(async (p) => { if (p.files && p.files.length) { const h = p.files[0]; openFile(await h.getFile(), h); } });
  }
  window.addEventListener('beforeunload', () => { if (dirty) saveNow(); });
  document.addEventListener('visibilitychange', () => { if (document.hidden && dirty) saveNow(); });

  // ================= mulai =================
  async function init() {
    try { const z = +localStorage.getItem('amjsheet.zoom'); if (z) zoom = z; $('zoom').value = String(zoom); } catch (e) { /* abaikan */ }
    updateColorBars();
    let doc = null;
    try { const last = localStorage.getItem('amjsheet.last'); if (last) doc = await DB.get(last); if (!doc) { const all = await DB.all(); doc = all.sort((a, b) => b.updated - a.updated)[0]; } } catch (e) { console.warn('IndexedDB tidak tersedia', e); }
    if (doc && doc.data) loadDoc(doc);
    else { wb = newWorkbook(); rebuildStyleIdx(); docId = uid(); si = 0; buildGeo(); renderTabs(); updateUI(); requestDraw(); $('saveState').textContent = 'Belum ada perubahan'; }
    focusGrid();
    if (location.hash === '#demo') loadDemo();
  }
  function loadDemo() {
    const nwb = newWorkbook(); const idx = new Map(); const sh = nwb.sheets[0]; sh.name = 'Penjualan';
    const hdr = internIn(nwb, idx, { b: 1, bg: '#d0e0e3', bd: { t: 1, b: 1, l: 1, r: 1 }, al: 'center' });
    const rp = internIn(nwb, idx, { nf: '"Rp "#,##0' }); const dt = internIn(nwb, idx, { nf: 'dd/mm/yyyy' });
    const rows = [['Tanggal', 'Toko', 'Produk', 'Qty', 'Harga', 'Total'], ['01/12/2026', 'Berkah', 'Vivobook 14', 3, 7499000], ['02/12/2026', 'Alibaba Kawi', 'Zenbook 14 OLED', 1, 15999000], ['03/12/2026', 'Berkah', 'ROG Strix G16', 2, 24999000], ['04/12/2026', 'Mega Komputer', 'Vivobook 14', 5, 7499000], ['05/12/2026', 'Alibaba Kawi', 'TUF Gaming A15', 2, 12999000]];
    rows.forEach((row, r) => row.forEach((v, c) => { const p = r === 0 ? { v } : typeof v === 'string' ? SF.parseInput(v) : { v }; sh.cells.set(KEY(r, c), { v: p.v, s: r === 0 ? hdr : c === 0 ? dt : c === 4 ? rp : 0 }); }));
    for (let r = 1; r < rows.length; r++) sh.cells.set(KEY(r, 5), { f: '=D' + (r + 1) + '*E' + (r + 1), s: rp });
    sh.cells.set(KEY(rows.length, 4), { v: 'Total', s: internIn(nwb, idx, { b: 1, al: 'right' }) });
    sh.cells.set(KEY(rows.length, 5), { f: '=SUM(F2:F' + rows.length + ')', s: internIn(nwb, idx, { b: 1, nf: '"Rp "#,##0', bd: { t: 1, b: 2 } }) });
    sh.colW = { 0: 95, 1: 120, 2: 150, 3: 50, 4: 120, 5: 140 }; sh.freeze = { r: 1, c: 0 };
    setWorkbook(nwb, 'Contoh Penjualan');
  }

  // kait uji
  window.SHEET = {
    get wb() { return wb; }, get sel() { return sel; }, get si() { return si; }, engine, setActive, setInput: (r, c, t) => { pushUndo(); setInput(si, r, c, t); changed(); },
    value: (ref) => { const t = FX.tokenize(ref)[0]; return engine.value(t.sheet ? engine.api.findSheet(t.sheet) : si, t.r1, t.c1); },
    text: (ref) => { const t = FX.tokenize(ref)[0]; const s = t.sheet ? engine.api.findSheet(t.sheet) : si; return SF.formatValue(engine.value(s, t.r1, t.c1), styleOf(getCell(wb.sheets[s], t.r1, t.c1)).nf).t; },
    box: (ref) => { const t = FX.tokenize(ref)[0]; const v = vp(); const g = gridWrap.getBoundingClientRect(); const rc = cellRect(t.r1, t.c1, v); return { x: g.left + rc.x * zoom, y: g.top + rc.y * zoom, w: rc.w * zoom, h: rc.h * zoom, vw: innerWidth }; },
    select: (ref) => { const t = FX.tokenize(ref)[0]; setActive(t.r1, t.c1); sel.er = t.r2; sel.ec = t.c2; selChanged(); },
    chartDialog, selectChart, chartData, addImage, setImgMode, imageItemsAtCell, cellImgAt: (r, c) => cellImgAt(S(), r, c), cfFor: (r, c) => cfFor(S(), r, c), dvAt: (r, c) => dvAt(S(), r, c), dvOptions, dvAllows, noteAt: (r, c) => noteAt(S(), r, c), parseSqref, cfDialog, dvDialog, noteDialog, openDvMenu, get selChart() { return selChart; }, buildXlsx, openFile, undo, redo, sortCmd, toggleFilter, insertRows, deleteRows, insertCols, deleteCols, doFill, toggleMerge, copySel, pasteInternal, pasteText, applyFilter, autoSum, loadDemo, setFreeze, switchSheet, addSheet, renameSheet, get edit() { return edit; }, get clip() { return clip; }, startEdit, commitEdit, editKey: (k) => editKey(k, editor),
  };
  init();
})();
