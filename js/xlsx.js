/* Amajing Sheet — baca & tulis .xlsx (dan CSV) tanpa library luar. */
(function (G) {
  'use strict';
  const SF = G.SheetFormat; const FX = G.SheetFormula;
  const { KEY, MAXC } = FX;

  // ================= ZIP =================
  const CRC_TABLE = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
  function crc32(b) { let c = 0xFFFFFFFF; for (let i = 0; i < b.length; i++) c = CRC_TABLE[(c ^ b[i]) & 0xFF] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }

  async function streamBytes(data, ctor) {
    const s = new Blob([data]).stream().pipeThrough(new ctor('deflate-raw'));
    return new Uint8Array(await new Response(s).arrayBuffer());
  }

  async function unzip(buf) {
    const u8 = new Uint8Array(buf); const dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
    let eocd = -1;
    for (let i = u8.length - 22; i >= Math.max(0, u8.length - 65557); i--) if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    if (eocd < 0) throw new Error('File ini bukan .xlsx yang valid (atau rusak).');
    const n = dv.getUint16(eocd + 10, true); let p = dv.getUint32(eocd + 16, true);
    const dec = new TextDecoder();
    const out = {};
    for (let k = 0; k < n; k++) {
      if (dv.getUint32(p, true) !== 0x02014b50) break;
      const method = dv.getUint16(p + 10, true); const csize = dv.getUint32(p + 20, true);
      const nl = dv.getUint16(p + 28, true); const xl = dv.getUint16(p + 30, true); const cl = dv.getUint16(p + 32, true);
      const lho = dv.getUint32(p + 42, true);
      const name = dec.decode(u8.subarray(p + 46, p + 46 + nl));
      p += 46 + nl + xl + cl;
      const start = lho + 30 + dv.getUint16(lho + 26, true) + dv.getUint16(lho + 28, true);
      out[name] = { method, data: u8.subarray(start, start + csize) };
    }
    return {
      has: (name) => !!out[name],
      names: () => Object.keys(out),
      async bytes(name) {
        const e = out[name]; if (!e) return null;
        if (e.method === 0) return e.data;
        if (e.method === 8) {
          if (typeof DecompressionStream === 'undefined') throw new Error('Browser ini belum bisa membuka .xlsx (perlu Chrome/Edge/Firefox/Safari versi baru).');
          return streamBytes(e.data, DecompressionStream);
        }
        throw new Error('Metode kompresi tidak didukung: ' + e.method);
      },
      async text(name) { const b = await this.bytes(name); return b ? new TextDecoder().decode(b) : null; },
    };
  }

  async function zip(files) {
    const enc = new TextEncoder();
    const canDeflate = typeof CompressionStream !== 'undefined';
    const d = new Date();
    const dosTime = (d.getHours() << 11) | (d.getMinutes() << 5) | (d.getSeconds() >> 1);
    const dosDate = ((d.getFullYear() - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate();
    const chunks = []; const central = []; let offset = 0;
    for (const [name, content] of files) {
      const nameB = enc.encode(name);
      const raw = typeof content === 'string' ? enc.encode(content) : content;
      const crc = crc32(raw);
      let data = raw; let method = 0;
      if (canDeflate && raw.length > 200) { data = await streamBytes(raw, CompressionStream); method = 8; }
      const lh = new DataView(new ArrayBuffer(30));
      lh.setUint32(0, 0x04034b50, true); lh.setUint16(4, 20, true); lh.setUint16(6, 0x0800, true); lh.setUint16(8, method, true);
      lh.setUint16(10, dosTime, true); lh.setUint16(12, dosDate, true); lh.setUint32(14, crc, true);
      lh.setUint32(18, data.length, true); lh.setUint32(22, raw.length, true); lh.setUint16(26, nameB.length, true); lh.setUint16(28, 0, true);
      chunks.push(new Uint8Array(lh.buffer), nameB, data);
      const ch = new DataView(new ArrayBuffer(46));
      ch.setUint32(0, 0x02014b50, true); ch.setUint16(4, 20, true); ch.setUint16(6, 20, true); ch.setUint16(8, 0x0800, true); ch.setUint16(10, method, true);
      ch.setUint16(12, dosTime, true); ch.setUint16(14, dosDate, true); ch.setUint32(16, crc, true);
      ch.setUint32(20, data.length, true); ch.setUint32(24, raw.length, true); ch.setUint16(28, nameB.length, true);
      ch.setUint32(42, offset, true);
      central.push(new Uint8Array(ch.buffer), nameB);
      offset += 30 + nameB.length + data.length;
    }
    const cdSize = central.reduce((a, c) => a + c.length, 0);
    const end = new DataView(new ArrayBuffer(22));
    end.setUint32(0, 0x06054b50, true); end.setUint16(8, files.length, true); end.setUint16(10, files.length, true);
    end.setUint32(12, cdSize, true); end.setUint32(16, offset, true);
    return new Blob([...chunks, ...central, new Uint8Array(end.buffer)], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }

  // ================= util XML =================
  const xmlParse = (s) => new DOMParser().parseFromString(s, 'application/xml');
  const kids = (el, name) => { const o = []; if (!el) return o; for (let n = el.firstElementChild; n; n = n.nextElementSibling) if (!name || n.localName === name) o.push(n); return o; };
  const kid = (el, name) => { if (!el) return null; for (let n = el.firstElementChild; n; n = n.nextElementSibling) if (n.localName === name) return n; return null; };
  const all = (el, name) => (el ? Array.from(el.getElementsByTagNameNS('*', name)) : []);
  const esc = (s) => String(s).replace(/[\x00-\x08\x0B\x0C\x0E-\x1F￾￿]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const attr = (el, n) => (el ? el.getAttribute(n) : null);

  function resolvePath(base, target) {
    if (target[0] === '/') return target.slice(1);
    const parts = base.split('/'); parts.pop();
    for (const seg of target.split('/')) { if (seg === '..') parts.pop(); else if (seg !== '.') parts.push(seg); }
    return parts.join('/');
  }
  async function rels(z, path) {
    const dir = path.split('/'); const file = dir.pop();
    const rp = (dir.length ? dir.join('/') + '/' : '') + '_rels/' + file + '.rels';
    const t = await z.text(rp); const m = {};
    if (!t) return m;
    for (const r of all(xmlParse(t), 'Relationship')) m[r.getAttribute('Id')] = { target: resolvePath(path, r.getAttribute('Target')), type: r.getAttribute('Type') || '' };
    return m;
  }

  // ================= warna =================
  const INDEXED = ['000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080', '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF', '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF', '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99', '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696', '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333'];
  const DEFAULT_THEME = ['FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '0563C1', '954F72'];
  function tint(hex, t) {
    if (!t) return hex;
    const n = parseInt(hex, 16); let r = (n >> 16) & 255; let g = (n >> 8) & 255; let b = n & 255;
    const f = (c) => Math.round(t < 0 ? c * (1 + t) : c + (255 - c) * t);
    r = f(r); g = f(g); b = f(b);
    return ((1 << 24) | (r << 16) | (g << 8) | b).toString(16).slice(1).toUpperCase();
  }
  function colorOf(el, theme) {
    if (!el) return null;
    if (el.getAttribute('auto') === '1') return null;
    let hex = null;
    const rgb = el.getAttribute('rgb');
    if (rgb) hex = rgb.length === 8 ? rgb.slice(2) : rgb;
    else if (el.hasAttribute('theme')) hex = theme[+el.getAttribute('theme')] || null;
    else if (el.hasAttribute('indexed')) { const i = +el.getAttribute('indexed'); hex = i < 64 ? INDEXED[i] : null; }
    if (!hex) return null;
    hex = tint(hex.toUpperCase(), +(el.getAttribute('tint') || 0));
    return '#' + hex;
  }

  const BUILTIN_FMT = {
    0: 'General', 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 9: '0%', 10: '0.00%', 11: '0.00E+00', 12: 'General', 13: 'General',
    14: 'dd/mm/yyyy', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy', 18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM', 20: 'hh:mm', 21: 'hh:mm:ss', 22: 'dd/mm/yyyy hh:mm',
    37: '#,##0 ;(#,##0)', 38: '#,##0 ;[Red](#,##0)', 39: '#,##0.00;(#,##0.00)', 40: '#,##0.00;[Red](#,##0.00)', 45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mm:ss.0', 48: '##0.0E+0', 49: '@',
  };
  for (let i = 27; i <= 36; i++) BUILTIN_FMT[i] = 'dd/mm/yyyy';
  for (let i = 50; i <= 58; i++) BUILTIN_FMT[i] = 'dd/mm/yyyy';

  // ================= BACA =================
  /** @returns {Promise<{sheets:[], styles:[], active:number}>} */
  async function readXlsx(buf, intern) {
    const z = await unzip(buf);
    let wbPath = 'xl/workbook.xml';
    const rootRels = await rels(z, '');
    for (const r of Object.values(rootRels)) if (/officeDocument$/.test(r.type)) wbPath = r.target;
    const wbXml = await z.text(wbPath);
    if (!wbXml) throw new Error('Isi workbook tidak ditemukan. Pastikan file berformat .xlsx (bukan .xls lama).');
    const wbDoc = xmlParse(wbXml);
    const wbRels = await rels(z, wbPath);
    const date1904 = all(wbDoc, 'workbookPr').some((e) => e.getAttribute('date1904') === '1' || e.getAttribute('date1904') === 'true');

    // tema
    let theme = DEFAULT_THEME.slice();
    const themeRel = Object.values(wbRels).find((r) => /theme$/.test(r.type));
    if (themeRel) {
      const tx = await z.text(themeRel.target);
      if (tx) {
        const cs = all(xmlParse(tx), 'clrScheme')[0];
        if (cs) {
          const get = (n) => { const e = kid(cs, n); if (!e) return null; const s = kid(e, 'srgbClr'); if (s) return s.getAttribute('val'); const y = kid(e, 'sysClr'); return y ? y.getAttribute('lastClr') : null; };
          const order = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
          theme = order.map((n, i) => get(n) || DEFAULT_THEME[i]);
        }
      }
    }

    // shared strings
    const sst = [];
    const sstRel = Object.values(wbRels).find((r) => /sharedStrings$/.test(r.type));
    const sstXml = sstRel ? await z.text(sstRel.target) : await z.text('xl/sharedStrings.xml');
    if (sstXml) {
      for (const si of all(xmlParse(sstXml), 'si')) {
        let s = '';
        for (const n of si.childNodes) {
          if (n.localName === 't') s += n.textContent;
          else if (n.localName === 'r') { const t = kid(n, 't'); if (t) s += t.textContent; }
        }
        sst.push(s);
      }
    }

    // gaya
    const xfStyle = []; const xfNf = []; let dxfs = [];
    const stRel = Object.values(wbRels).find((r) => /styles$/.test(r.type));
    const stXml = stRel ? await z.text(stRel.target) : await z.text('xl/styles.xml');
    if (stXml) {
      const sd = xmlParse(stXml);
      const numFmts = { ...BUILTIN_FMT };
      for (const f of all(sd, 'numFmt')) numFmts[+f.getAttribute('numFmtId')] = f.getAttribute('formatCode');
      const fontsEl = all(sd, 'fonts')[0];
      const fonts = kids(fontsEl, 'font').map((f) => {
        const o = {};
        const b = kid(f, 'b'); if (b && b.getAttribute('val') !== '0' && b.getAttribute('val') !== 'false') o.b = 1;
        const i = kid(f, 'i'); if (i && i.getAttribute('val') !== '0' && i.getAttribute('val') !== 'false') o.i = 1;
        const u = kid(f, 'u'); if (u && u.getAttribute('val') !== 'none') o.u = 1;
        const st = kid(f, 'strike'); if (st && st.getAttribute('val') !== '0') o.s = 1;
        const sz = kid(f, 'sz'); if (sz) o.fs = +sz.getAttribute('val');
        const col = colorOf(kid(f, 'color'), theme); if (col && col !== '#000000') o.fc = col;
        return o;
      });
      const baseFs = fonts[0] && fonts[0].fs ? fonts[0].fs : 11;
      const fills = kids(all(sd, 'fills')[0], 'fill').map((f) => {
        const p = kid(f, 'patternFill');
        if (!p || !p.getAttribute('patternType') || p.getAttribute('patternType') === 'none') return null;
        return colorOf(kid(p, 'fgColor'), theme) || (p.getAttribute('patternType') === 'solid' ? colorOf(kid(p, 'bgColor'), theme) : null);
      });
      const borders = kids(all(sd, 'borders')[0], 'border').map((b) => {
        const o = {};
        for (const [side, k] of [['left', 'l'], ['right', 'r'], ['top', 't'], ['bottom', 'b']]) {
          const e = kid(b, side);
          if (e && e.getAttribute('style') && e.getAttribute('style') !== 'none') o[k] = /medium|thick|double/.test(e.getAttribute('style')) ? 2 : 1;
        }
        return Object.keys(o).length ? o : null;
      });
      dxfs = kids(all(sd, 'dxfs')[0], 'dxf').map((d) => {
        const o = {}; const fo = kid(d, 'font');
        if (fo) { const b = kid(fo, 'b'); if (b && b.getAttribute('val') !== '0') o.b = 1; const c = colorOf(kid(fo, 'color'), theme); if (c) o.fc = c; }
        const p = kid(kid(d, 'fill'), 'patternFill'); if (p) { const c = colorOf(kid(p, 'bgColor'), theme) || colorOf(kid(p, 'fgColor'), theme); if (c) o.bg = c; }
        return o;
      });
      const xfs = kids(all(sd, 'cellXfs')[0], 'xf');
      xfs.forEach((x, idx) => {
        const st = {};
        const font = fonts[+(x.getAttribute('fontId') || 0)];
        if (font) { Object.assign(st, font); if (st.fs === baseFs || st.fs === 11) delete st.fs; }
        const fill = fills[+(x.getAttribute('fillId') || 0)]; if (fill) st.bg = fill;
        const bd = borders[+(x.getAttribute('borderId') || 0)]; if (bd) st.bd = bd;
        const nf = numFmts[+(x.getAttribute('numFmtId') || 0)]; if (nf && nf !== 'General') st.nf = nf;
        xfNf[idx] = nf;
        const al = kid(x, 'alignment');
        if (al) {
          const h = al.getAttribute('horizontal'); if (h === 'left' || h === 'center' || h === 'right') st.al = h; else if (h === 'centerContinuous') st.al = 'center';
          const v = al.getAttribute('vertical'); if (v === 'top' || v === 'center' || v === 'bottom') st.va = v === 'center' ? 'middle' : v;
          if (al.getAttribute('wrapText') === '1' || al.getAttribute('wrapText') === 'true') st.wrap = 1;
        }
        xfStyle[idx] = Object.keys(st).length ? intern(st) : 0;
      });
    }

    const sheets = [];
    let active = 0;
    const view = all(wbDoc, 'workbookView')[0];
    if (view && view.getAttribute('activeTab')) active = +view.getAttribute('activeTab');
    const sheetEls = all(wbDoc, 'sheet');
    for (const se of sheetEls) {
      const rid = se.getAttribute('r:id') || se.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
      const rel = wbRels[rid];
      const name = se.getAttribute('name');
      if (!rel || !/worksheet$/.test(rel.type)) continue; // lewati chartsheet
      const xml = await z.text(rel.target);
      if (!xml) continue;
      const sh = parseSheet(xml, name, sst, xfStyle, date1904, xfNf);
      sheets.push(sh);
      if (se.getAttribute('state') === 'hidden' || se.getAttribute('state') === 'veryHidden') sh.hidden = true;
      try { readRules(sh, dxfs, theme); } catch (e) { console.warn('Aturan tidak terbaca', e); } delete sh._doc;
      try { await readNotes(z, rel.target, sh); } catch (e) { console.warn('Catatan tidak terbaca', e); }
      try { await readDrawings(z, rel.target, sh, theme); } catch (e) { console.warn('Grafik tidak terbaca', e); sh.lost = (sh.lost || 0) + 1; }
    }
    if (!sheets.length) throw new Error('Tidak ada sheet yang bisa dibaca di file ini.');
    return { sheets, active: Math.min(active, sheets.length - 1) };
  }

  function parseSheet(xml, name, sst, xfStyle, date1904, xfNf) {
    const doc = xmlParse(xml);
    const sh = { name, cells: new Map(), colW: {}, rowH: {}, colHidden: {}, rowHidden: {}, merges: [], freeze: { r: 0, c: 0 } };
    const fmt = all(doc, 'sheetFormatPr')[0];
    if (fmt) {
      if (fmt.getAttribute('defaultColWidth')) sh.defW = Math.round(+fmt.getAttribute('defaultColWidth') * 7);
      else if (fmt.getAttribute('baseColWidth')) sh.defW = Math.round(+fmt.getAttribute('baseColWidth') * 7 + 8);
      if (fmt.getAttribute('defaultRowHeight')) sh.defH = Math.max(18, Math.round(+fmt.getAttribute('defaultRowHeight') * 4 / 3));
    }
    if (!sh.defW) sh.defW = 64 + 8;
    for (const col of all(doc, 'col')) {
      const min = +col.getAttribute('min') - 1; const max = Math.min(+col.getAttribute('max') - 1, min + 300, MAXC - 1);
      const w = col.getAttribute('width');
      for (let c = min; c <= max; c++) {
        if (w) sh.colW[c] = Math.max(8, Math.round(+w * 7 + 5) - 5);
        if (col.getAttribute('hidden') === '1' || col.getAttribute('hidden') === 'true') sh.colHidden[c] = 1;
      }
    }
    const pane = all(doc, 'pane')[0];
    if (pane && (pane.getAttribute('state') === 'frozen' || pane.getAttribute('state') === 'frozenSplit')) {
      sh.freeze = { r: Math.round(+(pane.getAttribute('ySplit') || 0)), c: Math.round(+(pane.getAttribute('xSplit') || 0)) };
    }
    const shared = {};
    const sheetData = all(doc, 'sheetData')[0];
    let rowIdx = -1;
    for (const row of kids(sheetData, 'row')) {
      rowIdx = row.getAttribute('r') ? +row.getAttribute('r') - 1 : rowIdx + 1;
      const r = rowIdx;
      if (row.getAttribute('ht') && (row.getAttribute('customHeight') === '1' || row.getAttribute('customHeight') === 'true')) sh.rowH[r] = Math.max(4, Math.round(+row.getAttribute('ht') * 4 / 3));
      if (row.getAttribute('hidden') === '1' || row.getAttribute('hidden') === 'true') sh.rowHidden[r] = 1;
      const rowS = row.getAttribute('customFormat') === '1' ? xfStyle[+(row.getAttribute('s') || 0)] || 0 : 0;
      let colIdx = -1;
      for (const c of kids(row, 'c')) {
        const ref = c.getAttribute('r');
        if (ref) { const m = ref.match(/^([A-Z]+)/i); colIdx = FX.colIndex(m[1]); } else colIdx++;
        const t = c.getAttribute('t'); const s = c.getAttribute('s');
        const st = s != null ? (xfStyle[+s] || 0) : rowS;
        const vEl = kid(c, 'v'); const fEl = kid(c, 'f');
        let v = null;
        const vt = vEl ? vEl.textContent : null;
        if (t === 's') v = vt != null ? (sst[+vt] ?? '') : null;
        else if (t === 'b') v = vt === '1' || vt === 'true';
        else if (t === 'e') v = vt ? (FX.E && Object.values(FX.E).find((e) => e.code === vt)) || new FX.FErr(vt) : null;
        else if (t === 'str') v = vt;
        else if (t === 'inlineStr') { const is = kid(c, 'is'); v = is ? all(is, 't').map((x) => x.textContent).join('') : ''; }
        else if (vt != null && vt !== '') v = +vt;
        if (typeof v === 'number' && date1904 && s != null && SF.isDateCode(xfNf[+s] || '')) v += 1462;
        let f = null;
        if (fEl) {
          const ft = fEl.getAttribute('t');
          const text = fEl.textContent;
          if (ft === 'shared') {
            const si = fEl.getAttribute('si');
            if (text) { shared[si] = { f: '=' + text, r, c: colIdx }; f = '=' + text; }
            else if (shared[si]) f = FX.shiftFormula(shared[si].f, r - shared[si].r, colIdx - shared[si].c);
          } else if (text) f = '=' + text;
          if (f) f = f.replace(/_xlfn\.|_xlws\./g, '');
        }
        if (v === null && !f && !st) continue;
        const cell = {};
        if (f) { cell.f = f; if (v !== null) cell.cv = v; }
        else if (v !== null) cell.v = isErrObj(v) ? v.code : v;
        if (st) cell.s = st;
        sh.cells.set(KEY(r, colIdx), cell);
      }
    }
    for (const m of all(doc, 'mergeCell')) {
      const ref = m.getAttribute('ref'); const mm = ref && ref.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/i);
      if (mm) sh.merges.push({ r1: +mm[2] - 1, c1: FX.colIndex(mm[1]), r2: +mm[4] - 1, c2: FX.colIndex(mm[3]) });
    }
    sh._doc = doc;
    return sh;
  }
  const isErrObj = (v) => v && typeof v === 'object' && v.code;

  // ================= format bersyarat, validasi, catatan: baca =================
  function sqrefRanges(s) {
    const out = [];
    for (const p of String(s || '').replace(/\$/g, '').trim().split(/\s+/)) {
      const m = /^([A-Z]{1,3})(\d+)(?::([A-Z]{1,3})(\d+))?$/i.exec(p); if (!m) continue;
      const r1 = +m[2] - 1; const c1 = FX.colIndex(m[1].toUpperCase()); const r2 = m[3] ? +m[4] - 1 : r1; const c2 = m[3] ? FX.colIndex(m[3].toUpperCase()) : c1;
      out.push({ r1: Math.min(r1, r2), c1: Math.min(c1, c2), r2: Math.max(r1, r2), c2: Math.max(c1, c2) });
    }
    return out;
  }
  const OPS = { greaterThan: 'gt', lessThan: 'lt', greaterThanOrEqual: 'ge', lessThanOrEqual: 'le', equal: 'eq', notEqual: 'ne', between: 'between', notBetween: 'notBetween' };
  const unq = (f) => { f = String(f || '').trim(); return /^".*"$/.test(f) ? f.slice(1, -1).replace(/""/g, '"') : f; };
  function readRules(sh, dxfs, theme) {
    const doc = sh._doc; if (!doc) return;
    const rules = [];
    for (const cf of all(doc, 'conditionalFormatting')) {
      if (cf.parentNode && cf.parentNode.localName !== 'worksheet') continue; // lewati versi x14
      const ranges = sqrefRanges(cf.getAttribute('sqref')); if (!ranges.length) continue;
      for (const r of kids(cf, 'cfRule')) {
        const t = r.getAttribute('type'); const pr = +(r.getAttribute('priority') || 999);
        const fmt = dxfs[+(r.getAttribute('dxfId') || -1)] || null; const fx = kids(r, 'formula').map((e) => e.textContent);
        let rule = null;
        if (t === 'cellIs' && OPS[r.getAttribute('operator')]) rule = { type: OPS[r.getAttribute('operator')], v1: unq(fx[0]), v2: unq(fx[1]) };
        else if (t === 'containsText' && r.getAttribute('text') != null) rule = { type: 'text', v1: r.getAttribute('text') };
        else if (t === 'duplicateValues') rule = { type: 'dup' };
        else if (t === 'uniqueValues') rule = { type: 'uniq' };
        else if (t === 'top10') rule = { type: r.getAttribute('bottom') === '1' ? 'bottom' : 'top', v1: r.getAttribute('rank') || '10', pct: r.getAttribute('percent') === '1' ? 1 : undefined };
        else if (t === 'aboveAverage') rule = { type: r.getAttribute('aboveAverage') === '0' ? 'below' : 'above' };
        else if (t === 'colorScale') { const cols = all(r, 'color').map((c) => colorOf(c, theme)).filter(Boolean); if (cols.length >= 2) rule = { type: 'scale', colors: cols.slice(0, 3) }; }
        else if (t === 'dataBar') { const c = colorOf(all(r, 'color')[0], theme); rule = { type: 'bar', color: c || '#638EC6' }; }
        if (!rule) continue;
        if (!/^(scale|bar)$/.test(rule.type)) { if (!fmt || !Object.keys(fmt).length) continue; rule.fmt = { ...fmt }; }
        rule.ranges = ranges; rule._p = pr; rules.push(rule);
      }
    }
    rules.sort((a, b) => a._p - b._p); rules.forEach((r) => { delete r._p; if (r.pct === undefined) delete r.pct; });
    if (rules.length) sh.cf = rules;
    const dv = [];
    for (const d of all(doc, 'dataValidation')) {
      if (d.getAttribute('type') !== 'list') continue;
      const ranges = sqrefRanges(d.getAttribute('sqref')); const f1 = (kid(d, 'formula1') || all(d, 'f')[0] || {}).textContent; if (!ranges.length || !f1) continue;
      const o = { ranges, strict: d.getAttribute('showErrorMessage') === '1' && d.getAttribute('errorStyle') !== 'warning' && d.getAttribute('errorStyle') !== 'information' };
      if (/^".*"$/.test(f1.trim())) o.list = unq(f1).split(',').map((x) => x.trim()).filter(Boolean); else o.src = f1.trim().replace(/^=/, '');
      dv.push(o);
    }
    if (dv.length) sh.dv = dv;
  }
  async function readNotes(z, sheetPath, sh) {
    const srels = await rels(z, sheetPath);
    const cr = Object.values(srels).find((r) => /\/comments$/.test(r.type)); if (!cr) return;
    const x = await z.text(cr.target); if (!x) return;
    const notes = {};
    for (const c of all(xmlParse(x), 'comment')) {
      const m = /^([A-Z]{1,3})(\d+)$/i.exec(c.getAttribute('ref') || ''); if (!m) continue;
      const tx = all(c, 't').map((t) => t.textContent).join('').replace(/\r\n?/g, '\n').trim(); if (!tx) continue;
      notes[KEY(+m[2] - 1, FX.colIndex(m[1].toUpperCase()))] = tx;
    }
    if (Object.keys(notes).length) sh.notes = notes;
  }

  // ================= GRAFIK: baca =================
  const EMU = 9525;
  const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const colPx = (sh, c) => (sh.colHidden && sh.colHidden[c] ? 0 : sh.colW && sh.colW[c] != null ? sh.colW[c] : sh.defW || 90);
  const rowPx = (sh, r) => (sh.rowHidden && sh.rowHidden[r] ? 0 : sh.rowH && sh.rowH[r] != null ? sh.rowH[r] : sh.defH || 21);
  function pxToCell(sh, x, axis) { // posisi absolut → {i, off}
    let i = 0; const f = axis === 'c' ? colPx : rowPx;
    while (i < 20000) { const w = f(sh, i); if (x < w || (w === 0 && x <= 0)) break; x -= w; i++; }
    return { i, off: Math.max(0, x) };
  }
  async function readDrawings(z, sheetPath, sh, theme) {
    const srels = await rels(z, sheetPath);
    for (const rel of Object.values(srels)) {
      if (!/\/drawing$/.test(rel.type)) continue;
      const dx = await z.text(rel.target); if (!dx) continue;
      const ddoc = xmlParse(dx); const drels = await rels(z, rel.target);
      const root = ddoc.documentElement;
      for (const an of kids(root)) {
        if (!/Anchor$/.test(an.localName)) continue;
        const gf = all(an, 'graphicFrame')[0]; const chEl = gf && all(gf, 'chart').find((e) => e.namespaceURI && /chart$/.test(e.namespaceURI));
        const picEl = !chEl && kid(an, 'pic');
        if (picEl) { try { const im = await readPic(z, an, picEl, drels, sh); if (im) (sh.charts || (sh.charts = [])).push(im); else sh.lost = (sh.lost || 0) + 1; } catch (e) { sh.lost = (sh.lost || 0) + 1; } continue; }
        if (!chEl) { if (kids(an).some((k) => /^(sp|grpSp|cxnSp|graphicFrame)$/.test(k.localName))) sh.lost = (sh.lost || 0) + 1; continue; }
        const rid = chEl.getAttributeNS(R_NS, 'id') || chEl.getAttribute('r:id'); const crel = drels[rid];
        if (!crel) continue;
        const cx = await z.text(crel.target); if (!cx) continue;
        const ch = parseChart(cx, theme); if (!ch) { sh.lost = (sh.lost || 0) + 1; continue; }
        const pt = (el) => ({ c: +(all(el, 'col')[0] || {}).textContent || 0, dx: Math.round(+((all(el, 'colOff')[0] || {}).textContent || 0) / EMU), r: +(all(el, 'row')[0] || {}).textContent || 0, dy: Math.round(+((all(el, 'rowOff')[0] || {}).textContent || 0) / EMU) });
        const ext = kid(an, 'ext') || all(an, 'ext').find((e) => e.parentNode && e.parentNode.localName === 'xfrm');
        let a; let w = 480; let h = 288;
        if (an.localName === 'absoluteAnchor') {
          const pos = kid(an, 'pos'); const x = Math.round(+attr(pos, 'x') / EMU); const y = Math.round(+attr(pos, 'y') / EMU);
          const cc = pxToCell(sh, x, 'c'); const rr = pxToCell(sh, y, 'r'); a = { c: cc.i, dx: cc.off, r: rr.i, dy: rr.off };
        } else a = pt(kid(an, 'from'));
        if (an.localName === 'twoCellAnchor') {
          const t = pt(kid(an, 'to'));
          w = t.dx - a.dx; for (let c = a.c; c < t.c; c++) w += colPx(sh, c);
          h = t.dy - a.dy; for (let r = a.r; r < t.r; r++) h += rowPx(sh, r);
        } else if (ext && attr(ext, 'cx')) { w = Math.round(+attr(ext, 'cx') / EMU); h = Math.round(+attr(ext, 'cy') / EMU); }
        ch.a = a; ch.w = Math.max(60, Math.round(w)); ch.h = Math.max(40, Math.round(h));
        (sh.charts || (sh.charts = [])).push(ch);
      }
    }
  }
  const MIME = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp', svg: 'image/svg+xml' };
  function b64(bytes) { let s = ''; for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000)); return btoa(s); }
  function anchorBox(an, sh) {
    const pt = (el) => ({ c: +(all(el, 'col')[0] || {}).textContent || 0, dx: Math.round(+((all(el, 'colOff')[0] || {}).textContent || 0) / EMU), r: +(all(el, 'row')[0] || {}).textContent || 0, dy: Math.round(+((all(el, 'rowOff')[0] || {}).textContent || 0) / EMU) });
    const ext = kid(an, 'ext') || all(an, 'ext').find((e) => e.parentNode && e.parentNode.localName === 'xfrm');
    let a; let w = 200; let h = 150;
    if (an.localName === 'absoluteAnchor') {
      const pos = kid(an, 'pos'); const x = Math.round(+attr(pos, 'x') / EMU); const y = Math.round(+attr(pos, 'y') / EMU);
      const cc = pxToCell(sh, x, 'c'); const rr = pxToCell(sh, y, 'r'); a = { c: cc.i, dx: cc.off, r: rr.i, dy: rr.off };
    } else a = pt(kid(an, 'from'));
    if (an.localName === 'twoCellAnchor') {
      const t = pt(kid(an, 'to'));
      w = t.dx - a.dx; for (let c = a.c; c < t.c; c++) w += colPx(sh, c);
      h = t.dy - a.dy; for (let r = a.r; r < t.r; r++) h += rowPx(sh, r);
    } else if (ext && attr(ext, 'cx')) { w = Math.round(+attr(ext, 'cx') / EMU); h = Math.round(+attr(ext, 'cy') / EMU); }
    return { a, w: Math.round(w), h: Math.round(h) };
  }
  async function readPic(z, an, pic, drels, sh) {
    const blip = all(pic, 'blip')[0]; if (!blip) return null;
    const rid = blip.getAttributeNS(R_NS, 'embed') || blip.getAttribute('r:embed'); const rel = drels[rid]; if (!rel) return null;
    const bytes = await z.bytes(rel.target); if (!bytes) return null;
    const ext = (rel.target.split('.').pop() || '').toLowerCase(); const mime = MIME[ext]; if (!mime) return null;
    const nv = all(pic, 'cNvPr')[0]; const descr = nv ? nv.getAttribute('descr') || '' : ''; const name = nv ? nv.getAttribute('name') || 'Gambar' : 'Gambar';
    const mode = /^amj:cell/.test(descr) ? 'cell' : /^amj:under/.test(descr) ? 'under' : 'over';
    const b = anchorBox(an, sh);
    const o = { kind: 'img', name, src: 'data:' + mime + ';base64,' + b64(bytes), mode, a: b.a, w: Math.max(8, b.w), h: Math.max(8, b.h) };
    const m = /amj:\w+;(\d+)x(\d+)/.exec(descr); if (m) { o.fw = +m[1]; o.fh = +m[2]; }
    if (mode === 'cell') o.a = { r: b.a.r, c: b.a.c, dx: 0, dy: 0 };
    return o;
  }
  function fillColor(spPr, theme) {
    if (!spPr) return null;
    let fill = kid(spPr, 'solidFill');
    if (!fill) { const ln = kid(spPr, 'ln'); fill = ln && kid(ln, 'solidFill'); }
    if (!fill) return null;
    const s = kid(fill, 'srgbClr'); if (s) return '#' + s.getAttribute('val').toUpperCase();
    const sc = kid(fill, 'schemeClr');
    if (sc) { const m = /^accent(\d)$/.exec(sc.getAttribute('val')); if (m) return '#' + theme[3 + +m[1]]; }
    return null;
  }
  function cacheOf(el) {
    if (!el) return null;
    const c = all(el, 'strCache')[0] || all(el, 'numCache')[0] || all(el, 'strLit')[0] || all(el, 'numLit')[0];
    if (!c) return null;
    const n = +((kid(c, 'ptCount') || {}).getAttribute ? kid(c, 'ptCount').getAttribute('val') : 0) || 0;
    const out = new Array(n).fill(null);
    for (const p of kids(c, 'pt')) { const i = +p.getAttribute('idx'); const v = (kid(p, 'v') || {}).textContent; out[i] = v; }
    return out;
  }
  const refOf = (el) => { const f = el && all(el, 'f')[0]; const t = f ? f.textContent.trim() : ''; return t && !/^\(/.test(t) ? t.replace(/^=/, '') : null; };
  function parseChart(xml, theme) {
    const doc = xmlParse(xml);
    const plot = all(doc, 'plotArea')[0]; if (!plot) return null;
    const groups = kids(plot).filter((e) => /Chart$/.test(e.localName));
    if (!groups.length) return null;
    const g0 = groups[0]; const ln = g0.localName;
    const val = (el, n) => { const e = kid(el, n); return e ? e.getAttribute('val') : null; };
    const grp = val(g0, 'grouping') || '';
    let type = 'col';
    if (/^bar(3D)?Chart$/.test(ln)) type = (val(g0, 'barDir') === 'bar' ? 'bar' : 'col') + (/stacked/i.test(grp) ? 'Stack' : '');
    else if (/^(line|line3D|stock|radar)Chart$/.test(ln)) type = 'line';
    else if (/^area(3D)?Chart$/.test(ln)) type = 'area';
    else if (/^(pie|pie3D|ofPie)Chart$/.test(ln)) type = 'pie';
    else if (ln === 'doughnutChart') type = 'donut';
    else if (/^(scatter|bubble)Chart$/.test(ln)) type = 'scatter';
    const series = []; let ptColors = null; const colors = [];
    for (const g of groups) {
      for (const s of kids(g, 'ser')) {
        const o = {};
        const tx = kid(s, 'tx');
        if (tx) { const r = refOf(tx); if (r) o.tx = r; const cv = cacheOf(tx); if (cv && cv[0] != null) o.txt = cv[0]; else { const v = kid(tx, 'v'); if (v) o.txt = v.textContent; } }
        const cat = kid(s, 'cat') || kid(s, 'xVal'); const vl = kid(s, 'val') || kid(s, 'yVal');
        if (cat) { o.cat = refOf(cat); o.catLit = cacheOf(cat); o.catNum = !!(all(cat, 'numRef')[0] || all(cat, 'numLit')[0]); }
        if (vl) { o.val = refOf(vl); o.valLit = cacheOf(vl); }
        if (!o.val && !o.valLit) continue;
        colors.push(fillColor(kid(s, 'spPr'), theme) || (kid(s, 'marker') && fillColor(kid(kid(s, 'marker'), 'spPr'), theme)) || null);
        if (type === 'pie' || type === 'donut') {
          const dp = kids(s, 'dPt'); if (dp.length) { ptColors = []; for (const p of dp) ptColors[+val(p, 'idx')] = fillColor(kid(p, 'spPr'), theme); }
        }
        series.push(o);
      }
    }
    if (!series.length) return null;
    const chartEl = all(doc, 'chart').find((e) => e.parentNode && e.parentNode.localName === 'chartSpace');
    let title = '';
    const tEl = chartEl && kid(chartEl, 'title');
    if (tEl) { title = all(tEl, 't').map((x) => x.textContent).join('').trim(); if (!title) { const r = refOf(tEl); if (!r && series.length === 1) title = series[0].txt || ''; } }
    const legEl = chartEl && kid(chartEl, 'legend');
    let legend = 'none';
    if (legEl) { const p = val(legEl, 'legendPos') || 'r'; legend = p === 'b' ? 'b' : p === 't' ? 't' : 'r'; }
    const labels = all(plot, 'dLbls').some((d) => { const sv = kid(d, 'showVal'); return sv && (sv.getAttribute('val') === '1' || sv.getAttribute('val') === 'true'); });
    return { type, title, legend, labels, series, colors: colors.some(Boolean) ? colors : null, ptColors };
  }

  // ================= TULIS =================
  const BUILTIN_REV = { General: 0, '0': 1, '0.00': 2, '#,##0': 3, '#,##0.00': 4, '0%': 9, '0.00%': 10, '0.00E+00': 11, 'h:mm AM/PM': 18, 'h:mm:ss AM/PM': 19, '@': 49 };
  const hexArgb = (h) => 'FF' + h.replace('#', '').toUpperCase().padStart(6, '0').slice(0, 6);

  /**
   * wb: { sheets:[{name, cells:Map, colW, rowH, colHidden, rowHidden, merges, freeze, defW, filter}], styles:[], active }
   * valueOf(si, r, c) → nilai terhitung (untuk cache hasil rumus)
   */
  async function writeXlsx(wb, valueOf, opt) {
    opt = opt || {};
    const drawings = []; let chartNo = 0; let mediaNo = 0; const mediaExt = new Set();
    const sRels = wb.sheets.map(() => []); const dxfs = []; let noteNo = 0; const noteFiles = [];
    const styles = wb.styles;
    const fonts = ['<font><sz val="11"/><name val="Calibri"/><family val="2"/></font>']; const fontIdx = new Map([[fonts[0], 0]]);
    const fills = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>']; const fillIdx = new Map();
    const borders = ['<border><left/><right/><top/><bottom/><diagonal/></border>']; const borderIdx = new Map([[borders[0], 0]]);
    const numFmts = []; const nfIdx = new Map();
    const xfs = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>']; const xfIdx = new Map();
    const styleToXf = new Map();
    function xfFor(sid) {
      if (!sid) return 0;
      if (styleToXf.has(sid)) return styleToXf.get(sid);
      const st = styles[sid] || {};
      let font = '<font>' + (st.b ? '<b/>' : '') + (st.i ? '<i/>' : '') + (st.s ? '<strike/>' : '') + (st.u ? '<u/>' : '') + '<sz val="' + (st.fs || 11) + '"/>' + (st.fc ? '<color rgb="' + hexArgb(st.fc) + '"/>' : '') + '<name val="Calibri"/><family val="2"/></font>';
      if (!fontIdx.has(font)) { fontIdx.set(font, fonts.length); fonts.push(font); }
      let fillId = 0;
      if (st.bg) { const fx = '<fill><patternFill patternType="solid"><fgColor rgb="' + hexArgb(st.bg) + '"/><bgColor indexed="64"/></patternFill></fill>'; if (!fillIdx.has(fx)) { fillIdx.set(fx, fills.length); fills.push(fx); } fillId = fillIdx.get(fx); }
      let borderId = 0;
      if (st.bd) {
        const side = (n, k) => (st.bd[k] ? '<' + n + ' style="' + (st.bd[k] === 2 ? 'medium' : 'thin') + '"><color indexed="64"/></' + n + '>' : '<' + n + '/>');
        const bx = '<border>' + side('left', 'l') + side('right', 'r') + side('top', 't') + side('bottom', 'b') + '<diagonal/></border>';
        if (!borderIdx.has(bx)) { borderIdx.set(bx, borders.length); borders.push(bx); } borderId = borderIdx.get(bx);
      }
      let numFmtId = 0;
      if (st.nf && st.nf !== 'General') {
        if (BUILTIN_REV[st.nf] != null) numFmtId = BUILTIN_REV[st.nf];
        else { if (!nfIdx.has(st.nf)) { nfIdx.set(st.nf, 164 + numFmts.length); numFmts.push(st.nf); } numFmtId = nfIdx.get(st.nf); }
      }
      const alignAttrs = (st.al ? ' horizontal="' + st.al + '"' : '') + (st.va ? ' vertical="' + (st.va === 'middle' ? 'center' : st.va) + '"' : '') + (st.wrap ? ' wrapText="1"' : '');
      const xf = '<xf numFmtId="' + numFmtId + '" fontId="' + fontIdx.get(font) + '" fillId="' + fillId + '" borderId="' + borderId + '" xfId="0"' +
        (numFmtId ? ' applyNumberFormat="1"' : '') + (fontIdx.get(font) ? ' applyFont="1"' : '') + (fillId ? ' applyFill="1"' : '') + (borderId ? ' applyBorder="1"' : '') +
        (alignAttrs ? ' applyAlignment="1"><alignment' + alignAttrs + '/></xf>' : '/>');
      if (!xfIdx.has(xf)) { xfIdx.set(xf, xfs.length); xfs.push(xf); }
      const id = xfIdx.get(xf); styleToXf.set(sid, id); return id;
    }

    const sst = []; const sstIdx = new Map();
    const strId = (s) => { if (!sstIdx.has(s)) { sstIdx.set(s, sst.length); sst.push(s); } return sstIdx.get(s); };

    const files = [];
    const sheetXml = [];
    wb.sheets.forEach((sh, si) => {
      const rows = new Map();
      for (const [k, cell] of sh.cells) { const r = Math.floor(k / MAXC); const c = k - r * MAXC; if (!rows.has(r)) rows.set(r, []); rows.get(r).push([c, cell]); }
      for (const r of Object.keys(sh.rowH || {})) if (!rows.has(+r)) rows.set(+r, []);
      for (const r of Object.keys(sh.rowHidden || {})) if (!rows.has(+r)) rows.set(+r, []);
      const rowKeys = [...rows.keys()].sort((a, b) => a - b);
      let maxR = 0; let maxC = 0;
      let x = '';
      for (const r of rowKeys) {
        const cells = rows.get(r).sort((a, b) => a[0] - b[0]);
        const ht = sh.rowH && sh.rowH[r]; const hid = sh.rowHidden && sh.rowHidden[r];
        x += '<row r="' + (r + 1) + '"' + (ht ? ' ht="' + (ht * 0.75).toFixed(2) + '" customHeight="1"' : '') + (hid ? ' hidden="1"' : '') + '>';
        for (const [c, cell] of cells) {
          maxR = Math.max(maxR, r); maxC = Math.max(maxC, c);
          const ref = FX.addr(r, c); const s = xfFor(cell.s); const sa = s ? ' s="' + s + '"' : '';
          if (cell.f) {
            let ok = true; try { FX.parse(cell.f.slice(1)); } catch (e) { ok = false; }
            if (ok) {
              const v = valueOf(si, r, c);
              let tv = '';
              if (typeof v === 'number' && isFinite(v)) tv = '<v>' + v + '</v>';
              else if (typeof v === 'string') tv = '<v>' + esc(v) + '</v>';
              else if (typeof v === 'boolean') tv = '<v>' + (v ? 1 : 0) + '</v>';
              else if (isErrObj(v) && /^#(DIV\/0!|N\/A|VALUE!|REF!|NAME\?|NUM!|NULL!)$/.test(v.code)) tv = '<v>' + esc(v.code) + '</v>';
              const t = typeof v === 'string' ? ' t="str"' : typeof v === 'boolean' ? ' t="b"' : isErrObj(v) && tv ? ' t="e"' : '';
              x += '<c r="' + ref + '"' + sa + t + '><f>' + esc(FX.normalizeFormula(cell.f).slice(1)) + '</f>' + tv + '</c>';
              continue;
            }
            x += '<c r="' + ref + '"' + sa + ' t="s"><v>' + strId(cell.f) + '</v></c>';
            continue;
          }
          const v = cell.v;
          if (v === null || v === undefined || v === '') x += '<c r="' + ref + '"' + sa + '/>';
          else if (typeof v === 'number') x += '<c r="' + ref + '"' + sa + '><v>' + v + '</v></c>';
          else if (typeof v === 'boolean') x += '<c r="' + ref + '"' + sa + ' t="b"><v>' + (v ? 1 : 0) + '</v></c>';
          else x += '<c r="' + ref + '"' + sa + ' t="s"><v>' + strId(String(v)) + '</v></c>';
        }
        x += '</row>';
      }
      // kolom
      let cols = '';
      const colKeys = [...new Set([...Object.keys(sh.colW || {}), ...Object.keys(sh.colHidden || {})].map(Number))].sort((a, b) => a - b);
      for (const c of colKeys) {
        const w = (sh.colW && sh.colW[c] != null ? sh.colW[c] : (sh.defW || 90));
        cols += '<col min="' + (c + 1) + '" max="' + (c + 1) + '" width="' + Math.max(0.5, (w / 7)).toFixed(2) + '" customWidth="1"' + (sh.colHidden && sh.colHidden[c] ? ' hidden="1"' : '') + '/>';
      }
      const fz = sh.freeze || { r: 0, c: 0 };
      let pane = '';
      if (fz.r || fz.c) {
        const ap = fz.r && fz.c ? 'bottomRight' : fz.r ? 'bottomLeft' : 'topRight';
        pane = '<pane' + (fz.c ? ' xSplit="' + fz.c + '"' : '') + (fz.r ? ' ySplit="' + fz.r + '"' : '') + ' topLeftCell="' + FX.addr(fz.r, fz.c) + '" activePane="' + ap + '" state="frozen"/><selection pane="' + ap + '"/>';
      }
      const defW = sh.defW || 90;
      let out = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">';
      out += '<dimension ref="' + (rowKeys.length ? 'A1:' + FX.addr(maxR, maxC) : 'A1') + '"/>';
      out += '<sheetViews><sheetView workbookViewId="0"' + (si === wb.active ? ' tabSelected="1"' : '') + '>' + pane + '</sheetView></sheetViews>';
      const defH = sh.defH || 21; out += '<sheetFormatPr defaultRowHeight="' + +(defH * 0.75).toFixed(2) + '"' + (defH !== 20 ? ' customHeight="1"' : '') + ' defaultColWidth="' + (defW / 7).toFixed(2) + '"/>';
      if (cols) out += '<cols>' + cols + '</cols>';
      out += '<sheetData>' + x + '</sheetData>';
      if (sh.filter) out += '<autoFilter ref="' + FX.rangeAddr(sh.filter.r, sh.filter.c1, Math.max(sh.filter.r, sh.filter.r2 || maxR), sh.filter.c2) + '"/>';
      if (sh.merges && sh.merges.length) out += '<mergeCells count="' + sh.merges.length + '">' + sh.merges.map((m) => '<mergeCell ref="' + FX.rangeAddr(m.r1, m.c1, m.r2, m.c2) + '"/>').join('') + '</mergeCells>';
      const sq = (ranges) => ranges.map((g) => FX.rangeAddr(Math.min(g.r1, 1048575), Math.min(g.c1, 16383), Math.min(g.r2, 1048575), Math.min(g.c2, 16383))).join(' ');
      (sh.cf || []).forEach((rule, i) => {
        if (!rule.ranges || !rule.ranges.length) return;
        const pr = ' priority="' + (i + 1) + '"'; let body = '';
        const dx = () => { const f = rule.fmt || {}; dxfs.push('<dxf>' + (f.b || f.fc ? '<font>' + (f.b ? '<b/>' : '') + (f.fc ? '<color rgb="FF' + f.fc.replace('#', '').toUpperCase() + '"/>' : '') + '</font>' : '') + (f.bg ? '<fill><patternFill patternType="solid"><bgColor rgb="FF' + f.bg.replace('#', '').toUpperCase() + '"/></patternFill></fill>' : '') + '</dxf>'); return ' dxfId="' + (dxfs.length - 1) + '"'; };
        const fv = (v) => { const s2 = String(v == null ? '' : v).trim(); return '<formula>' + esc(s2 !== '' && !isNaN(+s2.replace(',', '.')) ? String(+s2.replace(',', '.')) : '"' + s2.replace(/"/g, '""') + '"') + '</formula>'; };
        const rgb = (c) => '<color rgb="FF' + String(c).replace('#', '').toUpperCase() + '"/>';
        const t = rule.type; const OP = { gt: 'greaterThan', lt: 'lessThan', ge: 'greaterThanOrEqual', le: 'lessThanOrEqual', eq: 'equal', ne: 'notEqual', between: 'between', notBetween: 'notBetween' };
        if (OP[t]) body = '<cfRule type="cellIs"' + dx() + pr + ' operator="' + OP[t] + '">' + fv(rule.v1) + (t === 'between' || t === 'notBetween' ? fv(rule.v2) : '') + '</cfRule>';
        else if (t === 'text') { const g = rule.ranges[0]; body = '<cfRule type="containsText"' + dx() + pr + ' operator="containsText" text="' + esc(rule.v1) + '"><formula>' + esc('NOT(ISERROR(SEARCH("' + String(rule.v1).replace(/"/g, '""') + '",' + FX.addr(g.r1, g.c1) + ')))') + '</formula></cfRule>'; }
        else if (t === 'dup' || t === 'uniq') body = '<cfRule type="' + (t === 'dup' ? 'duplicateValues' : 'uniqueValues') + '"' + dx() + pr + '/>';
        else if (t === 'top' || t === 'bottom') body = '<cfRule type="top10"' + dx() + pr + ' rank="' + (parseInt(rule.v1, 10) || 10) + '"' + (rule.pct ? ' percent="1"' : '') + (t === 'bottom' ? ' bottom="1"' : '') + '/>';
        else if (t === 'above' || t === 'below') body = '<cfRule type="aboveAverage"' + dx() + pr + (t === 'below' ? ' aboveAverage="0"' : '') + '/>';
        else if (t === 'scale') { const cs = rule.colors || []; body = '<cfRule type="colorScale"' + pr + '><colorScale><cfvo type="min"/>' + (cs.length >= 3 ? '<cfvo type="percentile" val="50"/>' : '') + '<cfvo type="max"/>' + cs.map(rgb).join('') + '</colorScale></cfRule>'; }
        else if (t === 'bar') body = '<cfRule type="dataBar"' + pr + '><dataBar><cfvo type="min"/><cfvo type="max"/>' + rgb(rule.color || '#638EC6') + '</dataBar></cfRule>';
        if (body) out += '<conditionalFormatting sqref="' + sq(rule.ranges) + '">' + body + '</conditionalFormatting>';
      });
      const dvs = (sh.dv || []).filter((d) => d.ranges && d.ranges.length && (d.src || (d.list && d.list.length)));
      if (dvs.length) {
        out += '<dataValidations count="' + dvs.length + '">' + dvs.map((d) => {
          let f1 = d.src ? d.src : '"' + d.list.map((x) => String(x).replace(/\s*,\s*/g, ' ').replace(/"/g, '""')).join(',').slice(0, 255) + '"';
          return '<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="' + (d.strict === false ? '0' : '1') + '" sqref="' + sq(d.ranges) + '"><formula1>' + esc(f1) + '</formula1></dataValidation>';
        }).join('') + '</dataValidations>';
      }
      out += '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>';
      const chs = (sh.charts || []).filter((ch) => ch && ch.a);
      if (chs.length) {
        const dn = drawings.length + 1; const items = [];
        chs.forEach((ch) => {
          if (ch.kind === 'img') {
            const m = /^data:image\/([a-z+]+);base64,(.*)$/i.exec(ch.src || ''); if (!m) return;
            let ext = m[1].toLowerCase().replace('jpeg', 'jpg').replace('svg+xml', 'svg'); if (!/^(png|jpg|gif|bmp)$/.test(ext)) return;
            const bin = atob(m[2]); const bytes = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
            mediaNo++; mediaExt.add(ext);
            items.push({ pic: true, media: 'image' + mediaNo + '.' + ext, bytes, anchor: picAnchorXml(sh, ch, items.length + 1, mediaNo) });
          } else if (opt.chartData) { chartNo++; items.push({ no: chartNo, xml: chartXml(ch, opt.chartData(si, ch)), anchor: anchorXml(sh, ch, items.length + 1, chartNo) }); }
        });
        if (items.length) { drawings.push({ si, dn, items }); const rid = 'rId' + (sRels[si].length + 1); sRels[si].push('<Relationship Id="' + rid + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing' + dn + '.xml"/>'); out += '<drawing r:id="' + rid + '"/>'; }
      }
      const nks = Object.keys(sh.notes || {}).filter((k) => sh.notes[k]);
      if (nks.length) {
        noteNo++; const nn = noteNo; const r1 = 'rId' + (sRels[si].length + 1); const r2 = 'rId' + (sRels[si].length + 2);
        sRels[si].push('<Relationship Id="' + r1 + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing' + nn + '.vml"/>', '<Relationship Id="' + r2 + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments' + nn + '.xml"/>');
        out += '<legacyDrawing r:id="' + r1 + '"/>';
        const list = nks.map((k) => { const r = Math.floor(+k / MAXC); return { r, c: +k - r * MAXC, t: sh.notes[k] }; }).sort((a, b) => a.r - b.r || a.c - b.c);
        noteFiles.push(['xl/comments' + nn + '.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>Amajing Sheet</author></authors><commentList>' + list.map((n) => '<comment ref="' + FX.addr(n.r, n.c) + '" authorId="0"><text><t xml:space="preserve">' + esc(n.t) + '</t></text></comment>').join('') + '</commentList></comments>']);
        noteFiles.push(['xl/drawings/vmlDrawing' + nn + '.vml', '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="' + nn + '"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>' +
          list.map((n, j) => '<v:shape id="_x0000_s' + (nn * 1024 + j + 1) + '" type="#_x0000_t202" style="position:absolute;margin-left:80pt;margin-top:2pt;width:108pt;height:60pt;z-index:' + (j + 1) + ';visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto"><v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>' + [n.c + 1, 15, Math.max(0, n.r - 1), 10, n.c + 3, 15, n.r + 3, 4].join(', ') + '</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>' + n.r + '</x:Row><x:Column>' + n.c + '</x:Column></x:ClientData></v:shape>').join('') + '</xml>']);
      }
      out += '</worksheet>';
      sheetXml.push(out);
    });

    const n = wb.sheets.length;
    const ct = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' + (noteNo ? '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>' : '') + [...mediaExt].map((e) => '<Default Extension="' + e + '" ContentType="' + ({ png: 'image/png', jpg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp' })[e] + '"/>').join('') +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      wb.sheets.map((_, i) => '<Override PartName="/xl/worksheets/sheet' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>').join('') +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>' +
      drawings.map((d) => '<Override PartName="/xl/drawings/drawing' + d.dn + '.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>' + d.items.filter((it) => !it.pic).map((it) => '<Override PartName="/xl/charts/chart' + it.no + '.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>').join('')).join('') +
      noteFiles.filter((x) => /comments\d+\.xml$/.test(x[0])).map((x) => '<Override PartName="/' + x[0] + '" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>').join('') +
      '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>';
    files.push(['[Content_Types].xml', ct]);
    files.push(['_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>']);
    files.push(['docProps/app.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Amajing Sheet</Application></Properties>']);
    const wbx = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView activeTab="' + (wb.active || 0) + '"/></bookViews><sheets>' +
      wb.sheets.map((s, i) => '<sheet name="' + esc(s.name) + '" sheetId="' + (i + 1) + '"' + (s.hidden ? ' state="hidden"' : '') + ' r:id="rId' + (i + 1) + '"/>').join('') +
      '</sheets>' + (wb.sheets.some((s) => s.filter) ? '<definedNames>' + wb.sheets.map((s, i) => (s.filter ? '<definedName name="_xlnm._FilterDatabase" localSheetId="' + i + '" hidden="1">' + esc(FX.quoteSheet(s.name)) + '!' + FX.rangeAddr(s.filter.r, s.filter.c1, Math.max(s.filter.r, s.filter.r2 || s.filter.r), s.filter.c2).replace(/([A-Z]+)(\d+)/g, '$$$1$$$2') + '</definedName>' : '')).join('') + '</definedNames>' : '') +
      '<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>';
    files.push(['xl/workbook.xml', wbx]);
    files.push(['xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      wb.sheets.map((_, i) => '<Relationship Id="rId' + (i + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + (i + 1) + '.xml"/>').join('') +
      '<Relationship Id="rId' + (n + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '<Relationship Id="rId' + (n + 2) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>']);
    sheetXml.forEach((x, i) => files.push(['xl/worksheets/sheet' + (i + 1) + '.xml', x]));
    const RELS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">';
    sRels.forEach((rl, i) => { if (rl.length) files.push(['xl/worksheets/_rels/sheet' + (i + 1) + '.xml.rels', RELS + rl.join('') + '</Relationships>']); });
    for (const nf of noteFiles) files.push(nf);
    for (const d of drawings) {
      files.push(['xl/drawings/drawing' + d.dn + '.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' + d.items.map((it) => it.anchor).join('') + '</xdr:wsDr>']);
      files.push(['xl/drawings/_rels/drawing' + d.dn + '.xml.rels', RELS + d.items.map((it, j) => (it.pic ? '<Relationship Id="rId' + (j + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/' + it.media + '"/>' : '<Relationship Id="rId' + (j + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart' + it.no + '.xml"/>')).join('') + '</Relationships>']);
      for (const it of d.items) files.push(it.pic ? ['xl/media/' + it.media, it.bytes] : ['xl/charts/chart' + it.no + '.xml', it.xml]);
    }
    const stylesXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      (numFmts.length ? '<numFmts count="' + numFmts.length + '">' + numFmts.map((f, i) => '<numFmt numFmtId="' + (164 + i) + '" formatCode="' + esc(f) + '"/>').join('') + '</numFmts>' : '') +
      '<fonts count="' + fonts.length + '">' + fonts.join('') + '</fonts>' +
      '<fills count="' + fills.length + '">' + fills.join('') + '</fills>' +
      '<borders count="' + borders.length + '">' + borders.join('') + '</borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="' + xfs.length + '">' + xfs.join('') + '</cellXfs>' +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' + (dxfs.length ? '<dxfs count="' + dxfs.length + '">' + dxfs.join('') + '</dxfs>' : '') + '</styleSheet>';
    files.push(['xl/styles.xml', stylesXml]);
    files.push(['xl/sharedStrings.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="' + sst.length + '" uniqueCount="' + sst.length + '">' +
      sst.map((s) => '<si><t' + (/^\s|\s$|\n/.test(s) ? ' xml:space="preserve"' : '') + '>' + esc(s) + '</t></si>').join('') + '</sst>']);
    return zip(files);
  }

  // ================= GRAFIK: tulis =================
  function picAnchorXml(sh, o, id, no) {
    let a = o.a; let w = o.w; let h = o.h; let editAs = 'oneCell';
    if (o.mode === 'cell') {
      // muat di sel (atau sel gabungan), ikuti sisi terbesar
      const mg = (sh.merges || []).find((m) => m.r1 === a.r && m.c1 === a.c);
      let cw = 0; for (let c = a.c; c <= (mg ? mg.c2 : a.c); c++) cw += colPx(sh, c);
      let rh = 0; for (let r = a.r; r <= (mg ? mg.r2 : a.r); r++) rh += rowPx(sh, r);
      const nw = o.nw || o.w || 1; const nh = o.nh || o.h || 1; const k = Math.min(Math.max(1, cw - 4) / nw, Math.max(1, rh - 4) / nh);
      w = Math.max(1, Math.round(nw * k)); h = Math.max(1, Math.round(nh * k));
      a = { r: a.r, c: a.c, dx: Math.round((cw - w) / 2), dy: Math.round((rh - h) / 2) }; editAs = 'twoCell';
    }
    const ft = fromTo(sh, a, w, h);
    const descr = o.mode === 'cell' ? 'amj:cell' + (o.fw ? ';' + o.fw + 'x' + o.fh : '') : o.mode === 'under' ? 'amj:under' : '';
    return '<xdr:twoCellAnchor editAs="' + editAs + '">' + ft +
      '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="' + (id + 1) + '" name="' + esc(String(o.name || 'Gambar ' + no).slice(0, 60)) + '"' + (descr ? ' descr="' + descr + '"' : '') + '/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>' +
      '<xdr:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rId' + id + '">' + (o.mode === 'under' ? '<a:alphaModFix amt="50000"/>' : '') + '</a:blip><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>' +
      '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + Math.round(w * EMU) + '" cy="' + Math.round(h * EMU) + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>';
  }
  function fromTo(sh, a, w, h) {
    let x = a.dx + w; let c = a.c; while (c < 16000 && x >= colPx(sh, c) && colPx(sh, c) > 0) { x -= colPx(sh, c); c++; }
    let y = a.dy + h; let r = a.r; while (r < 1048000 && y >= rowPx(sh, r) && rowPx(sh, r) > 0) { y -= rowPx(sh, r); r++; }
    const pt = (tag, cc, dx, rr, dy) => '<xdr:' + tag + '><xdr:col>' + cc + '</xdr:col><xdr:colOff>' + Math.round(dx * EMU) + '</xdr:colOff><xdr:row>' + rr + '</xdr:row><xdr:rowOff>' + Math.round(dy * EMU) + '</xdr:rowOff></xdr:' + tag + '>';
    return pt('from', a.c, a.dx, a.r, a.dy) + pt('to', c, x, r, y);
  }
  function anchorXml(sh, ch, id, no) {
    const a = ch.a; let x = a.dx + ch.w; let c = a.c; while (c < 16000 && x >= colPx(sh, c) && colPx(sh, c) > 0) { x -= colPx(sh, c); c++; }
    let y = a.dy + ch.h; let r = a.r; while (r < 1048000 && y >= rowPx(sh, r) && rowPx(sh, r) > 0) { y -= rowPx(sh, r); r++; }
    const pt = (tag, cc, dx, rr, dy) => '<xdr:' + tag + '><xdr:col>' + cc + '</xdr:col><xdr:colOff>' + Math.round(dx * EMU) + '</xdr:colOff><xdr:row>' + rr + '</xdr:row><xdr:rowOff>' + Math.round(dy * EMU) + '</xdr:rowOff></xdr:' + tag + '>';
    return '<xdr:twoCellAnchor editAs="oneCell">' + pt('from', a.c, a.dx, a.r, a.dy) + pt('to', c, x, r, y) +
      '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="' + (id + 1) + '" name="Grafik ' + no + '"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>' +
      '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId' + id + '"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>';
  }
  const hx = (c) => String(c || '#0f766e').replace('#', '').toUpperCase().slice(0, 6);
  const solid = (c, alpha) => '<a:solidFill><a:srgbClr val="' + hx(c) + '">' + (alpha ? '<a:alpha val="' + alpha + '"/>' : '') + '</a:srgbClr></a:solidFill>';
  function strCache(vals) { return '<c:strCache><c:ptCount val="' + vals.length + '"/>' + vals.map((v, i) => (v == null || v === '' ? '' : '<c:pt idx="' + i + '"><c:v>' + esc(v) + '</c:v></c:pt>')).join('') + '</c:strCache>'; }
  function numCache(vals) { return '<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="' + vals.length + '"/>' + vals.map((v, i) => (typeof v === 'number' && isFinite(v) ? '<c:pt idx="' + i + '"><c:v>' + v + '</c:v></c:pt>' : '')).join('') + '</c:numCache>'; }
  function chartXml(ch, cd) {
    const t = ch.type || 'col'; const pie = t === 'pie' || t === 'donut'; const sc = t === 'scatter';
    const ser = cd.series.map((s, i) => {
      const col = (cd.colors && cd.colors[i]) || '#0f766e';
      let x = '<c:ser><c:idx val="' + i + '"/><c:order val="' + i + '"/>';
      if (s.nameRef) x += '<c:tx><c:strRef><c:f>' + esc(s.nameRef) + '</c:f>' + strCache([s.name || '']) + '</c:strRef></c:tx>';
      else if (s.name) x += '<c:tx><c:v>' + esc(s.name) + '</c:v></c:tx>';
      if (t === 'line') x += '<c:spPr><a:ln w="28575" cap="rnd">' + solid(col) + '<a:round/></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="5"/><c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="19050">' + solid(col) + '</a:ln></c:spPr></c:marker>';
      else if (sc) x += '<c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="6"/><c:spPr>' + solid(col) + '<a:ln><a:noFill/></a:ln></c:spPr></c:marker>';
      else if (t === 'area') x += '<c:spPr>' + solid(col, 55000) + '<a:ln w="25400">' + solid(col) + '</a:ln></c:spPr>';
      else if (!pie) x += '<c:spPr>' + solid(col) + '</c:spPr><c:invertIfNegative val="0"/>';
      if (pie) x += cd.series[0].vals.map((_, j) => '<c:dPt><c:idx val="' + j + '"/><c:bubble3D val="0"/><c:spPr>' + solid((cd.ptColors && cd.ptColors[j]) || '#0f766e') + '<a:ln w="12700"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln></c:spPr></c:dPt>').join('');
      const catTag = sc ? 'xVal' : 'cat'; const valTag = sc ? 'yVal' : 'val';
      if (s.catVals) {
        if (s.catNum) x += '<c:' + catTag + '>' + (s.catRef ? '<c:numRef><c:f>' + esc(s.catRef) + '</c:f>' + numCache(s.catVals) + '</c:numRef>' : '<c:numLit>' + numCache(s.catVals).slice(12, -13) + '</c:numLit>') + '</c:' + catTag + '>';
        else x += '<c:' + catTag + '>' + (s.catRef ? '<c:strRef><c:f>' + esc(s.catRef) + '</c:f>' + strCache(s.catVals) + '</c:strRef>' : '<c:strLit>' + strCache(s.catVals).slice(12, -13) + '</c:strLit>') + '</c:' + catTag + '>';
      }
      x += '<c:' + valTag + '>' + (s.valRef ? '<c:numRef><c:f>' + esc(s.valRef) + '</c:f>' + numCache(s.vals) + '</c:numRef>' : '<c:numLit>' + numCache(s.vals).slice(12, -13) + '</c:numLit>') + '</c:' + valTag + '>';
      if (t === 'line' || sc) x += '<c:smooth val="0"/>';
      return x + '</c:ser>';
    }).join('');
    const dl = ch.labels || pie ? '<c:dLbls><c:showLegendKey val="0"/><c:showVal val="' + (ch.labels ? 1 : 0) + '"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="' + (pie && !ch.labels ? 1 : 0) + '"/><c:showBubbleSize val="0"/></c:dLbls>' : '';
    const ax = '<c:axId val="500001"/><c:axId val="500002"/>';
    let g;
    if (t === 'col' || t === 'colStack' || t === 'bar' || t === 'barStack') {
      const st = /Stack$/.test(t);
      g = '<c:barChart><c:barDir val="' + (t.startsWith('bar') ? 'bar' : 'col') + '"/><c:grouping val="' + (st ? 'stacked' : 'clustered') + '"/><c:varyColors val="0"/>' + ser + dl + '<c:gapWidth val="' + (st ? 60 : 80) + '"/>' + (st ? '<c:overlap val="100"/>' : '') + ax + '</c:barChart>';
    } else if (t === 'line') g = '<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>' + ser + dl + '<c:marker val="1"/>' + ax + '</c:lineChart>';
    else if (t === 'area') g = '<c:areaChart><c:grouping val="standard"/><c:varyColors val="0"/>' + ser + dl + ax + '</c:areaChart>';
    else if (t === 'pie') g = '<c:pieChart><c:varyColors val="1"/>' + ser + dl + '<c:firstSliceAng val="0"/></c:pieChart>';
    else if (t === 'donut') g = '<c:doughnutChart><c:varyColors val="1"/>' + ser + dl + '<c:firstSliceAng val="0"/><c:holeSize val="55"/></c:doughnutChart>';
    else g = '<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>' + ser + dl + ax + '</c:scatterChart>';
    const txPr = '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900"><a:solidFill><a:srgbClr val="595959"/></a:solidFill></a:defRPr></a:pPr><a:endParaRPr lang="id-ID"/></a:p></c:txPr>';
    const line = '<c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="BFBFBF"/></a:solidFill></a:ln></c:spPr>';
    const grid = '<c:majorGridlines><c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="E6E8EC"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>';
    const horiz = t === 'bar' || t === 'barStack';
    let axes = '';
    if (!pie) {
      const valAx = (id, cross, pos, gl, cb, cr) => '<c:valAx><c:axId val="' + id + '"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="' + pos + '"/>' + (gl ? grid : '') + '<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:spPr><a:ln><a:noFill/></a:ln></c:spPr>' + txPr + '<c:crossAx val="' + cross + '"/><c:crosses val="' + (cr || 'autoZero') + '"/><c:crossBetween val="' + cb + '"/></c:valAx>';
      if (sc) axes = valAx(500001, 500002, 'b', false, 'midCat') + valAx(500002, 500001, 'l', true, 'midCat');
      else axes = '<c:catAx><c:axId val="500001"/><c:scaling><c:orientation val="' + (horiz ? 'maxMin' : 'minMax') + '"/></c:scaling><c:delete val="0"/><c:axPos val="' + (horiz ? 'l' : 'b') + '"/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="low"/>' + line + txPr + '<c:crossAx val="500002"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>' +
        valAx(500002, 500001, horiz ? 'b' : 'l', true, 'between', horiz ? 'max' : '');
    }
    let leg = ch.legend || 'auto'; if (leg === 'auto') leg = pie || cd.series.length > 1 ? 'b' : 'none';
    const title = ch.title ? '<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1400" b="1"/></a:pPr><a:r><a:rPr lang="id-ID" sz="1400" b="1"/><a:t>' + esc(ch.title) + '</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>' : '<c:autoTitleDeleted val="1"/>';
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:roundedCorners val="0"/><c:chart>' + title +
      '<c:plotArea><c:layout/>' + g + axes + '</c:plotArea>' + (leg !== 'none' ? '<c:legend><c:legendPos val="' + leg + '"/><c:overlay val="0"/>' + txPr + '</c:legend>' : '') + '<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>' +
      '<c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr>' +
      '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr><a:latin typeface="Calibri"/></a:defRPr></a:pPr><a:endParaRPr lang="id-ID"/></a:p></c:txPr></c:chartSpace>';
  }

  // ================= CSV =================
  function parseCsv(text) {
    text = text.replace(/^﻿/, '');
    const first = text.split(/\r?\n/, 1)[0] || '';
    const count = (ch) => first.split(ch).length - 1;
    const delim = count('\t') > count(';') && count('\t') > count(',') ? '\t' : count(';') > count(',') ? ';' : ',';
    const rows = []; let row = []; let cur = ''; let q = false;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (q) { if (ch === '"') { if (text[i + 1] === '"') { cur += '"'; i++; } else q = false; } else cur += ch; continue; }
      if (ch === '"' && cur === '') { q = true; continue; }
      if (ch === delim) { row.push(cur); cur = ''; continue; }
      if (ch === '\n' || ch === '\r') { if (ch === '\r' && text[i + 1] === '\n') i++; row.push(cur); rows.push(row); row = []; cur = ''; continue; }
      cur += ch;
    }
    if (cur !== '' || row.length) { row.push(cur); rows.push(row); }
    return rows;
  }
  function toCsv(rows, delim = ',') {
    return '﻿' + rows.map((r) => r.map((v) => { const s = v == null ? '' : String(v); return /["\n\r]/.test(s) || s.includes(delim) ? '"' + s.replace(/"/g, '""') + '"' : s; }).join(delim)).join('\r\n');
  }

  G.SheetXlsx = { readXlsx, writeXlsx, parseCsv, toCsv, unzip };
})(typeof window !== 'undefined' ? window : globalThis);
