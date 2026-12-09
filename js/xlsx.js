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
    const xfStyle = []; const xfNf = [];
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
      sheets.push(parseSheet(xml, name, sst, xfStyle, date1904, xfNf));
      if (se.getAttribute('state') === 'hidden' || se.getAttribute('state') === 'veryHidden') sheets[sheets.length - 1].hidden = true;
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
    return sh;
  }
  const isErrObj = (v) => v && typeof v === 'object' && v.code;

  // ================= TULIS =================
  const BUILTIN_REV = { General: 0, '0': 1, '0.00': 2, '#,##0': 3, '#,##0.00': 4, '0%': 9, '0.00%': 10, '0.00E+00': 11, 'h:mm AM/PM': 18, 'h:mm:ss AM/PM': 19, '@': 49 };
  const hexArgb = (h) => 'FF' + h.replace('#', '').toUpperCase().padStart(6, '0').slice(0, 6);

  /**
   * wb: { sheets:[{name, cells:Map, colW, rowH, colHidden, rowHidden, merges, freeze, defW, filter}], styles:[], active }
   * valueOf(si, r, c) → nilai terhitung (untuk cache hasil rumus)
   */
  async function writeXlsx(wb, valueOf) {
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
      out += '<sheetFormatPr defaultRowHeight="15" defaultColWidth="' + (defW / 7).toFixed(2) + '"/>';
      if (cols) out += '<cols>' + cols + '</cols>';
      out += '<sheetData>' + x + '</sheetData>';
      if (sh.filter) out += '<autoFilter ref="' + FX.rangeAddr(sh.filter.r, sh.filter.c1, Math.max(sh.filter.r, sh.filter.r2 || maxR), sh.filter.c2) + '"/>';
      if (sh.merges && sh.merges.length) out += '<mergeCells count="' + sh.merges.length + '">' + sh.merges.map((m) => '<mergeCell ref="' + FX.rangeAddr(m.r1, m.c1, m.r2, m.c2) + '"/>').join('') + '</mergeCells>';
      out += '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>';
      sheetXml.push(out);
    });

    const n = wb.sheets.length;
    const ct = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      wb.sheets.map((_, i) => '<Override PartName="/xl/worksheets/sheet' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>').join('') +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>' +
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
    const stylesXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      (numFmts.length ? '<numFmts count="' + numFmts.length + '">' + numFmts.map((f, i) => '<numFmt numFmtId="' + (164 + i) + '" formatCode="' + esc(f) + '"/>').join('') + '</numFmts>' : '') +
      '<fonts count="' + fonts.length + '">' + fonts.join('') + '</fonts>' +
      '<fills count="' + fills.length + '">' + fills.join('') + '</fills>' +
      '<borders count="' + borders.length + '">' + borders.join('') + '</borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="' + xfs.length + '">' + xfs.join('') + '</cellXfs>' +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
    files.push(['xl/styles.xml', stylesXml]);
    files.push(['xl/sharedStrings.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="' + sst.length + '" uniqueCount="' + sst.length + '">' +
      sst.map((s) => '<si><t' + (/^\s|\s$|\n/.test(s) ? ' xml:space="preserve"' : '') + '>' + esc(s) + '</t></si>').join('') + '</sst>']);
    return zip(files);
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
