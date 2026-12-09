/* Amajing Sheet — format angka/tanggal (gaya Indonesia: ribuan ".", desimal ",") dan pembaca input sel. */
(function (G) {
  'use strict';

  const EPOCH = Date.UTC(1899, 11, 30);
  const DAY = 86400000;
  const BULAN = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
  const BLN = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];
  const HARI = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];
  const HR = ['Min', 'Sen', 'Sel', 'Rab', 'Kam', 'Jum', 'Sab'];

  function serialToDate(s) { return new Date(EPOCH + Math.round(s * DAY)); }
  function dateToSerial(y, m, d) { return (Date.UTC(y, m - 1, d) - EPOCH) / DAY; }
  function jsDateToSerial(dt) { return (Date.UTC(dt.getFullYear(), dt.getMonth(), dt.getDate(), dt.getHours(), dt.getMinutes(), dt.getSeconds()) - EPOCH) / DAY; }

  function group(intStr) { return intStr.replace(/\B(?=(\d{3})+(?!\d))/g, '.'); }

  function fmtGeneral(n) {
    if (!isFinite(n)) return '#NUM!';
    if (n === 0) return '0';
    const a = Math.abs(n);
    let s;
    if (a >= 1e11 || a < 1e-9) s = expo(n, 5);
    else {
      s = String(+n.toPrecision(11));
      if (/e/i.test(s)) s = expo(n, 5);
    }
    return s.replace('.', ',');
  }
  function expo(n, dec) {
    let s = n.toExponential(dec);
    let [m, e] = s.split('e');
    if (m.includes('.')) m = m.replace(/0+$/, '').replace(/\.$/, '');
    const sign = e[0] === '-' ? '-' : '+';
    e = e.replace(/^[+-]/, '');
    if (e.length < 2) e = '0' + e;
    return m + 'E' + sign + e;
  }

  // ---------- pemecah kode format ----------
  function splitSections(code) {
    const out = []; let cur = ''; let q = false;
    for (let i = 0; i < code.length; i++) {
      const ch = code[i];
      if (ch === '"') q = !q;
      if (ch === '\\' && !q) { cur += ch + (code[i + 1] || ''); i++; continue; }
      if (ch === ';' && !q) { out.push(cur); cur = ''; continue; }
      cur += ch;
    }
    out.push(cur);
    return out;
  }

  const COLORS = { red: '#d93025', merah: '#d93025', blue: '#1a56db', green: '#188038', black: '#000000', white: '#ffffff', yellow: '#b58900', magenta: '#c0389b', cyan: '#0b8a9c' };

  function stripMeta(sec) {
    // ambil warna & kondisi, ubah [$Rp-421] jadi literal
    let color = null; let cond = null;
    sec = sec.replace(/\[([^\]]*)\]/g, (m, inner) => {
      const low = inner.toLowerCase();
      if (COLORS[low]) { color = COLORS[low]; return ''; }
      if (/^color\d+$/.test(low)) return '';
      const cm = inner.match(/^(<=|>=|<>|<|>|=)\s*(-?[\d.]+)$/);
      if (cm) { cond = { op: cm[1], v: +cm[2] }; return ''; }
      const cur = inner.match(/^\$([^-]*)(?:-[0-9A-Fa-f]+)?$/);
      if (cur) return cur[1] ? '"' + cur[1].replace(/"/g, '') + '"' : '';
      if (/^(h+|m+|s+)$/i.test(inner)) return m; // waktu berjalan
      return '';
    });
    return { sec, color, cond };
  }

  function isDateCode(sec) {
    const s = sec.replace(/"[^"]*"/g, '').replace(/\\./g, '').replace(/\[(?!h|m|s)[^\]]*\]/gi, '');
    if (/general/i.test(s)) return false;
    return /[dmyhs]/i.test(s.replace(/E[+-]/g, ''));
  }

  const cache = new Map();
  function compile(code) {
    let c = cache.get(code);
    if (c) return c;
    const raw = splitSections(code);
    const secs = raw.map((s) => {
      const meta = stripMeta(s);
      const isDate = isDateCode(meta.sec);
      const isText = !isDate && meta.sec.includes('@');
      const isGeneral = /^\s*general\s*$/i.test(meta.sec) || meta.sec.trim() === '';
      return { src: meta.sec, color: meta.color, cond: meta.cond, isDate, isText, isGeneral, num: (!isDate && !isText && !isGeneral) ? compileNum(meta.sec) : null, date: isDate ? compileDate(meta.sec) : null };
    });
    c = { secs };
    if (cache.size > 500) cache.clear();
    cache.set(code, c);
    return c;
  }

  // token literal & placeholder
  function lexNum(sec) {
    const toks = [];
    for (let i = 0; i < sec.length; i++) {
      const ch = sec[i];
      if (ch === '"') { const j = sec.indexOf('"', i + 1); const end = j < 0 ? sec.length : j; toks.push({ lit: sec.slice(i + 1, end) }); i = end; continue; }
      if (ch === '\\') { toks.push({ lit: sec[i + 1] || '' }); i++; continue; }
      if (ch === '_') { toks.push({ lit: ' ' }); i++; continue; }
      if (ch === '*') { i++; continue; }
      if ('0#?.,'.includes(ch)) { toks.push({ p: ch }); continue; }
      if ((ch === 'E' || ch === 'e') && (sec[i + 1] === '+' || sec[i + 1] === '-')) { toks.push({ p: 'E' + sec[i + 1] }); i++; continue; }
      if (ch === '%') { toks.push({ pct: true, lit: '%' }); continue; }
      toks.push({ lit: ch });
    }
    return toks;
  }

  function compileNum(sec) {
    const toks = lexNum(sec);
    let first = -1; let last = -1;
    toks.forEach((t, i) => { if (t.p && t.p !== ',' && t.p !== '.' || (t.p && t.p[0] === 'E')) { if (first < 0) first = i; last = i; } });
    // sertakan . , di antara placeholder
    let pattern = '';
    const before = []; const after = [];
    let pct = 0;
    toks.forEach((t, i) => {
      if (t.pct) pct++;
      if (first >= 0 && i >= first && i <= last) { pattern += t.p || (t.lit || ''); }
      else if (first < 0 || i < first) before.push(t.lit != null ? t.lit : (t.p === ',' || t.p === '.' ? t.p : ''));
      else after.push(t.lit != null ? t.lit : (t.p === ',' ? '' : t.p === '.' ? '' : ''));
    });
    // koma di ujung setelah pattern = skala ribuan
    let scale = 0;
    for (let i = last + 1; i < toks.length && toks[i].p === ','; i++) scale++;
    let exp = null;
    const em = pattern.match(/E([+-])(.*)$/);
    if (em) { exp = { sign: em[1], digits: (em[2].match(/0/g) || []).length || 1 }; pattern = pattern.slice(0, em.index); }
    const dot = pattern.indexOf('.');
    const intPat = dot >= 0 ? pattern.slice(0, dot) : pattern;
    const decPat = dot >= 0 ? pattern.slice(dot + 1) : '';
    return {
      before: before.join(''), after: after.join(''), pct, scale, exp,
      hasNum: first >= 0,
      thousands: intPat.includes(','),
      minInt: (intPat.match(/0/g) || []).length,
      decMin: (decPat.match(/0/g) || []).length,
      decMax: (decPat.match(/[0#?]/g) || []).length,
      hasDot: dot >= 0,
    };
  }

  function roundTo(n, d) {
    const f = Math.pow(10, d);
    const v = Math.round(+(Math.abs(n) * f).toPrecision(15)) / f;
    return n < 0 ? -v : v;
  }

  function applyNum(n, f) {
    if (!f.hasNum) return f.before + f.after;
    let v = Math.abs(n) * Math.pow(100, f.pct) / Math.pow(1000, f.scale);
    let body;
    if (f.exp) {
      let s = v.toExponential(f.decMax);
      let [m, e] = s.split('e');
      const es = e[0] === '-' ? '-' : (f.exp.sign === '+' ? '+' : '');
      e = e.replace(/^[+-]/, '').padStart(f.exp.digits, '0');
      body = m.replace('.', ',') + 'E' + es + e;
    } else {
      v = roundTo(v, f.decMax);
      let [ip, dp = ''] = v.toFixed(f.decMax).split('.');
      while (dp.length > f.decMin && dp.endsWith('0')) dp = dp.slice(0, -1);
      if (ip === '0' && f.minInt === 0) ip = '';
      if (ip.length < f.minInt) ip = ip.padStart(f.minInt, '0');
      if (f.thousands) ip = group(ip);
      body = ip + (dp.length || (f.hasDot && f.decMax === 0 && false) ? ',' + dp : '');
    }
    return f.before + body + f.after;
  }

  // ---------- tanggal ----------
  function compileDate(sec) {
    const toks = [];
    const low = sec;
    for (let i = 0; i < low.length;) {
      const ch = low[i];
      const rest = low.slice(i);
      if (ch === '"') { const j = low.indexOf('"', i + 1); const end = j < 0 ? low.length : j; toks.push({ lit: low.slice(i + 1, end) }); i = end + 1; continue; }
      if (ch === '\\') { toks.push({ lit: low[i + 1] || '' }); i += 2; continue; }
      let m;
      if ((m = rest.match(/^\[(h+|m+|s+)\]/i))) { toks.push({ el: m[1][0].toLowerCase(), n: m[1].length }); i += m[0].length; continue; }
      if ((m = rest.match(/^(am\/pm|a\/p)/i))) { toks.push({ ap: m[1] }); i += m[0].length; continue; }
      if ((m = rest.match(/^(y+|m+|d+|h+|s+)/i))) { toks.push({ k: m[1][0].toLowerCase(), n: m[1].length }); i += m[0].length; continue; }
      if ((m = rest.match(/^\.0+/)) && toks.length && toks[toks.length - 1].k === 's') { toks.push({ frac: m[0].length - 1 }); i += m[0].length; continue; }
      if (ch === '_') { toks.push({ lit: ' ' }); i += 2; continue; }
      if (ch === '*') { i += 2; continue; }
      toks.push({ lit: ch }); i++;
    }
    // m setelah h atau sebelum s = menit
    for (let i = 0; i < toks.length; i++) {
      if (toks[i].k !== 'm') continue;
      let prev = null; let next = null;
      for (let j = i - 1; j >= 0; j--) if (toks[j].k || toks[j].el) { prev = toks[j]; break; }
      for (let j = i + 1; j < toks.length; j++) if (toks[j].k || toks[j].el) { next = toks[j]; break; }
      if ((prev && (prev.k === 'h' || prev.el === 'h')) || (next && (next.k === 's' || next.el === 's'))) toks[i].k = 'n';
    }
    return { toks, ampm: toks.some((t) => t.ap) };
  }

  function applyDate(serial, d) {
    if (serial < 0 || !isFinite(serial)) return '#'.repeat(8);
    const totalSec = Math.round(serial * 86400);
    const dt = new Date(EPOCH + Math.floor(totalSec / 86400) * DAY);
    const secOfDay = totalSec - Math.floor(totalSec / 86400) * 86400;
    const H = Math.floor(secOfDay / 3600); const M = Math.floor((secOfDay % 3600) / 60); const S = secOfDay % 60;
    const y = dt.getUTCFullYear(); const mo = dt.getUTCMonth(); const day = dt.getUTCDate(); const wd = dt.getUTCDay();
    const p2 = (x) => String(x).padStart(2, '0');
    let out = '';
    for (const t of d.toks) {
      if (t.lit != null) { out += t.lit; continue; }
      if (t.ap) { const pm = H >= 12; out += t.ap.length > 3 ? (pm ? 'PM' : 'AM') : (pm ? 'P' : 'A'); continue; }
      if (t.frac != null) continue;
      if (t.el) {
        const v = t.el === 'h' ? Math.floor(totalSec / 3600) : t.el === 'm' ? Math.floor(totalSec / 60) : totalSec;
        out += String(v).padStart(t.n, '0'); continue;
      }
      switch (t.k) {
        case 'y': out += t.n <= 2 ? p2(y % 100) : String(y); break;
        case 'm': out += t.n === 1 ? (mo + 1) : t.n === 2 ? p2(mo + 1) : t.n === 3 ? BLN[mo] : t.n === 5 ? BULAN[mo][0] : BULAN[mo]; break;
        case 'd': out += t.n === 1 ? day : t.n === 2 ? p2(day) : t.n === 3 ? HR[wd] : HARI[wd]; break;
        case 'h': { let h = H; if (d.ampm) { h = H % 12; if (h === 0) h = 12; } out += t.n >= 2 ? p2(h) : h; break; }
        case 'n': out += t.n >= 2 ? p2(M) : M; break;
        case 's': out += t.n >= 2 ? p2(S) : S; break;
      }
    }
    return out;
  }

  function condOk(c, n) {
    switch (c.op) { case '<': return n < c.v; case '<=': return n <= c.v; case '>': return n > c.v; case '>=': return n >= c.v; case '=': return n === c.v; case '<>': return n !== c.v; }
    return true;
  }

  /** Format nilai untuk tampil. Hasil: {t, color, al} */
  function formatValue(v, nf) {
    if (v === null || v === undefined || v === '') return { t: '' };
    if (typeof v === 'object' && v.code) return { t: v.code, al: 'center', err: true };
    if (typeof v === 'boolean') return { t: v ? 'TRUE' : 'FALSE', al: 'center' };
    if (typeof v === 'string') {
      if (nf && nf.includes('@')) {
        const c = compile(nf); const s = c.secs.length >= 4 ? c.secs[3] : c.secs.find((x) => x.isText);
        if (s) return { t: lexNum(s.src).map((t) => t.lit === '@' ? v : (t.lit != null ? t.lit : '')).join(''), color: s.color, al: 'left' };
      }
      return { t: v, al: 'left' };
    }
    if (typeof v !== 'number') return { t: String(v) };
    if (!nf || /^general$/i.test(nf)) return { t: fmtGeneral(v), al: 'right' };
    const c = compile(nf);
    let sec; let n = v;
    const s = c.secs;
    if (s.some((x) => x.cond)) {
      sec = s.find((x) => x.cond && condOk(x.cond, v)) || s.find((x) => !x.cond) || s[0];
      if (v < 0 && sec !== s[0]) n = Math.abs(v);
    } else if (s.length === 1 || v > 0 || (v === 0 && s.length < 3)) sec = s[0];
    else if (v < 0) { sec = s[1] && !s[1].isText ? s[1] : s[0]; if (s[1] && !s[1].isText) n = -v; }
    else sec = s[2];
    if (!sec) sec = s[0];
    if (sec.isText) return { t: fmtGeneral(v), al: 'right' };
    if (sec.isGeneral) { const t = fmtGeneral(n); return { t: (sec.src.replace(/general/i, '').trim() && false) || t, color: sec.color, al: 'right' }; }
    if (sec.isDate) return { t: applyDate(n, sec.date), color: sec.color, al: 'right' };
    let t = applyNum(n, sec.num);
    if (n < 0 && sec === s[0]) {
      // nilai negatif di satu bagian: tanda minus di depan (hindari -0)
      if (/[1-9]/.test(t)) t = '-' + t;
    }
    return { t, color: sec.color, al: 'right' };
  }

  // ---------- baca input ----------
  function parseNum(t) {
    t = String(t).trim();
    if (!t) return null;
    let neg = false;
    if (/^\(.*\)$/.test(t)) { neg = true; t = t.slice(1, -1).trim(); }
    let m = t.match(/^([-+]?)(.*)$/);
    if (m[1] === '-') neg = !neg;
    t = m[2];
    let n = null;
    if (/^\d{1,3}(\.\d{3})+(,\d+)?$/.test(t)) n = +t.replace(/\./g, '').replace(',', '.');
    else if (/^\d*,\d+$/.test(t)) n = +t.replace(',', '.');
    else if (/^\d{1,3}(,\d{3})+\.\d+$/.test(t)) n = +t.replace(/,/g, '');
    else if (/^(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$/.test(t)) n = +t;
    if (n === null || !isFinite(n)) return null;
    return neg ? -n : n;
  }

  function decimalsOf(t) { const m = String(t).match(/[.,](\d+)$/); return m && !/^\d{1,3}(\.\d{3})+$/.test(String(t).trim()) ? m[1].length : 0; }

  function parseDate(t) {
    let m = t.match(/^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2}|\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/);
    let y; let mo; let d; let time = 0;
    if (m) { d = +m[1]; mo = +m[2]; y = +m[3]; if (y < 100) y += y < 30 ? 2000 : 1900; if (m[4] != null) time = (+m[4] * 3600 + +m[5] * 60 + +(m[6] || 0)) / 86400; }
    else if ((m = t.match(/^(\d{4})[/\-.](\d{1,2})[/\-.](\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?$/))) { y = +m[1]; mo = +m[2]; d = +m[3]; if (m[4] != null) time = (+m[4] * 3600 + +m[5] * 60 + +(m[6] || 0)) / 86400; }
    else if ((m = t.match(/^(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})$/))) {
      const name = m[2].toLowerCase().slice(0, 3);
      const EN = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
      let i = BLN.findIndex((b) => b.toLowerCase() === name); if (i < 0) i = EN.indexOf(name);
      if (i < 0) return null;
      d = +m[1]; mo = i + 1; y = +m[3];
    } else return null;
    if (mo < 1 || mo > 12 || d < 1 || d > 31) return null;
    const dt = new Date(Date.UTC(y, mo - 1, d));
    if (dt.getUTCMonth() !== mo - 1) return null;
    return { v: dateToSerial(y, mo, d) + time, time: time > 0 };
  }

  /** Teks yang diketik → {v, nf?} */
  function parseInput(raw) {
    if (raw == null || raw === '') return { v: null };
    const s = String(raw);
    if (s[0] === "'") return { v: s.slice(1), forceText: true };
    const t = s.trim();
    if (!t) return { v: s };
    if (/^0\d{4,}$/.test(t)) return { v: s }; // nomor HP / kode dengan nol di depan tetap teks
    if (/^(true|benar)$/i.test(t)) return { v: true };
    if (/^(false|salah)$/i.test(t)) return { v: false };
    let m = t.match(/^(-?)\s*rp\.?\s*(.+)$/i);
    if (m) { const n = parseNum(m[2]); if (n !== null) { const dec = decimalsOf(m[2]); return { v: m[1] ? -n : n, nf: '"Rp "#,##0' + (dec ? '.' + '0'.repeat(Math.min(dec, 2)) : '') }; } }
    m = t.match(/^(.+?)\s*%$/);
    if (m) { const n = parseNum(m[1]); if (n !== null) { const dec = decimalsOf(m[1]); return { v: n / 100, nf: dec ? '0.' + '0'.repeat(Math.min(dec, 4)) + '%' : '0%' }; } }
    const n = parseNum(t);
    if (n !== null) {
      const grouped = /^[-+(]?\d{1,3}([.,]\d{3})+/.test(t) && /\d[.,]\d{3}([.,]|$)/.test(t) && !/^[-+]?\d*,\d+$/.test(t);
      return grouped ? { v: n, nf: decimalsOf(t) && !/^\d{1,3}(\.\d{3})+$/.test(t) ? '#,##0.00' : '#,##0' } : { v: n };
    }
    const d = parseDate(t);
    if (d) return { v: d.v, nf: d.time ? 'dd/mm/yyyy hh:mm' : 'dd/mm/yyyy' };
    m = t.match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?$/);
    if (m && +m[1] < 48 && +m[2] < 60) return { v: (+m[1] * 3600 + +m[2] * 60 + +(m[3] || 0)) / 86400, nf: m[3] ? 'hh:mm:ss' : 'hh:mm' };
    return { v: s };
  }

  /** Ubah jumlah desimal kode format (untuk tombol .0 / .00) */
  function adjustDecimals(nf, delta, sample) {
    if (!nf || /^general$/i.test(nf)) {
      let cur = 0;
      if (typeof sample === 'number') { const t = fmtGeneral(sample); const m = t.match(/,(\d+)/); cur = m ? m[1].length : 0; }
      const n = Math.max(0, cur + delta);
      return n ? '0.' + '0'.repeat(n) : '0';
    }
    if (isDateCode(nf)) return nf;
    return splitSections(nf).map((sec) => {
      // sembunyikan teks dalam kutip/[..] supaya tidak ikut diganti
      const masked = sec.replace(/"[^"]*"|\[[^\]]*\]|\\./g, (m) => ' '.repeat(m.length));
      const re = /[0#?][0#?,]*(\.[0#?]*)?/g;
      let m; let found = null;
      while ((m = re.exec(masked))) { found = m; }
      if (!found) return sec;
      const ip = found[0].split('.')[0];
      const cur = found[1] ? found[1].length - 1 : 0;
      const n = Math.max(0, cur + delta);
      return sec.slice(0, found.index) + ip + (n ? '.' + '0'.repeat(n) : '') + sec.slice(found.index + found[0].length);
    }).join(';');
  }

  G.SheetFormat = { formatValue, parseInput, parseNum, fmtGeneral, serialToDate, dateToSerial, jsDateToSerial, isDateCode, adjustDecimals, splitSections, BULAN, BLN, HARI };
})(typeof window !== 'undefined' ? window : globalThis);
