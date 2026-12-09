/* Amajing Sheet — mesin rumus: tokenizer, parser, evaluator, ±130 fungsi gaya Excel. */
(function (G) {
  'use strict';
  const SF = G.SheetFormat;

  const MAXR = 1048576; const MAXC = 16384;
  const KEY = (r, c) => r * MAXC + c;

  class FErr { constructor(code) { this.code = code; } toString() { return this.code; } }
  const E = {
    div0: new FErr('#DIV/0!'), na: new FErr('#N/A'), value: new FErr('#VALUE!'), ref: new FErr('#REF!'),
    name: new FErr('#NAME?'), num: new FErr('#NUM!'), nul: new FErr('#NULL!'), circ: new FErr('#CIRC!'), err: new FErr('#ERROR!'),
  };
  const ERR_BY_CODE = {}; Object.values(E).forEach((e) => { ERR_BY_CODE[e.code] = e; });
  const isErr = (v) => v instanceof FErr;

  // ---------- alamat ----------
  function colName(c) { let s = ''; c++; while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; }
  function colIndex(s) { let n = 0; s = s.toUpperCase(); for (let i = 0; i < s.length; i++) n = n * 26 + (s.charCodeAt(i) - 64); return n - 1; }
  function addr(r, c) { return colName(c) + (r + 1); }
  function rangeAddr(r1, c1, r2, c2) { return r1 === r2 && c1 === c2 ? addr(r1, c1) : addr(r1, c1) + ':' + addr(r2, c2); }
  function quoteSheet(n) { return /^[A-Za-z_À-￿][\w.À-￿]*$/.test(n) && !/^[A-Za-z]{1,3}\d+$/.test(n) && !/^(TRUE|FALSE)$/i.test(n) ? n : "'" + n.replace(/'/g, "''") + "'"; }

  // ---------- tokenizer ----------
  const RE_REF = /^(?:('(?:[^']|'')+'|[A-Za-z_À-￿][\w.À-￿]*)!)?(?:(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?::(\$?)([A-Za-z]{1,3})(\$?)(\d+))?|(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})|(\$?)(\d+):(\$?)(\d+))(?![\w(!.À-￿])/;
  const RE_NUM = /^(\d+(\.\d*)?|\.\d+)([eE][-+]?\d+)?/;
  const RE_ERRLIT = /^#(DIV\/0!|N\/A|VALUE!|REF!|NAME\?|NUM!|NULL!)/i;
  const RE_NAME = /^[A-Za-z_À-￿][\w.À-￿]*/;

  function mkRef(m, s, e) {
    let sheet = null;
    if (m[1] != null) sheet = m[1][0] === "'" ? m[1].slice(1, -1).replace(/''/g, "'") : m[1];
    const t = { t: 'ref', s, e, sheet };
    if (m[3] != null) {
      t.r1 = +m[5] - 1; t.c1 = colIndex(m[3]); t.ar1 = !!m[4]; t.ac1 = !!m[2];
      if (m[7] != null) { t.kind = 'range'; t.r2 = +m[9] - 1; t.c2 = colIndex(m[7]); t.ar2 = !!m[8]; t.ac2 = !!m[6]; }
      else { t.kind = 'cell'; t.r2 = t.r1; t.c2 = t.c1; t.ar2 = t.ar1; t.ac2 = t.ac1; }
    } else if (m[11] != null) {
      t.kind = 'col'; t.c1 = colIndex(m[11]); t.c2 = colIndex(m[13]); t.ac1 = !!m[10]; t.ac2 = !!m[12]; t.r1 = 0; t.r2 = MAXR - 1;
    } else {
      t.kind = 'row'; t.r1 = +m[15] - 1; t.r2 = +m[17] - 1; t.ar1 = !!m[14]; t.ar2 = !!m[16]; t.c1 = 0; t.c2 = MAXC - 1;
    }
    if (t.kind !== 'cell') { // normalisasi urutan
      if (t.kind !== 'row' && t.c1 > t.c2) { [t.c1, t.c2] = [t.c2, t.c1]; [t.ac1, t.ac2] = [t.ac2, t.ac1]; }
      if (t.kind !== 'col' && t.r1 > t.r2) { [t.r1, t.r2] = [t.r2, t.r1]; [t.ar1, t.ar2] = [t.ar2, t.ar1]; }
    }
    if (t.r1 >= MAXR || t.r2 >= MAXR || t.c1 >= MAXC || t.c2 >= MAXC || t.r1 < 0 || t.c1 < 0) return null;
    return t;
  }

  function refText(t) {
    const p = t.sheet != null ? quoteSheet(t.sheet) + '!' : '';
    const A = (abs) => (abs ? '$' : '');
    if (t.kind === 'col') return p + A(t.ac1) + colName(t.c1) + ':' + A(t.ac2) + colName(t.c2);
    if (t.kind === 'row') return p + A(t.ar1) + (t.r1 + 1) + ':' + A(t.ar2) + (t.r2 + 1);
    const a = A(t.ac1) + colName(t.c1) + A(t.ar1) + (t.r1 + 1);
    if (t.kind === 'cell') return p + a;
    return p + a + ':' + A(t.ac2) + colName(t.c2) + A(t.ar2) + (t.r2 + 1);
  }

  function tokenize(src) {
    const toks = []; let i = 0;
    while (i < src.length) {
      const ch = src[i];
      if (ch === ' ' || ch === '\n' || ch === '\t' || ch === '\r') { i++; continue; }
      const rest = src.slice(i);
      let m;
      if (ch === '"') {
        let j = i + 1; let v = '';
        for (;;) {
          if (j >= src.length) throw new SyntaxError('Tanda kutip belum ditutup');
          if (src[j] === '"') { if (src[j + 1] === '"') { v += '"'; j += 2; continue; } break; }
          v += src[j++];
        }
        toks.push({ t: 'str', v, s: i, e: j + 1 }); i = j + 1; continue;
      }
      if (ch === '#' && (m = rest.match(RE_ERRLIT))) { toks.push({ t: 'err', v: m[0].toUpperCase(), s: i, e: i + m[0].length }); i += m[0].length; continue; }
      if ((ch === "'" || /[A-Za-z_$\dÀ-￿]/.test(ch)) && (m = rest.match(RE_REF))) {
        const prev = toks[toks.length - 1];
        // "1:2" setelah angka/ref bukan ref baris kalau konteksnya aneh — terima saja
        const ref = mkRef(m, i, i + m[0].length);
        if (ref && !(prev && (prev.t === 'num' || prev.t === 'ref' || prev.t === 'str'))) { toks.push(ref); i += m[0].length; continue; }
      }
      if (/[\d.]/.test(ch) && (m = rest.match(RE_NUM))) { toks.push({ t: 'num', v: +m[0], s: i, e: i + m[0].length }); i += m[0].length; continue; }
      if ((m = rest.match(RE_NAME))) {
        const up = m[0].toUpperCase();
        let j = i + m[0].length; while (src[j] === ' ') j++;
        if (src[j] === '(') toks.push({ t: 'fn', v: up, s: i, e: i + m[0].length });
        else if (up === 'TRUE' || up === 'FALSE') toks.push({ t: 'bool', v: up === 'TRUE', s: i, e: i + m[0].length });
        else toks.push({ t: 'name', v: m[0], s: i, e: i + m[0].length });
        i += m[0].length; continue;
      }
      const two = src.substr(i, 2);
      if (two === '<=' || two === '>=' || two === '<>') { toks.push({ t: 'op', v: two, s: i, e: i + 2 }); i += 2; continue; }
      if ('+-*/^&=<>%'.includes(ch)) { toks.push({ t: 'op', v: ch, s: i, e: i + 1 }); i++; continue; }
      if (ch === '(') { toks.push({ t: 'lp', s: i, e: i + 1 }); i++; continue; }
      if (ch === ')') { toks.push({ t: 'rp', s: i, e: i + 1 }); i++; continue; }
      if (ch === ',' || ch === ';') { toks.push({ t: 'sep', v: ch, s: i, e: i + 1 }); i++; continue; }
      if (ch === '{') { toks.push({ t: 'lb', s: i, e: i + 1 }); i++; continue; }
      if (ch === '}') { toks.push({ t: 'rb', s: i, e: i + 1 }); i++; continue; }
      if (ch === ':') { toks.push({ t: 'colon', s: i, e: i + 1 }); i++; continue; }
      throw new SyntaxError('Karakter tidak dikenal: ' + ch);
    }
    return toks;
  }

  // ---------- parser ----------
  const BP = { '=': 1, '<>': 1, '<': 1, '>': 1, '<=': 1, '>=': 1, '&': 2, '+': 3, '-': 3, '*': 4, '/': 4, '^': 5 };
  function parse(src) {
    const toks = tokenize(src); let i = 0;
    const peek = () => toks[i];
    const next = () => toks[i++];
    const fail = (msg) => { throw new SyntaxError(msg || 'Rumus tidak valid'); };
    function expr(min) {
      let left = prefix();
      for (;;) {
        const t = peek();
        if (!t) break;
        if (t.t === 'op' && t.v === '%') { next(); left = { k: 'pct', a: left }; continue; }
        if (t.t === 'colon' && left.k === 'ref') { // A1:INDEX(..) atau Sheet!A1:B2 terpisah
          next(); const r = prefix();
          if (r.k !== 'ref') fail();
          left = { k: 'ref', t: { ...left.t, kind: 'range', r1: Math.min(left.t.r1, r.t.r1), c1: Math.min(left.t.c1, r.t.c1), r2: Math.max(left.t.r2, r.t.r2), c2: Math.max(left.t.c2, r.t.c2) } };
          continue;
        }
        if (t.t !== 'op' || !(t.v in BP)) break;
        const bp = BP[t.v];
        if (bp < min) break;
        next();
        left = { k: 'bin', op: t.v, a: left, b: expr(bp + 1) };
      }
      return left;
    }
    function prefix() {
      const t = next();
      if (!t) fail('Rumus belum lengkap');
      switch (t.t) {
        case 'num': return { k: 'num', v: t.v };
        case 'str': return { k: 'str', v: t.v };
        case 'bool': return { k: 'bool', v: t.v };
        case 'err': return { k: 'err', v: ERR_BY_CODE[t.v] || E.err };
        case 'ref': return { k: 'ref', t };
        case 'name': return { k: 'name', v: t.v };
        case 'op':
          if (t.v === '-' || t.v === '+') return { k: 'un', op: t.v, a: expr(6) };
          return fail();
        case 'lp': { const e = expr(0); const r = next(); if (!r || r.t !== 'rp') fail('Kurung belum ditutup'); return { k: 'paren', a: e }; }
        case 'fn': {
          const lp = next(); if (!lp || lp.t !== 'lp') fail();
          const args = [];
          if (peek() && peek().t === 'rp') { next(); return { k: 'fn', name: t.v, args }; }
          for (;;) {
            const p = peek();
            if (!p) fail('Kurung belum ditutup');
            if (p.t === 'sep' || p.t === 'rp') args.push({ k: 'blank' });
            else args.push(expr(0));
            const q = next();
            if (!q) fail('Kurung belum ditutup');
            if (q.t === 'rp') break;
            if (q.t !== 'sep') fail();
          }
          return { k: 'fn', name: t.v, args };
        }
        case 'lb': {
          const rows = [[]];
          for (;;) {
            const p = next(); if (!p) fail();
            if (p.t === 'rb') break;
            if (p.t === 'sep') { if (p.v === ';') rows.push([]); continue; }
            let v;
            if (p.t === 'op' && p.v === '-') { const n = next(); if (!n || n.t !== 'num') fail(); v = -n.v; }
            else if (p.t === 'num' || p.t === 'str' || p.t === 'bool') v = p.v;
            else if (p.t === 'err') v = ERR_BY_CODE[p.v] || E.err;
            else fail();
            rows[rows.length - 1].push(v);
          }
          return { k: 'arr', v: rows };
        }
      }
      return fail();
    }
    const out = expr(0);
    if (i < toks.length) fail('Ada sisa teks yang tidak dimengerti');
    return out;
  }

  // ---------- transformasi referensi (copy/geser/sisip/hapus) ----------
  /** fn(tok) → tok baru | null (=#REF!) | undefined (tetap) */
  function transformRefs(formula, fn) {
    if (!formula || formula[0] !== '=') return formula;
    const src = formula.slice(1);
    let toks;
    try { toks = tokenize(src); } catch (e) { return formula; }
    let out = ''; let pos = 0; let changed = false;
    for (const t of toks) {
      if (t.t === 'sep' && t.v === ';') { // samakan pemisah ke koma (standar file Excel)
        out += src.slice(pos, t.s) + ','; pos = t.e; changed = true; continue;
      }
      if (t.t !== 'ref') continue;
      const r = fn({ ...t });
      if (r === undefined) continue;
      out += src.slice(pos, t.s) + (r === null ? (t.sheet != null ? quoteSheet(t.sheet) + '!' : '') + '#REF!' : refText(r));
      pos = t.e; changed = true;
    }
    if (!changed) return formula;
    return '=' + out + src.slice(pos);
  }

  function normalizeFormula(f) { return transformRefs(f, () => undefined); }

  function shiftFormula(formula, dr, dc) {
    if (!dr && !dc) return formula;
    return transformRefs(formula, (t) => {
      if (t.kind !== 'col') { if (!t.ar1) t.r1 += dr; if (!t.ar2) t.r2 += dr; }
      if (t.kind !== 'row') { if (!t.ac1) t.c1 += dc; if (!t.ac2) t.c2 += dc; }
      if (t.r1 < 0 || t.c1 < 0 || t.r2 < 0 || t.c2 < 0 || t.r1 >= MAXR || t.r2 >= MAXR || t.c1 >= MAXC || t.c2 >= MAXC) return null;
      if (t.kind === 'range') { if (t.r1 > t.r2) [t.r1, t.r2] = [t.r2, t.r1]; if (t.c1 > t.c2) [t.c1, t.c2] = [t.c2, t.c1]; }
      return t;
    });
  }

  /** Sisip/hapus baris (axis 'r') atau kolom ('c') di sheet target. delta>0 sisip di 'at', delta<0 hapus [at, at-delta). */
  function structuralFormula(formula, ownSheet, target, axis, at, delta) {
    const same = (a, b) => String(a).toLowerCase() === String(b).toLowerCase();
    return transformRefs(formula, (t) => {
      const sh = t.sheet != null ? t.sheet : ownSheet;
      if (!same(sh, target)) return undefined;
      if (axis === 'r' && t.kind === 'col') return undefined;
      if (axis === 'c' && t.kind === 'row') return undefined;
      const k1 = axis === 'r' ? 'r1' : 'c1'; const k2 = axis === 'r' ? 'r2' : 'c2';
      let a = t[k1]; let b = t[k2];
      if (delta > 0) {
        if (a >= at) a += delta;
        if (b >= at) b += delta;
      } else {
        const n = -delta; const end = at + n - 1;
        if (a >= at && b <= end) return null;
        if (a > end) a -= n; else if (a >= at) a = at;
        if (b > end) b -= n; else if (b >= at) b = at - 1;
        if (b < a) return null;
      }
      const max = axis === 'r' ? MAXR : MAXC;
      if (a >= max) return null;
      t[k1] = a; t[k2] = Math.min(b, max - 1);
      return t;
    });
  }

  function renameSheetInFormula(formula, oldName, newName) {
    return transformRefs(formula, (t) => {
      if (t.sheet == null || t.sheet.toLowerCase() !== oldName.toLowerCase()) return undefined;
      if (newName === null) return null;
      t.sheet = newName; return t;
    });
  }

  /** Daftar ref dalam rumus (untuk sorotan warna saat mengedit) */
  function refsIn(formula) {
    if (!formula || formula[0] !== '=') return [];
    try { return tokenize(formula.slice(1)).filter((t) => t.t === 'ref').map((t) => ({ ...t, s: t.s + 1, e: t.e + 1 })); } catch (e) { return []; }
  }

  // ---------- nilai & koersi ----------
  class Rng {
    constructor(eng, si, r1, c1, r2, c2) { this.eng = eng; this.si = si; this.r1 = r1; this.c1 = c1; this.r2 = r2; this.c2 = c2; }
    get bounds() { return this.eng.bounds(this.si); }
    get er() { return Math.min(this.r2, this.bounds.r); }
    get ec() { return Math.min(this.c2, this.bounds.c); }
    get rows() { return Math.max(0, this.er - this.r1 + 1); }
    get cols() { return Math.max(0, this.ec - this.c1 + 1); }
    get fullRows() { return this.r2 - this.r1 + 1; }
    get fullCols() { return this.c2 - this.c1 + 1; }
    get(i, j) { return this.eng.value(this.si, this.r1 + i, this.c1 + j); }
    *values() { const er = this.er; const ec = this.ec; for (let r = this.r1; r <= er; r++) for (let c = this.c1; c <= ec; c++) yield this.eng.value(this.si, r, c); }
    toArray() { const out = []; const er = this.er; const ec = this.ec; for (let r = this.r1; r <= er; r++) { const row = []; for (let c = this.c1; c <= ec; c++) row.push(this.eng.value(this.si, r, c)); out.push(row); } return out; }
    sub(i, j, h, w) { return new Rng(this.eng, this.si, this.r1 + i, this.c1 + j, this.r1 + i + h - 1, this.c1 + j + w - 1); }
  }
  const isRng = (v) => v instanceof Rng;
  const isArr = (v) => Array.isArray(v);

  function toArr(v) { if (isRng(v)) return v.toArray(); if (isArr(v)) return v; return [[v]]; }
  function dims(v) { if (isRng(v)) return [v.rows, v.cols]; if (isArr(v)) return [v.length, v[0] ? v[0].length : 0]; return [1, 1]; }

  function scalar(v, ctx) {
    if (isRng(v)) {
      if (v.fullRows === 1 && v.fullCols === 1) return v.get(0, 0);
      if (ctx) {
        if (v.fullCols === 1 && ctx.r >= v.r1 && ctx.r <= v.r2) return v.eng.value(v.si, ctx.r, v.c1);
        if (v.fullRows === 1 && ctx.c >= v.c1 && ctx.c <= v.c2) return v.eng.value(v.si, v.r1, ctx.c);
      }
      throw E.value;
    }
    if (isArr(v)) return v[0] && v[0].length ? v[0][0] : null;
    return v;
  }

  function toNum(v) {
    if (typeof v === 'number') return v;
    if (v === null || v === undefined) return 0;
    if (typeof v === 'boolean') return v ? 1 : 0;
    if (isErr(v)) throw v;
    if (typeof v === 'string') {
      if (v.trim() === '') throw E.value;
      const p = SF.parseInput(v);
      if (typeof p.v === 'number') return p.v;
      const n = SF.parseNum(v);
      if (n !== null) return n;
      throw E.value;
    }
    throw E.value;
  }
  function toStr(v) {
    if (v === null || v === undefined) return '';
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    if (typeof v === 'number') return SF.fmtGeneral(v);
    if (isErr(v)) throw v;
    return String(v);
  }
  function toBool(v) {
    if (typeof v === 'boolean') return v;
    if (typeof v === 'number') return v !== 0;
    if (v === null || v === undefined) return false;
    if (isErr(v)) throw v;
    if (typeof v === 'string') { const u = v.trim().toUpperCase(); if (u === 'TRUE' || u === 'BENAR') return true; if (u === 'FALSE' || u === 'SALAH') return false; }
    throw E.value;
  }
  function typeRank(v) { return typeof v === 'number' ? 1 : typeof v === 'string' ? 2 : typeof v === 'boolean' ? 3 : 0; }
  function cmp(a, b) {
    if (a === null || a === undefined) a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0;
    if (b === null || b === undefined) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0;
    const ta = typeRank(a); const tb = typeRank(b);
    if (ta !== tb) return ta < tb ? -1 : 1;
    if (typeof a === 'string') { const x = a.toLowerCase(); const y = b.toLowerCase(); return x < y ? -1 : x > y ? 1 : 0; }
    return a < b ? -1 : a > b ? 1 : 0;
  }

  function numOut(n) {
    if (typeof n !== 'number' || !isFinite(n) || isNaN(n)) throw E.num;
    // rapikan galat floating point kecil
    if (n !== 0 && Math.abs(n) < 1e15) { const r = +n.toPrecision(15); return r; }
    return n;
  }

  function binScalar(op, a, b) {
    if (isErr(a)) return a; if (isErr(b)) return b;
    try {
      switch (op) {
        case '&': return toStr(a) + toStr(b);
        case '=': return cmp(a, b) === 0;
        case '<>': return cmp(a, b) !== 0;
        case '<': return cmp(a, b) < 0;
        case '>': return cmp(a, b) > 0;
        case '<=': return cmp(a, b) <= 0;
        case '>=': return cmp(a, b) >= 0;
      }
      const x = toNum(a); const y = toNum(b);
      switch (op) {
        case '+': return numOut(x + y);
        case '-': return numOut(x - y);
        case '*': return numOut(x * y);
        case '/': if (y === 0) return E.div0; return numOut(x / y);
        case '^': if (x === 0 && y === 0) return E.num; return numOut(Math.pow(x, y));
      }
    } catch (e) { if (isErr(e)) return e; throw e; }
    return E.value;
  }

  function broadcast(a, b, f) {
    const A = toArr(a); const B = toArr(b);
    const rows = Math.max(A.length, B.length); const cols = Math.max((A[0] || []).length, (B[0] || []).length);
    const pick = (M, i, j) => { const r = M.length === 1 ? 0 : i; const c = (M[0] || []).length === 1 ? 0 : j; return M[r] && c < M[r].length ? M[r][c] : E.na; };
    const out = [];
    for (let i = 0; i < rows; i++) { const row = []; for (let j = 0; j < cols; j++) row.push(f(pick(A, i, j), pick(B, i, j))); out.push(row); }
    return out;
  }
  function mapArr(v, f) { return toArr(v).map((row) => row.map(f)); }

  // ---------- kriteria (COUNTIF dll) ----------
  function wildRe(s) {
    let re = '';
    for (let i = 0; i < s.length; i++) {
      const ch = s[i];
      if (ch === '~' && i + 1 < s.length) { re += s[i + 1].replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); i++; }
      else if (ch === '*') re += '[\\s\\S]*';
      else if (ch === '?') re += '[\\s\\S]';
      else re += ch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    }
    return new RegExp('^' + re + '$', 'i');
  }
  function numberish(s) { if (typeof s === 'number') return s; const p = SF.parseInput(s); return typeof p.v === 'number' ? p.v : null; }
  function makeCrit(c) {
    if (isErr(c)) throw c;
    if (typeof c === 'number') return (v) => typeof v === 'number' ? v === c : (typeof v === 'string' && numberish(v) === c);
    if (typeof c === 'boolean') return (v) => v === c;
    let s = c == null ? '' : String(c); let op = '=';
    const m = s.match(/^(<=|>=|<>|=|<|>)([\s\S]*)$/);
    if (m) { op = m[1]; s = m[2]; }
    const n = s.trim() === '' ? null : numberish(s);
    if (op === '=' || op === '<>') {
      let pred;
      if (s === '') pred = op === '=' && !m ? (v) => v === null || v === '' : (v) => v === null || v === '';
      else if (n !== null) pred = (v) => (typeof v === 'number' && Math.abs(v - n) < 1e-12) || (typeof v === 'string' && numberish(v) === n);
      else if (/^(true|false)$/i.test(s)) { const b = /^true$/i.test(s); pred = (v) => v === b; }
      else if (/[*?]/.test(s)) { const re = wildRe(s); pred = (v) => typeof v === 'string' && re.test(v); }
      else { const low = s.toLowerCase(); pred = (v) => typeof v === 'string' && v.toLowerCase() === low; }
      return op === '=' ? pred : (v) => !pred(v);
    }
    const test = (x) => (op === '<' ? x < 0 : op === '>' ? x > 0 : op === '<=' ? x <= 0 : x >= 0);
    if (n !== null) return (v) => typeof v === 'number' && test(v - n);
    const low = s.toLowerCase();
    return (v) => typeof v === 'string' && test(v.toLowerCase() < low ? -1 : v.toLowerCase() > low ? 1 : 0);
  }

  // ---------- engine ----------
  class Engine {
    constructor(api) {
      // api: { sheetCount(), sheetName(i), findSheet(name)→i, cell(si,r,c)→{v,f,cv}, keys(si)→iterable of numeric keys }
      this.api = api; this.gen = 0; this.cache = []; this.busy = new Set(); this.astCache = new Map(); this._bounds = []; this.lookupCache = new Map();
    }
    invalidate() { this.gen++; this.cache = []; this._bounds = []; this.lookupCache.clear(); }
    bounds(si) {
      let b = this._bounds[si];
      if (b) return b;
      let r = -1; let c = -1;
      for (const k of this.api.keys(si)) { const rr = Math.floor(k / MAXC); const cc = k - rr * MAXC; if (rr > r) r = rr; if (cc > c) c = cc; }
      b = { r, c }; this._bounds[si] = b; return b;
    }
    ast(f) {
      let a = this.astCache.get(f);
      if (a) return a;
      try { a = parse(f.slice(1)); } catch (e) { a = { k: 'syntax', msg: e.message }; }
      if (this.astCache.size > 20000) this.astCache.clear();
      this.astCache.set(f, a);
      return a;
    }
    value(si, r, c) {
      let m = this.cache[si];
      if (!m) { m = new Map(); this.cache[si] = m; }
      const k = KEY(r, c);
      if (m.has(k)) return m.get(k);
      const cell = this.api.cell(si, r, c);
      if (!cell) return null;
      if (!cell.f) { const v = cell.v === undefined ? null : cell.v; return v; }
      const bk = si + ':' + k;
      if (this.busy.has(bk)) return E.circ;
      this.busy.add(bk);
      let v;
      try { v = this.evalFormula(cell.f, si, r, c); }
      catch (e) { v = isErr(e) ? e : (e instanceof RangeError ? E.circ : E.err); }
      this.busy.delete(bk);
      if (isErr(v) && (v === E.name) && cell.cv !== undefined && cell.cv !== null) v = cell.cv; // fungsi belum didukung → pakai hasil tersimpan dari Excel
      m.set(k, v);
      return v;
    }
    evalFormula(f, si, r, c) {
      const a = this.ast(f);
      if (a.k === 'syntax') return E.err;
      const ctx = { si, r, c };
      let v = this.ev(a, ctx);
      if (isRng(v) || isArr(v)) { try { v = scalar(v, ctx); } catch (e) { v = isRng(v) ? v.get(0, 0) : E.value; } }
      if (v === null || v === undefined) v = 0;
      return v;
    }
    /** Hitung teks rumus bebas (untuk uji / bilah status) */
    evalText(text, si = 0, r = 0, c = 0) { return this.evalFormula(text[0] === '=' ? text : '=' + text, si, r, c); }
    sheetIndex(t, ctx) {
      if (t.sheet == null) return ctx.si;
      const i = this.api.findSheet(t.sheet);
      if (i < 0) throw E.ref;
      return i;
    }
    ev(n, ctx) {
      switch (n.k) {
        case 'num': case 'str': case 'bool': return n.v;
        case 'err': return n.v;
        case 'blank': return null;
        case 'paren': return this.ev(n.a, ctx);
        case 'name': return E.name;
        case 'arr': return n.v;
        case 'ref': {
          const t = n.t; const si = this.sheetIndex(t, ctx);
          if (t.kind === 'cell') return this.value(si, t.r1, t.c1);
          return new Rng(this, si, t.r1, t.c1, t.r2, t.c2);
        }
        case 'un': {
          const a = this.ev(n.a, ctx);
          const f = (x) => { if (isErr(x)) return x; try { const v = toNum(x); return n.op === '-' ? -v : v; } catch (e) { return e; } };
          return isRng(a) || isArr(a) ? mapArr(a, f) : f(a);
        }
        case 'pct': {
          const a = this.ev(n.a, ctx);
          const f = (x) => { if (isErr(x)) return x; try { return numOut(toNum(x) / 100); } catch (e) { return e; } };
          return isRng(a) || isArr(a) ? mapArr(a, f) : f(a);
        }
        case 'bin': {
          const a = this.ev(n.a, ctx); const b = this.ev(n.b, ctx);
          if (isRng(a) || isArr(a) || isRng(b) || isArr(b)) {
            if (!ctx.arrayMode && isRng(a) && !isRng(b) && !isArr(b) && a.fullRows * a.fullCols === 1) return binScalar(n.op, a.get(0, 0), b);
            return broadcast(a, b, (x, y) => binScalar(n.op, x, y));
          }
          return binScalar(n.op, a, b);
        }
        case 'fn': {
          const def = FN[n.name];
          if (!def) return E.name;
          if (def.min != null && n.args.length < def.min) return E.value;
          try {
            if (def.lazy) return def.f(n.args, ctx, this);
            const prev = ctx.arrayMode; if (def.array) ctx.arrayMode = true;
            const args = n.args.map((a) => this.ev(a, ctx));
            ctx.arrayMode = prev;
            if (!def.errOk) for (const a of args) if (isErr(a)) return a;
            return def.f(args, ctx, this);
          } catch (e) { if (isErr(e)) return e; if (e instanceof RangeError) throw e; console.warn(e); return E.value; }
        }
      }
      return E.err;
    }
  }

  // ---------- pembantu fungsi ----------
  function* flatVals(args) { // {v, ref:boolean}
    for (const a of args) {
      if (isRng(a)) { for (const v of a.values()) yield { v, ref: true }; }
      else if (isArr(a)) { for (const row of a) for (const v of row) yield { v, ref: true }; }
      else yield { v: a, ref: false };
    }
  }
  function nums(args) {
    const out = [];
    for (const { v, ref } of flatVals(args)) {
      if (isErr(v)) throw v;
      if (ref) { if (typeof v === 'number') out.push(v); }
      else if (v !== null) out.push(toNum(v));
    }
    return out;
  }
  const S = (args, i, ctx) => scalar(args[i], ctx);
  const N = (args, i, ctx, def) => { if (i >= args.length || args[i] === null) { if (def !== undefined) return def; } return toNum(S(args, i, ctx)); };
  const T = (args, i, ctx, def) => { if (i >= args.length) return def; return toStr(S(args, i, ctx)); };
  const B = (args, i, ctx, def) => { if (i >= args.length || args[i] === null) return def; return toBool(S(args, i, ctx)); };
  const asRng = (v) => { if (isRng(v) || isArr(v)) return v; return [[v]]; };
  const getAt = (v, i, j) => (isRng(v) ? v.get(i, j) : (v[i] && v[i][j] !== undefined ? v[i][j] : null));

  function round(n, d) { const f = Math.pow(10, d); const v = Math.round(+(Math.abs(n) * f).toPrecision(15)) / f; return n < 0 ? -v : v; }
  function roundUp(n, d) { const f = Math.pow(10, d); const v = Math.ceil(+(Math.abs(n) * f).toPrecision(15)) / f; return n < 0 ? -v : v; }
  function roundDown(n, d) { const f = Math.pow(10, d); const v = Math.floor(+(Math.abs(n) * f).toPrecision(15)) / f; return n < 0 ? -v : v; }

  function ymd(serial) { const d = SF.serialToDate(Math.floor(serial)); return { y: d.getUTCFullYear(), m: d.getUTCMonth() + 1, d: d.getUTCDate(), wd: d.getUTCDay() }; }
  function serial(y, m, d) { return SF.dateToSerial(y, m, d); }
  function today() { const t = new Date(); return serial(t.getFullYear(), t.getMonth() + 1, t.getDate()); }

  function lookupKey(v) { return typeof v === 'number' ? 'n' + v : typeof v === 'string' ? 's' + v.toLowerCase() : typeof v === 'boolean' ? 'b' + v : null; }
  /** cari posisi persis di vektor (rng/array 1D). axis: 'r' (turun) atau 'c' (ke kanan) */
  function exactIndex(eng, vec, val, axis, reverse) {
    const len = isRng(vec) ? (axis === 'r' ? vec.rows : vec.cols) : (axis === 'r' ? vec.length : (vec[0] || []).length);
    const at = (i) => (axis === 'r' ? getAt(vec, i, 0) : getAt(vec, 0, i));
    if (typeof val === 'string' && /[*?~]/.test(val)) {
      const re = wildRe(val);
      for (let k = 0; k < len; k++) { const i = reverse ? len - 1 - k : k; const v = at(i); if (typeof v === 'string' && re.test(v)) return i; }
      return -1;
    }
    const key = lookupKey(val);
    if (key === null) return -1;
    if (isRng(vec) && !reverse && len > 30) {
      const ck = vec.si + '|' + vec.r1 + '|' + vec.c1 + '|' + len + '|' + axis;
      let idx = eng.lookupCache.get(ck);
      if (!idx) {
        idx = new Map();
        for (let i = 0; i < len; i++) { const k = lookupKey(at(i)); if (k !== null && !idx.has(k)) idx.set(k, i); }
        eng.lookupCache.set(ck, idx);
      }
      const i = idx.get(key);
      return i === undefined ? -1 : i;
    }
    for (let k = 0; k < len; k++) { const i = reverse ? len - 1 - k : k; if (lookupKey(at(i)) === key) return i; }
    return -1;
  }
  function approxIndex(vec, val, axis, mode) { // mode 1: terbesar ≤ val (urut naik), -1: terkecil ≥ val (urut turun)
    const len = isRng(vec) ? (axis === 'r' ? vec.rows : vec.cols) : (axis === 'r' ? vec.length : (vec[0] || []).length);
    const at = (i) => (axis === 'r' ? getAt(vec, i, 0) : getAt(vec, 0, i));
    let best = -1;
    for (let i = 0; i < len; i++) {
      const v = at(i);
      if (v === null || typeRank(v) !== typeRank(val)) continue;
      const c = cmp(v, val);
      if (mode === 1) { if (c <= 0) best = i; else break; }
      else { if (c >= 0) best = i; else break; }
    }
    return best;
  }
  function nearestIndex(vec, val, axis, mode) { // XLOOKUP match_mode -1 / 1 tanpa syarat urut
    const len = isRng(vec) ? (axis === 'r' ? vec.rows : vec.cols) : (axis === 'r' ? vec.length : (vec[0] || []).length);
    const at = (i) => (axis === 'r' ? getAt(vec, i, 0) : getAt(vec, 0, i));
    let best = -1; let bv = null;
    for (let i = 0; i < len; i++) {
      const v = at(i);
      if (v === null || typeRank(v) !== typeRank(val)) continue;
      const c = cmp(v, val);
      if (c === 0) return i;
      if (mode === -1 && c < 0 && (bv === null || cmp(v, bv) > 0)) { best = i; bv = v; }
      if (mode === 1 && c > 0 && (bv === null || cmp(v, bv) < 0)) { best = i; bv = v; }
    }
    return best;
  }

  function stat(arr, kind) {
    const n = arr.length;
    if (kind === 'median') { if (!n) throw E.num; const s = [...arr].sort((a, b) => a - b); return n % 2 ? s[(n - 1) / 2] : (s[n / 2 - 1] + s[n / 2]) / 2; }
    const mean = arr.reduce((a, b) => a + b, 0) / n;
    const ss = arr.reduce((a, b) => a + (b - mean) * (b - mean), 0);
    if (kind === 'vars') { if (n < 2) throw E.div0; return ss / (n - 1); }
    if (kind === 'varp') { if (n < 1) throw E.div0; return ss / n; }
    return 0;
  }

  function ifsPairs(args, ctx, start) {
    const preds = [];
    for (let i = start; i + 1 < args.length; i += 2) {
      const rng = asRng(args[i]); const crit = makeCrit(scalar(args[i + 1], ctx));
      preds.push({ rng, crit });
    }
    return preds;
  }
  function ifsRows(preds) {
    if (!preds.length) throw E.value;
    const [h, w] = dims(preds[0].rng);
    for (const p of preds) { const [h2, w2] = dims(p.rng); if (isRng(p.rng) ? (p.rng.fullRows !== preds[0].rng.fullRows || p.rng.fullCols !== preds[0].rng.fullCols) : (h2 !== h || w2 !== w)) throw E.value; }
    let H = 0; let W = 0;
    for (const p of preds) { const [a, b] = dims(p.rng); H = Math.max(H, a); W = Math.max(W, b); }
    const out = [];
    for (let i = 0; i < H; i++) for (let j = 0; j < W; j++) { if (preds.every((p) => p.crit(getAt(p.rng, i, j)))) out.push([i, j]); }
    return out;
  }

  function textOf(v, nf) { const f = SF.formatValue(v, nf); return f.t; }

  function subtotalFn(code, vals) {
    const n = vals.filter((v) => typeof v === 'number');
    switch (code % 100) {
      case 1: if (!n.length) throw E.div0; return n.reduce((a, b) => a + b, 0) / n.length;
      case 2: return n.length;
      case 3: return vals.filter((v) => v !== null && v !== '').length;
      case 4: return n.length ? Math.max(...n) : 0;
      case 5: return n.length ? Math.min(...n) : 0;
      case 6: return n.reduce((a, b) => a * b, 1);
      case 7: return Math.sqrt(stat(n, 'vars'));
      case 8: return Math.sqrt(stat(n, 'varp'));
      case 9: return n.reduce((a, b) => a + b, 0);
      case 10: return stat(n, 'vars');
      case 11: return stat(n, 'varp');
    }
    throw E.value;
  }

  // ---------- daftar fungsi ----------
  const FN = {};
  const def = (names, f, opt = {}) => names.split(' ').forEach((n) => { FN[n] = { f, ...opt }; });

  // Matematika
  def('SUM', (a) => numOut(nums(a).reduce((x, y) => x + y, 0)));
  def('PRODUCT', (a) => numOut(nums(a).reduce((x, y) => x * y, 1)));
  def('AVERAGE', (a) => { const n = nums(a); if (!n.length) throw E.div0; return numOut(n.reduce((x, y) => x + y, 0) / n.length); });
  def('AVERAGEA', (a) => { const v = [...flatVals(a)].filter((x) => x.v !== null).map((x) => (typeof x.v === 'number' ? x.v : typeof x.v === 'boolean' ? +x.v : 0)); if (!v.length) throw E.div0; return v.reduce((x, y) => x + y, 0) / v.length; });
  def('MIN', (a) => { const n = nums(a); return n.length ? Math.min(...n) : 0; });
  def('MAX', (a) => { const n = nums(a); return n.length ? Math.max(...n) : 0; });
  def('COUNT', (a) => { let k = 0; for (const { v, ref } of flatVals(a)) { if (typeof v === 'number') k++; else if (!ref && v !== null && !isErr(v)) { try { toNum(v); if (typeof v !== 'boolean') k++; else k++; } catch (e) { /* bukan angka */ } } } return k; }, { errOk: true });
  def('COUNTA', (a) => { let k = 0; for (const { v } of flatVals(a)) if (v !== null && v !== undefined) k++; return k; }, { errOk: true });
  def('COUNTBLANK', (a) => { let k = 0; const r = a[0]; if (isRng(r)) { const total = r.fullRows * r.fullCols; let filled = 0; for (const v of r.values()) if (v !== null && v !== '') filled++; k = total - filled; } return k; }, { errOk: true });
  def('ROUND', (a, c) => round(N(a, 0, c), N(a, 1, c, 0)), { min: 1 });
  def('ROUNDUP', (a, c) => roundUp(N(a, 0, c), N(a, 1, c, 0)), { min: 1 });
  def('ROUNDDOWN', (a, c) => roundDown(N(a, 0, c), N(a, 1, c, 0)), { min: 1 });
  def('TRUNC', (a, c) => roundDown(N(a, 0, c), N(a, 1, c, 0)), { min: 1 });
  def('INT', (a, c) => Math.floor(N(a, 0, c)), { min: 1 });
  def('ABS', (a, c) => Math.abs(N(a, 0, c)), { min: 1 });
  def('SIGN', (a, c) => Math.sign(N(a, 0, c)), { min: 1 });
  def('MOD', (a, c) => { const x = N(a, 0, c); const y = N(a, 1, c); if (y === 0) throw E.div0; return numOut(x - y * Math.floor(x / y)); }, { min: 2 });
  def('POWER', (a, c) => numOut(Math.pow(N(a, 0, c), N(a, 1, c))), { min: 2 });
  def('SQRT', (a, c) => { const x = N(a, 0, c); if (x < 0) throw E.num; return Math.sqrt(x); }, { min: 1 });
  def('EXP', (a, c) => numOut(Math.exp(N(a, 0, c))), { min: 1 });
  def('LN', (a, c) => { const x = N(a, 0, c); if (x <= 0) throw E.num; return Math.log(x); }, { min: 1 });
  def('LOG', (a, c) => { const x = N(a, 0, c); const b = N(a, 1, c, 10); if (x <= 0 || b <= 0 || b === 1) throw E.num; return numOut(Math.log(x) / Math.log(b)); }, { min: 1 });
  def('LOG10', (a, c) => { const x = N(a, 0, c); if (x <= 0) throw E.num; return Math.log10(x); }, { min: 1 });
  def('PI', () => Math.PI);
  def('RAND', () => Math.random());
  def('RANDBETWEEN', (a, c) => { const lo = Math.ceil(N(a, 0, c)); const hi = Math.floor(N(a, 1, c)); if (hi < lo) throw E.num; return lo + Math.floor(Math.random() * (hi - lo + 1)); }, { min: 2 });
  def('CEILING CEILING.MATH', (a, c) => { const x = N(a, 0, c); const s = N(a, 1, c, 1); if (s === 0) return 0; return numOut(Math.ceil(+(x / s).toPrecision(15)) * s); }, { min: 1 });
  def('FLOOR FLOOR.MATH', (a, c) => { const x = N(a, 0, c); const s = N(a, 1, c, 1); if (s === 0) throw E.div0; return numOut(Math.floor(+(x / s).toPrecision(15)) * s); }, { min: 1 });
  def('MROUND', (a, c) => { const x = N(a, 0, c); const s = N(a, 1, c); if (s === 0) return 0; if (Math.sign(x) * Math.sign(s) < 0) throw E.num; return numOut(round(x / s, 0) * s); }, { min: 2 });
  def('EVEN', (a, c) => { const x = N(a, 0, c); const v = Math.ceil(Math.abs(x) / 2) * 2; return x < 0 ? -v : v; }, { min: 1 });
  def('ODD', (a, c) => { const x = N(a, 0, c); let v = Math.ceil(Math.abs(x)); if (v % 2 === 0) v++; return x < 0 ? -v : v; }, { min: 1 });
  def('SUMSQ', (a) => nums(a).reduce((x, y) => x + y * y, 0));
  def('MEDIAN', (a) => stat(nums(a), 'median'));
  def('STDEV STDEV.S', (a) => Math.sqrt(stat(nums(a), 'vars')));
  def('STDEVP STDEV.P', (a) => Math.sqrt(stat(nums(a), 'varp')));
  def('VAR VAR.S', (a) => stat(nums(a), 'vars'));
  def('VARP VAR.P', (a) => stat(nums(a), 'varp'));
  def('MODE MODE.SNGL', (a) => { const n = nums(a); const cnt = new Map(); let best = null; let bc = 1; for (const x of n) { const k = (cnt.get(x) || 0) + 1; cnt.set(x, k); if (k > bc) { bc = k; best = x; } } if (best === null) throw E.na; return best; });
  def('LARGE', (a, c) => { const n = nums([a[0]]).sort((x, y) => y - x); const k = N(a, 1, c); if (k < 1 || k > n.length) throw E.num; return n[Math.ceil(k) - 1]; }, { min: 2 });
  def('SMALL', (a, c) => { const n = nums([a[0]]).sort((x, y) => x - y); const k = N(a, 1, c); if (k < 1 || k > n.length) throw E.num; return n[Math.ceil(k) - 1]; }, { min: 2 });
  def('RANK RANK.EQ', (a, c) => { const x = N(a, 0, c); const n = nums([a[1]]); const asc = N(a, 2, c, 0) !== 0; if (!n.includes(x)) throw E.na; return 1 + n.filter((v) => (asc ? v < x : v > x)).length; }, { min: 2 });
  def('PERCENTILE PERCENTILE.INC', (a, c) => { const n = nums([a[0]]).sort((x, y) => x - y); const k = N(a, 1, c); if (!n.length || k < 0 || k > 1) throw E.num; const p = k * (n.length - 1); const lo = Math.floor(p); return n[lo] + (p - lo) * ((n[lo + 1] ?? n[lo]) - n[lo]); }, { min: 2 });
  def('QUARTILE QUARTILE.INC', (a, c) => FN.PERCENTILE.f([a[0], N(a, 1, c) / 4], c), { min: 2 });
  def('SUMPRODUCT', (a) => {
    const arrs = a.map(toArr);
    const h = arrs[0].length; const w = (arrs[0][0] || []).length;
    for (const m of arrs) if (m.length !== h || (m[0] || []).length !== w) throw E.value;
    let s = 0;
    for (let i = 0; i < h; i++) for (let j = 0; j < w; j++) { let p = 1; for (const m of arrs) { const v = m[i][j]; if (isErr(v)) throw v; p *= typeof v === 'number' ? v : typeof v === 'boolean' ? +v : 0; } s += p; }
    return numOut(s);
  }, { min: 1, array: true });
  def('SUBTOTAL', (a, c, eng) => {
    const code = N(a, 0, c); const vals = [];
    for (const r of a.slice(1)) {
      if (isRng(r)) {
        const er = r.er; const ec = r.ec;
        for (let rr = r.r1; rr <= er; rr++) {
          if (code > 100 && eng.api.rowHidden && eng.api.rowHidden(r.si, rr)) continue;
          for (let cc = r.c1; cc <= ec; cc++) { const v = eng.value(r.si, rr, cc); if (isErr(v)) throw v; vals.push(v); }
        }
      } else vals.push(scalar(r, c));
    }
    return numOut(subtotalFn(code, vals));
  }, { min: 2 });
  def('SUMIF', (a, c) => {
    const rng = asRng(a[0]); const crit = makeCrit(scalar(a[1], c)); const sr = a.length > 2 && a[2] !== null ? asRng(a[2]) : rng;
    const [h, w] = dims(rng); let s = 0;
    for (let i = 0; i < h; i++) for (let j = 0; j < w; j++) if (crit(getAt(rng, i, j))) { const v = getAt(sr, i, j); if (isErr(v)) throw v; if (typeof v === 'number') s += v; }
    return numOut(s);
  }, { min: 2 });
  def('COUNTIF', (a, c) => { const rng = asRng(a[0]); const crit = makeCrit(scalar(a[1], c)); let k = 0; if (isRng(rng)) { const [h, w] = [rng.fullRows, rng.fullCols]; const bh = rng.rows; const bw = rng.cols; for (let i = 0; i < bh; i++) for (let j = 0; j < bw; j++) if (crit(rng.get(i, j))) k++; if (crit(null)) k += h * w - bh * bw; } else { for (const row of rng) for (const v of row) if (crit(v)) k++; } return k; }, { min: 2 });
  def('AVERAGEIF', (a, c) => {
    const rng = asRng(a[0]); const crit = makeCrit(scalar(a[1], c)); const sr = a.length > 2 && a[2] !== null ? asRng(a[2]) : rng;
    const [h, w] = dims(rng); let s = 0; let k = 0;
    for (let i = 0; i < h; i++) for (let j = 0; j < w; j++) if (crit(getAt(rng, i, j))) { const v = getAt(sr, i, j); if (typeof v === 'number') { s += v; k++; } }
    if (!k) throw E.div0; return numOut(s / k);
  }, { min: 2 });
  const ifsAgg = (kind) => (a, c) => {
    const target = asRng(a[0]); const rows = ifsRows(ifsPairs(a, c, 1));
    const vals = []; for (const [i, j] of rows) { const v = getAt(target, i, j); if (isErr(v)) throw v; if (typeof v === 'number') vals.push(v); }
    if (kind === 'sum') return numOut(vals.reduce((x, y) => x + y, 0));
    if (kind === 'avg') { if (!vals.length) throw E.div0; return numOut(vals.reduce((x, y) => x + y, 0) / vals.length); }
    if (kind === 'max') return vals.length ? Math.max(...vals) : 0;
    return vals.length ? Math.min(...vals) : 0;
  };
  def('SUMIFS', ifsAgg('sum'), { min: 3 });
  def('AVERAGEIFS', ifsAgg('avg'), { min: 3 });
  def('MAXIFS', ifsAgg('max'), { min: 3 });
  def('MINIFS', ifsAgg('min'), { min: 3 });
  def('COUNTIFS', (a, c) => ifsRows(ifsPairs(a, c, 0)).length, { min: 2 });

  // Logika
  def('IF', (args, ctx, eng) => {
    const cond = eng.ev(args[0], ctx);
    const cv = scalar(cond, ctx); if (isErr(cv)) return cv;
    const ok = toBool(cv);
    if (ok) return args.length > 1 ? (args[1].k === 'blank' ? 0 : eng.ev(args[1], ctx)) : true;
    return args.length > 2 ? (args[2].k === 'blank' ? 0 : eng.ev(args[2], ctx)) : false;
  }, { lazy: true, min: 1 });
  def('IFS', (args, ctx, eng) => {
    for (let i = 0; i + 1 < args.length; i += 2) { const v = scalar(eng.ev(args[i], ctx), ctx); if (isErr(v)) return v; if (toBool(v)) return eng.ev(args[i + 1], ctx); }
    return E.na;
  }, { lazy: true, min: 2 });
  def('IFERROR', (args, ctx, eng) => { let v; try { v = eng.ev(args[0], ctx); if (isRng(v)) v = scalar(v, ctx); } catch (e) { if (isErr(e)) v = e; else throw e; } return isErr(v) ? (args[1] ? eng.ev(args[1], ctx) : '') : v; }, { lazy: true, min: 1 });
  def('IFNA', (args, ctx, eng) => { let v; try { v = eng.ev(args[0], ctx); if (isRng(v)) v = scalar(v, ctx); } catch (e) { if (isErr(e)) v = e; else throw e; } return v === E.na ? eng.ev(args[1], ctx) : v; }, { lazy: true, min: 2 });
  def('SWITCH', (args, ctx, eng) => {
    const v = scalar(eng.ev(args[0], ctx), ctx); if (isErr(v)) return v;
    let i = 1;
    for (; i + 1 < args.length; i += 2) { const k = scalar(eng.ev(args[i], ctx), ctx); if (cmp(v, k) === 0 && typeRank(v) === typeRank(k)) return eng.ev(args[i + 1], ctx); }
    return i < args.length ? eng.ev(args[i], ctx) : E.na;
  }, { lazy: true, min: 3 });
  const bools = (a) => { const out = []; for (const { v, ref } of flatVals(a)) { if (isErr(v)) throw v; if (v === null) continue; if (ref && typeof v === 'string') continue; out.push(toBool(v)); } if (!out.length) throw E.value; return out; };
  def('AND', (a) => bools(a).every(Boolean));
  def('OR', (a) => bools(a).some(Boolean));
  def('XOR', (a) => bools(a).filter(Boolean).length % 2 === 1);
  def('NOT', (a, c) => !toBool(S(a, 0, c)), { min: 1 });
  def('TRUE', () => true);
  def('FALSE', () => false);

  // Info
  const isF = (test) => (a, c) => { let v; try { v = scalar(a[0], c); } catch (e) { v = e; } return test(v); };
  def('ISBLANK', isF((v) => v === null), { errOk: true, min: 1 });
  def('ISNUMBER', isF((v) => typeof v === 'number'), { errOk: true, min: 1 });
  def('ISTEXT', isF((v) => typeof v === 'string'), { errOk: true, min: 1 });
  def('ISNONTEXT', isF((v) => typeof v !== 'string'), { errOk: true, min: 1 });
  def('ISLOGICAL', isF((v) => typeof v === 'boolean'), { errOk: true, min: 1 });
  def('ISERROR', isF((v) => isErr(v)), { errOk: true, min: 1 });
  def('ISERR', isF((v) => isErr(v) && v !== E.na), { errOk: true, min: 1 });
  def('ISNA', isF((v) => v === E.na), { errOk: true, min: 1 });
  def('ISEVEN', (a, c) => Math.floor(Math.abs(N(a, 0, c))) % 2 === 0, { min: 1 });
  def('ISODD', (a, c) => Math.floor(Math.abs(N(a, 0, c))) % 2 === 1, { min: 1 });
  def('NA', () => E.na);
  def('N', (a, c) => { const v = S(a, 0, c); return typeof v === 'number' ? v : typeof v === 'boolean' ? +v : 0; }, { min: 1 });
  def('T', (a, c) => { const v = S(a, 0, c); return typeof v === 'string' ? v : ''; }, { min: 1 });

  // Teks
  def('LEN', (a, c) => T(a, 0, c).length, { min: 1 });
  def('LEFT', (a, c) => { const n = N(a, 1, c, 1); if (n < 0) throw E.value; return T(a, 0, c).slice(0, n); }, { min: 1 });
  def('RIGHT', (a, c) => { const n = N(a, 1, c, 1); if (n < 0) throw E.value; const s = T(a, 0, c); return n === 0 ? '' : s.slice(-n); }, { min: 1 });
  def('MID', (a, c) => { const s = T(a, 0, c); const st = N(a, 1, c); const n = N(a, 2, c); if (st < 1 || n < 0) throw E.value; return s.substr(st - 1, n); }, { min: 3 });
  def('UPPER', (a, c) => T(a, 0, c).toUpperCase(), { min: 1 });
  def('LOWER', (a, c) => T(a, 0, c).toLowerCase(), { min: 1 });
  def('PROPER', (a, c) => T(a, 0, c).toLowerCase().replace(/(^|[^A-Za-zÀ-￿'])([a-zà-￿])/g, (m, p, ch) => p + ch.toUpperCase()), { min: 1 });
  def('TRIM', (a, c) => T(a, 0, c).replace(/ +/g, ' ').trim(), { min: 1 });
  def('CLEAN', (a, c) => T(a, 0, c).replace(/[\x00-\x1f]/g, ''), { min: 1 });
  def('CONCATENATE', (a, c) => a.map((x, i) => T(a, i, c)).join(''));
  def('CONCAT', (a) => { let s = ''; for (const { v } of flatVals(a)) { if (isErr(v)) throw v; s += toStr(v); } return s; });
  def('TEXTJOIN', (a, c) => { const d = T(a, 0, c); const skip = B(a, 1, c, true); const parts = []; for (const { v } of flatVals(a.slice(2))) { if (isErr(v)) throw v; const s = toStr(v); if (skip && s === '') continue; parts.push(s); } return parts.join(d); }, { min: 3 });
  def('SUBSTITUTE', (a, c) => {
    const s = T(a, 0, c); const o = T(a, 1, c); const nw = T(a, 2, c); const inst = a.length > 3 ? N(a, 3, c) : null;
    if (!o) return s;
    if (inst === null) return s.split(o).join(nw);
    let idx = -1; for (let k = 0; k < inst; k++) { idx = s.indexOf(o, idx + 1); if (idx < 0) return s; }
    return s.slice(0, idx) + nw + s.slice(idx + o.length);
  }, { min: 3 });
  def('REPLACE', (a, c) => { const s = T(a, 0, c); const st = N(a, 1, c); const n = N(a, 2, c); return s.slice(0, st - 1) + T(a, 3, c) + s.slice(st - 1 + n); }, { min: 4 });
  def('FIND', (a, c) => { const f = T(a, 0, c); const s = T(a, 1, c); const st = N(a, 2, c, 1); const i = s.indexOf(f, st - 1); if (i < 0 || st < 1) throw E.value; return i + 1; }, { min: 2 });
  def('SEARCH', (a, c) => {
    const f = T(a, 0, c); const s = T(a, 1, c); const st = N(a, 2, c, 1);
    if (/[*?]/.test(f)) { const re = new RegExp(wildRe(f).source.slice(1, -1), 'i'); const m = re.exec(s.slice(st - 1)); if (!m) throw E.value; return m.index + st; }
    const i = s.toLowerCase().indexOf(f.toLowerCase(), st - 1); if (i < 0) throw E.value; return i + 1;
  }, { min: 2 });
  def('REPT', (a, c) => { const n = N(a, 1, c); if (n < 0) throw E.value; return T(a, 0, c).repeat(Math.floor(n)); }, { min: 2 });
  def('EXACT', (a, c) => T(a, 0, c) === T(a, 1, c), { min: 2 });
  def('CHAR', (a, c) => String.fromCharCode(N(a, 0, c)), { min: 1 });
  def('CODE', (a, c) => { const s = T(a, 0, c); if (!s) throw E.value; return s.charCodeAt(0); }, { min: 1 });
  def('UNICHAR', (a, c) => String.fromCodePoint(N(a, 0, c)), { min: 1 });
  def('VALUE NUMBERVALUE', (a, c) => { const v = S(a, 0, c); if (typeof v === 'number') return v; return toNum(v); }, { min: 1 });
  def('TEXT', (a, c) => { const v = S(a, 0, c); const f = T(a, 1, c); let x = v; if (typeof v === 'string') { const p = SF.parseInput(v); if (typeof p.v === 'number') x = p.v; } return textOf(x, f.replace(/(^|[^"])\bhh?:nn\b/gi, '$1hh:mm')); }, { min: 2 });
  def('FIXED', (a, c) => { const d = N(a, 1, c, 2); const no = B(a, 2, c, false); return textOf(round(N(a, 0, c), d), (no ? '0' : '#,##0') + (d > 0 ? '.' + '0'.repeat(d) : '')); }, { min: 1 });
  def('DOLLAR RUPIAH', (a, c) => { const d = N(a, 1, c, 0); return textOf(N(a, 0, c), '"Rp "#,##0' + (d > 0 ? '.' + '0'.repeat(d) : '')); }, { min: 1 });
  def('TEXTBEFORE', (a, c) => { const s = T(a, 0, c); const d = T(a, 1, c); const n = N(a, 2, c, 1); let i = -1; if (n > 0) { for (let k = 0; k < n; k++) { i = s.indexOf(d, i + 1); if (i < 0) throw E.na; } } else { i = s.length + 1; for (let k = 0; k < -n; k++) { i = s.lastIndexOf(d, i - 1); if (i < 0) throw E.na; } } return s.slice(0, i); }, { min: 2 });
  def('TEXTAFTER', (a, c) => { const s = T(a, 0, c); const d = T(a, 1, c); const n = N(a, 2, c, 1); let i = -1; if (n > 0) { for (let k = 0; k < n; k++) { i = s.indexOf(d, i + 1); if (i < 0) throw E.na; } } else { i = s.length + 1; for (let k = 0; k < -n; k++) { i = s.lastIndexOf(d, i - 1); if (i < 0) throw E.na; } } return s.slice(i + d.length); }, { min: 2 });

  // Tanggal & waktu
  def('TODAY', () => today());
  def('NOW', () => SF.jsDateToSerial(new Date()));
  def('DATE', (a, c) => { let y = Math.floor(N(a, 0, c)); if (y < 1900) y += 1900; const m = Math.floor(N(a, 1, c)); const d = Math.floor(N(a, 2, c)); const v = (Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000; if (v < 0) throw E.num; return v; }, { min: 3 });
  def('TIME', (a, c) => { const v = (N(a, 0, c) * 3600 + N(a, 1, c) * 60 + N(a, 2, c)) / 86400; return v - Math.floor(v); }, { min: 3 });
  def('YEAR', (a, c) => ymd(N(a, 0, c)).y, { min: 1 });
  def('MONTH', (a, c) => ymd(N(a, 0, c)).m, { min: 1 });
  def('DAY', (a, c) => ymd(N(a, 0, c)).d, { min: 1 });
  def('HOUR', (a, c) => { const v = N(a, 0, c); return Math.floor(Math.round((v - Math.floor(v)) * 86400) / 3600); }, { min: 1 });
  def('MINUTE', (a, c) => { const v = N(a, 0, c); return Math.floor((Math.round((v - Math.floor(v)) * 86400) % 3600) / 60); }, { min: 1 });
  def('SECOND', (a, c) => { const v = N(a, 0, c); return Math.round((v - Math.floor(v)) * 86400) % 60; }, { min: 1 });
  def('WEEKDAY', (a, c) => { const wd = ymd(N(a, 0, c)).wd; const t = N(a, 1, c, 1); if (t === 1) return wd + 1; if (t === 2 || t === 11) return wd === 0 ? 7 : wd; if (t === 3) return wd === 0 ? 6 : wd - 1; throw E.num; }, { min: 1 });
  def('WEEKNUM', (a, c) => { const s = Math.floor(N(a, 0, c)); const t = N(a, 1, c, 1); const { y } = ymd(s); const jan1 = serial(y, 1, 1); const wd1 = ymd(jan1).wd; const off = t === 2 || t === 11 ? (wd1 + 6) % 7 : wd1; return Math.floor((s - jan1 + off) / 7) + 1; }, { min: 1 });
  def('ISOWEEKNUM', (a, c) => { const s = Math.floor(N(a, 0, c)); const d = SF.serialToDate(s); const t = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate())); const day = t.getUTCDay() || 7; t.setUTCDate(t.getUTCDate() + 4 - day); const y0 = new Date(Date.UTC(t.getUTCFullYear(), 0, 1)); return Math.ceil(((t - y0) / 86400000 + 1) / 7); }, { min: 1 });
  def('EDATE', (a, c) => { const { y, m, d } = ymd(N(a, 0, c)); const k = Math.trunc(N(a, 1, c)); const last = new Date(Date.UTC(y, m - 1 + k + 1, 0)).getUTCDate(); return serial(y, m + k, Math.min(d, last)); }, { min: 2 });
  def('EOMONTH', (a, c) => { const { y, m } = ymd(N(a, 0, c)); const k = Math.trunc(N(a, 1, c)); return (Date.UTC(y, m + k, 0) - Date.UTC(1899, 11, 30)) / 86400000; }, { min: 2 });
  def('DAYS', (a, c) => Math.floor(N(a, 0, c)) - Math.floor(N(a, 1, c)), { min: 2 });
  def('DATEDIF', (a, c) => {
    const s = Math.floor(N(a, 0, c)); const e = Math.floor(N(a, 1, c)); const u = T(a, 2, c).toUpperCase();
    if (s > e) throw E.num;
    const A = ymd(s); const Bd = ymd(e);
    let months = (Bd.y - A.y) * 12 + (Bd.m - A.m); if (Bd.d < A.d) months--;
    switch (u) {
      case 'D': return e - s;
      case 'M': return months;
      case 'Y': return Math.floor(months / 12);
      case 'YM': return months % 12;
      case 'MD': { let d = Bd.d - A.d; if (d < 0) d += new Date(Date.UTC(Bd.y, Bd.m - 1, 0)).getUTCDate(); return d; }
      case 'YD': { let x = serial(Bd.y, A.m, A.d); if (x > e) x = serial(Bd.y - 1, A.m, A.d); return e - x; }
    }
    throw E.num;
  }, { min: 3 });
  const holidaysSet = (v) => new Set(v === undefined || v === null ? [] : nums([v]).map(Math.floor));
  def('NETWORKDAYS', (a, c) => {
    let s = Math.floor(N(a, 0, c)); let e = Math.floor(N(a, 1, c)); const hol = holidaysSet(a[2]); let sign = 1;
    if (s > e) { [s, e] = [e, s]; sign = -1; }
    let k = 0; for (let d = s; d <= e; d++) { const wd = ymd(d).wd; if (wd !== 0 && wd !== 6 && !hol.has(d)) k++; }
    return k * sign;
  }, { min: 2 });
  def('WORKDAY', (a, c) => {
    let d = Math.floor(N(a, 0, c)); let n = Math.trunc(N(a, 1, c)); const hol = holidaysSet(a[2]); const step = n < 0 ? -1 : 1;
    while (n !== 0) { d += step; const wd = ymd(d).wd; if (wd !== 0 && wd !== 6 && !hol.has(d)) n -= step; }
    return d;
  }, { min: 2 });
  def('DATEVALUE', (a, c) => { const v = S(a, 0, c); const p = SF.parseInput(String(v)); if (typeof p.v !== 'number') throw E.value; return Math.floor(p.v); }, { min: 1 });
  def('TIMEVALUE', (a, c) => { const v = S(a, 0, c); const p = SF.parseInput(String(v)); if (typeof p.v !== 'number') throw E.value; return p.v - Math.floor(p.v); }, { min: 1 });

  // Pencarian & referensi
  def('VLOOKUP', (a, c, eng) => {
    const val = S(a, 0, c); if (isErr(val)) throw val;
    const tbl = asRng(a[1]); const col = Math.trunc(N(a, 2, c)); const approx = B(a, 3, c, true);
    const [, w] = isRng(tbl) ? [0, tbl.fullCols] : dims(tbl);
    if (col < 1) throw E.value; if (col > w) throw E.ref;
    const first = isRng(tbl) ? tbl.sub(0, 0, tbl.fullRows, 1) : tbl.map((r) => [r[0]]);
    const i = approx ? approxIndex(first, val, 'r', 1) : exactIndex(eng, first, val, 'r');
    if (i < 0) throw E.na;
    return getAt(tbl, i, col - 1);
  }, { min: 3 });
  def('HLOOKUP', (a, c, eng) => {
    const val = S(a, 0, c); if (isErr(val)) throw val;
    const tbl = asRng(a[1]); const row = Math.trunc(N(a, 2, c)); const approx = B(a, 3, c, true);
    const h = isRng(tbl) ? tbl.fullRows : tbl.length;
    if (row < 1) throw E.value; if (row > h) throw E.ref;
    const first = isRng(tbl) ? tbl.sub(0, 0, 1, tbl.fullCols) : [tbl[0]];
    const i = approx ? approxIndex(first, val, 'c', 1) : exactIndex(eng, first, val, 'c');
    if (i < 0) throw E.na;
    return getAt(tbl, row - 1, i);
  }, { min: 3 });
  const vecAxis = (v) => { if (isRng(v)) return v.fullCols === 1 ? 'r' : v.fullRows === 1 ? 'c' : null; const [h, w] = dims(v); return w === 1 ? 'r' : h === 1 ? 'c' : null; };
  def('MATCH', (a, c, eng) => {
    const val = S(a, 0, c); if (isErr(val)) throw val;
    const vec = asRng(a[1]); const type = N(a, 2, c, 1); const ax = vecAxis(vec);
    if (!ax) throw E.na;
    const i = type === 0 ? exactIndex(eng, vec, val, ax) : approxIndex(vec, val, ax, type > 0 ? 1 : -1);
    if (i < 0) throw E.na; return i + 1;
  }, { min: 2 });
  def('XMATCH', (a, c, eng) => {
    const val = S(a, 0, c); const vec = asRng(a[1]); const mode = N(a, 2, c, 0); const search = N(a, 3, c, 1); const ax = vecAxis(vec);
    if (!ax) throw E.value;
    const i = mode === 0 || mode === 2 ? exactIndex(eng, vec, val, ax, search < 0) : nearestIndex(vec, val, ax, mode);
    if (i < 0) throw E.na; return i + 1;
  }, { min: 2 });
  def('XLOOKUP', (a, c, eng) => {
    const val = S(a, 0, c); if (isErr(val)) throw val;
    const look = asRng(a[1]); const ret = asRng(a[2]); const mode = N(a, 4, c, 0); const search = N(a, 5, c, 1);
    const ax = vecAxis(look); if (!ax) throw E.value;
    const i = mode === 0 || mode === 2 ? exactIndex(eng, look, val, ax, search < 0) : nearestIndex(look, val, ax, mode);
    if (i < 0) { if (a.length > 3 && a[3] !== null) return a[3]; throw E.na; }
    if (isRng(ret)) return ax === 'r' ? ret.sub(i, 0, 1, ret.fullCols) : ret.sub(0, i, ret.fullRows, 1);
    return ax === 'r' ? [ret[i] || [E.na]] : ret.map((r) => [r[i]]);
  }, { min: 3, errOk: true });
  def('INDEX', (a, c) => {
    const rng = asRng(a[0]); let r = Math.trunc(N(a, 1, c, 0)); let col = a.length > 2 ? Math.trunc(N(a, 2, c, 0)) : null;
    const H = isRng(rng) ? rng.fullRows : rng.length; const W = isRng(rng) ? rng.fullCols : (rng[0] || []).length;
    if (col === null) { if (H === 1) { col = r; r = 1; } else if (W === 1) col = 1; else col = 0; }
    if (r < 0 || col < 0 || r > H || col > W) throw E.ref;
    if (r === 0 && col === 0) return rng;
    if (r === 0) return isRng(rng) ? rng.sub(0, col - 1, H, 1) : rng.map((x) => [x[col - 1]]);
    if (col === 0) return isRng(rng) ? rng.sub(r - 1, 0, 1, W) : [rng[r - 1]];
    return isRng(rng) ? rng.sub(r - 1, col - 1, 1, 1) : rng[r - 1][col - 1];
  }, { min: 2 });
  def('CHOOSE', (a, c) => { const i = Math.trunc(N(a, 0, c)); if (i < 1 || i >= a.length) throw E.value; return a[i]; }, { min: 2, errOk: true });
  def('ROW', (args, ctx, eng) => { if (!args.length || args[0].k === 'blank') return ctx.r + 1; if (args[0].k !== 'ref') { const v = eng.ev(args[0], ctx); if (isRng(v)) return v.r1 + 1; throw E.value; } return args[0].t.r1 + 1; }, { lazy: true });
  def('COLUMN', (args, ctx, eng) => { if (!args.length || args[0].k === 'blank') return ctx.c + 1; if (args[0].k !== 'ref') { const v = eng.ev(args[0], ctx); if (isRng(v)) return v.c1 + 1; throw E.value; } return args[0].t.c1 + 1; }, { lazy: true });
  def('ROWS', (a) => (isRng(a[0]) ? a[0].fullRows : isArr(a[0]) ? a[0].length : 1), { min: 1 });
  def('COLUMNS', (a) => (isRng(a[0]) ? a[0].fullCols : isArr(a[0]) ? (a[0][0] || []).length : 1), { min: 1 });
  def('OFFSET', (a, c) => {
    const base = a[0]; if (!isRng(base)) throw E.value;
    const dr = Math.trunc(N(a, 1, c)); const dc = Math.trunc(N(a, 2, c));
    const h = a.length > 3 && a[3] !== null ? Math.trunc(N(a, 3, c)) : base.fullRows; const w = a.length > 4 && a[4] !== null ? Math.trunc(N(a, 4, c)) : base.fullCols;
    const r1 = base.r1 + dr; const c1 = base.c1 + dc;
    if (r1 < 0 || c1 < 0 || h < 1 || w < 1) throw E.ref;
    return new Rng(base.eng, base.si, r1, c1, r1 + h - 1, c1 + w - 1);
  }, { min: 3 });
  def('INDIRECT', (a, c, eng) => {
    const s = T(a, 0, c); let toks;
    try { toks = tokenize(s.trim()); } catch (e) { throw E.ref; }
    if (toks.length !== 1 || toks[0].t !== 'ref') throw E.ref;
    const t = toks[0]; const si = eng.sheetIndex(t, c);
    return new Rng(eng, si, t.r1, t.c1, t.r2, t.c2);
  }, { min: 1 });
  def('ADDRESS', (a, c) => { const r = N(a, 0, c); const col = N(a, 1, c); const ab = N(a, 2, c, 1); const sh = a.length > 4 ? T(a, 4, c) : ''; const ar = ab === 1 || ab === 2; const ac = ab === 1 || ab === 3; return (sh ? quoteSheet(sh) + '!' : '') + (ac ? '$' : '') + colName(col - 1) + (ar ? '$' : '') + r; }, { min: 2 });
  def('TRANSPOSE', (a) => { const m = toArr(a[0]); return (m[0] || []).map((_, j) => m.map((row) => row[j])); }, { min: 1 });
  def('ERROR.TYPE', (a, c) => { let v; try { v = scalar(a[0], c); } catch (e) { v = e; } const codes = ['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A']; if (!isErr(v)) throw E.na; return codes.indexOf(v.code) + 1 || 8; }, { errOk: true, min: 1 });

  // ---------- bantuan fungsi (untuk saran saat mengetik) ----------
  const HELP = {
    SUM: ['angka1, [angka2], …', 'Menjumlahkan angka'], AVERAGE: ['angka1, [angka2], …', 'Rata-rata'], MIN: ['angka1, …', 'Nilai terkecil'], MAX: ['angka1, …', 'Nilai terbesar'],
    COUNT: ['nilai1, …', 'Menghitung sel berisi angka'], COUNTA: ['nilai1, …', 'Menghitung sel yang tidak kosong'], COUNTBLANK: ['rentang', 'Menghitung sel kosong'],
    IF: ['kondisi, [jika_benar], [jika_salah]', 'Pilih hasil berdasarkan kondisi'], IFS: ['kondisi1, hasil1, …', 'Beberapa kondisi berurutan'],
    IFERROR: ['nilai, jika_error', 'Ganti hasil error'], IFNA: ['nilai, jika_na', 'Ganti hasil #N/A'], AND: ['logika1, …', 'BENAR jika semua benar'], OR: ['logika1, …', 'BENAR jika salah satu benar'], NOT: ['logika', 'Membalik BENAR/SALAH'],
    SUMIF: ['rentang, kriteria, [rentang_jumlah]', 'Jumlah dengan satu syarat'], SUMIFS: ['rentang_jumlah, rentang1, kriteria1, …', 'Jumlah dengan banyak syarat'],
    COUNTIF: ['rentang, kriteria', 'Hitung dengan satu syarat'], COUNTIFS: ['rentang1, kriteria1, …', 'Hitung dengan banyak syarat'],
    AVERAGEIF: ['rentang, kriteria, [rentang_rata]', 'Rata-rata dengan syarat'], AVERAGEIFS: ['rentang_rata, rentang1, kriteria1, …', 'Rata-rata banyak syarat'],
    MAXIFS: ['rentang_maks, rentang1, kriteria1, …', 'Maks dengan syarat'], MINIFS: ['rentang_min, rentang1, kriteria1, …', 'Min dengan syarat'],
    VLOOKUP: ['nilai_cari, tabel, no_kolom, [perkiraan]', 'Cari ke bawah di kolom pertama tabel (pakai FALSE untuk persis)'], HLOOKUP: ['nilai_cari, tabel, no_baris, [perkiraan]', 'Cari ke samping di baris pertama'],
    XLOOKUP: ['nilai_cari, rentang_cari, rentang_hasil, [jika_tidak_ada], [mode], [arah]', 'Pencarian modern, persis secara bawaan'],
    MATCH: ['nilai_cari, rentang, [jenis]', 'Posisi nilai dalam rentang (0 = persis)'], XMATCH: ['nilai_cari, rentang, [mode], [arah]', 'Posisi nilai (persis secara bawaan)'],
    INDEX: ['rentang, baris, [kolom]', 'Ambil nilai di posisi tertentu'], CHOOSE: ['indeks, nilai1, nilai2, …', 'Pilih nilai ke-n'],
    ROUND: ['angka, digit', 'Membulatkan'], ROUNDUP: ['angka, digit', 'Membulatkan ke atas'], ROUNDDOWN: ['angka, digit', 'Membulatkan ke bawah'], INT: ['angka', 'Bilangan bulat ke bawah'], ABS: ['angka', 'Nilai mutlak'],
    MOD: ['angka, pembagi', 'Sisa bagi'], POWER: ['angka, pangkat', 'Pangkat'], SQRT: ['angka', 'Akar kuadrat'], CEILING: ['angka, kelipatan', 'Bulatkan ke atas ke kelipatan'], FLOOR: ['angka, kelipatan', 'Bulatkan ke bawah ke kelipatan'], MROUND: ['angka, kelipatan', 'Bulatkan ke kelipatan terdekat'],
    SUMPRODUCT: ['larik1, [larik2], …', 'Jumlah hasil kali'], PRODUCT: ['angka1, …', 'Hasil kali'], MEDIAN: ['angka1, …', 'Nilai tengah'], LARGE: ['rentang, k', 'Nilai terbesar ke-k'], SMALL: ['rentang, k', 'Nilai terkecil ke-k'], RANK: ['angka, rentang, [urutan]', 'Peringkat angka'],
    STDEV: ['angka1, …', 'Simpangan baku sampel'], SUBTOTAL: ['kode_fungsi, rentang1, …', 'Subtotal (109 = jumlah, abaikan baris tersembunyi)'],
    CONCAT: ['teks1, …', 'Gabung teks'], CONCATENATE: ['teks1, …', 'Gabung teks'], TEXTJOIN: ['pemisah, abaikan_kosong, teks1, …', 'Gabung teks dengan pemisah'],
    LEFT: ['teks, [jumlah]', 'Karakter dari kiri'], RIGHT: ['teks, [jumlah]', 'Karakter dari kanan'], MID: ['teks, mulai, jumlah', 'Karakter dari tengah'], LEN: ['teks', 'Panjang teks'],
    UPPER: ['teks', 'Huruf besar'], LOWER: ['teks', 'Huruf kecil'], PROPER: ['teks', 'Huruf Awal Kapital'], TRIM: ['teks', 'Hapus spasi berlebih'],
    SUBSTITUTE: ['teks, lama, baru, [ke-n]', 'Ganti teks'], REPLACE: ['teks, mulai, jumlah, baru', 'Ganti sebagian teks'], FIND: ['cari, teks, [mulai]', 'Posisi teks (huruf besar/kecil dibedakan)'], SEARCH: ['cari, teks, [mulai]', 'Posisi teks (tanpa beda huruf)'],
    TEXT: ['nilai, format', 'Ubah angka jadi teks berformat, mis. "dd/mm/yyyy" atau "#,##0"'], VALUE: ['teks', 'Ubah teks jadi angka'], REPT: ['teks, jumlah', 'Ulangi teks'],
    TEXTBEFORE: ['teks, pemisah, [ke-n]', 'Teks sebelum pemisah'], TEXTAFTER: ['teks, pemisah, [ke-n]', 'Teks sesudah pemisah'],
    TODAY: ['', 'Tanggal hari ini'], NOW: ['', 'Tanggal dan jam sekarang'], DATE: ['tahun, bulan, hari', 'Membuat tanggal'], YEAR: ['tanggal', 'Tahun'], MONTH: ['tanggal', 'Bulan'], DAY: ['tanggal', 'Hari (tanggal)'],
    WEEKDAY: ['tanggal, [jenis]', 'Hari dalam minggu'], EOMONTH: ['tanggal, bulan', 'Akhir bulan'], EDATE: ['tanggal, bulan', 'Tanggal n bulan lagi'], DATEDIF: ['awal, akhir, satuan', 'Selisih tanggal: "Y", "M", "D"'],
    NETWORKDAYS: ['awal, akhir, [libur]', 'Jumlah hari kerja'], WORKDAY: ['awal, hari, [libur]', 'Tanggal setelah n hari kerja'], DAYS: ['akhir, awal', 'Selisih hari'],
    ISBLANK: ['nilai', 'Apakah kosong'], ISNUMBER: ['nilai', 'Apakah angka'], ISTEXT: ['nilai', 'Apakah teks'], ISERROR: ['nilai', 'Apakah error'],
    ROW: ['[ref]', 'Nomor baris'], COLUMN: ['[ref]', 'Nomor kolom'], ROWS: ['rentang', 'Jumlah baris'], COLUMNS: ['rentang', 'Jumlah kolom'], OFFSET: ['ref, baris, kolom, [tinggi], [lebar]', 'Rentang bergeser'], INDIRECT: ['teks_ref', 'Ref dari teks'],
  };

  const HELP_EN = {
    SUM: ['number1, [number2], …', 'Adds numbers'], AVERAGE: ['number1, [number2], …', 'Average'], MIN: ['number1, …', 'Smallest value'], MAX: ['number1, …', 'Largest value'],
    COUNT: ['value1, …', 'Counts cells with numbers'], COUNTA: ['value1, …', 'Counts non-empty cells'], COUNTBLANK: ['range', 'Counts empty cells'],
    IF: ['condition, [if_true], [if_false]', 'Choose a result based on a condition'], IFS: ['condition1, result1, …', 'Several conditions in order'],
    IFERROR: ['value, if_error', 'Replace an error result'], IFNA: ['value, if_na', 'Replace a #N/A result'], AND: ['logical1, …', 'TRUE if all are true'], OR: ['logical1, …', 'TRUE if any is true'], NOT: ['logical', 'Reverses TRUE/FALSE'],
    SUMIF: ['range, criteria, [sum_range]', 'Sum with one condition'], SUMIFS: ['sum_range, range1, criteria1, …', 'Sum with several conditions'],
    COUNTIF: ['range, criteria', 'Count with one condition'], COUNTIFS: ['range1, criteria1, …', 'Count with several conditions'],
    AVERAGEIF: ['range, criteria, [average_range]', 'Average with a condition'], AVERAGEIFS: ['average_range, range1, criteria1, …', 'Average with several conditions'],
    MAXIFS: ['max_range, range1, criteria1, …', 'Max with conditions'], MINIFS: ['min_range, range1, criteria1, …', 'Min with conditions'],
    VLOOKUP: ['lookup_value, table, col_index, [approximate]', 'Look down the first column of a table (use FALSE for exact)'], HLOOKUP: ['lookup_value, table, row_index, [approximate]', 'Look across the first row'],
    XLOOKUP: ['lookup_value, lookup_range, return_range, [if_not_found], [mode], [direction]', 'Modern lookup, exact by default'],
    MATCH: ['lookup_value, range, [type]', 'Position of a value in a range (0 = exact)'], XMATCH: ['lookup_value, range, [mode], [direction]', 'Position of a value (exact by default)'],
    INDEX: ['range, row, [column]', 'Value at a given position'], CHOOSE: ['index, value1, value2, …', 'Pick the n-th value'],
    ROUND: ['number, digits', 'Rounds a number'], ROUNDUP: ['number, digits', 'Rounds up'], ROUNDDOWN: ['number, digits', 'Rounds down'], INT: ['number', 'Rounds down to an integer'], ABS: ['number', 'Absolute value'],
    MOD: ['number, divisor', 'Remainder'], POWER: ['number, power', 'Power'], SQRT: ['number', 'Square root'], CEILING: ['number, multiple', 'Round up to a multiple'], FLOOR: ['number, multiple', 'Round down to a multiple'], MROUND: ['number, multiple', 'Round to the nearest multiple'],
    SUMPRODUCT: ['array1, [array2], …', 'Sum of products'], PRODUCT: ['number1, …', 'Product'], MEDIAN: ['number1, …', 'Middle value'], LARGE: ['range, k', 'k-th largest value'], SMALL: ['range, k', 'k-th smallest value'], RANK: ['number, range, [order]', 'Rank of a number'],
    STDEV: ['number1, …', 'Sample standard deviation'], SUBTOTAL: ['function_code, range1, …', 'Subtotal (109 = sum, ignore hidden rows)'],
    CONCAT: ['text1, …', 'Joins text'], CONCATENATE: ['text1, …', 'Joins text'], TEXTJOIN: ['delimiter, ignore_empty, text1, …', 'Joins text with a delimiter'],
    LEFT: ['text, [count]', 'Characters from the left'], RIGHT: ['text, [count]', 'Characters from the right'], MID: ['text, start, count', 'Characters from the middle'], LEN: ['text', 'Length of text'],
    UPPER: ['text', 'Upper case'], LOWER: ['text', 'Lower case'], PROPER: ['text', 'Capitalize Each Word'], TRIM: ['text', 'Removes extra spaces'],
    SUBSTITUTE: ['text, old, new, [instance]', 'Replaces text'], REPLACE: ['text, start, count, new', 'Replaces part of a text'], FIND: ['find, text, [start]', 'Position of text (case-sensitive)'], SEARCH: ['find, text, [start]', 'Position of text (not case-sensitive)'],
    TEXT: ['value, format', 'Turns a number into formatted text, e.g. "dd/mm/yyyy" or "#,##0"'], VALUE: ['text', 'Turns text into a number'], REPT: ['text, count', 'Repeats text'],
    TEXTBEFORE: ['text, delimiter, [instance]', 'Text before a delimiter'], TEXTAFTER: ['text, delimiter, [instance]', 'Text after a delimiter'],
    TODAY: ['', "Today's date"], NOW: ['', 'Current date and time'], DATE: ['year, month, day', 'Makes a date'], YEAR: ['date', 'Year'], MONTH: ['date', 'Month'], DAY: ['date', 'Day of the month'],
    WEEKDAY: ['date, [type]', 'Day of the week'], EOMONTH: ['date, months', 'End of month'], EDATE: ['date, months', 'Date n months later'], DATEDIF: ['start, end, unit', 'Difference between dates: "Y", "M", "D"'],
    NETWORKDAYS: ['start, end, [holidays]', 'Number of working days'], WORKDAY: ['start, days, [holidays]', 'Date after n working days'], DAYS: ['end, start', 'Days between dates'],
    ISBLANK: ['value', 'Is it empty'], ISNUMBER: ['value', 'Is it a number'], ISTEXT: ['value', 'Is it text'], ISERROR: ['value', 'Is it an error'],
    ROW: ['[ref]', 'Row number'], COLUMN: ['[ref]', 'Column number'], ROWS: ['range', 'Number of rows'], COLUMNS: ['range', 'Number of columns'], OFFSET: ['ref, rows, cols, [height], [width]', 'Shifted range'], INDIRECT: ['ref_text', 'Reference from text'],
  };

  G.SheetFormula = {
    Engine, FErr, E, isErr, parse, tokenize, transformRefs, shiftFormula, structuralFormula, renameSheetInFormula, normalizeFormula, refsIn,
    colName, colIndex, addr, rangeAddr, quoteSheet, KEY, MAXR, MAXC, FN, HELP, HELP_EN, cmp, toStr,
    fnNames: () => Object.keys(FN).sort(),
  };
})(typeof window !== 'undefined' ? window : globalThis);
