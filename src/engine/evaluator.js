// Εκτίμηση του συντακτικού δέντρου: αναφορές, τελεστές με «εκπομπή» πινάκων (broadcasting), ονόματα,
// δομημένες αναφορές πινάκων, LET/LAMBDA, κλήση συναρτήσεων με αυτόματη «ανύψωση» σε πίνακες (lifting).
import { key, keyRow, keyCol, MAX_ROWS, MAX_COLS } from './address.js';
import { ERR, XErr, XArray, XRef, XUnion, XLambda, isErr, isArr, isRef, toNumber, toText, compare, MISSING } from './values.js';
import { registerAll } from './functions/index.js';

export { MISSING };

export class Evaluator {
  constructor(wb) {
    this.wb = wb;
    this.functions = new Map();
    this.nameStack = new Set();
    registerAll(this);
  }
  /**
   * Καταχώριση συνάρτησης.
   * opts.min/max: πλήθος ορισμάτων · opts.lazy: παίρνει τους κόμβους (όχι τιμές)
   * opts.lift: true ή πίνακας θέσεων — τα ορίσματα αυτά είναι βαθμωτά· πίνακας → αποτέλεσμα στοιχείο-προς-στοιχείο
   */
  def(name, fn, opts = {}) {
    const d = { name, fn, min: opts.min ?? 0, max: opts.max ?? (opts.min ?? 0), lazy: !!opts.lazy, lift: opts.lift, refs: opts.refs, volatile: !!opts.volatile, cat: opts.cat };
    if (opts.max === Infinity || opts.varargs) d.max = 255;
    this.functions.set(name.toUpperCase(), d);
    for (const a of opts.alias || []) this.functions.set(a.toUpperCase(), d);
  }

  /* ---------- είσοδος ---------- */
  evalFormula(ast, si, r, c) {
    const ctx = { ev: this, wb: this.wb, si, r, c, scope: null };
    let v = this.eval(ast, ctx);
    return this.finish(v);
  }
  finish(v) {
    if (v === MISSING) return 0;
    if (isRef(v)) v = this.deref(v);
    if (v instanceof XUnion) return ERR.VALUE;
    if (v instanceof XLambda) return ERR.CALC;
    if (v == null) return 0;
    if (isArr(v)) {
      if (!v.rows || !v.cols) return ERR.CALC;
      v = v.map((x) => (x == null || x === MISSING ? 0 : x instanceof XLambda ? ERR.CALC : typeof x === 'number' && !Number.isFinite(x) ? ERR.NUM : x));
      if (v.rows === 1 && v.cols === 1) return v.get(0, 0);
      return v;
    }
    if (typeof v === 'number' && !Number.isFinite(v)) return ERR.NUM;
    return v;
  }

  /* ---------- αναφορές ---------- */
  sheetOf(name, ctx) { if (name == null) return ctx.si; const i = this.wb.sheetIndex(name); return i; }
  /** Τιμή ενός κελιού. */
  cellValue(si, r, c) { return this.wb.getValue(si, r, c); }
  /** Αναφορά → βαθμωτή τιμή (1 κελί) ή πίνακας. */
  deref(ref) {
    if (!isRef(ref)) return ref;
    if (ref.sheetEnd != null && ref.sheetEnd !== ref.sheet) return ERR.VALUE;
    if (ref.single) return this.cellValue(ref.sheet, ref.r1, ref.c1);
    return this.grid(ref);
  }
  /** Οι τιμές μιας περιοχής ως πίνακας· οι ολόκληρες στήλες/γραμμές περιορίζονται στη χρησιμοποιούμενη περιοχή. */
  grid(ref) {
    if (!isRef(ref)) return isArr(ref) ? ref : new XArray([[ref]]);
    const { r1, c1 } = ref; let { r2, c2 } = ref;
    if ((r2 - r1 + 1) * (c2 - c1 + 1) > 65536) {
      const u = this.wb.sheets[ref.sheet]?.usedRange();
      r2 = Math.max(r1, Math.min(r2, u ? u.r2 : r1)); c2 = Math.max(c1, Math.min(c2, u ? u.c2 : c1));
    }
    const data = new Array(r2 - r1 + 1);
    for (let r = r1; r <= r2; r++) { const row = new Array(c2 - c1 + 1); for (let c = c1; c <= c2; c++) row[c - c1] = this.cellValue(ref.sheet, r, c); data[r - r1] = row; }
    return new XArray(data);
  }
  /** Επανάληψη μόνο στα μη κενά κελιά μιας περιοχής (αραιά, με σειρά γραμμών). fn(v, r, c, si). */
  eachCell(ref, fn) {
    const last = ref.sheetEnd ?? ref.sheet;
    for (let s = Math.min(ref.sheet, last); s <= Math.max(ref.sheet, last); s++) {
      const sh = this.wb.sheets[s]; if (!sh) continue;
      const area = (ref.r2 - ref.r1 + 1) * (ref.c2 - ref.c1 + 1);
      if (area <= 4096 || area <= (sh.cells.size + sh.spill.size) * 2) {
        for (let r = ref.r1; r <= ref.r2; r++) for (let c = ref.c1; c <= ref.c2; c++) { const v = this.cellValue(s, r, c); if (v != null) fn(v, r, c, s); }
      } else {
        const keys = [];
        const take = (k) => { const r = keyRow(k); const c = keyCol(k); if (r >= ref.r1 && r <= ref.r2 && c >= ref.c1 && c <= ref.c2) keys.push(k); };
        for (const k of sh.cells.keys()) take(k); for (const k of sh.spill.keys()) take(k);
        keys.sort((a, b) => a - b);
        for (const k of keys) { const v = this.cellValue(s, keyRow(k), keyCol(k)); if (v != null) fn(v, keyRow(k), keyCol(k), s); }
      }
    }
  }

  /* ---------- εκτίμηση ---------- */
  eval(n, ctx) {
    switch (n.t) {
      case 'num': case 'str': case 'bool': return n.v;
      case 'err': return n.v;
      case 'missing': return MISSING;
      case 'ref': {
        const s = this.sheetOf(n.sheet, ctx); if (s < 0) return ERR.REF;
        const x = new XRef(s, n.r, n.c); if (n.sheet2) { const s2 = this.wb.sheetIndex(n.sheet2); if (s2 < 0) return ERR.REF; x.sheetEnd = s2; } return x;
      }
      case 'range': {
        const s = this.sheetOf(n.sheet, ctx); if (s < 0) return ERR.REF;
        const x = new XRef(s, Math.min(n.a.r, n.b.r), Math.min(n.a.c, n.b.c), Math.max(n.a.r, n.b.r), Math.max(n.a.c, n.b.c));
        if (n.sheet2) { const s2 = this.wb.sheetIndex(n.sheet2); if (s2 < 0) return ERR.REF; x.sheetEnd = s2; } return x;
      }
      case 'name': return this.resolveName(n, ctx);
      case 'func': return this.callFunc(n, ctx);
      case 'call': {
        const f = n.fn.t === 'name' ? this.resolveName(n.fn, ctx) : this.eval(n.fn, ctx);
        if (!(f instanceof XLambda)) return isErr(f) ? f : ERR.VALUE;
        return this.callLambda(f, n.args.map((a) => this.eval(a, ctx)));
      }
      case 'paren': return this.eval(n.e, ctx);
      case 'un': { const v = this.val(this.eval(n.e, ctx)); return this.map1(v, (x) => { const k = num0(x); return isErr(k) ? k : -k; }); }
      case 'pct': { const v = this.val(this.eval(n.e, ctx)); return this.map1(v, (x) => { const k = num0(x); return isErr(k) ? k : k / 100; }); }
      case 'at': { const v = this.eval(n.e, ctx); return this.implicit(v, ctx); }
      case 'bin': return this.binary(n.op, this.val(this.eval(n.a, ctx)), this.val(this.eval(n.b, ctx)));
      case 'arr': return new XArray(n.v.map((row) => row.slice()));
      case 'union': {
        const refs = []; for (const x of n.refs) { const v = this.eval(x, ctx); if (isRef(v)) refs.push(v); else if (v instanceof XUnion) refs.push(...v.refs); else return isErr(v) ? v : ERR.VALUE; }
        return new XUnion(refs);
      }
      case 'isect': {
        const a = this.eval(n.a, ctx); const b = this.eval(n.b, ctx);
        if (!isRef(a) || !isRef(b)) return isErr(a) ? a : isErr(b) ? b : ERR.VALUE;
        if (a.sheet !== b.sheet) return ERR.VALUE;
        const r1 = Math.max(a.r1, b.r1); const c1 = Math.max(a.c1, b.c1); const r2 = Math.min(a.r2, b.r2); const c2 = Math.min(a.c2, b.c2);
        return r1 > r2 || c1 > c2 ? ERR.NULL : new XRef(a.sheet, r1, c1, r2, c2);
      }
      case 'rangeop': {
        const a = this.eval(n.a, ctx); const b = this.eval(n.b, ctx);
        if (!isRef(a) || !isRef(b)) return isErr(a) ? a : isErr(b) ? b : ERR.VALUE;
        if (a.sheet !== b.sheet) return ERR.VALUE;
        return new XRef(a.sheet, Math.min(a.r1, b.r1), Math.min(a.c1, b.c1), Math.max(a.r2, b.r2), Math.max(a.c2, b.c2));
      }
      case 'spillref': {
        const a = this.eval(n.e, ctx); if (!isRef(a)) return isErr(a) ? a : ERR.REF;
        const sh = this.wb.sheets[a.sheet]; const k = key(a.r1, a.c1);
        this.cellValue(a.sheet, a.r1, a.c1); // υπολογισμός πρώτα
        const ext = sh.spills.get(k); if (!ext) return sh.cells.get(k)?.f != null ? a : ERR.REF;
        if (ext.blocked) return ERR.SPILL;
        return new XRef(a.sheet, a.r1, a.c1, a.r1 + ext.rows - 1, a.c1 + ext.cols - 1);
      }
      case 'sref': return this.structRef(n.v, ctx);
      default: return ERR.VALUE;
    }
  }
  /** Τιμή για υπολογισμό (αναφορές → τιμές). */
  val(v) { if (isRef(v)) return this.deref(v); if (v instanceof XUnion) return ERR.VALUE; if (v === MISSING) return null; return v; }
  /** Σιωπηρή τομή (@): η τιμή στη γραμμή/στήλη του κελιού. */
  implicit(v, ctx) {
    if (isRef(v)) {
      if (v.single) return this.cellValue(v.sheet, v.r1, v.c1);
      if (v.c1 === v.c2 && ctx.r >= v.r1 && ctx.r <= v.r2) return this.cellValue(v.sheet, ctx.r, v.c1);
      if (v.r1 === v.r2 && ctx.c >= v.c1 && ctx.c <= v.c2) return this.cellValue(v.sheet, v.r1, ctx.c);
      return ERR.VALUE;
    }
    if (isArr(v)) return v.get(0, 0);
    return v;
  }
  map1(v, fn) { return isArr(v) ? v.map((x) => fn(x)) : fn(v); }
  /** Εκπομπή δύο τελεστέων σε κοινό μέγεθος (όπως το Excel: διάσταση 1 επεκτείνεται, τα υπόλοιπα → #N/A). */
  broadcast(a, b, fn) {
    if (!isArr(a) && !isArr(b)) return fn(a, b);
    const ra = isArr(a) ? a.rows : 1; const ca = isArr(a) ? a.cols : 1; const rb = isArr(b) ? b.rows : 1; const cb = isArr(b) ? b.cols : 1;
    const R = Math.max(ra, rb); const C = Math.max(ca, cb);
    const out = new Array(R);
    for (let r = 0; r < R; r++) { const row = new Array(C); for (let c = 0; c < C; c++) row[c] = fn(pick(a, r, c), pick(b, r, c)); out[r] = row; }
    return new XArray(out);
  }
  binary(op, a, b) {
    return this.broadcast(a, b, (x, y) => {
      if (isErr(x)) return x; if (isErr(y)) return y;
      switch (op) {
        case '+': case '-': case '*': case '/': case '^': {
          const p = num0(x); if (isErr(p)) return p; const q = num0(y); if (isErr(q)) return q;
          let r;
          if (op === '+') r = p + q; else if (op === '-') r = p - q; else if (op === '*') r = p * q;
          else if (op === '/') { if (q === 0) return ERR.DIV0; r = p / q; }
          else { if (p === 0 && q === 0) return ERR.NUM; if (p === 0 && q < 0) return ERR.DIV0; r = Math.pow(p, q); }
          return Number.isFinite(r) ? r : ERR.NUM;
        }
        case '&': { const s = toText(x); const t = toText(y); return s + t; }
        default: {
          const k = compare(x, y);
          switch (op) { case '=': return k === 0; case '<>': return k !== 0; case '<': return k < 0; case '>': return k > 0; case '<=': return k <= 0; case '>=': return k >= 0; }
          return ERR.VALUE;
        }
      }
    });
  }

  /* ---------- ονόματα / πίνακες ---------- */
  resolveName(n, ctx) {
    const nm = n.name.toLowerCase();
    if (!n.sheet) for (let s = ctx.scope; s; s = s.parent) if (s.vars.has(nm)) return s.vars.get(nm);
    const si = n.sheet ? this.wb.sheetIndex(n.sheet) : ctx.si;
    const def = this.wb.getName(n.name, si);
    if (def) {
      if (isErr(def.ast)) return def.ast;
      const k = (def.sheet ?? '') + '!' + nm; if (this.nameStack.has(k)) return ERR.REF;
      this.nameStack.add(k);
      try { return this.eval(def.ast, { ev: this, wb: this.wb, si: def.sheet ?? ctx.si, r: ctx.r, c: ctx.c, scope: null }); } finally { this.nameStack.delete(k); }
    }
    const t = this.table(n.name); if (t) return this.tableArea(t, '#Data');
    return ERR.NAME;
  }
  table(name) { const n = String(name).toLowerCase(); return this.wb.tables.find((t) => t.name.toLowerCase() === n); }
  tableAt(si, r, c) { return this.wb.tables.find((t) => t.sheet === si && r >= t.r1 && r <= t.r2 && c >= t.c1 && c <= t.c2); }
  tableArea(t, spec, ctx) {
    const hdr = t.header !== false ? 1 : 0; const tot = t.totals ? 1 : 0;
    switch (spec.toLowerCase()) {
      case '#all': return new XRef(t.sheet, t.r1, t.c1, t.r2, t.c2);
      case '#headers': return hdr ? new XRef(t.sheet, t.r1, t.c1, t.r1, t.c2) : ERR.REF;
      case '#totals': return tot ? new XRef(t.sheet, t.r2, t.c1, t.r2, t.c2) : ERR.REF;
      case '#this row': return ctx && ctx.r >= t.r1 + hdr && ctx.r <= t.r2 - tot ? new XRef(t.sheet, ctx.r, t.c1, ctx.r, t.c2) : ERR.VALUE;
      default: return new XRef(t.sheet, t.r1 + hdr, t.c1, Math.max(t.r1 + hdr, t.r2 - tot), t.c2);
    }
  }
  /** Δομημένες αναφορές: Πίνακας1[Στήλη], Πίνακας1[[#Headers],[Α]:[Β]], [@Στήλη], Πίνακας1[#All]. */
  structRef(txt, ctx) {
    const i = txt.indexOf('['); const tname = txt.slice(0, i); let inner = txt.slice(i + 1, -1).trim();
    const t = tname ? this.table(tname) : this.tableAt(ctx.si, ctx.r, ctx.c);
    if (!t) return ERR.REF;
    let specials = []; let c1 = null; let c2 = null;
    if (inner.startsWith('@')) { specials.push('#This Row'); inner = inner.slice(1).trim(); if (inner.startsWith('[')) inner = inner; else if (inner) inner = '[' + inner + ']'; }
    const parts = inner.startsWith('[') ? splitTop(inner) : inner ? ['[' + inner + ']'] : [];
    for (const p of parts) {
      if (p === ':') continue;
      const s = unesc(p.replace(/^\[|\]$/g, '').trim());
      if (s.startsWith('#')) specials.push(s);
      else { const ci = t.columns.findIndex((x) => x.toLowerCase() === s.toLowerCase()); if (ci < 0) return ERR.REF; if (c1 == null) c1 = ci; else c2 = ci; }
    }
    // [Α]:[Β]
    if (c2 == null) c2 = c1;
    let area;
    if (!specials.length) area = this.tableArea(t, '#Data', ctx);
    else {
      const rs = specials.map((s) => this.tableArea(t, s, ctx)); if (rs.some(isErr)) return rs.find(isErr);
      area = new XRef(t.sheet, Math.min(...rs.map((x) => x.r1)), t.c1, Math.max(...rs.map((x) => x.r2)), t.c2);
    }
    if (isErr(area)) return area;
    if (c1 != null) { area.c1 = t.c1 + Math.min(c1, c2); area.c2 = t.c1 + Math.max(c1, c2); }
    return area;
  }

  /* ---------- συναρτήσεις ---------- */
  callFunc(n, ctx) {
    const name = n.name;
    // μεταβλητή LET ή όνομα που είναι λάμδα
    const lname = name.toLowerCase();
    for (let s = ctx.scope; s; s = s.parent) if (s.vars.has(lname)) { const f = s.vars.get(lname); return f instanceof XLambda ? this.callLambda(f, n.args.map((a) => this.eval(a, ctx))) : ERR.VALUE; }
    const def = this.functions.get(name);
    if (!def) {
      const nd = this.wb.getName(name, ctx.si);
      if (nd) { const f = this.resolveName({ name, sheet: null }, ctx); if (f instanceof XLambda) return this.callLambda(f, n.args.map((a) => this.eval(a, ctx))); return isErr(f) ? f : ERR.VALUE; }
      return ERR.NAME;
    }
    if (n.args.length < def.min || n.args.length > def.max) return ERR.VALUE;
    if (def.lazy) return this.run(def, ctx, n.args);
    const args = n.args.map((a) => this.eval(a, ctx));
    if (def.lift) return this.lifted(def, ctx, args);
    return this.run(def, ctx, args);
  }
  run(def, ctx, args) {
    try { const v = def.fn(ctx, ...args); return typeof v === 'number' && !Number.isFinite(v) ? ERR.NUM : v; }
    catch (e) { if (e instanceof XErr) return e; throw e; }
  }
  /** Ανύψωση: όπου βαθμωτό όρισμα είναι πίνακας/περιοχή, η συνάρτηση εφαρμόζεται σε κάθε στοιχείο. */
  lifted(def, ctx, args) {
    const pos = def.lift === true ? args.map((_, i) => i) : def.lift.filter((i) => i < args.length);
    let R = 1; let C = 1; let any = false;
    for (const i of pos) {
      let v = args[i];
      if (isRef(v)) { v = v.single && v.sheetEnd == null ? this.cellValue(v.sheet, v.r1, v.c1) : this.deref(v); args[i] = v; }
      if (v instanceof XUnion) args[i] = ERR.VALUE;
      if (isArr(v)) { if (v.rows === 1 && v.cols === 1) args[i] = v.get(0, 0); else { any = true; R = Math.max(R, v.rows); C = Math.max(C, v.cols); } }
    }
    if (!any) return this.run(def, ctx, args);
    const out = new Array(R);
    for (let r = 0; r < R; r++) {
      const row = new Array(C);
      for (let c = 0; c < C; c++) { const a = args.slice(); for (const i of pos) if (isArr(a[i])) a[i] = pick(a[i], r, c); row[c] = this.run(def, ctx, a); if (isArr(row[c])) row[c] = row[c].get(0, 0); else if (isRef(row[c])) row[c] = this.val(row[c]); }
      out[r] = row;
    }
    return new XArray(out);
  }
  callLambda(f, args) {
    if (!(f instanceof XLambda)) return ERR.VALUE;
    if (args.length > f.params.length) return ERR.VALUE;
    const vars = new Map(); f.params.forEach((p, i) => vars.set(p, i < args.length ? args[i] : MISSING));
    const base = f.scope; const ctx = { ...base, scope: { vars, parent: base.scope } };
    this.depth = (this.depth || 0) + 1;
    try { if (this.depth > 1024) return ERR.NUM; return this.eval(f.body, ctx); } finally { this.depth--; }
  }
}

function pick(a, r, c) {
  if (!isArr(a)) return a;
  const rr = a.rows === 1 ? 0 : r; const cc = a.cols === 1 ? 0 : c;
  if (rr >= a.rows || cc >= a.cols) return ERR.NA;
  return a.data[rr][cc];
}
function num0(x) { if (x === MISSING) return 0; return toNumber(x); }
function splitTop(s) {
  // «[[#Headers],[Α]:[Β]]» → ['[#Headers]', '[Α]', ':', '[Β]']
  if (s.startsWith('[') && s.endsWith(']') && isWrapped(s)) s = s.slice(1, -1);
  const out = []; let depth = 0; let cur = '';
  for (let i = 0; i < s.length; i++) {
    const ch = s[i];
    if (ch === "'" && i + 1 < s.length) { cur += ch + s[++i]; continue; }
    if (ch === '[') { depth++; cur += ch; continue; }
    if (ch === ']') { depth--; cur += ch; if (!depth) { out.push(cur.trim()); cur = ''; } continue; }
    if (!depth && ch === ',') continue;
    if (!depth && ch === ':') { out.push(':'); continue; }
    if (!depth && /\s/.test(ch)) continue;
    cur += ch;
  }
  if (cur.trim()) out.push('[' + cur.trim() + ']');
  return out;
}
function isWrapped(s) { let d = 0; for (let i = 0; i < s.length; i++) { if (s[i] === "'") { i++; continue; } if (s[i] === '[') d++; else if (s[i] === ']') { d--; if (d === 0 && i < s.length - 1) return false; } } return true; }
const unesc = (s) => s.replace(/'(.)/g, '$1');
export { MAX_ROWS, MAX_COLS };
