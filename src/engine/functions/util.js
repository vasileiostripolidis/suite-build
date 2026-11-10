// Βοηθητικά για τις βιβλιοθήκες συναρτήσεων. Οι μετατροπές «πετούν» XErr, που η κλήση μετατρέπει σε αποτέλεσμα.
import { ERR, XErr, XArray, XRef, XUnion, XLambda, isErr, isArr, isRef, toNumber, toText, toBool, compare, parseNumberText, MISSING } from '../values.js';

export { ERR, XErr, XArray, XRef, XUnion, XLambda, isErr, isArr, isRef, MISSING, compare, toText };
export const isMissing = (v) => v === MISSING;
export const fail = (e = ERR.VALUE) => { throw e; };

/** Βαθμωτή τιμή από όρισμα (αναφορά ενός κελιού, πίνακας 1×1). */
export function scalar(ctx, v) {
  if (v === MISSING || v === undefined) return null;
  if (isRef(v)) { if (v.single && v.sheetEnd == null) return ctx.ev.cellValue(v.sheet, v.r1, v.c1); throw ERR.VALUE; }
  if (isArr(v)) { if (v.rows === 1 && v.cols === 1) return v.get(0, 0); throw ERR.VALUE; }
  if (v instanceof XUnion || v instanceof XLambda) throw ERR.VALUE;
  return v;
}
const absent = (v) => v === MISSING || v === undefined;
export function num(ctx, v, def) {
  if (absent(v) && def !== undefined) return def;
  const s = scalar(ctx, v);
  const n = toNumber(s); if (isErr(n)) throw n; return n;
}
export const int = (ctx, v, def) => Math.trunc(num(ctx, v, def));
export function str(ctx, v, def) {
  if (absent(v) && def !== undefined) return def;
  const s = scalar(ctx, v); const t = toText(s); if (isErr(t)) throw t; return t;
}
export function bool(ctx, v, def) {
  if (absent(v) && def !== undefined) return def;
  const s = scalar(ctx, v); if (s == null) return def ?? false; const b = toBool(s); if (isErr(b)) throw b; return b;
}
/** Οποιοδήποτε όρισμα → πίνακας (XArray). */
export function arr(ctx, v) {
  if (v === MISSING) return new XArray([[null]]);
  if (isRef(v)) { if (v.sheetEnd != null && v.sheetEnd !== v.sheet) throw ERR.VALUE; return ctx.ev.grid(v); }
  if (isArr(v)) return v;
  if (v instanceof XUnion) throw ERR.VALUE;
  return new XArray([[v]]);
}
/** Επίπεδη λίστα όλων των τιμών (με σειρά γραμμών). */
export function flat(ctx, v) { const a = arr(ctx, v); const out = []; for (const row of a.data) for (const x of row) out.push(x); return out; }

/**
 * Συλλογή αριθμών όπως SUM/AVERAGE: από αναφορές μόνο αριθμοί· άμεσα ορίσματα: κείμενο-αριθμός και λογικές μετρούν.
 * mode 'A' (AVERAGEA κ.λπ.): στις αναφορές, κείμενο=0, TRUE=1.
 */
export function nums(ctx, args, { mode, errors = 'throw', out = [] } = {}) {
  const pushRef = (v) => {
    if (typeof v === 'number') out.push(v);
    else if (isErr(v)) { if (errors === 'throw') throw v; }
    else if (mode === 'A') { if (typeof v === 'boolean') out.push(v ? 1 : 0); else if (typeof v === 'string') out.push(0); }
  };
  for (const a of args) {
    if (a === MISSING) { continue; }
    if (isRef(a)) { ctx.ev.eachCell(a, pushRef); continue; }
    if (a instanceof XUnion) { for (const r of a.refs) ctx.ev.eachCell(r, pushRef); continue; }
    if (isArr(a)) { for (const row of a.data) for (const v of row) pushRef(v); continue; }
    if (isErr(a)) { if (errors === 'throw') throw a; continue; }
    if (a == null) { out.push(0); continue; }
    const n = toNumber(a); if (isErr(n)) throw n; out.push(n);
  }
  return out;
}
/** Όλες οι τιμές (για COUNTA κ.λπ.): κάθε στοιχείο με «πηγή» για να ξέρουμε αν ήρθε από αναφορά. */
export function values(ctx, args, fn) {
  for (const a of args) {
    if (a === MISSING) { fn(null, false); continue; }
    if (isRef(a)) { ctx.ev.eachCell(a, (v) => fn(v, true)); continue; }
    if (a instanceof XUnion) { for (const r of a.refs) ctx.ev.eachCell(r, (v) => fn(v, true)); continue; }
    if (isArr(a)) { for (const row of a.data) for (const v of row) fn(v, true); continue; }
    fn(a, false);
  }
}
/** Πλήθος κελιών μιας περιοχής/πίνακα. */
export function areaSize(ctx, a) {
  if (isRef(a)) return (a.r2 - a.r1 + 1) * (a.c2 - a.c1 + 1) * (Math.abs((a.sheetEnd ?? a.sheet) - a.sheet) + 1);
  if (isArr(a)) return a.rows * a.cols;
  if (a instanceof XUnion) return a.refs.reduce((s, r) => s + areaSize(ctx, r), 0);
  return 1;
}
/** Αριθμοί από πίνακα (για στατιστικές με ζεύγη): κρατά θέσεις, μη αριθμοί → null. */
export function numsPositional(ctx, v) { return flat(ctx, v).map((x) => { if (isErr(x)) throw x; return typeof x === 'number' ? x : null; }); }

/** Μετατροπή σε πίνακα αποτελέσματος από 2Δ JS πίνακα. */
export const A = (d) => new XArray(d);
export const col = (list) => new XArray(list.map((x) => [x]));
export const row = (list) => new XArray([list]);

/* ---------- κριτήρια (COUNTIF/SUMIF/…) ---------- */
export function wildcardRe(p) {
  let re = '';
  for (let i = 0; i < p.length; i++) {
    const ch = p[i];
    if (ch === '~' && i + 1 < p.length && '*?~'.includes(p[i + 1])) { re += '\\' + p[++i]; continue; }
    if (ch === '*') re += '[\\s\\S]*'; else if (ch === '?') re += '[\\s\\S]'; else re += ch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  }
  return new RegExp('^' + re + '$', 'i');
}
const hasWild = (s) => /(^|[^~])[*?]/.test(s);
/** Κριτήριο όπως το Excel: ">5", "<>κείμενο", "=", "a*", αριθμός, λογική τιμή, σφάλμα. Επιστρέφει συνάρτηση (τιμή → bool). */
export function criterion(c) {
  if (c == null || c === MISSING) return (v) => v == null || v === '' || v === 0;
  if (typeof c === 'number') return (v) => (typeof v === 'number' ? v === c : typeof v === 'string' ? parseNumberText(v) === c : false);
  if (typeof c === 'boolean') return (v) => v === c;
  if (isErr(c)) return (v) => isErr(v) && v.code === c.code;
  const s = String(c);
  const m = /^(<=|>=|<>|<|>|=)?([\s\S]*)$/.exec(s); const op = m[1] || '='; const rhs = m[2];
  const n = rhs === '' ? null : parseNumberText(rhs);
  const b = /^(true|false)$/i.test(rhs) ? /^true$/i.test(rhs) : null;
  const e = /^#/.test(rhs) ? rhs.toUpperCase() : null;
  if (op === '=' || op === '<>') {
    let test;
    if (rhs === '') test = op === '=' && !m[1] ? (v) => v == null || v === '' : (v) => v == null || v === '';
    else if (n != null) test = (v) => (typeof v === 'number' ? Math.abs(v - n) < 1e-12 * Math.max(1, Math.abs(n)) : typeof v === 'string' && parseNumberText(v) === n);
    else if (b != null) test = (v) => v === b;
    else if (e) test = (v) => isErr(v) && v.code === e;
    else if (hasWild(rhs)) { const re = wildcardRe(rhs); test = (v) => typeof v === 'string' && re.test(v); }
    else { const low = rhs.replace(/~([*?~])/g, '$1').toLowerCase(); test = (v) => typeof v === 'string' && v.toLowerCase() === low; }
    if (op === '<>') { if (rhs === '') return (v) => !(v == null || v === ''); return (v) => !test(v); }
    if (rhs === '' && m[1] === '=') return (v) => v == null || v === '';
    return test;
  }
  // < > <= >=
  if (n != null) return (v) => typeof v === 'number' && cmpOp(op, v, n);
  if (rhs === '') return () => false;
  return (v) => typeof v === 'string' && cmpOp(op, compare(v, rhs), 0);
}
function cmpOp(op, a, b) { switch (op) { case '<': return a < b; case '>': return a > b; case '<=': return a <= b; case '>=': return a >= b; } return false; }

/** Συνδυασμός περιοχών κριτηρίων: επιστρέφει λίστα δεικτών (r,c σχετικά) που ικανοποιούν όλα. */
export function matchCriteria(ctx, pairs) {
  // pairs: [[rangeArg, critArg], …]
  let R = null; let C = null; const grids = [];
  for (const [ra, ca] of pairs) {
    const g = arr(ctx, ra); if (R == null) { R = g.rows; C = g.cols; } else if (g.rows !== R || g.cols !== C) throw ERR.VALUE;
    grids.push([g, criterion(scalar(ctx, ca))]);
  }
  const hits = [];
  for (let r = 0; r < R; r++) for (let c = 0; c < C; c++) if (grids.every(([g, f]) => f(g.data[r][c]))) hits.push([r, c]);
  return { hits, rows: R, cols: C };
}

/* ---------- αριθμητικά ---------- */
export const round = (x, d = 0) => { const m = Math.pow(10, d); const y = Math.abs(x) * m; const r = Math.round(+(y.toPrecision(15))) / m; return Math.sign(x) * r; };
export const fix15 = (x) => (Number.isFinite(x) ? +x.toPrecision(15) : x);
export function checkNum(x) { if (!Number.isFinite(x)) throw ERR.NUM; return x; }
export function sum(a) { let s = 0; let c = 0; for (const x of a) { const y = x - c; const t = s + y; c = (t - s) - y; s = t; } return s; }
export const mean = (a) => sum(a) / a.length;
export function sortedNums(a) { return a.slice().sort((x, y) => x - y); }
