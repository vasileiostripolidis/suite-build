// Μαθηματικές και τριγωνομετρικές συναρτήσεις.
import { ERR, XRef, isErr, isArr, isRef, MISSING, num, int, str, bool, arr, flat, nums, values, matchCriteria, criterion, scalar, A, col, round, sum, checkNum, fix15, areaSize } from './util.js';
import { toNumber } from '../values.js';

export default function (ev) {
  const d = ev.def.bind(ev);
  const cat = 'math';
  const L = { lift: true, cat };
  const f1 = (name, fn, check) => d(name, (ctx, x) => { const v = num(ctx, x); if (check && !check(v)) throw ERR.NUM; return checkNum(fn(v)); }, { min: 1, max: 1, ...L });
  f1('ABS', Math.abs); f1('SIGN', Math.sign); f1('INT', Math.floor); f1('EXP', Math.exp);
  f1('SQRT', Math.sqrt, (x) => x >= 0); f1('SQRTPI', (x) => Math.sqrt(x * Math.PI), (x) => x >= 0);
  f1('LN', Math.log, (x) => x > 0); f1('LOG10', Math.log10, (x) => x > 0);
  f1('SIN', Math.sin); f1('COS', Math.cos); f1('TAN', Math.tan);
  f1('ASIN', Math.asin, (x) => x >= -1 && x <= 1); f1('ACOS', Math.acos, (x) => x >= -1 && x <= 1); f1('ATAN', Math.atan);
  f1('SINH', Math.sinh); f1('COSH', Math.cosh); f1('TANH', Math.tanh);
  f1('ASINH', Math.asinh); f1('ACOSH', Math.acosh, (x) => x >= 1); f1('ATANH', Math.atanh, (x) => x > -1 && x < 1);
  const nz = (x) => { if (x === 0) throw ERR.DIV0; return x; };
  f1('COT', (x) => 1 / Math.tan(nz(x))); f1('COTH', (x) => 1 / Math.tanh(nz(x)));
  f1('SEC', (x) => 1 / Math.cos(x)); f1('SECH', (x) => 1 / Math.cosh(x));
  f1('CSC', (x) => 1 / Math.sin(nz(x))); f1('CSCH', (x) => 1 / Math.sinh(nz(x)));
  f1('ACOT', (x) => Math.PI / 2 - Math.atan(x)); f1('ACOTH', (x) => 0.5 * Math.log((x + 1) / (x - 1)), (x) => Math.abs(x) > 1);
  f1('DEGREES', (x) => (x * 180) / Math.PI); f1('RADIANS', (x) => (x * Math.PI) / 180);
  f1('FACT', (x) => fact(Math.trunc(x)), (x) => x >= 0 && x < 171);
  f1('FACTDOUBLE', (x) => { let r = 1; for (let k = Math.trunc(x); k > 1; k -= 2) r *= k; return r; }, (x) => x >= -1);
  f1('EVEN', (x) => { const s = Math.sign(x) || 1; const a = Math.ceil(Math.abs(x)); return s * (a % 2 ? a + 1 : a); });
  f1('ODD', (x) => { const s = Math.sign(x) || 1; let a = Math.ceil(Math.abs(x)); if (a % 2 === 0) a += 1; return s * a; });
  f1('GAMMA', (x) => gamma(x), (x) => !(x <= 0 && Number.isInteger(x)));
  d('PI', () => Math.PI, { cat });
  d('ATAN2', (ctx, x, y) => { const a = num(ctx, x); const b = num(ctx, y); if (!a && !b) throw ERR.DIV0; return Math.atan2(b, a); }, { min: 2, max: 2, ...L });
  d('LOG', (ctx, x, b) => { const v = num(ctx, x); const base = num(ctx, b, 10); if (v <= 0 || base <= 0) throw ERR.NUM; if (base === 1) throw ERR.DIV0; return Math.log(v) / Math.log(base); }, { min: 1, max: 2, ...L });
  d('POWER', (ctx, x, y) => { const a = num(ctx, x); const b = num(ctx, y); if (a === 0 && b === 0) throw ERR.NUM; if (a === 0 && b < 0) throw ERR.DIV0; return checkNum(Math.pow(a, b)); }, { min: 2, max: 2, ...L });
  d('MOD', (ctx, x, y) => { const a = num(ctx, x); const b = num(ctx, y); if (b === 0) throw ERR.DIV0; const r = a - b * Math.floor(a / b); return fix15(r); }, { min: 2, max: 2, ...L });
  d('QUOTIENT', (ctx, x, y) => { const b = num(ctx, y); if (b === 0) throw ERR.DIV0; return Math.trunc(num(ctx, x) / b); }, { min: 2, max: 2, ...L });
  d('ROUND', (ctx, x, n) => round(num(ctx, x), int(ctx, n)), { min: 2, max: 2, ...L });
  const dirRound = (x, n, up) => { const m = Math.pow(10, n); const y = +(Math.abs(x) * m).toPrecision(15); return Math.sign(x) * (up ? Math.ceil(y) : Math.floor(y)) / m; };
  d('ROUNDUP', (ctx, x, n) => dirRound(num(ctx, x), int(ctx, n), true), { min: 2, max: 2, ...L });
  d('ROUNDDOWN', (ctx, x, n) => dirRound(num(ctx, x), int(ctx, n), false), { min: 2, max: 2, ...L });
  d('TRUNC', (ctx, x, n) => dirRound(num(ctx, x), int(ctx, n, 0), false), { min: 1, max: 2, ...L });
  d('MROUND', (ctx, x, m) => { const a = num(ctx, x); const b = num(ctx, m); if (b === 0) return 0; if (Math.sign(a) * Math.sign(b) < 0) throw ERR.NUM; return fix15(round(a / b, 0) * b); }, { min: 2, max: 2, ...L });
  const ceilTo = (x, s) => (s === 0 ? 0 : fix15(Math.ceil(fix15(x / s)) * s));
  const floorTo = (x, s) => (s === 0 ? 0 : fix15(Math.floor(fix15(x / s)) * s));
  d('CEILING', (ctx, x, s) => { const a = num(ctx, x); const b = num(ctx, s); if (b === 0) return 0; if (a > 0 && b < 0) throw ERR.NUM; return a < 0 && b < 0 ? -ceilTo(-a, -b) : ceilTo(a, b); }, { min: 2, max: 2, ...L });
  d('FLOOR', (ctx, x, s) => { const a = num(ctx, x); const b = num(ctx, s); if (b === 0) { if (a === 0) return 0; throw ERR.DIV0; } if (a > 0 && b < 0) throw ERR.NUM; return a < 0 && b < 0 ? -floorTo(-a, -b) : floorTo(a, b); }, { min: 2, max: 2, ...L });
  d('CEILING.MATH', (ctx, x, s, m) => { const a = num(ctx, x); const b = Math.abs(num(ctx, s, 1)) || 0; const mode = num(ctx, m, 0); if (!b) return 0; return a < 0 && mode ? -ceilTo(-a, b) : ceilTo(a, b); }, { min: 1, max: 3, ...L });
  d('FLOOR.MATH', (ctx, x, s, m) => { const a = num(ctx, x); const b = Math.abs(num(ctx, s, 1)) || 0; const mode = num(ctx, m, 0); if (!b) return 0; return a < 0 && mode ? -floorTo(-a, b) : floorTo(a, b); }, { min: 1, max: 3, ...L });
  d('CEILING.PRECISE', (ctx, x, s) => ceilTo(num(ctx, x), Math.abs(num(ctx, s, 1))), { min: 1, max: 2, ...L, alias: ['ISO.CEILING'] });
  d('FLOOR.PRECISE', (ctx, x, s) => floorTo(num(ctx, x), Math.abs(num(ctx, s, 1))), { min: 1, max: 2, ...L });
  d('COMBIN', (ctx, n, k) => { const a = Math.trunc(num(ctx, n)); const b = Math.trunc(num(ctx, k)); if (a < 0 || b < 0 || b > a) throw ERR.NUM; return combin(a, b); }, { min: 2, max: 2, ...L });
  d('COMBINA', (ctx, n, k) => { const a = Math.trunc(num(ctx, n)); const b = Math.trunc(num(ctx, k)); if (a < 0 || b < 0 || (a === 0 && b > 0)) throw ERR.NUM; return b === 0 ? 1 : combin(a + b - 1, b); }, { min: 2, max: 2, ...L });
  d('PERMUT', (ctx, n, k) => { const a = Math.trunc(num(ctx, n)); const b = Math.trunc(num(ctx, k)); if (a < 0 || b < 0 || b > a) throw ERR.NUM; let r = 1; for (let i = 0; i < b; i++) r *= a - i; return r; }, { min: 2, max: 2, ...L });
  d('PERMUTATIONA', (ctx, n, k) => { const a = Math.trunc(num(ctx, n)); const b = Math.trunc(num(ctx, k)); if (a < 0 || b < 0) throw ERR.NUM; return Math.pow(a, b); }, { min: 2, max: 2, ...L });
  const gcd2 = (a, b) => { while (b) [a, b] = [b, a % b]; return a; };
  const intList = (ctx, a) => nums(ctx, a).map((x) => { if (x < 0) throw ERR.NUM; return Math.trunc(x); });
  d('GCD', (ctx, ...a) => intList(ctx, a).reduce(gcd2, 0), { min: 1, max: 255, cat });
  d('LCM', (ctx, ...a) => intList(ctx, a).reduce((x, y) => (x === 0 || y === 0 ? 0 : (x / gcd2(x, y)) * y), 1), { min: 1, max: 255, cat });
  d('MULTINOMIAL', (ctx, ...a) => { const l = intList(ctx, a); let s = 0; let r = 1; for (const k of l) { for (let i = 1; i <= k; i++) { s++; r = (r * s) / i; } } return Math.round(r); }, { min: 1, max: 255, cat });

  /* ---------- αθροίσματα ---------- */
  d('SUM', (ctx, ...a) => sum(nums(ctx, a)), { min: 1, max: 255, cat });
  d('PRODUCT', (ctx, ...a) => { const l = nums(ctx, a); return l.length ? l.reduce((x, y) => x * y, 1) : 0; }, { min: 1, max: 255, cat });
  d('SUMSQ', (ctx, ...a) => sum(nums(ctx, a).map((x) => x * x)), { min: 1, max: 255, cat });
  d('SUMPRODUCT', (ctx, ...a) => {
    const gs = a.map((x) => (isArr(x) || isRef(x) ? arr(ctx, x) : arr(ctx, scalar(ctx, x))));
    const R = gs[0].rows; const C = gs[0].cols; if (gs.some((g) => g.rows !== R || g.cols !== C)) throw ERR.VALUE;
    let s = 0;
    for (let r = 0; r < R; r++) for (let c = 0; c < C; c++) { let p = 1; for (const g of gs) { const v = g.data[r][c]; if (isErr(v)) throw v; p *= typeof v === 'number' ? v : 0; } s += p; }
    return s;
  }, { min: 1, max: 255, cat });
  const pairs = (ctx, x, y, fn) => { const a = flat(ctx, x); const b = flat(ctx, y); if (a.length !== b.length) throw ERR.NA; let s = 0; for (let i = 0; i < a.length; i++) { if (isErr(a[i])) throw a[i]; if (isErr(b[i])) throw b[i]; if (typeof a[i] === 'number' && typeof b[i] === 'number') s += fn(a[i], b[i]); } return s; };
  d('SUMX2MY2', (ctx, x, y) => pairs(ctx, x, y, (a, b) => a * a - b * b), { min: 2, max: 2, cat });
  d('SUMX2PY2', (ctx, x, y) => pairs(ctx, x, y, (a, b) => a * a + b * b), { min: 2, max: 2, cat });
  d('SUMXMY2', (ctx, x, y) => pairs(ctx, x, y, (a, b) => (a - b) ** 2), { min: 2, max: 2, cat });
  d('SERIESSUM', (ctx, x, n, m, coef) => { const X = num(ctx, x); const N = num(ctx, n); const M = num(ctx, m); const cs = flat(ctx, coef); let s = 0; cs.forEach((c, i) => { const k = toNumber(c); if (isErr(k)) throw ERR.VALUE; s += k * Math.pow(X, N + i * M); }); return s; }, { min: 4, max: 4, cat });
  d('SUMIF', (ctx, range, crit, sumRange) => {
    const g = arr(ctx, range); const f = criterion(scalar(ctx, crit));
    let sg = g;
    if (sumRange !== undefined && sumRange !== MISSING) { if (isRef(sumRange)) { const ref = sumRange; const r2 = ref.r1 + g.rows - 1; const c2 = ref.c1 + g.cols - 1; sg = ctx.ev.grid(new XRef(ref.sheet, ref.r1, ref.c1, r2, c2)); } else sg = arr(ctx, sumRange); }
    let s = 0; for (let r = 0; r < g.rows; r++) for (let c = 0; c < g.cols; c++) if (f(g.data[r][c])) { const v = sg.data[r]?.[c]; if (isErr(v)) throw v; if (typeof v === 'number') s += v; }
    return s;
  }, { min: 2, max: 3, lift: [1], cat });
  d('SUMIFS', (ctx, sumRange, ...cr) => {
    if (cr.length % 2) throw ERR.VALUE; const sg = arr(ctx, sumRange); const p = []; for (let i = 0; i < cr.length; i += 2) p.push([cr[i], cr[i + 1]]);
    const { hits, rows, cols } = matchCriteria(ctx, p); if (rows !== sg.rows || cols !== sg.cols) throw ERR.VALUE;
    let s = 0; for (const [r, c] of hits) { const v = sg.data[r][c]; if (isErr(v)) throw v; if (typeof v === 'number') s += v; } return s;
  }, { min: 3, max: 255, lift: [2, 4, 6, 8, 10, 12, 14, 16, 18, 20], cat });

  /* ---------- SUBTOTAL / AGGREGATE ---------- */
  const SUBFN = { 1: 'AVERAGE', 2: 'COUNT', 3: 'COUNTA', 4: 'MAX', 5: 'MIN', 6: 'PRODUCT', 7: 'STDEV.S', 8: 'STDEV.P', 9: 'SUM', 10: 'VAR.S', 11: 'VAR.P' };
  /** Αφαιρεί κελιά με SUBTOTAL/AGGREGATE (και, αν ζητηθεί, κρυφές γραμμές) από τις αναφορές. */
  const filtered = (ctx, args, { hidden, nested = true, errors = false }) => args.map((a) => {
    if (!isRef(a)) return a;
    const sh = ctx.wb.sheets[a.sheet]; const g = ctx.ev.grid(a);
    return g.map((v, r, c) => {
      const R = a.r1 + r; const C = a.c1 + c;
      if (hidden && (sh.rows.get(R)?.hidden || sh.rows.get(R)?.filtered)) return null;
      if (!hidden && sh.rows.get(R)?.filtered) return null;
      const cell = sh.cell(R, C); if (nested && cell?.f && /\b(SUBTOTAL|AGGREGATE)\s*\(/i.test(cell.f)) return null;
      if (errors && isErr(v)) return null;
      return v;
    });
  });
  const callFn = (ctx, name, args) => { const def = ctx.ev.functions.get(name); return def.fn(ctx, ...args); };
  d('SUBTOTAL', (ctx, fn, ...refs) => {
    const k = int(ctx, fn); const base = k > 100 ? k - 100 : k; const name = SUBFN[base]; if (!name) throw ERR.VALUE;
    return callFn(ctx, name, filtered(ctx, refs, { hidden: k > 100 }));
  }, { min: 2, max: 255, cat });
  const AGGFN = { ...SUBFN, 12: 'MEDIAN', 13: 'MODE.SNGL', 14: 'LARGE', 15: 'SMALL', 16: 'PERCENTILE.INC', 17: 'QUARTILE.INC', 18: 'PERCENTILE.EXC', 19: 'QUARTILE.EXC' };
  d('AGGREGATE', (ctx, fn, opt, ...refs) => {
    const k = int(ctx, fn); const o = int(ctx, opt, 0); const name = AGGFN[k]; if (!name || o < 0 || o > 7) throw ERR.VALUE;
    const ignNested = [0, 1, 2, 3].includes(o); const ignHidden = [1, 3, 5, 7].includes(o); const ignErr = [2, 3, 6, 7].includes(o);
    if (k >= 14) { if (refs.length < 2) throw ERR.VALUE; const [a, kk] = refs; let g = filtered(ctx, [a], { hidden: ignHidden, nested: ignNested, errors: ignErr })[0]; if (!isRef(g) && isArr(g) && ignErr) g = g.map((v) => (isErr(v) ? null : v)); return callFn(ctx, name, [g, kk]); }
    let list = filtered(ctx, refs, { hidden: ignHidden, nested: ignNested, errors: ignErr }); if (ignErr) list = list.map((g) => (isArr(g) ? g.map((v) => (isErr(v) ? null : v)) : g));
    return callFn(ctx, name, list);
  }, { min: 3, max: 255, cat });

  /* ---------- πίνακες / τυχαίοι ---------- */
  d('RAND', () => Math.random(), { cat, volatile: true });
  d('RANDBETWEEN', (ctx, a, b) => { const lo = Math.ceil(num(ctx, a)); const hi = Math.floor(num(ctx, b)); if (lo > hi) throw ERR.NUM; return lo + Math.floor(Math.random() * (hi - lo + 1)); }, { min: 2, max: 2, ...L, volatile: true });
  d('RANDARRAY', (ctx, r, c, mn, mx, whole) => {
    const R = int(ctx, r, 1); const C = int(ctx, c, 1); const lo = num(ctx, mn, 0); const hi = num(ctx, mx, 1); const w = bool(ctx, whole, false);
    if (R < 1 || C < 1) throw ERR.VALUE; if (lo > hi) throw ERR.VALUE;
    const out = []; for (let i = 0; i < R; i++) { const row = []; for (let j = 0; j < C; j++) row.push(w ? Math.ceil(lo) + Math.floor(Math.random() * (Math.floor(hi) - Math.ceil(lo) + 1)) : lo + Math.random() * (hi - lo)); out.push(row); }
    return A(out);
  }, { min: 0, max: 5, cat, volatile: true });
  d('SEQUENCE', (ctx, r, c, st, sp) => {
    const R = int(ctx, r); const C = int(ctx, c, 1); const s = num(ctx, st, 1); const p = num(ctx, sp, 1);
    if (R < 1 || C < 1) throw ERR.CALC; if (R * C > 1048576 * 16) throw ERR.NUM;
    const out = []; for (let i = 0; i < R; i++) { const row = []; for (let j = 0; j < C; j++) row.push(s + (i * C + j) * p); out.push(row); } return A(out);
  }, { min: 1, max: 4, cat });
  const matrix = (ctx, v) => { const g = arr(ctx, v); return g.data.map((row) => row.map((x) => { if (isErr(x)) throw x; if (typeof x !== 'number') throw ERR.VALUE; return x; })); };
  d('MMULT', (ctx, a, b) => { const x = matrix(ctx, a); const y = matrix(ctx, b); if (x[0].length !== y.length) throw ERR.VALUE; return A(x.map((row) => y[0].map((_, j) => row.reduce((s, v, k) => s + v * y[k][j], 0)))); }, { min: 2, max: 2, cat });
  d('MDETERM', (ctx, a) => { const m = matrix(ctx, a); if (m.length !== m[0].length) throw ERR.VALUE; return fix15(lu(m).det); }, { min: 1, max: 1, cat });
  d('MINVERSE', (ctx, a) => { const m = matrix(ctx, a); if (m.length !== m[0].length) throw ERR.VALUE; const inv = inverse(m); if (!inv) throw ERR.NUM; return A(inv); }, { min: 1, max: 1, cat });
  d('MUNIT', (ctx, n) => { const k = int(ctx, n); if (k < 1) throw ERR.VALUE; return A(Array.from({ length: k }, (_, i) => Array.from({ length: k }, (_, j) => (i === j ? 1 : 0)))); }, { min: 1, max: 1, cat });

  /* ---------- βάσεις / ρωμαϊκά ---------- */
  d('BASE', (ctx, n, radix, len) => { const v = Math.trunc(num(ctx, n)); const b = int(ctx, radix); const l = int(ctx, len, 0); if (v < 0 || v >= 2 ** 53 || b < 2 || b > 36 || l < 0 || l > 255) throw ERR.NUM; return v.toString(b).toUpperCase().padStart(l, '0'); }, { min: 2, max: 3, ...L });
  d('DECIMAL', (ctx, t, radix) => { const s = str(ctx, t).trim(); const b = int(ctx, radix); if (b < 2 || b > 36 || s.length > 255) throw ERR.NUM; let v = 0; for (const ch of s.toLowerCase()) { const k = parseInt(ch, 36); if (Number.isNaN(k) || k >= b) throw ERR.NUM; v = v * b + k; } return v; }, { min: 2, max: 2, ...L });
  d('ROMAN', (ctx, n, form) => { const v = Math.trunc(num(ctx, n)); const f = isMissing(form) ? 0 : typeof scalar(ctx, form) === 'boolean' ? (scalar(ctx, form) ? 0 : 4) : int(ctx, form); if (v < 0 || v > 3999 || f < 0 || f > 4) throw ERR.VALUE; return roman(v, f); }, { min: 1, max: 2, ...L });
  d('ARABIC', (ctx, t) => { let s = str(ctx, t).trim().toUpperCase(); let neg = false; if (s.startsWith('-')) { neg = true; s = s.slice(1); } if (s.length > 255 || /[^MDCLXVI]/.test(s)) throw ERR.VALUE; const V = { M: 1000, D: 500, C: 100, L: 50, X: 10, V: 5, I: 1 }; let r = 0; for (let i = 0; i < s.length; i++) { const a = V[s[i]]; const b = V[s[i + 1]] || 0; r += a < b ? -a : a; } return neg ? -r : r; }, { min: 1, max: 1, ...L });
  void areaSize; void values; void col; void MISSING;
}

const isMissing = (v) => v === MISSING;
export function fact(n) { let r = 1; for (let i = 2; i <= n; i++) r *= i; return r; }
export function combin(n, k) { k = Math.min(k, n - k); let r = 1; for (let i = 1; i <= k; i++) r = (r * (n - k + i)) / i; return Math.round(r); }
/** Γάμμα (Lanczos). */
export function gamma(x) {
  if (x < 0.5) return Math.PI / (Math.sin(Math.PI * x) * gamma(1 - x));
  return Math.exp(gammaln(x));
}
const LG = [0.99999999999980993, 676.5203681218851, -1259.1392167224028, 771.32342877765313, -176.61502916214059, 12.507343278686905, -0.13857109526572012, 9.9843695780195716e-6, 1.5056327351493116e-7];
export function gammaln(x) {
  if (x < 0.5) return Math.log(Math.PI / Math.abs(Math.sin(Math.PI * x))) - gammaln(1 - x);
  x -= 1; let a = LG[0]; const t = x + 7.5; for (let i = 1; i < 9; i++) a += LG[i] / (x + i);
  return 0.5 * Math.log(2 * Math.PI) + (x + 0.5) * Math.log(t) - t + Math.log(a);
}
export function lu(m) {
  const n = m.length; const a = m.map((r) => r.slice()); let det = 1;
  for (let i = 0; i < n; i++) {
    let p = i; for (let k = i + 1; k < n; k++) if (Math.abs(a[k][i]) > Math.abs(a[p][i])) p = k;
    if (Math.abs(a[p][i]) < 1e-300) return { det: 0 };
    if (p !== i) { [a[p], a[i]] = [a[i], a[p]]; det = -det; }
    det *= a[i][i];
    for (let k = i + 1; k < n; k++) { const f = a[k][i] / a[i][i]; for (let j = i; j < n; j++) a[k][j] -= f * a[i][j]; }
  }
  return { det };
}
export function inverse(m) {
  const n = m.length; const a = m.map((r, i) => [...r, ...Array.from({ length: n }, (_, j) => (i === j ? 1 : 0))]);
  for (let i = 0; i < n; i++) {
    let p = i; for (let k = i + 1; k < n; k++) if (Math.abs(a[k][i]) > Math.abs(a[p][i])) p = k;
    if (Math.abs(a[p][i]) < 1e-14) return null;
    [a[p], a[i]] = [a[i], a[p]]; const piv = a[i][i]; for (let j = 0; j < 2 * n; j++) a[i][j] /= piv;
    for (let k = 0; k < n; k++) if (k !== i) { const f = a[k][i]; if (f) for (let j = 0; j < 2 * n; j++) a[k][j] -= f * a[i][j]; }
  }
  return a.map((r) => r.slice(n).map((x) => (Math.abs(x) < 1e-15 ? 0 : x)));
}
function roman(n, form) {
  if (n === 0) return '';
  // μορφή 0 (κλασική) έως 4 (πιο συνοπτική), όπως το Excel
  const tables = [
    [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']],
    [[1000, 'M'], [950, 'LM'], [900, 'CM'], [500, 'D'], [450, 'LD'], [400, 'CD'], [100, 'C'], [95, 'VC'], [90, 'XC'], [50, 'L'], [45, 'VL'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']],
    [[1000, 'M'], [990, 'XM'], [950, 'LM'], [900, 'CM'], [500, 'D'], [490, 'XD'], [450, 'LD'], [400, 'CD'], [100, 'C'], [99, 'IC'], [90, 'XC'], [50, 'L'], [45, 'VL'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']],
    [[1000, 'M'], [995, 'VM'], [990, 'XM'], [950, 'LM'], [900, 'CM'], [500, 'D'], [495, 'VD'], [490, 'XD'], [450, 'LD'], [400, 'CD'], [100, 'C'], [99, 'IC'], [90, 'XC'], [50, 'L'], [45, 'VL'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']],
    [[1000, 'M'], [999, 'IM'], [995, 'VM'], [990, 'XM'], [950, 'LM'], [900, 'CM'], [500, 'D'], [499, 'ID'], [495, 'VD'], [490, 'XD'], [450, 'LD'], [400, 'CD'], [100, 'C'], [99, 'IC'], [90, 'XC'], [50, 'L'], [45, 'VL'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']],
  ];
  let s = ''; for (const [v, t] of tables[form]) while (n >= v) { s += t; n -= v; } return s;
}
