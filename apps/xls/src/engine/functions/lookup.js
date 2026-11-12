// Αναζήτηση και αναφορά, δυναμικοί πίνακες.
import { ERR, XRef, XUnion, isErr, isArr, isRef, MISSING, num, int, str, bool, arr, flat, scalar, A, col, row, wildcardRe, compare } from './util.js';
import { a1, colName, parseA1, parseRange, MAX_ROWS, MAX_COLS, quoteSheet } from '../address.js';
import { parse } from '../parser.js';
import { toText } from '../values.js';
import { pivotValue } from '../../core/pivot.js';

export default function (ev) {
  const d = ev.def.bind(ev);
  const cat = 'lookup';
  const given = (v) => v !== undefined && v !== MISSING;

  /* ---------- αντιστοίχιση ---------- */
  const eq = (a, b) => {
    if (typeof a === 'string' && typeof b === 'string') return a.toLowerCase() === b.toLowerCase();
    return a === b || (typeof a === 'number' && typeof b === 'number' && Math.abs(a - b) <= 1e-14 * Math.max(Math.abs(a), Math.abs(b)));
  };
  const sameType = (a, b) => typeof a === typeof b && a != null;
  /** Ακριβής αναζήτηση (με μπαλαντέρ για κείμενο αν wild). */
  const exactFind = (list, x, wild, rev = false) => {
    const re = wild && typeof x === 'string' && /[*?~]/.test(x) ? wildcardRe(x) : null;
    const n = list.length;
    for (let k = 0; k < n; k++) { const i = rev ? n - 1 - k : k; const v = list[i]; if (re ? typeof v === 'string' && re.test(v) : eq(v, x)) return i; }
    return -1;
  };
  /** Δυαδική αναζήτηση για προσεγγιστικό ταίριασμα (ταξινομημένα δεδομένα): το μεγαλύτερο ≤ x. */
  const approxFind = (list, x, desc = false) => {
    let lo = 0; let hi = list.length - 1; let best = -1;
    while (lo <= hi) {
      const mid = (lo + hi) >> 1; let v = list[mid];
      // τιμές άλλου τύπου: ψάχνουμε την πλησιέστερη συμβατή
      if (!sameType(v, x)) { let j = mid - 1; while (j >= lo && !sameType(list[j], x)) j--; if (j < lo) { lo = mid + 1; continue; } v = list[j]; const c = compare(v, x); if (desc ? c >= 0 : c <= 0) { best = j; lo = mid + 1; } else hi = j - 1; continue; }
      const c = compare(v, x);
      if (desc ? c >= 0 : c <= 0) { best = mid; lo = mid + 1; } else hi = mid - 1;
    }
    return best;
  };
  d('MATCH', (ctx, x, look, t) => {
    const v = scalar(ctx, x); if (isErr(v)) return v; const g = arr(ctx, look); if (g.rows > 1 && g.cols > 1) throw ERR.NA;
    const list = g.rows === 1 ? g.data[0] : g.data.map((r) => r[0]); const type = given(t) ? Math.sign(num(ctx, t)) : 1;
    let i;
    if (type === 0) i = exactFind(list, v ?? 0, true);
    else if (type === 1) i = approxFind(list, v ?? 0);
    else { i = -1; for (let k = 0; k < list.length; k++) { if (!sameType(list[k], v)) continue; if (compare(list[k], v) >= 0) i = k; else break; } }
    if (i < 0) throw ERR.NA; return i + 1;
  }, { min: 2, max: 3, lift: [0], cat });
  const vh = (horiz) => (ctx, x, table, idx, rl) => {
    const v = scalar(ctx, x); if (isErr(v)) return v; const g = arr(ctx, table); const k = int(ctx, idx); const approx = given(rl) ? bool(ctx, rl) : true;
    if (k < 1) throw ERR.VALUE; if (k > (horiz ? g.rows : g.cols)) throw ERR.REF;
    const keys = horiz ? g.data[0] : g.data.map((r) => r[0]);
    const i = approx ? approxFind(keys, v ?? 0) : exactFind(keys, v ?? 0, true);
    if (i < 0) throw ERR.NA; return horiz ? g.data[k - 1][i] : g.data[i][k - 1];
  };
  d('VLOOKUP', vh(false), { min: 3, max: 4, lift: [0, 2], cat });
  d('HLOOKUP', vh(true), { min: 3, max: 4, lift: [0, 2], cat });
  d('LOOKUP', (ctx, x, look, res) => {
    const v = scalar(ctx, x); if (isErr(v)) return v; const g = arr(ctx, look);
    let keys; let vals;
    if (given(res)) { keys = g.rows === 1 ? g.data[0] : g.data.map((r) => r[0]); const r = arr(ctx, res); vals = r.rows === 1 ? r.data[0] : r.data.map((q) => q[0]); }
    else if (g.cols > g.rows) { keys = g.data[0]; vals = g.data[g.rows - 1]; } else { keys = g.data.map((r) => r[0]); vals = g.data.map((r) => r[g.cols - 1]); }
    const i = approxFind(keys, v); if (i < 0) throw ERR.NA; if (i >= vals.length) throw ERR.NA; return vals[i];
  }, { min: 2, max: 3, lift: [0], cat });
  /** XLOOKUP / XMATCH: match_mode 0 ακριβές, -1 ακριβές ή μικρότερο, 1 ακριβές ή μεγαλύτερο, 2 μπαλαντέρ· search_mode 1, -1, 2, -2. */
  const xfind = (list, v, mm, sm) => {
    if (sm === 2 || sm === -2) {
      if (mm === 0 || mm === 2) { const desc = sm === -2; let lo = 0; let hi = list.length - 1; while (lo <= hi) { const mid = (lo + hi) >> 1; const c = compare(list[mid], v); if (c === 0 && sameType(list[mid], v)) return mid; if (desc ? c > 0 : c < 0) lo = mid + 1; else hi = mid - 1; } return -1; }
      const i = approxFind(list, v, sm === -2); if (mm === -1) return i >= 0 && sameType(list[i], v) ? i : -1;
      if (i >= 0 && eq(list[i], v)) return i; const j = i + 1; return j < list.length ? j : -1;
    }
    const rev = sm === -1;
    if (mm === 0 || mm === 2) return exactFind(list, v, mm === 2, rev);
    let best = -1; const n = list.length;
    for (let k = 0; k < n; k++) {
      const i = rev ? n - 1 - k : k; const x = list[i]; if (!sameType(x, v)) continue; const c = compare(x, v);
      if (c === 0) return i;
      if (mm === -1 && c < 0 && (best < 0 || compare(x, list[best]) > 0)) best = i;
      if (mm === 1 && c > 0 && (best < 0 || compare(x, list[best]) < 0)) best = i;
    }
    return best;
  };
  d('XLOOKUP', (ctx, x, look, ret, nf, mm, sm) => {
    const lg = arr(ctx, look); const vertical = lg.cols === 1; if (lg.rows > 1 && lg.cols > 1) throw ERR.VALUE;
    const keys = vertical ? lg.data.map((r) => r[0]) : lg.data[0];
    const M = int(ctx, mm, 0); const S = int(ctx, sm, 1); if (![0, -1, 1, 2].includes(M) || ![1, -1, 2, -2].includes(S)) throw ERR.VALUE;
    const one = (v) => {
      if (isErr(v)) return v;
      const i = xfind(keys, v ?? '', M, S);
      if (i < 0) { if (given(nf)) return ctx.ev.val(nf); return ERR.NA; }
      // επιστρέφει αναφορά όταν γίνεται (για A1:XLOOKUP(...))
      if (isRef(ret)) return vertical ? new XRef(ret.sheet, ret.r1 + i, ret.c1, ret.r1 + i, ret.c2) : new XRef(ret.sheet, ret.r1, ret.c1 + i, ret.r2, ret.c1 + i);
      const rg = arr(ctx, ret); if ((vertical ? rg.rows : rg.cols) !== keys.length) return ERR.VALUE;
      return vertical ? A([rg.data[i]]) : col(rg.data.map((r) => r[i]));
    };
    const xv = ctx.ev.val(x);
    if (isArr(xv)) return xv.map((v) => { let r = one(v); if (isRef(r)) r = ctx.ev.deref(r); return isArr(r) ? r.get(0, 0) : r; });
    if (isRef(ret)) { const rg = ret; if ((vertical ? rg.rows : rg.cols) !== keys.length) return ERR.VALUE; }
    return one(xv);
  }, { min: 3, max: 6, cat });
  d('XMATCH', (ctx, x, look, mm, sm) => {
    const lg = arr(ctx, look); if (lg.rows > 1 && lg.cols > 1) throw ERR.VALUE; const keys = lg.cols === 1 ? lg.data.map((r) => r[0]) : lg.data[0];
    const M = int(ctx, mm, 0); const S = int(ctx, sm, 1);
    const v = scalar(ctx, x); if (isErr(v)) return v; const i = xfind(keys, v ?? '', M, S); if (i < 0) throw ERR.NA; return i + 1;
  }, { min: 2, max: 4, lift: [0], cat });

  /* ---------- GETPIVOTDATA ---------- */
  d('GETPIVOTDATA', (ctx, field, ref, ...pairs) => {
    if (!isRef(ref) || pairs.length % 2) throw ERR.REF;
    const pv = (ctx.wb.sheets[ref.sheet]?.pivots || []).find((p) => p.out && ref.r1 >= p.out.r1 && ref.r1 <= p.out.r2 && ref.c1 >= p.out.c1 && ref.c1 <= p.out.c2);
    if (!pv) throw ERR.REF;
    const list = []; for (let i = 0; i < pairs.length; i += 2) list.push([str(ctx, pairs[i]), scalar(ctx, pairs[i + 1])]);
    const v = pivotValue(ctx.wb, pv, str(ctx, field), list);
    if (v === undefined || v === null) throw ERR.REF;
    return v;
  }, { min: 2, max: 254, cat, volatile: true });

  /* ---------- INDEX / OFFSET / INDIRECT ---------- */
  d('INDEX', (ctx, a, r, c, area) => {
    let src = a;
    if (src instanceof XUnion) { const k = int(ctx, area, 1); if (k < 1 || k > src.refs.length) throw ERR.REF; src = src.refs[k - 1]; }
    const R = int(ctx, r, 0); const C = int(ctx, c, 0);
    if (isRef(src)) {
      const rows = src.r2 - src.r1 + 1; const cols = src.c2 - src.c1 + 1;
      let rr = R; let cc = C;
      if (!given(c) && rows === 1 && cols > 1) { cc = R; rr = 0; }
      if (rr < 0 || cc < 0 || rr > rows || cc > cols) throw ERR.REF;
      return new XRef(src.sheet, rr ? src.r1 + rr - 1 : src.r1, cc ? src.c1 + cc - 1 : src.c1, rr ? src.r1 + rr - 1 : src.r2, cc ? src.c1 + cc - 1 : src.c2);
    }
    const g = arr(ctx, src); let rr = R; let cc = C;
    if (!given(c) && g.rows === 1) { cc = R; rr = 0; }
    if (rr < 0 || cc < 0 || rr > g.rows || cc > g.cols) throw ERR.REF;
    if (rr && cc) return g.data[rr - 1][cc - 1];
    if (rr) return A([g.data[rr - 1]]); if (cc) return col(g.data.map((x) => x[cc - 1]));
    return g;
  }, { min: 1, max: 4, lift: [1, 2], cat });
  d('OFFSET', (ctx, ref, r, c, h, w) => {
    if (!isRef(ref)) throw ERR.VALUE;
    const R = int(ctx, r); const C = int(ctx, c); const H = given(h) ? int(ctx, h) : ref.r2 - ref.r1 + 1; const W = given(w) ? int(ctx, w) : ref.c2 - ref.c1 + 1;
    if (H === 0 || W === 0) throw ERR.REF;
    let r1 = ref.r1 + R; let c1 = ref.c1 + C; let r2 = r1 + H - 1; let c2 = c1 + W - 1; if (H < 0) { r2 = r1; r1 = r1 + H + 1; } if (W < 0) { c2 = c1; c1 = c1 + W + 1; }
    if (r1 < 0 || c1 < 0 || r2 >= MAX_ROWS || c2 >= MAX_COLS) throw ERR.REF;
    return new XRef(ref.sheet, r1, c1, r2, c2);
  }, { min: 3, max: 5, cat, volatile: true });
  d('INDIRECT', (ctx, t, style) => {
    const s = str(ctx, t).trim(); const isA1 = given(style) ? bool(ctx, style) : true;
    let text = s;
    if (!isA1) text = r1c1ToA1(s, ctx.r, ctx.c);
    if (!text) throw ERR.REF;
    let ast; try { ast = parse(text); } catch { throw ERR.REF; }
    if (!['ref', 'range', 'name', 'sref'].includes(ast.t)) throw ERR.REF;
    const v = ctx.ev.eval(ast, ctx); if (!isRef(v)) throw ERR.REF; return v;
  }, { min: 1, max: 2, cat, volatile: true });
  d('ROW', (ctx, ref) => { if (!given(ref)) return ctx.r + 1; if (!isRef(ref)) throw ERR.VALUE; return ref.single ? ref.r1 + 1 : col(Array.from({ length: Math.min(ref.r2, ref.r1 + 1048575) - ref.r1 + 1 }, (_, i) => ref.r1 + i + 1)); }, { min: 0, max: 1, cat });
  d('COLUMN', (ctx, ref) => { if (!given(ref)) return ctx.c + 1; if (!isRef(ref)) throw ERR.VALUE; return ref.single ? ref.c1 + 1 : row(Array.from({ length: ref.c2 - ref.c1 + 1 }, (_, i) => ref.c1 + i + 1)); }, { min: 0, max: 1, cat });
  d('ROWS', (ctx, a) => (isRef(a) ? a.r2 - a.r1 + 1 : arr(ctx, a).rows), { min: 1, max: 1, cat });
  d('COLUMNS', (ctx, a) => (isRef(a) ? a.c2 - a.c1 + 1 : arr(ctx, a).cols), { min: 1, max: 1, cat });
  d('AREAS', (ctx, a) => (a instanceof XUnion ? a.refs.length : isRef(a) ? 1 : (() => { throw ERR.VALUE; })()), { min: 1, max: 1, cat });
  d('ADDRESS', (ctx, r, c, ab, a1s, sh) => {
    const R = int(ctx, r); const C = int(ctx, c); const t = int(ctx, ab, 1); const style = given(a1s) ? bool(ctx, a1s) : true;
    if (R < 1 || C < 1 || R > MAX_ROWS || C > MAX_COLS || t < 1 || t > 4) throw ERR.VALUE;
    let s;
    if (style) s = (t === 1 || t === 3 ? '$' : '') + colName(C - 1) + (t === 1 || t === 2 ? '$' : '') + R;
    else s = 'R' + (t === 1 || t === 2 ? R : `[${R}]`) + 'C' + (t === 1 || t === 3 ? C : `[${C}]`);
    if (given(sh)) { const n = str(ctx, sh); if (n) s = quoteSheet(n) + '!' + s; }
    return s;
  }, { min: 2, max: 5, lift: true, cat });
  d('CHOOSE', (ctx, i, ...ns) => {
    const iv = ctx.ev.val(ctx.ev.eval(i, ctx));
    const pick = (k) => { const n = Math.trunc(typeof k === 'number' ? k : num(ctx, k)); if (n < 1 || n > ns.length) return ERR.VALUE; return ns[n - 1].t === 'missing' ? 0 : ctx.ev.eval(ns[n - 1], ctx); };
    if (isArr(iv)) return iv.map((k) => { if (isErr(k)) return k; let v = pick(k); v = ctx.ev.val(v); return isArr(v) ? v.get(0, 0) : v; });
    if (isErr(iv)) return iv; return pick(iv);
  }, { min: 2, max: 255, lazy: true, cat });
  d('TRANSPOSE', (ctx, a) => { const g = arr(ctx, a); return A(Array.from({ length: g.cols }, (_, c) => g.data.map((r) => (r[c] == null ? 0 : r[c])))); }, { min: 1, max: 1, cat });
  d('HYPERLINK', (ctx, l, f) => (given(f) ? ctx.ev.val(f) : str(ctx, l)), { min: 1, max: 2, lift: true, cat });
  d('FORMULATEXT', (ctx, ref) => { if (!isRef(ref)) throw ERR.VALUE; const f = ctx.wb.getFormula(ref.sheet, ref.r1, ref.c1); if (!f) throw ERR.NA; return f; }, { min: 1, max: 1, cat });

  /* ---------- δυναμικοί πίνακες ---------- */
  d('FILTER', (ctx, a, inc, empty) => {
    const g = arr(ctx, a); const m = arr(ctx, inc);
    const truthy = (v) => { if (isErr(v)) throw v; if (typeof v === 'string') throw ERR.VALUE; return !!v; };
    let out;
    if (m.cols === 1 && m.rows === g.rows) out = g.data.filter((_, i) => truthy(m.data[i][0]));
    else if (m.rows === 1 && m.cols === g.cols) { const keep = m.data[0].map(truthy); out = g.data.map((r) => r.filter((_, j) => keep[j])); if (!out[0].length) out = []; }
    else throw ERR.VALUE;
    if (!out.length) { if (given(empty)) return ctx.ev.val(empty); throw ERR.CALC; }
    return A(out);
  }, { min: 2, max: 3, cat });
  const sortRows = (rowsArr, keys) => {
    const idx = rowsArr.map((_, i) => i);
    idx.sort((i, j) => { for (const k of keys) { const c = cmpSort(k.vals[i], k.vals[j]); if (c) return c * k.ord; } return i - j; });
    return idx;
  };
  d('SORT', (ctx, a, si, so, byCol) => {
    const g = arr(ctx, a); const bc = given(byCol) ? bool(ctx, byCol) : false; const data = bc ? transpose(g.data) : g.data;
    const idxs = given(si) ? flat(ctx, si).map((x) => Math.trunc(+x)) : [1]; const ords = given(so) ? flat(ctx, so).map((x) => Math.trunc(+x)) : [1];
    const keys = idxs.map((k, i) => { if (k < 1 || k > (data[0]?.length || 0)) throw ERR.VALUE; const o = ords[i] ?? ords[0]; if (o !== 1 && o !== -1) throw ERR.VALUE; return { vals: data.map((r) => r[k - 1]), ord: o }; });
    const res = sortRows(data, keys).map((i) => data[i]);
    return A(bc ? transpose(res) : res);
  }, { min: 1, max: 4, cat });
  d('SORTBY', (ctx, a, ...bys) => {
    const g = arr(ctx, a); const keys = [];
    for (let i = 0; i < bys.length; i += 2) { const k = arr(ctx, bys[i]); const o = given(bys[i + 1]) ? int(ctx, bys[i + 1]) : 1; if (o !== 1 && o !== -1) throw ERR.VALUE; let vals; if (k.cols === 1 && k.rows === g.rows) vals = k.data.map((r) => r[0]); else if (k.rows === 1 && k.cols === g.cols) vals = k.data[0]; else throw ERR.VALUE; keys.push({ vals, ord: o, byCol: k.rows === 1 && g.rows !== 1 }); }
    if (keys[0]?.byCol) { const t = transpose(g.data); return A(transpose(sortRows(t, keys).map((i) => t[i]))); }
    return A(sortRows(g.data, keys).map((i) => g.data[i]));
  }, { min: 2, max: 255, cat });
  d('UNIQUE', (ctx, a, byCol, once) => {
    const g = arr(ctx, a); const bc = given(byCol) ? bool(ctx, byCol) : false; const ex = given(once) ? bool(ctx, once) : false;
    const data = bc ? transpose(g.data) : g.data; const keyOf = (r) => JSON.stringify(r.map((v) => (typeof v === 'string' ? 's' + v.toLowerCase() : isErr(v) ? 'e' + v.code : v)));
    const count = new Map(); for (const r of data) { const k = keyOf(r); count.set(k, (count.get(k) || 0) + 1); }
    const seen = new Set(); const out = [];
    for (const r of data) { const k = keyOf(r); if (seen.has(k)) continue; seen.add(k); if (ex && count.get(k) > 1) continue; out.push(r); }
    if (!out.length) throw ERR.CALC;
    return A(bc ? transpose(out) : out);
  }, { min: 1, max: 3, cat });
  const takeDrop = (take) => (ctx, a, r, c) => {
    const g = arr(ctx, a); let data = g.data;
    if (given(r)) { const k = int(ctx, r); if (take) { if (!k) throw ERR.CALC; data = k > 0 ? data.slice(0, k) : data.slice(k); } else data = k >= 0 ? data.slice(k) : data.slice(0, k); }
    if (given(c)) { const k = int(ctx, c); if (take) { if (!k) throw ERR.CALC; data = data.map((x) => (k > 0 ? x.slice(0, k) : x.slice(k))); } else data = data.map((x) => (k >= 0 ? x.slice(k) : x.slice(0, k))); }
    if (!data.length || !data[0].length) throw ERR.CALC; return A(data);
  };
  d('TAKE', takeDrop(true), { min: 2, max: 3, cat });
  d('DROP', takeDrop(false), { min: 2, max: 3, cat });
  d('CHOOSEROWS', (ctx, a, ...ks) => { const g = arr(ctx, a); const out = []; for (const k of ks) for (const v of flat(ctx, k)) { const i = Math.trunc(+v); if (!i || Math.abs(i) > g.rows) throw ERR.VALUE; out.push(g.data[i > 0 ? i - 1 : g.rows + i]); } return A(out); }, { min: 2, max: 255, cat });
  d('CHOOSECOLS', (ctx, a, ...ks) => { const g = arr(ctx, a); const idx = []; for (const k of ks) for (const v of flat(ctx, k)) { const i = Math.trunc(+v); if (!i || Math.abs(i) > g.cols) throw ERR.VALUE; idx.push(i > 0 ? i - 1 : g.cols + i); } return A(g.data.map((r) => idx.map((i) => r[i]))); }, { min: 2, max: 255, cat });
  d('EXPAND', (ctx, a, r, c, pad) => { const g = arr(ctx, a); const R = given(r) ? int(ctx, r) : g.rows; const C = given(c) ? int(ctx, c) : g.cols; if (R < g.rows || C < g.cols) throw ERR.VALUE; const pv = given(pad) ? ctx.ev.val(pad) : ERR.NA; return A(Array.from({ length: R }, (_, i) => Array.from({ length: C }, (_, j) => (i < g.rows && j < g.cols ? g.data[i][j] : pv)))); }, { min: 2, max: 4, cat });
  d('VSTACK', (ctx, ...as) => { const gs = as.map((x) => arr(ctx, x)); const C = Math.max(...gs.map((g) => g.cols)); const out = []; for (const g of gs) for (const r of g.data) { const x = r.slice(); while (x.length < C) x.push(ERR.NA); out.push(x); } return A(out); }, { min: 1, max: 254, cat });
  d('HSTACK', (ctx, ...as) => { const gs = as.map((x) => arr(ctx, x)); const R = Math.max(...gs.map((g) => g.rows)); return A(Array.from({ length: R }, (_, i) => gs.flatMap((g) => (i < g.rows ? g.data[i] : new Array(g.cols).fill(ERR.NA))))); }, { min: 1, max: 254, cat });
  const toList = (ctx, a, ign, byCol) => { const g = arr(ctx, a); const ig = int(ctx, ign, 0); const bc = given(byCol) ? bool(ctx, byCol) : false; const data = bc ? transpose(g.data) : g.data; const out = []; for (const r of data) for (const v of r) { if ((ig === 1 || ig === 3) && v == null) continue; if ((ig === 2 || ig === 3) && isErr(v)) continue; out.push(v); } if (!out.length) throw ERR.CALC; return out; };
  d('TOCOL', (ctx, a, ign, bc) => col(toList(ctx, a, ign, bc)), { min: 1, max: 3, cat });
  d('TOROW', (ctx, a, ign, bc) => row(toList(ctx, a, ign, bc)), { min: 1, max: 3, cat });
  const wrap = (byRows) => (ctx, v, n, pad) => { const l = flat(ctx, v); const k = int(ctx, n); if (k < 1) throw ERR.NUM; const pv = given(pad) ? ctx.ev.val(pad) : ERR.NA; const groups = []; for (let i = 0; i < l.length; i += k) { const g = l.slice(i, i + k); while (g.length < k) g.push(pv); groups.push(g); } return A(byRows ? groups : transpose(groups)); };
  d('WRAPROWS', wrap(true), { min: 2, max: 3, cat });
  d('WRAPCOLS', wrap(false), { min: 2, max: 3, cat });
  d('TRIMRANGE', (ctx, a, tr, tc) => {
    if (!isRef(a)) return arr(ctx, a); const g = ctx.ev.grid(a); const R = int(ctx, tr, 3); const C = int(ctx, tc, 3);
    let r1 = 0; let r2 = g.rows - 1; let c1 = 0; let c2 = g.cols - 1; const emptyRow = (i) => g.data[i].every((v) => v == null); const emptyCol = (j) => g.data.every((r) => r[j] == null);
    if (R & 1) while (r1 < r2 && emptyRow(r1)) r1++; if (R & 2) while (r2 > r1 && emptyRow(r2)) r2--;
    if (C & 1) while (c1 < c2 && emptyCol(c1)) c1++; if (C & 2) while (c2 > c1 && emptyCol(c2)) c2--;
    return new XRef(a.sheet, a.r1 + r1, a.c1 + c1, a.r1 + r2, a.c1 + c2);
  }, { min: 1, max: 3, cat });
  void a1; void parseA1; void parseRange; void toText;
}
function transpose(d) { if (!d.length) return []; return d[0].map((_, c) => d.map((r) => r[c])); }
/** Σύγκριση για ταξινόμηση: αριθμοί < κείμενα < λογικές < σφάλματα < κενά (τα κενά πάντα στο τέλος). */
export function cmpSort(a, b) {
  const rk = (v) => (v == null ? 5 : typeof v === 'number' ? 1 : typeof v === 'string' ? 2 : typeof v === 'boolean' ? 3 : 4);
  const x = rk(a); const y = rk(b); if (x !== y) return x - y;
  if (x === 1) return a - b; if (x === 2) return a.localeCompare(b, undefined, { sensitivity: 'base', numeric: false }); if (x === 3) return (a ? 1 : 0) - (b ? 1 : 0); return 0;
}
/** R1C1 → A1 (για INDIRECT(..., FALSE)). */
export function r1c1ToA1(s, r0, c0) {
  const m = /^(?:(.+)!)?R(\[-?\d+\]|\d+)?C(\[-?\d+\]|\d+)?(?::R(\[-?\d+\]|\d+)?C(\[-?\d+\]|\d+)?)?$/i.exec(s);
  if (!m) return null;
  const part = (x, base) => (x == null ? base : x.startsWith('[') ? base + +x.slice(1, -1) : +x - 1);
  const r1 = part(m[2], r0); const c1 = part(m[3], c0);
  let out = (m[1] ? m[1] + '!' : '') + colName(c1) + (r1 + 1);
  if (m[4] !== undefined || m[5] !== undefined) out += ':' + colName(part(m[5], c0)) + (part(m[4], r0) + 1);
  return out;
}
