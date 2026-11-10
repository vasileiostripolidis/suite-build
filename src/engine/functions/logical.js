// Λογικές συναρτήσεις, LET/LAMBDA και συναρτήσεις υψηλής τάξης (MAP, REDUCE, SCAN, BYROW, BYCOL, MAKEARRAY).
import { ERR, XArray, XLambda, isErr, isArr, isRef, MISSING, scalar, arr, values, int, num, A } from './util.js';
import { toBool } from '../values.js';

export default function (ev) {
  const d = ev.def.bind(ev);
  const cat = 'logical';
  /** Συλλογή λογικών τιμών (AND/OR/XOR): κείμενα σε αναφορές αγνοούνται. */
  const bools = (ctx, args) => {
    const out = [];
    values(ctx, args, (v, fromRef) => {
      if (v == null || v === MISSING) { if (!fromRef && v === MISSING) out.push(false); return; }
      if (isErr(v)) throw v;
      if (typeof v === 'string') { if (fromRef) return; const b = toBool(v); if (isErr(b)) throw b; out.push(b); return; }
      out.push(typeof v === 'number' ? v !== 0 : !!v);
    });
    if (!out.length) throw ERR.VALUE;
    return out;
  };
  d('AND', (ctx, ...a) => bools(ctx, a).every(Boolean), { min: 1, max: 255, cat });
  d('OR', (ctx, ...a) => bools(ctx, a).some(Boolean), { min: 1, max: 255, cat });
  d('XOR', (ctx, ...a) => bools(ctx, a).filter(Boolean).length % 2 === 1, { min: 1, max: 255, cat });
  d('NOT', (ctx, v) => { const s = scalar(ctx, v); if (isErr(s)) return s; const b = toBool(s ?? false); if (isErr(b)) return b; return !b; }, { min: 1, max: 1, lift: true, cat });
  d('TRUE', () => true, { cat }); d('FALSE', () => false, { cat });

  const evalv = (ctx, n) => ctx.ev.eval(n, ctx);
  d('IF', (ctx, c, a, b) => {
    let cv = ctx.ev.val(evalv(ctx, c));
    const pickBranch = (t) => (t ? (a ? (a.t === 'missing' ? 0 : evalv(ctx, a)) : true) : (b ? (b.t === 'missing' ? 0 : evalv(ctx, b)) : false));
    if (isArr(cv)) {
      const av = a ? ctx.ev.val(a.t === 'missing' ? 0 : evalv(ctx, a)) : true; const bv = b ? ctx.ev.val(b.t === 'missing' ? 0 : evalv(ctx, b)) : false;
      return ctx.ev.broadcast(cv, ctx.ev.broadcast(av, bv, (x, y) => [x, y]), (cc, xy) => { if (isErr(cc)) return cc; const t = toBool(cc ?? false); if (isErr(t)) return t; return Array.isArray(xy) ? (t ? xy[0] : xy[1]) : xy; });
    }
    if (isErr(cv)) return cv;
    const t = toBool(cv ?? false); if (isErr(t)) return t;
    return pickBranch(t);
  }, { min: 1, max: 3, lazy: true, cat });
  d('IFS', (ctx, ...ns) => {
    if (ns.length % 2) return ERR.VALUE;
    for (let i = 0; i < ns.length; i += 2) { const cv = scalar(ctx, evalv(ctx, ns[i])); if (isErr(cv)) return cv; const t = toBool(cv ?? false); if (isErr(t)) return t; if (t) return evalv(ctx, ns[i + 1]); }
    return ERR.NA;
  }, { min: 2, max: 254, lazy: true, cat });
  const errWrap = (pred) => (ctx, vn, altn) => {
    const v = ctx.ev.val(evalv(ctx, vn));
    let alt; const getAlt = () => (alt ??= ctx.ev.val(altn.t === 'missing' ? '' : evalv(ctx, altn)) ?? '');
    if (isArr(v)) return v.map((x) => (pred(x) ? (() => { const a = getAlt(); return isArr(a) ? a.get(0, 0) : a; })() : x));
    return pred(v) ? getAlt() : v ?? 0;
  };
  d('IFERROR', errWrap(isErr), { min: 2, max: 2, lazy: true, cat });
  d('IFNA', errWrap((x) => isErr(x) && x === ERR.NA), { min: 2, max: 2, lazy: true, cat });
  d('SWITCH', (ctx, en, ...ns) => {
    const v = ctx.ev.val(evalv(ctx, en));
    const one = (x) => {
      if (isErr(x)) return x;
      for (let i = 0; i + 1 < ns.length; i += 2) { const k = scalar(ctx, evalv(ctx, ns[i])); if (isErr(k)) return k; if (k === x || (typeof k === 'string' && typeof x === 'string' && k.toLowerCase() === x.toLowerCase())) return ctx.ev.val(evalv(ctx, ns[i + 1])); }
      return ns.length % 2 ? ctx.ev.val(evalv(ctx, ns[ns.length - 1])) : ERR.NA;
    };
    if (isArr(v)) return v.map((x) => { const r = one(x); return isArr(r) ? r.get(0, 0) : r; });
    return one(v);
  }, { min: 3, max: 254, lazy: true, cat });

  /* ---------- LET / LAMBDA ---------- */
  d('LET', (ctx, ...ns) => {
    if (ns.length < 3 || ns.length % 2 === 0) return ERR.VALUE;
    const scope = { vars: new Map(), parent: ctx.scope }; const c2 = { ...ctx, scope };
    for (let i = 0; i < ns.length - 1; i += 2) { if (ns[i].t !== 'name' || ns[i].sheet) return ERR.VALUE; scope.vars.set(ns[i].name.toLowerCase(), evalv(c2, ns[i + 1])); }
    return evalv(c2, ns[ns.length - 1]);
  }, { min: 3, max: 253, lazy: true, cat });
  d('LAMBDA', (ctx, ...ns) => {
    const params = ns.slice(0, -1); if (params.some((p) => p.t !== 'name' || p.sheet)) return ERR.VALUE;
    const names = params.map((p) => p.name.toLowerCase()); if (new Set(names).size !== names.length) return ERR.VALUE;
    return new XLambda(names, ns[ns.length - 1], ctx);
  }, { min: 1, max: 254, lazy: true, cat });
  d('ISOMITTED', (ctx, n) => { if (n.t !== 'name') return false; for (let s = ctx.scope; s; s = s.parent) if (s.vars.has(n.name.toLowerCase())) return s.vars.get(n.name.toLowerCase()) === MISSING; return false; }, { min: 1, max: 1, lazy: true, cat });
  const lam = (f) => { if (!(f instanceof XLambda)) throw isErr(f) ? f : ERR.VALUE; return f; };
  const call = (ctx, f, ...a) => { let v = ctx.ev.callLambda(f, a); if (isRef(v)) v = ctx.ev.deref(v); return v; };
  const one = (v) => (isArr(v) ? (v.rows === 1 && v.cols === 1 ? v.get(0, 0) : ERR.CALC) : v ?? 0);
  d('MAP', (ctx, ...a) => {
    const f = lam(a.pop()); const arrs = a.map((x) => arr(ctx, x));
    const R = Math.max(...arrs.map((x) => x.rows)); const C = Math.max(...arrs.map((x) => x.cols));
    const out = []; for (let r = 0; r < R; r++) { const row = []; for (let c = 0; c < C; c++) row.push(one(call(ctx, f, ...arrs.map((x) => (x.rows === 1 && x.cols === 1 ? x.get(0, 0) : r < x.rows && c < x.cols ? x.get(r, c) : ERR.NA))))); out.push(row); }
    return A(out);
  }, { min: 2, max: 254, cat });
  d('REDUCE', (ctx, init, a, f) => { f = lam(f); let acc = init === MISSING ? 0 : ctx.ev.val(init); const g = arr(ctx, a); for (const row of g.data) for (const x of row) acc = call(ctx, f, acc, x); return acc; }, { min: 3, max: 3, cat });
  d('SCAN', (ctx, init, a, f) => { f = lam(f); let acc = init === MISSING ? 0 : ctx.ev.val(init); const g = arr(ctx, a); return g.map((x) => { acc = call(ctx, f, acc, x); return one(acc); }); }, { min: 3, max: 3, cat });
  d('BYROW', (ctx, a, f) => { f = lam(f); const g = arr(ctx, a); return A(g.data.map((row) => [one(call(ctx, f, A([row])))])); }, { min: 2, max: 2, cat });
  d('BYCOL', (ctx, a, f) => { f = lam(f); const g = arr(ctx, a); const out = []; for (let c = 0; c < g.cols; c++) out.push(one(call(ctx, f, A(g.data.map((row) => [row[c]]))))); return A([out]); }, { min: 2, max: 2, cat });
  d('MAKEARRAY', (ctx, r, c, f) => { f = lam(f); const R = int(ctx, r); const C = int(ctx, c); if (R < 1 || C < 1) return ERR.VALUE; const out = []; for (let i = 1; i <= R; i++) { const row = []; for (let j = 1; j <= C; j++) row.push(one(call(ctx, f, i, j))); out.push(row); } return A(out); }, { min: 3, max: 3, cat });
  void num; void XArray;
}
