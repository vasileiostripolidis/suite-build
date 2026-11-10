// Οικονομικές συναρτήσεις (χρονική αξία χρήματος, αποσβέσεις, ομόλογα, τοκομερίδια).
import { ERR, isErr, MISSING, num, int, bool, flat, nums, scalar, arr, sum } from './util.js';
import { fromSerial, dateSerial } from '../values.js';
import { yearfrac } from './date.js';
import { parseValue } from './text.js';

export default function (ev) {
  const d = ev.def.bind(ev);
  const cat = 'financial';
  const L = { lift: true, cat };
  const given = (v) => v !== undefined && v !== MISSING;
  const typ = (ctx, t) => (num(ctx, t, 0) ? 1 : 0);
  /* ---------- χρονική αξία ---------- */
  const fv = (r, n, p, pv, t) => (r === 0 ? -(pv + p * n) : -(pv * (1 + r) ** n + (p * (1 + r * t) * ((1 + r) ** n - 1)) / r));
  const pmt = (r, n, pv, f, t) => { if (n === 0) throw ERR.NUM; if (r === 0) return -(pv + f) / n; const k = (1 + r) ** n; return -(r * (pv * k + f)) / ((1 + r * t) * (k - 1)); };
  const pvf = (r, n, p, f, t) => (r === 0 ? -(f + p * n) : -(f + (p * (1 + r * t) * ((1 + r) ** n - 1)) / r) / (1 + r) ** n);
  d('FV', (ctx, r, n, p, pv, t) => fv(num(ctx, r), num(ctx, n), num(ctx, p, 0), num(ctx, pv, 0), typ(ctx, t)), { min: 3, max: 5, ...L });
  d('PV', (ctx, r, n, p, f, t) => pvf(num(ctx, r), num(ctx, n), num(ctx, p, 0), num(ctx, f, 0), typ(ctx, t)), { min: 3, max: 5, ...L });
  d('PMT', (ctx, r, n, pv, f, t) => pmt(num(ctx, r), num(ctx, n), num(ctx, pv), num(ctx, f, 0), typ(ctx, t)), { min: 3, max: 5, ...L });
  d('NPER', (ctx, r, p, pv, f, t) => {
    const R = num(ctx, r); const P = num(ctx, p); const PV = num(ctx, pv); const F = num(ctx, f, 0); const T = typ(ctx, t);
    if (R === 0) { if (P === 0) throw ERR.NUM; return -(PV + F) / P; }
    const a = P * (1 + R * T) - F * R; const b = PV * R + P * (1 + R * T); if (a / b <= 0) throw ERR.NUM; return Math.log(a / b) / Math.log(1 + R);
  }, { min: 3, max: 5, ...L });
  const ipmt = (r, per, n, pv, f, t) => {
    if (per < 1 || per > n) throw ERR.NUM;
    const p = pmt(r, n, pv, f, t);
    if (per === 1 && t === 1) return 0;
    const bal = fv(r, per - 1, p, pv, t); // υπόλοιπο στην αρχή της περιόδου
    let ip = bal * r; if (t === 1) ip /= 1 + r; return ip;
  };
  d('IPMT', (ctx, r, per, n, pv, f, t) => ipmt(num(ctx, r), num(ctx, per), num(ctx, n), num(ctx, pv), num(ctx, f, 0), typ(ctx, t)), { min: 4, max: 6, ...L });
  d('PPMT', (ctx, r, per, n, pv, f, t) => { const R = num(ctx, r); const N = num(ctx, n); const PV = num(ctx, pv); const F = num(ctx, f, 0); const T = typ(ctx, t); return pmt(R, N, PV, F, T) - ipmt(R, num(ctx, per), N, PV, F, T); }, { min: 4, max: 6, ...L });
  d('CUMIPMT', (ctx, r, n, pv, s, e, t) => { const R = num(ctx, r); const N = int(ctx, n); const PV = num(ctx, pv); const S = int(ctx, s); const E = int(ctx, e); const T = int(ctx, t); if (R <= 0 || N <= 0 || PV <= 0 || S < 1 || E < S || E > N || (T !== 0 && T !== 1)) throw ERR.NUM; let c = 0; for (let k = S; k <= E; k++) c += ipmt(R, k, N, PV, 0, T); return c; }, { min: 6, max: 6, ...L });
  d('CUMPRINC', (ctx, r, n, pv, s, e, t) => { const R = num(ctx, r); const N = int(ctx, n); const PV = num(ctx, pv); const S = int(ctx, s); const E = int(ctx, e); const T = int(ctx, t); if (R <= 0 || N <= 0 || PV <= 0 || S < 1 || E < S || E > N || (T !== 0 && T !== 1)) throw ERR.NUM; const p = pmt(R, N, PV, 0, T); let c = 0; for (let k = S; k <= E; k++) c += p - ipmt(R, k, N, PV, 0, T); return c; }, { min: 6, max: 6, ...L });
  d('ISPMT', (ctx, r, per, n, pv) => { const R = num(ctx, r); const P = num(ctx, per); const N = num(ctx, n); const PV = num(ctx, pv); if (N === 0) throw ERR.DIV0; return PV * R * (P / N - 1); }, { min: 4, max: 4, ...L });
  d('RATE', (ctx, n, p, pv, f, t, g) => {
    const N = num(ctx, n); const P = num(ctx, p); const PV = num(ctx, pv); const F = num(ctx, f, 0); const T = typ(ctx, t); let r = num(ctx, g, 0.1);
    const fn = (x) => (Math.abs(x) < 1e-12 ? PV + P * N + F : PV * (1 + x) ** N + (P * (1 + x * T) * ((1 + x) ** N - 1)) / x + F);
    for (let i = 0; i < 100; i++) { const y = fn(r); const h = 1e-7 * Math.max(1, Math.abs(r)); const dy = (fn(r + h) - fn(r - h)) / (2 * h); if (!dy) break; const nr = r - y / dy; if (!Number.isFinite(nr) || nr <= -1) throw ERR.NUM; if (Math.abs(nr - r) < 1e-12) return nr; r = nr; }
    if (Math.abs(fn(r)) < 1e-6) return r; throw ERR.NUM;
  }, { min: 3, max: 6, ...L });
  d('NPV', (ctx, r, ...vs) => { const R = num(ctx, r); if (R === -1) throw ERR.DIV0; const l = nums(ctx, vs); return l.reduce((s, v, i) => s + v / (1 + R) ** (i + 1), 0); }, { min: 2, max: 255, cat });
  const irr = (vals, guess) => {
    const f = (r) => vals.reduce((s, v, i) => s + v / (1 + r) ** i, 0);
    const df = (r) => vals.reduce((s, v, i) => s - (i * v) / (1 + r) ** (i + 1), 0);
    let r = guess;
    for (let i = 0; i < 100; i++) { const y = f(r); const dy = df(r); if (!dy) break; const nr = r - y / dy; if (!Number.isFinite(nr)) break; if (Math.abs(nr - r) < 1e-12) return nr; r = nr <= -1 ? (r - 1) / 2 : nr; }
    if (Math.abs(f(r)) < 1e-7) return r;
    // εφεδρικά: διχοτόμηση
    let lo = -0.9999; let hi = 10; if (f(lo) * f(hi) > 0) throw ERR.NUM;
    for (let i = 0; i < 300; i++) { const m = (lo + hi) / 2; if (f(lo) * f(m) <= 0) hi = m; else lo = m; } return (lo + hi) / 2;
  };
  d('IRR', (ctx, v, g) => { const l = nums(ctx, [v]); if (!l.some((x) => x > 0) || !l.some((x) => x < 0)) throw ERR.NUM; return irr(l, num(ctx, g, 0.1)); }, { min: 1, max: 2, cat });
  d('MIRR', (ctx, v, fr, rr) => { const l = nums(ctx, [v]); const F = num(ctx, fr); const R = num(ctx, rr); const n = l.length; const pos = l.reduce((s, x, i) => s + (x > 0 ? x * (1 + R) ** (n - 1 - i) : 0), 0); const neg = l.reduce((s, x, i) => s + (x < 0 ? x / (1 + F) ** i : 0), 0); if (!pos || !neg) throw ERR.DIV0; return (-pos / neg) ** (1 / (n - 1)) - 1; }, { min: 3, max: 3, cat });
  const xdates = (ctx, v, dts) => { const vals = flat(ctx, v).map((x) => { if (typeof x !== 'number') throw ERR.VALUE; return x; }); const ds = flat(ctx, dts).map((x) => { const n = typeof x === 'string' ? parseValue(x) : x; if (typeof n !== 'number') throw ERR.VALUE; return Math.floor(n); }); if (vals.length !== ds.length) throw ERR.NUM; if (ds.some((x) => x < ds[0])) throw ERR.NUM; return [vals, ds]; };
  const xnpv = (r, vals, ds) => vals.reduce((s, v, i) => s + v / (1 + r) ** ((ds[i] - ds[0]) / 365), 0);
  d('XNPV', (ctx, r, v, dts) => { const [vals, ds] = xdates(ctx, v, dts); return xnpv(num(ctx, r), vals, ds); }, { min: 3, max: 3, cat });
  d('XIRR', (ctx, v, dts, g) => {
    const [vals, ds] = xdates(ctx, v, dts); if (!vals.some((x) => x > 0) || !vals.some((x) => x < 0)) throw ERR.NUM; let r = num(ctx, g, 0.1);
    const df = (x) => vals.reduce((s, v2, i) => { const t = (ds[i] - ds[0]) / 365; return s - (t * v2) / (1 + x) ** (t + 1); }, 0);
    for (let i = 0; i < 100; i++) { const y = xnpv(r, vals, ds); const dy = df(r); const nr = r - y / dy; if (!Number.isFinite(nr)) break; if (Math.abs(nr - r) < 1e-12) return nr; r = nr <= -1 ? (r - 1) / 2 : nr; }
    if (Math.abs(xnpv(r, vals, ds)) < 1e-6) return r; throw ERR.NUM;
  }, { min: 2, max: 3, cat });
  d('EFFECT', (ctx, r, n) => { const R = num(ctx, r); const N = Math.trunc(num(ctx, n)); if (R <= 0 || N < 1) throw ERR.NUM; return (1 + R / N) ** N - 1; }, { min: 2, max: 2, ...L });
  d('NOMINAL', (ctx, r, n) => { const R = num(ctx, r); const N = Math.trunc(num(ctx, n)); if (R <= 0 || N < 1) throw ERR.NUM; return N * ((1 + R) ** (1 / N) - 1); }, { min: 2, max: 2, ...L });
  d('PDURATION', (ctx, r, pv, f) => { const R = num(ctx, r); const PV = num(ctx, pv); const F = num(ctx, f); if (R <= 0 || PV <= 0 || F <= 0) throw ERR.NUM; return (Math.log(F) - Math.log(PV)) / Math.log(1 + R); }, { min: 3, max: 3, ...L });
  d('RRI', (ctx, n, pv, f) => { const N = num(ctx, n); const PV = num(ctx, pv); const F = num(ctx, f); if (N <= 0 || PV === 0) throw ERR.NUM; return (F / PV) ** (1 / N) - 1; }, { min: 3, max: 3, ...L });
  d('FVSCHEDULE', (ctx, p, s) => { let v = num(ctx, p); for (const r of flat(ctx, s)) { if (isErr(r)) throw r; if (r != null && typeof r !== 'number') throw ERR.VALUE; v *= 1 + (r || 0); } return v; }, { min: 2, max: 2, cat });
  /* ---------- αποσβέσεις ---------- */
  d('SLN', (ctx, c, s, l) => { const L2 = num(ctx, l); if (L2 === 0) throw ERR.DIV0; return (num(ctx, c) - num(ctx, s)) / L2; }, { min: 3, max: 3, ...L });
  d('SYD', (ctx, c, s, l, p) => { const C = num(ctx, c); const S = num(ctx, s); const N = num(ctx, l); const P = num(ctx, p); if (N <= 0 || P <= 0 || P > N) throw ERR.NUM; return ((C - S) * (N - P + 1) * 2) / (N * (N + 1)); }, { min: 4, max: 4, ...L });
  d('DB', (ctx, c, s, l, p, m) => {
    const C = num(ctx, c); const S = num(ctx, s); const N = Math.trunc(num(ctx, l)); const P = Math.trunc(num(ctx, p)); const M = Math.trunc(num(ctx, m, 12));
    if (C < 0 || S < 0 || N <= 0 || P <= 0 || M < 1 || M > 12 || P > N + 1) throw ERR.NUM; if (C === 0) return 0;
    const rate = Math.round((1 - (S / C) ** (1 / N)) * 1000) / 1000; let tot = 0; let dep = 0;
    for (let k = 1; k <= P; k++) { if (k === 1) dep = (C * rate * M) / 12; else if (k === N + 1) dep = ((C - tot) * rate * (12 - M)) / 12; else dep = (C - tot) * rate; tot += dep; }
    return dep;
  }, { min: 4, max: 5, ...L });
  const ddb = (C, S, N, P, F) => { let tot = 0; let dep = 0; for (let k = 1; k <= P; k++) { dep = Math.min((C - tot) * (F / N), Math.max(0, C - S - tot)); tot += dep; } return dep; };
  d('DDB', (ctx, c, s, l, p, f) => { const C = num(ctx, c); const S = num(ctx, s); const N = num(ctx, l); const P = num(ctx, p); const F = num(ctx, f, 2); if (C < 0 || S < 0 || N <= 0 || P <= 0 || P > N || F <= 0) throw ERR.NUM; if (Number.isInteger(P)) return ddb(C, S, N, P, F); const k = Math.ceil(P); return ddb(C, S, N, k, F); }, { min: 4, max: 5, ...L });
  d('VDB', (ctx, c, s, l, st, en, f, nos) => {
    const C = num(ctx, c); const S = num(ctx, s); const N = num(ctx, l); const a = num(ctx, st); const b = num(ctx, en); const F = num(ctx, f, 2); const noSwitch = bool(ctx, nos, false);
    if (C < 0 || S < 0 || N <= 0 || a < 0 || b < a || b > N || F <= 0) throw ERR.NUM;
    // υπολογισμός ανά κλάσμα περιόδου, με αλλαγή σε σταθερή όταν συμφέρει
    const deprAt = (t0, t1) => {
      let book = C; let total = 0; let t = 0; let switched = false; let slPer = 0;
      while (t < t1 - 1e-12) {
        const step = Math.min(1, t1 - t, Math.ceil(t + 1e-12) - t || 1);
        let dd = Math.min(book * (F / N) * step, Math.max(0, book - S));
        if (!noSwitch) { const sl = (book - S) / (N - t) * step; if (switched || sl > dd) { if (!switched) { switched = true; slPer = (book - S) / (N - t); } dd = slPer * step; } }
        if (t >= t0 - 1e-12) total += dd; else if (t + step > t0) total += dd * ((t + step - t0) / step);
        book -= dd; t += step;
      }
      return total;
    };
    return deprAt(a, b);
  }, { min: 5, max: 7, ...L });
  // AMORLINC / AMORDEGRC (γαλλικό λογιστικό σύστημα)
  d('AMORLINC', (ctx, c, dp, fp, s, per, r, b) => {
    const C = num(ctx, c); const D1 = dv(ctx, dp); const F1 = dv(ctx, fp); const S = num(ctx, s); const P = Math.trunc(num(ctx, per)); const R = num(ctx, r); const B = int(ctx, b, 0); if (B === 2) throw ERR.NUM;
    const full = C * R; const first = yearfrac(D1, F1, B) * full; const maxP = Math.trunc((C - S - first) / full) + 1;
    if (P === 0) return first; if (P < maxP) return full; if (P === maxP) return Math.max(0, C - S - first - full * (maxP - 1)); return 0;
  }, { min: 6, max: 7, ...L });
  d('AMORDEGRC', (ctx, c, dp, fp, s, per, r, b) => {
    const C = num(ctx, c); const D1 = dv(ctx, dp); const F1 = dv(ctx, fp); const S = num(ctx, s); const P = Math.trunc(num(ctx, per)); const R = num(ctx, r); const B = int(ctx, b, 0);
    const life = 1 / R; const coef = life < 3 ? 1 : life < 5 ? 1.5 : life <= 6 ? 2 : 2.5; const rate = R * coef;
    let book = C; let dep = Math.round(yearfrac(D1, F1, B) * rate * C); book -= dep; if (P === 0) return dep;
    for (let k = 1; k <= P; k++) { const remaining = Math.ceil(life) - k; if (remaining < 0) return 0; if (remaining === 1) { dep = Math.round(book * 0.5); } else if (remaining === 0) { dep = book - S > 0 ? book - S : 0; } else dep = Math.round(rate * book); if (book - dep < S) dep = Math.max(0, book - S); book -= dep; }
    return dep;
  }, { min: 6, max: 7, ...L });
  /* ---------- ομόλογα και τοκομερίδια ---------- */
  const dv = (ctx, v) => { const s = scalar(ctx, v); const n = typeof s === 'string' ? parseValue(s) : num(ctx, s); if (n == null || n < 0) throw ERR.VALUE; return Math.floor(n); };
  const freqOk = (f) => { if (![1, 2, 4].includes(f)) throw ERR.NUM; return f; };
  const basisOk = (b) => { if (b < 0 || b > 4) throw ERR.NUM; return b; };
  const addM = (s, k) => { const p = fromSerial(s); const t = p.m - 1 + k; const y = p.y + Math.floor(t / 12); const m = (((t % 12) + 12) % 12) + 1; const last = new Date(Date.UTC(y, m, 0)).getUTCDate(); const eom = p.d === new Date(Date.UTC(p.y, p.m, 0)).getUTCDate(); return dateSerial(y, m, eom ? last : Math.min(p.d, last)); };
  /** Προηγούμενη/επόμενη ημερομηνία τοκομεριδίου (βήματα πίσω από τη λήξη). */
  const coupDates = (settle, mat, freq) => { const step = 12 / freq; let n = 0; let nxt = mat; let prev = addM(mat, -step); while (prev > settle) { nxt = prev; n++; prev = addM(mat, -step * (n + 1)); } return { pcd: prev, ncd: nxt, num: n + 1 }; };
  const daysBetween = (a, b, basis) => { if (basis === 0 || basis === 4) { const p = fromSerial(a); const q = fromSerial(b); let d1 = p.d; let d2 = q.d; if (basis === 4) { d1 = Math.min(d1, 30); d2 = Math.min(d2, 30); } else { if (d1 === 31) d1 = 30; if (d2 === 31 && d1 >= 30) d2 = 30; const lastFeb = (x) => x.m === 2 && x.d === new Date(Date.UTC(x.y, 2, 0)).getUTCDate(); if (lastFeb(p)) { d1 = 30; if (lastFeb(q)) d2 = 30; } } return (q.y - p.y) * 360 + (q.m - p.m) * 30 + (d2 - d1); } return b - a; };
  const coupDays = (pcd, ncd, freq, basis) => (basis === 1 ? ncd - pcd : basis === 3 ? 365 / freq : 360 / freq);
  const cargs = (ctx, s, m, f, b) => { const S = dv(ctx, s); const M = dv(ctx, m); if (S >= M) throw ERR.NUM; return [S, M, freqOk(int(ctx, f)), basisOk(int(ctx, b, 0))]; };
  d('COUPPCD', (ctx, s, m, f, b) => { const [S, M, F] = cargs(ctx, s, m, f, b); return coupDates(S, M, F).pcd; }, { min: 3, max: 4, ...L });
  d('COUPNCD', (ctx, s, m, f, b) => { const [S, M, F] = cargs(ctx, s, m, f, b); return coupDates(S, M, F).ncd; }, { min: 3, max: 4, ...L });
  d('COUPNUM', (ctx, s, m, f, b) => { const [S, M, F] = cargs(ctx, s, m, f, b); return coupDates(S, M, F).num; }, { min: 3, max: 4, ...L });
  d('COUPDAYBS', (ctx, s, m, f, b) => { const [S, M, F, B] = cargs(ctx, s, m, f, b); return daysBetween(coupDates(S, M, F).pcd, S, B); }, { min: 3, max: 4, ...L });
  d('COUPDAYS', (ctx, s, m, f, b) => { const [S, M, F, B] = cargs(ctx, s, m, f, b); const c = coupDates(S, M, F); return coupDays(c.pcd, c.ncd, F, B); }, { min: 3, max: 4, ...L });
  d('COUPDAYSNC', (ctx, s, m, f, b) => { const [S, M, F, B] = cargs(ctx, s, m, f, b); const c = coupDates(S, M, F); return B === 0 || B === 4 ? coupDays(c.pcd, c.ncd, F, B) - daysBetween(c.pcd, S, B) : c.ncd - S; }, { min: 3, max: 4, ...L });
  const price = (S, M, rate, yld, red, F, B) => {
    const c = coupDates(S, M, F); const E = coupDays(c.pcd, c.ncd, F, B); const A = daysBetween(c.pcd, S, B); const DSC = B === 0 || B === 4 ? E - A : c.ncd - S; const N = c.num; const coupon = (100 * rate) / F;
    if (N === 1) { const t = DSC / E; return (red + coupon) / (1 + (t * yld) / F) - (A / E) * coupon; }
    let p = red / (1 + yld / F) ** (N - 1 + DSC / E);
    for (let k = 1; k <= N; k++) p += coupon / (1 + yld / F) ** (k - 1 + DSC / E);
    return p - (A / E) * coupon;
  };
  d('PRICE', (ctx, s, m, r, y, rd, f, b) => { const [S, M, F, B] = cargs(ctx, s, m, f, b); const R = num(ctx, r); const Y = num(ctx, y); const RD = num(ctx, rd); if (R < 0 || Y < 0 || RD <= 0) throw ERR.NUM; return price(S, M, R, Y, RD, F, B); }, { min: 6, max: 7, ...L });
  d('YIELD', (ctx, s, m, r, p, rd, f, b) => {
    const [S, M, F, B] = cargs(ctx, s, m, f, b); const R = num(ctx, r); const P = num(ctx, p); const RD = num(ctx, rd); if (R < 0 || P <= 0 || RD <= 0) throw ERR.NUM;
    let y = R || 0.05; for (let i = 0; i < 100; i++) { const f0 = price(S, M, R, y, RD, F, B) - P; const h = 1e-7; const df = (price(S, M, R, y + h, RD, F, B) - price(S, M, R, y - h, RD, F, B)) / (2 * h); const ny = y - f0 / df; if (!Number.isFinite(ny)) throw ERR.NUM; if (Math.abs(ny - y) < 1e-12) return ny; y = ny; }
    return y;
  }, { min: 6, max: 7, ...L });
  const duration = (S, M, cpn, yld, F, B, mod) => {
    const c = coupDates(S, M, F); const E = coupDays(c.pcd, c.ncd, F, B); const A = daysBetween(c.pcd, S, B); const DSC = (B === 0 || B === 4 ? E - A : c.ncd - S); const N = c.num; const cp = (100 * cpn) / F;
    let num2 = 0; let den = 0; for (let k = 1; k <= N; k++) { const t = k - 1 + DSC / E; const cf = cp + (k === N ? 100 : 0); const pv = cf / (1 + yld / F) ** t; num2 += t * pv; den += pv; }
    const dur = num2 / den / F; return mod ? dur / (1 + yld / F) : dur;
  };
  d('DURATION', (ctx, s, m, c, y, f, b) => { const [S, M, F, B] = cargs(ctx, s, m, f, b); return duration(S, M, num(ctx, c), num(ctx, y), F, B, false); }, { min: 5, max: 6, ...L });
  d('MDURATION', (ctx, s, m, c, y, f, b) => { const [S, M, F, B] = cargs(ctx, s, m, f, b); return duration(S, M, num(ctx, c), num(ctx, y), F, B, true); }, { min: 5, max: 6, ...L });
  d('ACCRINT', (ctx, iss, fi, st, r, par, f, b, calc) => {
    const I = dv(ctx, iss); const S = dv(ctx, st); const R = num(ctx, r); const P = num(ctx, par, 1000); const F = freqOk(int(ctx, f)); const B = basisOk(int(ctx, b, 0)); void fi; void calc;
    if (R <= 0 || P <= 0 || I >= S) throw ERR.NUM; return P * R * yearfrac(I, S, B);
  }, { min: 6, max: 8, ...L });
  d('ACCRINTM', (ctx, iss, st, r, par, b) => { const I = dv(ctx, iss); const S = dv(ctx, st); const R = num(ctx, r); const P = num(ctx, par, 1000); const B = basisOk(int(ctx, b, 0)); if (R <= 0 || P <= 0 || I >= S) throw ERR.NUM; return P * R * yearfrac(I, S, B); }, { min: 3, max: 5, ...L });
  const yf = (S, M, B) => { if (S >= M) throw ERR.NUM; return yearfrac(S, M, B); };
  const db2 = (B) => (B === 1 || B === 3 ? 365 : 360);
  d('DISC', (ctx, s, m, p, r, b) => { const S = dv(ctx, s); const M = dv(ctx, m); const P = num(ctx, p); const R = num(ctx, r); const B = basisOk(int(ctx, b, 0)); if (P <= 0 || R <= 0) throw ERR.NUM; return (R - P) / R / yf(S, M, B); }, { min: 4, max: 5, ...L });
  d('INTRATE', (ctx, s, m, i, r, b) => { const S = dv(ctx, s); const M = dv(ctx, m); const I = num(ctx, i); const R = num(ctx, r); const B = basisOk(int(ctx, b, 0)); if (I <= 0 || R <= 0) throw ERR.NUM; return (R - I) / I / yf(S, M, B); }, { min: 4, max: 5, ...L });
  d('RECEIVED', (ctx, s, m, i, dsc, b) => { const S = dv(ctx, s); const M = dv(ctx, m); const I = num(ctx, i); const D = num(ctx, dsc); const B = basisOk(int(ctx, b, 0)); if (I <= 0 || D <= 0) throw ERR.NUM; const v = 1 - D * yf(S, M, B); if (v <= 0) throw ERR.NUM; return I / v; }, { min: 4, max: 5, ...L });
  d('PRICEDISC', (ctx, s, m, dsc, r, b) => { const S = dv(ctx, s); const M = dv(ctx, m); const D = num(ctx, dsc); const R = num(ctx, r); const B = basisOk(int(ctx, b, 0)); if (D <= 0 || R <= 0) throw ERR.NUM; return R - D * R * yf(S, M, B); }, { min: 4, max: 5, ...L });
  d('YIELDDISC', (ctx, s, m, p, r, b) => { const S = dv(ctx, s); const M = dv(ctx, m); const P = num(ctx, p); const R = num(ctx, r); const B = basisOk(int(ctx, b, 0)); if (P <= 0 || R <= 0) throw ERR.NUM; return (R - P) / P / yf(S, M, B); }, { min: 4, max: 5, ...L });
  d('PRICEMAT', (ctx, s, m, iss, r, y, b) => { const S = dv(ctx, s); const M = dv(ctx, m); const I = dv(ctx, iss); const R = num(ctx, r); const Y = num(ctx, y); const B = basisOk(int(ctx, b, 0)); if (R < 0 || Y < 0 || S >= M) throw ERR.NUM; const dim = yearfrac(I, M, B); const dsm = yearfrac(S, M, B); const dis = yearfrac(I, S, B); return (100 + dim * R * 100) / (1 + dsm * Y) - dis * R * 100; }, { min: 5, max: 6, ...L });
  d('YIELDMAT', (ctx, s, m, iss, r, p, b) => { const S = dv(ctx, s); const M = dv(ctx, m); const I = dv(ctx, iss); const R = num(ctx, r); const P = num(ctx, p); const B = basisOk(int(ctx, b, 0)); if (R < 0 || P <= 0 || S >= M) throw ERR.NUM; const dim = yearfrac(I, M, B); const dsm = yearfrac(S, M, B); const dis = yearfrac(I, S, B); return ((1 + dim * R) / (P / 100 + dis * R) - 1) / dsm; }, { min: 5, max: 6, ...L });
  const tb = (ctx, s, m) => { const S = dv(ctx, s); const M = dv(ctx, m); if (S >= M || M - S > 366) throw ERR.NUM; return M - S; };
  d('TBILLPRICE', (ctx, s, m, dsc) => { const dsm = tb(ctx, s, m); const D = num(ctx, dsc); if (D <= 0) throw ERR.NUM; return 100 * (1 - (D * dsm) / 360); }, { min: 3, max: 3, ...L });
  d('TBILLYIELD', (ctx, s, m, p) => { const dsm = tb(ctx, s, m); const P = num(ctx, p); if (P <= 0) throw ERR.NUM; return ((100 - P) / P) * (360 / dsm); }, { min: 3, max: 3, ...L });
  d('TBILLEQ', (ctx, s, m, dsc) => { const dsm = tb(ctx, s, m); const D = num(ctx, dsc); if (D <= 0) throw ERR.NUM; if (dsm <= 182) return (365 * D) / (360 - D * dsm); const price2 = 100 * (1 - (D * dsm) / 360); const a = dsm / 365 / 2 - 0.25 * 0; const t = dsm / 365; return (-2 * t + 2 * Math.sqrt(t * t - (2 * t - 1) * (1 - 100 / price2))) / (2 * t - 1); }, { min: 3, max: 3, ...L });
  d('DOLLARDE', (ctx, v, f) => { const x = num(ctx, v); const F = Math.trunc(num(ctx, f)); if (F < 0) throw ERR.NUM; if (F === 0) throw ERR.DIV0; const i = Math.trunc(x); const dig = Math.ceil(Math.log10(F + 1e-12)); return i + ((x - i) * 10 ** dig) / F; }, { min: 2, max: 2, ...L });
  d('DOLLARFR', (ctx, v, f) => { const x = num(ctx, v); const F = Math.trunc(num(ctx, f)); if (F < 0) throw ERR.NUM; if (F === 0) throw ERR.DIV0; const i = Math.trunc(x); const dig = Math.ceil(Math.log10(F + 1e-12)); return i + ((x - i) * F) / 10 ** dig; }, { min: 2, max: 2, ...L });
  void sum; void arr; void db2;
}
