// Στατιστικές συναρτήσεις (περιγραφικές, κατανομές, έλεγχοι, παλινδρόμηση) — με τα παλιά ονόματα συμβατότητας.
import { ERR, XRef, isErr, isArr, isRef, MISSING, num, int, bool, arr, flat, nums, values, matchCriteria, criterion, scalar, A, col, sum, mean, sortedNums, checkNum, areaSize, numsPositional } from './util.js';
import { gammaln, gamma, combin, inverse } from './math.js';
import * as D from './dist.js';
import { parseNumberText } from '../values.js';

export default function (ev) {
  const d = ev.def.bind(ev);
  const cat = 'stats';
  const V = { min: 1, max: 255, cat };
  const L = { lift: true, cat };
  const need = (l, n = 1, e = ERR.DIV0) => { if (l.length < n) throw e; return l; };

  /* ---------- περιγραφικά ---------- */
  d('AVERAGE', (ctx, ...a) => mean(need(nums(ctx, a))), V);
  d('AVERAGEA', (ctx, ...a) => mean(need(nums(ctx, a, { mode: 'A' }))), V);
  d('COUNT', (ctx, ...a) => { let n = 0; values(ctx, a, (v, ref) => { if (typeof v === 'number') n++; else if (!ref && (typeof v === 'boolean' || (typeof v === 'string' && parseNumberText(v) != null))) n++; }); return n; }, { min: 1, max: 255, cat });
  d('COUNTA', (ctx, ...a) => { let n = 0; values(ctx, a, (v, ref) => { if (v != null && v !== MISSING) n++; else if (!ref && v === MISSING) n++; }); return n; }, V);
  d('COUNTBLANK', (ctx, a) => { if (!isRef(a) && !isArr(a)) throw ERR.VALUE; let filled = 0; values(ctx, [a], (v) => { if (v != null && v !== '') filled++; }); return areaSize(ctx, a) - filled; }, { min: 1, max: 1, cat });
  d('MAX', (ctx, ...a) => { const l = nums(ctx, a); return l.length ? l.reduce((x, y) => (y > x ? y : x), -Infinity) : 0; }, V);
  d('MIN', (ctx, ...a) => { const l = nums(ctx, a); return l.length ? l.reduce((x, y) => (y < x ? y : x), Infinity) : 0; }, V);
  d('MAXA', (ctx, ...a) => { const l = nums(ctx, a, { mode: 'A' }); return l.length ? Math.max(...l) : 0; }, V);
  d('MINA', (ctx, ...a) => { const l = nums(ctx, a, { mode: 'A' }); return l.length ? Math.min(...l) : 0; }, V);
  const median = (l) => { const s = sortedNums(l); const n = s.length; return n % 2 ? s[(n - 1) / 2] : (s[n / 2 - 1] + s[n / 2]) / 2; };
  d('MEDIAN', (ctx, ...a) => median(need(nums(ctx, a), 1, ERR.NUM)), V);
  const modes = (l) => { const m = new Map(); let best = 1; for (const x of l) { const k = (m.get(x) || 0) + 1; m.set(x, k); if (k > best) best = k; } if (best < 2) throw ERR.NA; const out = []; const seen = new Set(); for (const x of l) if (m.get(x) === best && !seen.has(x)) { seen.add(x); out.push(x); } return out; };
  d('MODE.SNGL', (ctx, ...a) => modes(nums(ctx, a))[0], { ...V, alias: ['MODE'] });
  d('MODE.MULT', (ctx, ...a) => col(modes(nums(ctx, a))), V);
  const devsq = (l) => { const m = mean(l); return sum(l.map((x) => (x - m) ** 2)); };
  const varS = (l) => devsq(need(l, 2)) / (l.length - 1);
  const varP = (l) => devsq(need(l, 1)) / l.length;
  d('VAR.S', (ctx, ...a) => varS(nums(ctx, a)), { ...V, alias: ['VAR'] });
  d('VAR.P', (ctx, ...a) => varP(nums(ctx, a)), { ...V, alias: ['VARP'] });
  d('VARA', (ctx, ...a) => varS(nums(ctx, a, { mode: 'A' })), V);
  d('VARPA', (ctx, ...a) => varP(nums(ctx, a, { mode: 'A' })), V);
  d('STDEV.S', (ctx, ...a) => Math.sqrt(varS(nums(ctx, a))), { ...V, alias: ['STDEV'] });
  d('STDEV.P', (ctx, ...a) => Math.sqrt(varP(nums(ctx, a))), { ...V, alias: ['STDEVP'] });
  d('STDEVA', (ctx, ...a) => Math.sqrt(varS(nums(ctx, a, { mode: 'A' }))), V);
  d('STDEVPA', (ctx, ...a) => Math.sqrt(varP(nums(ctx, a, { mode: 'A' }))), V);
  d('DEVSQ', (ctx, ...a) => devsq(nums(ctx, a)), V);
  d('AVEDEV', (ctx, ...a) => { const l = need(nums(ctx, a), 1, ERR.NUM); const m = mean(l); return mean(l.map((x) => Math.abs(x - m))); }, V);
  d('GEOMEAN', (ctx, ...a) => { const l = need(nums(ctx, a), 1, ERR.NUM); if (l.some((x) => x <= 0)) throw ERR.NUM; return Math.exp(mean(l.map(Math.log))); }, V);
  d('HARMEAN', (ctx, ...a) => { const l = need(nums(ctx, a), 1, ERR.NUM); if (l.some((x) => x <= 0)) throw ERR.NUM; return l.length / sum(l.map((x) => 1 / x)); }, V);
  d('SKEW', (ctx, ...a) => { const l = need(nums(ctx, a), 3); const n = l.length; const m = mean(l); const s = Math.sqrt(varS(l)); if (!s) throw ERR.DIV0; return (n / ((n - 1) * (n - 2))) * sum(l.map((x) => ((x - m) / s) ** 3)); }, V);
  d('SKEW.P', (ctx, ...a) => { const l = need(nums(ctx, a), 1); const m = mean(l); const s = Math.sqrt(varP(l)); if (!s) throw ERR.DIV0; return mean(l.map((x) => ((x - m) / s) ** 3)); }, V);
  d('KURT', (ctx, ...a) => { const l = need(nums(ctx, a), 4); const n = l.length; const m = mean(l); const s = Math.sqrt(varS(l)); if (!s) throw ERR.DIV0; return ((n * (n + 1)) / ((n - 1) * (n - 2) * (n - 3))) * sum(l.map((x) => ((x - m) / s) ** 4)) - (3 * (n - 1) ** 2) / ((n - 2) * (n - 3)); }, V);
  d('TRIMMEAN', (ctx, a, p) => { const l = sortedNums(nums(ctx, [a])); const pc = num(ctx, p); if (pc < 0 || pc >= 1 || !l.length) throw ERR.NUM; let k = Math.floor((l.length * pc) / 2); return mean(l.slice(k, l.length - k)); }, { min: 2, max: 2, cat });
  d('LARGE', (ctx, a, k) => { const l = sortedNums(nums(ctx, [a])); const f = (kk) => { const i = Math.ceil(kk); if (i < 1 || i > l.length) return ERR.NUM; return l[l.length - i]; }; const kv = ctx.ev.val(k); return isArr(kv) ? kv.map((x) => f(num(ctx, x))) : f(num(ctx, kv)); }, { min: 2, max: 2, cat });
  d('SMALL', (ctx, a, k) => { const l = sortedNums(nums(ctx, [a])); const f = (kk) => { const i = Math.ceil(kk); if (i < 1 || i > l.length) return ERR.NUM; return l[i - 1]; }; const kv = ctx.ev.val(k); return isArr(kv) ? kv.map((x) => f(num(ctx, x))) : f(num(ctx, kv)); }, { min: 2, max: 2, cat });
  const pctInc = (l, p) => { const s = sortedNums(l); const n = s.length; if (!n || p < 0 || p > 1) throw ERR.NUM; const h = (n - 1) * p; const lo = Math.floor(h); return s[lo] + (h - lo) * ((s[lo + 1] ?? s[lo]) - s[lo]); };
  const pctExc = (l, p) => { const s = sortedNums(l); const n = s.length; const h = (n + 1) * p - 1; if (!n || p <= 0 || p >= 1 || h < 0 || h > n - 1) throw ERR.NUM; const lo = Math.floor(h); return s[lo] + (h - lo) * ((s[lo + 1] ?? s[lo]) - s[lo]); };
  d('PERCENTILE.INC', (ctx, a, p) => pctInc(nums(ctx, [a]), num(ctx, p)), { min: 2, max: 2, cat, alias: ['PERCENTILE'] });
  d('PERCENTILE.EXC', (ctx, a, p) => pctExc(nums(ctx, [a]), num(ctx, p)), { min: 2, max: 2, cat });
  d('QUARTILE.INC', (ctx, a, q) => { const k = Math.trunc(num(ctx, q)); if (k < 0 || k > 4) throw ERR.NUM; return pctInc(nums(ctx, [a]), k / 4); }, { min: 2, max: 2, cat, alias: ['QUARTILE'] });
  d('QUARTILE.EXC', (ctx, a, q) => { const k = Math.trunc(num(ctx, q)); if (k < 1 || k > 3) throw ERR.NUM; return pctExc(nums(ctx, [a]), k / 4); }, { min: 2, max: 2, cat });
  const rankOf = (ctx, x, ref, ord, avg) => { const v = num(ctx, x); const l = nums(ctx, [ref]); const asc = num(ctx, ord, 0) !== 0; if (!l.includes(v)) throw ERR.NA; const better = l.filter((y) => (asc ? y < v : y > v)).length; const ties = l.filter((y) => y === v).length; return avg ? better + (ties + 1) / 2 : better + 1; };
  d('RANK.EQ', (ctx, x, r, o) => rankOf(ctx, x, r, o, false), { min: 2, max: 3, lift: [0], cat, alias: ['RANK'] });
  d('RANK.AVG', (ctx, x, r, o) => rankOf(ctx, x, r, o, true), { min: 2, max: 3, lift: [0], cat });
  const prank = (ctx, a, x, sig, exc) => {
    const l = sortedNums(nums(ctx, [a])); const v = num(ctx, x); const s = int(ctx, sig, 3); if (!l.length || s < 1) throw ERR.NUM; if (v < l[0] || v > l[l.length - 1]) throw ERR.NA;
    const n = l.length; const rk = (y) => { const below = l.filter((z) => z < y).length; return exc ? (below + 1) / (n + 1) : n === 1 ? 1 : below / (n - 1); };
    let r; const i = l.indexOf(v);
    if (i >= 0) r = rk(v); else { let k = 0; while (l[k + 1] < v) k++; const lo = l[k]; const hi = l[k + 1]; r = rk(lo) + ((v - lo) / (hi - lo)) * (rk(hi) - rk(lo)); }
    const m = 10 ** s; return Math.floor(r * m + 1e-9) / m;
  };
  d('PERCENTRANK.INC', (ctx, a, x, s) => prank(ctx, a, x, s, false), { min: 2, max: 3, cat, alias: ['PERCENTRANK'] });
  d('PERCENTRANK.EXC', (ctx, a, x, s) => prank(ctx, a, x, s, true), { min: 2, max: 3, cat });
  d('STANDARDIZE', (ctx, x, m, s) => { const sd = num(ctx, s); if (sd <= 0) throw ERR.NUM; return (num(ctx, x) - num(ctx, m)) / sd; }, { min: 3, max: 3, ...L });
  d('FREQUENCY', (ctx, data, bins) => { const l = nums(ctx, [data]); const b = nums(ctx, [bins]); const sb = sortedNums(b); const cnt = new Array(b.length + 1).fill(0); for (const x of l) { let i = sb.findIndex((y) => x <= y); if (i < 0) i = b.length; cnt[i]++; } const res = b.map((bv) => cnt[sb.indexOf(bv)]); res.push(cnt[b.length]); return col(res); }, { min: 2, max: 2, cat });
  d('PROB', (ctx, x, p, lo, hi) => { const xs = numsPositional(ctx, x); const ps = numsPositional(ctx, p); if (xs.length !== ps.length) throw ERR.NA; const tot = sum(ps.filter((v) => v != null)); if (ps.some((v) => v != null && (v < 0 || v > 1)) || Math.abs(tot - 1) > 1e-9) throw ERR.NUM; const a = num(ctx, lo); const b = hi === undefined || hi === MISSING ? a : num(ctx, hi); let s = 0; xs.forEach((v, i) => { if (v != null && v >= a && v <= b) s += ps[i]; }); return s; }, { min: 3, max: 4, cat });

  /* ---------- υπό όρους ---------- */
  d('COUNTIF', (ctx, range, crit) => { const g = arr(ctx, range); const f = criterion(scalar(ctx, crit)); let n = 0; for (const row of g.data) for (const v of row) if (f(v)) n++; return n; }, { min: 2, max: 2, lift: [1], cat });
  const crPairs = (cr) => { if (cr.length % 2) throw ERR.VALUE; const p = []; for (let i = 0; i < cr.length; i += 2) p.push([cr[i], cr[i + 1]]); return p; };
  const LIFTODD = [1, 3, 5, 7, 9, 11, 13, 15, 17, 19];
  const LIFTEVEN = [2, 4, 6, 8, 10, 12, 14, 16, 18, 20];
  d('COUNTIFS', (ctx, ...cr) => matchCriteria(ctx, crPairs(cr)).hits.length, { min: 2, max: 254, lift: LIFTODD, cat });
  const pickNums = (ctx, target, cr) => { const g = arr(ctx, target); const { hits, rows, cols } = matchCriteria(ctx, crPairs(cr)); if (rows !== g.rows || cols !== g.cols) throw ERR.VALUE; const out = []; for (const [r, c] of hits) { const v = g.data[r][c]; if (isErr(v)) throw v; if (typeof v === 'number') out.push(v); } return out; };
  d('AVERAGEIF', (ctx, range, crit, avgRange) => { const g = arr(ctx, range); const f = criterion(scalar(ctx, crit)); let ag = g; if (avgRange !== undefined && avgRange !== MISSING) ag = isRef(avgRange) ? ctx.ev.grid(new XRef(avgRange.sheet, avgRange.r1, avgRange.c1, avgRange.r1 + g.rows - 1, avgRange.c1 + g.cols - 1)) : arr(ctx, avgRange); const l = []; for (let r = 0; r < g.rows; r++) for (let c = 0; c < g.cols; c++) if (f(g.data[r][c])) { const v = ag.data[r]?.[c]; if (isErr(v)) throw v; if (typeof v === 'number') l.push(v); } return mean(need(l)); }, { min: 2, max: 3, lift: [1], cat });
  d('AVERAGEIFS', (ctx, t, ...cr) => mean(need(pickNums(ctx, t, cr))), { min: 3, max: 255, lift: LIFTEVEN, cat });
  d('MAXIFS', (ctx, t, ...cr) => { const l = pickNums(ctx, t, cr); return l.length ? Math.max(...l) : 0; }, { min: 3, max: 255, lift: LIFTEVEN, cat });
  d('MINIFS', (ctx, t, ...cr) => { const l = pickNums(ctx, t, cr); return l.length ? Math.min(...l) : 0; }, { min: 3, max: 255, lift: LIFTEVEN, cat });

  /* ---------- ζεύγη / παλινδρόμηση ---------- */
  const xy = (ctx, ya, xa) => { const Y = flat(ctx, ya); const X = flat(ctx, xa); if (Y.length !== X.length) throw ERR.NA; const ys = []; const xs = []; for (let i = 0; i < Y.length; i++) { if (isErr(Y[i])) throw Y[i]; if (isErr(X[i])) throw X[i]; if (typeof Y[i] === 'number' && typeof X[i] === 'number') { ys.push(Y[i]); xs.push(X[i]); } } return [ys, xs]; };
  const cov = (a, b, s) => { const ma = mean(a); const mb = mean(b); return sum(a.map((x, i) => (x - ma) * (b[i] - mb))) / (a.length - (s ? 1 : 0)); };
  const correl = (ys, xs) => { if (ys.length < 2) throw ERR.DIV0; const r = cov(ys, xs, false) / Math.sqrt(cov(ys, ys, false) * cov(xs, xs, false)); if (!Number.isFinite(r)) throw ERR.DIV0; return r; };
  d('CORREL', (ctx, a, b) => { const [y, x] = xy(ctx, a, b); return correl(y, x); }, { min: 2, max: 2, cat, alias: ['PEARSON'] });
  d('RSQ', (ctx, a, b) => { const [y, x] = xy(ctx, a, b); return correl(y, x) ** 2; }, { min: 2, max: 2, cat });
  d('COVARIANCE.P', (ctx, a, b) => { const [y, x] = xy(ctx, a, b); return cov(need(y), x, false); }, { min: 2, max: 2, cat, alias: ['COVAR'] });
  d('COVARIANCE.S', (ctx, a, b) => { const [y, x] = xy(ctx, a, b); return cov(need(y, 2), x, true); }, { min: 2, max: 2, cat });
  const slope = (y, x) => { const v = cov(x, x, false); if (!v) throw ERR.DIV0; return cov(y, x, false) / v; };
  d('SLOPE', (ctx, a, b) => { const [y, x] = xy(ctx, a, b); return slope(need(y), x); }, { min: 2, max: 2, cat });
  d('INTERCEPT', (ctx, a, b) => { const [y, x] = xy(ctx, a, b); return mean(need(y)) - slope(y, x) * mean(x); }, { min: 2, max: 2, cat });
  d('STEYX', (ctx, a, b) => { const [y, x] = xy(ctx, a, b); if (y.length < 3) throw ERR.DIV0; const r2 = correl(y, x) ** 2; return Math.sqrt((devsq(y) * (1 - r2)) / (y.length - 2)); }, { min: 2, max: 2, cat });
  d('FORECAST.LINEAR', (ctx, xv, a, b) => { const [y, x] = xy(ctx, a, b); const m = slope(need(y), x); return mean(y) + m * (num(ctx, xv) - mean(x)); }, { min: 3, max: 3, lift: [0], cat, alias: ['FORECAST'] });
  d('FISHER', (ctx, x) => { const v = num(ctx, x); if (v <= -1 || v >= 1) throw ERR.NUM; return Math.atanh(v); }, { min: 1, max: 1, ...L });
  d('FISHERINV', (ctx, x) => Math.tanh(num(ctx, x)), { min: 1, max: 1, ...L });

  /** Πολλαπλή γραμμική παλινδρόμηση με ελάχιστα τετράγωνα (κανονικές εξισώσεις). */
  const regress = (ctx, ya, xa, constant, logY) => {
    const Yg = arr(ctx, ya); let Y = Yg.data.flat().map((v) => { if (typeof v !== 'number') throw ERR.VALUE; return logY ? (v <= 0 ? (() => { throw ERR.NUM; })() : Math.log(v)) : v; });
    const n = Y.length; let Xcols;
    if (xa === undefined || xa === MISSING) Xcols = [Y.map((_, i) => i + 1)];
    else {
      const Xg = arr(ctx, xa); const vals = (v) => { if (typeof v !== 'number') throw ERR.VALUE; return v; };
      if (Yg.cols === 1 && Xg.rows === n) Xcols = Array.from({ length: Xg.cols }, (_, j) => Xg.data.map((r) => vals(r[j])));
      else if (Yg.rows === 1 && Xg.cols === n) Xcols = Xg.data.map((r) => r.map(vals));
      else if (Xg.rows * Xg.cols === n) Xcols = [Xg.data.flat().map(vals)];
      else throw ERR.REF;
    }
    const k = Xcols.length; const p = k + (constant ? 1 : 0);
    const row = (i) => { const r = Xcols.map((c) => c[i]); if (constant) r.push(1); return r; };
    const XtX = Array.from({ length: p }, () => new Array(p).fill(0)); const XtY = new Array(p).fill(0);
    for (let i = 0; i < n; i++) { const r = row(i); for (let a = 0; a < p; a++) { XtY[a] += r[a] * Y[i]; for (let b = 0; b < p; b++) XtX[a][b] += r[a] * r[b]; } }
    const inv = inverse(XtX); if (!inv) throw ERR.NUM;
    const beta = inv.map((r) => r.reduce((s, v, j) => s + v * XtY[j], 0));
    return { beta, inv, Y, Xcols, n, k, p, row, constant };
  };
  const linestOut = (ctx, R, stats, logY) => {
    const { beta, inv, Y, n, k, p, row, constant } = R;
    // σειρά του Excel: mₙ … m₁, b
    const coefs = beta.slice(0, k).reverse(); const b = constant ? beta[k] : logY ? 1 : 0; const first = [...coefs.map((m) => (logY ? Math.exp(m) : m)), logY && constant ? Math.exp(b) : logY ? 1 : b];
    if (!stats) return A([first]);
    const fit = Y.map((_, i) => row(i).reduce((s, v, j) => s + v * beta[j], 0));
    const ssres = sum(Y.map((y, i) => (y - fit[i]) ** 2)); const my = mean(Y);
    const sstot = constant ? sum(Y.map((y) => (y - my) ** 2)) : sum(Y.map((y) => y * y)); const ssreg = sstot - ssres;
    const df = n - p; const se2 = df > 0 ? ssres / df : NaN;
    const ses = inv.map((r, i) => Math.sqrt(se2 * r[i]));
    const seRow = [...ses.slice(0, k).reverse(), constant ? ses[k] : ERR.NA];
    const r2 = sstot ? ssreg / sstot : 1; const sey = Math.sqrt(se2);
    const F = df > 0 ? ssreg / k / (ssres / df) : ERR.NUM;
    const pad = (arr2) => { while (arr2.length < k + 1) arr2.push(ERR.NA); return arr2; };
    return A([first, seRow, pad([r2, sey]), pad([F, df]), pad([ssreg, ssres])]);
  };
  d('LINEST', (ctx, y, x, c, s) => linestOut(ctx, regress(ctx, y, x, bool(ctx, c, true), false), bool(ctx, s, false), false), { min: 1, max: 4, cat });
  d('LOGEST', (ctx, y, x, c, s) => linestOut(ctx, regress(ctx, y, x, bool(ctx, c, true), true), bool(ctx, s, false), true), { min: 1, max: 4, cat });
  const predict = (ctx, y, x, nx, c, logY) => {
    const R = regress(ctx, y, x, bool(ctx, c, true), logY);
    let NX; if (nx === undefined || nx === MISSING) NX = Array.from({ length: R.n }, (_, i) => R.Xcols.map((cc) => cc[i]));
    else { const g = arr(ctx, nx); NX = R.k === 1 ? g.data.flat().map((v) => [num(ctx, v)]) : g.data.map((r) => r.map((v) => num(ctx, v))); }
    const out = NX.map((xs) => { const r = R.constant ? [...xs, 1] : xs; const v = r.reduce((s, q, j) => s + q * R.beta[j], 0); return logY ? Math.exp(v) : v; });
    if (nx !== undefined && nx !== MISSING) { const g = arr(ctx, nx); if (R.k === 1) return A(g.data.map((row, i) => row.map((_, j) => out[i * g.cols + j]))); }
    return col(out);
  };
  d('TREND', (ctx, y, x, nx, c) => predict(ctx, y, x, nx, c, false), { min: 1, max: 4, cat });
  d('GROWTH', (ctx, y, x, nx, c) => predict(ctx, y, x, nx, c, true), { min: 1, max: 4, cat });

  /* ---------- κατανομές ---------- */
  const pos = (x) => { if (!(x > 0)) throw ERR.NUM; return x; };
  const prob = (p, open = false) => { if (open ? p <= 0 || p >= 1 : p < 0 || p > 1) throw ERR.NUM; return p; };
  d('NORM.DIST', (ctx, x, m, s, c) => { const sd = pos(num(ctx, s)); const z = (num(ctx, x) - num(ctx, m)) / sd; return bool(ctx, c) ? D.normsdist(z) : D.normpdf(z) / sd; }, { min: 4, max: 4, ...L });
  d('NORMDIST', (ctx, x, m, s, c) => { const sd = pos(num(ctx, s)); const z = (num(ctx, x) - num(ctx, m)) / sd; return bool(ctx, c) ? D.normsdist(z) : D.normpdf(z) / sd; }, { min: 4, max: 4, ...L });
  d('NORM.INV', (ctx, p, m, s) => num(ctx, m) + pos(num(ctx, s)) * D.normsinv(prob(num(ctx, p), true)), { min: 3, max: 3, ...L, alias: ['NORMINV'] });
  d('NORM.S.DIST', (ctx, z, c) => (bool(ctx, c) ? D.normsdist(num(ctx, z)) : D.normpdf(num(ctx, z))), { min: 2, max: 2, ...L });
  d('NORMSDIST', (ctx, z) => D.normsdist(num(ctx, z)), { min: 1, max: 1, ...L });
  d('NORM.S.INV', (ctx, p) => D.normsinv(prob(num(ctx, p), true)), { min: 1, max: 1, ...L, alias: ['NORMSINV'] });
  d('PHI', (ctx, x) => D.normpdf(num(ctx, x)), { min: 1, max: 1, ...L });
  d('GAUSS', (ctx, x) => D.normsdist(num(ctx, x)) - 0.5, { min: 1, max: 1, ...L });
  d('LOGNORM.DIST', (ctx, x, m, s, c) => { const v = pos(num(ctx, x)); const sd = pos(num(ctx, s)); const z = (Math.log(v) - num(ctx, m)) / sd; return bool(ctx, c) ? D.normsdist(z) : D.normpdf(z) / (v * sd); }, { min: 4, max: 4, ...L });
  d('LOGNORMDIST', (ctx, x, m, s) => { const v = pos(num(ctx, x)); const sd = pos(num(ctx, s)); return D.normsdist((Math.log(v) - num(ctx, m)) / sd); }, { min: 3, max: 3, ...L });
  d('LOGNORM.INV', (ctx, p, m, s) => Math.exp(num(ctx, m) + pos(num(ctx, s)) * D.normsinv(prob(num(ctx, p), true))), { min: 3, max: 3, ...L, alias: ['LOGINV'] });
  d('EXPON.DIST', (ctx, x, l, c) => { const v = num(ctx, x); const lam = pos(num(ctx, l)); if (v < 0) throw ERR.NUM; return bool(ctx, c) ? 1 - Math.exp(-lam * v) : lam * Math.exp(-lam * v); }, { min: 3, max: 3, ...L, alias: ['EXPONDIST'] });
  d('WEIBULL.DIST', (ctx, x, a, b, c) => { const v = num(ctx, x); const al = pos(num(ctx, a)); const be = pos(num(ctx, b)); if (v < 0) throw ERR.NUM; return bool(ctx, c) ? 1 - Math.exp(-((v / be) ** al)) : (al / be ** al) * v ** (al - 1) * Math.exp(-((v / be) ** al)); }, { min: 4, max: 4, ...L, alias: ['WEIBULL'] });
  d('GAMMA.DIST', (ctx, x, a, b, c) => { const v = num(ctx, x); const al = pos(num(ctx, a)); const be = pos(num(ctx, b)); if (v < 0) throw ERR.NUM; return bool(ctx, c) ? D.gammp(al, v / be) : v === 0 ? (al === 1 ? 1 / be : al < 1 ? ERR.NUM : 0) : Math.exp((al - 1) * Math.log(v) - v / be - gammaln(al) - al * Math.log(be)); }, { min: 4, max: 4, ...L, alias: ['GAMMADIST'] });
  d('GAMMA.INV', (ctx, p, a, b) => { const pr = prob(num(ctx, p)); const al = pos(num(ctx, a)); const be = pos(num(ctx, b)); if (pr === 0) return 0; if (pr === 1) throw ERR.NUM; return be * D.invert((x) => D.gammp(al, x), pr, 0, Math.max(1, al * 4)); }, { min: 3, max: 3, ...L, alias: ['GAMMAINV'] });
  d('GAMMALN', (ctx, x) => gammaln(pos(num(ctx, x))), { min: 1, max: 1, ...L, alias: ['GAMMALN.PRECISE'] });
  const betaDist = (x, a, b, c, A_ = 0, B = 1) => { if (x < A_ || x > B || A_ === B) throw ERR.NUM; const z = (x - A_) / (B - A_); if (c) return D.betai(z, a, b); return Math.exp((a - 1) * Math.log(z) + (b - 1) * Math.log(1 - z) - (gammaln(a) + gammaln(b) - gammaln(a + b))) / (B - A_); };
  d('BETA.DIST', (ctx, x, a, b, c, lo, hi) => betaDist(num(ctx, x), pos(num(ctx, a)), pos(num(ctx, b)), bool(ctx, c), num(ctx, lo, 0), num(ctx, hi, 1)), { min: 4, max: 6, ...L });
  d('BETADIST', (ctx, x, a, b, lo, hi) => betaDist(num(ctx, x), pos(num(ctx, a)), pos(num(ctx, b)), true, num(ctx, lo, 0), num(ctx, hi, 1)), { min: 3, max: 5, ...L });
  d('BETA.INV', (ctx, p, a, b, lo, hi) => { const pr = prob(num(ctx, p)); const al = pos(num(ctx, a)); const be = pos(num(ctx, b)); const A_ = num(ctx, lo, 0); const B = num(ctx, hi, 1); const z = D.invert((x) => D.betai(x, al, be), pr, 0, 1); return A_ + z * (B - A_); }, { min: 3, max: 5, ...L, alias: ['BETAINV'] });
  const dfp = (x) => { const k = Math.trunc(x); if (k < 1) throw ERR.NUM; return k; };
  d('T.DIST', (ctx, x, df, c) => { const v = num(ctx, x); const k = dfp(num(ctx, df)); return bool(ctx, c) ? D.tcdf(v, k) : D.tpdf(v, k); }, { min: 3, max: 3, ...L });
  d('T.DIST.2T', (ctx, x, df) => { const v = num(ctx, x); if (v < 0) throw ERR.NUM; return 2 * (1 - D.tcdf(v, dfp(num(ctx, df)))); }, { min: 2, max: 2, ...L });
  d('T.DIST.RT', (ctx, x, df) => 1 - D.tcdf(num(ctx, x), dfp(num(ctx, df))), { min: 2, max: 2, ...L });
  d('TDIST', (ctx, x, df, tails) => { const v = num(ctx, x); if (v < 0) throw ERR.NUM; const t = int(ctx, tails); if (t !== 1 && t !== 2) throw ERR.NUM; return t * (1 - D.tcdf(v, dfp(num(ctx, df)))); }, { min: 3, max: 3, ...L });
  const tinv = (p, k) => (p === 0.5 ? 0 : p < 0.5 ? -D.invert((t) => D.tcdf(t, k), 1 - p, 0, 10) : D.invert((t) => D.tcdf(t, k), p, 0, 10));
  d('T.INV', (ctx, p, df) => tinv(prob(num(ctx, p), true), dfp(num(ctx, df))), { min: 2, max: 2, ...L });
  d('T.INV.2T', (ctx, p, df) => { const pr = num(ctx, p); if (pr <= 0 || pr > 1) throw ERR.NUM; return tinv(1 - pr / 2, dfp(num(ctx, df))); }, { min: 2, max: 2, ...L, alias: ['TINV'] });
  d('CHISQ.DIST', (ctx, x, k, c) => { const v = num(ctx, x); const df = dfp(num(ctx, k)); if (v < 0) throw ERR.NUM; return bool(ctx, c) ? D.chicdf(v, df) : D.chipdf(v, df); }, { min: 3, max: 3, ...L });
  d('CHISQ.DIST.RT', (ctx, x, k) => { const v = num(ctx, x); if (v < 0) throw ERR.NUM; return 1 - D.chicdf(v, dfp(num(ctx, k))); }, { min: 2, max: 2, ...L, alias: ['CHIDIST'] });
  d('CHISQ.INV', (ctx, p, k) => { const pr = prob(num(ctx, p)); const df = dfp(num(ctx, k)); if (pr === 1) throw ERR.NUM; return pr === 0 ? 0 : D.invert((x) => D.chicdf(x, df), pr, 0, Math.max(1, df * 2)); }, { min: 2, max: 2, ...L });
  d('CHISQ.INV.RT', (ctx, p, k) => { const pr = prob(num(ctx, p)); const df = dfp(num(ctx, k)); if (pr === 0) throw ERR.NUM; return pr === 1 ? 0 : D.invert((x) => D.chicdf(x, df), 1 - pr, 0, Math.max(1, df * 2)); }, { min: 2, max: 2, ...L, alias: ['CHIINV'] });
  d('F.DIST', (ctx, x, a, b, c) => { const v = num(ctx, x); const d1 = dfp(num(ctx, a)); const d2 = dfp(num(ctx, b)); if (v < 0) throw ERR.NUM; return bool(ctx, c) ? D.fcdf(v, d1, d2) : D.fpdf(v, d1, d2); }, { min: 4, max: 4, ...L });
  d('F.DIST.RT', (ctx, x, a, b) => { const v = num(ctx, x); if (v < 0) throw ERR.NUM; return 1 - D.fcdf(v, dfp(num(ctx, a)), dfp(num(ctx, b))); }, { min: 3, max: 3, ...L, alias: ['FDIST'] });
  d('F.INV', (ctx, p, a, b) => { const pr = prob(num(ctx, p)); const d1 = dfp(num(ctx, a)); const d2 = dfp(num(ctx, b)); if (pr === 1) throw ERR.NUM; return pr === 0 ? 0 : D.invert((x) => D.fcdf(x, d1, d2), pr, 0, 10); }, { min: 3, max: 3, ...L });
  d('F.INV.RT', (ctx, p, a, b) => { const pr = prob(num(ctx, p)); const d1 = dfp(num(ctx, a)); const d2 = dfp(num(ctx, b)); if (pr === 0) throw ERR.NUM; return pr === 1 ? 0 : D.invert((x) => D.fcdf(x, d1, d2), 1 - pr, 0, 10); }, { min: 3, max: 3, ...L, alias: ['FINV'] });
  const binpmf = (k, n, p) => (p === 0 ? (k === 0 ? 1 : 0) : p === 1 ? (k === n ? 1 : 0) : Math.exp(D.lnchoose(n, k) + k * Math.log(p) + (n - k) * Math.log(1 - p)));
  d('BINOM.DIST', (ctx, k, n, p, c) => { const K = Math.trunc(num(ctx, k)); const N = Math.trunc(num(ctx, n)); const P = prob(num(ctx, p)); if (K < 0 || K > N) throw ERR.NUM; if (!bool(ctx, c)) return binpmf(K, N, P); let s = 0; for (let i = 0; i <= K; i++) s += binpmf(i, N, P); return Math.min(1, s); }, { min: 4, max: 4, ...L, alias: ['BINOMDIST'] });
  d('BINOM.DIST.RANGE', (ctx, n, p, a, b) => { const N = Math.trunc(num(ctx, n)); const P = prob(num(ctx, p)); const lo = Math.trunc(num(ctx, a)); const hi = b === undefined || b === MISSING ? lo : Math.trunc(num(ctx, b)); if (lo < 0 || lo > N || hi < lo || hi > N) throw ERR.NUM; let s = 0; for (let i = lo; i <= hi; i++) s += binpmf(i, N, P); return s; }, { min: 3, max: 4, ...L });
  d('BINOM.INV', (ctx, n, p, al) => { const N = Math.trunc(num(ctx, n)); const P = prob(num(ctx, p)); const A_ = prob(num(ctx, al)); if (N < 0) throw ERR.NUM; let s = 0; for (let i = 0; i <= N; i++) { s += binpmf(i, N, P); if (s >= A_ - 1e-12) return i; } return N; }, { min: 3, max: 3, ...L, alias: ['CRITBINOM'] });
  d('NEGBINOM.DIST', (ctx, f, s, p, c) => { const F = Math.trunc(num(ctx, f)); const S = Math.trunc(num(ctx, s)); const P = prob(num(ctx, p)); if (F < 0 || S < 1) throw ERR.NUM; const pmf = (x) => Math.exp(D.lnchoose(x + S - 1, S - 1) + S * Math.log(P) + x * Math.log(1 - P)); if (!bool(ctx, c)) return pmf(F); let t = 0; for (let i = 0; i <= F; i++) t += pmf(i); return t; }, { min: 4, max: 4, ...L });
  d('NEGBINOMDIST', (ctx, f, s, p) => { const F = Math.trunc(num(ctx, f)); const S = Math.trunc(num(ctx, s)); const P = prob(num(ctx, p)); if (F < 0 || S < 1) throw ERR.NUM; return Math.exp(D.lnchoose(F + S - 1, S - 1) + S * Math.log(P) + F * Math.log(1 - P)); }, { min: 3, max: 3, ...L });
  const poispmf = (k, l) => Math.exp(k * Math.log(l) - l - gammaln(k + 1));
  d('POISSON.DIST', (ctx, x, m, c) => { const K = Math.trunc(num(ctx, x)); const l = num(ctx, m); if (K < 0 || l < 0) throw ERR.NUM; if (l === 0) return 1; return bool(ctx, c) ? D.gammq(K + 1, l) : poispmf(K, l); }, { min: 3, max: 3, ...L, alias: ['POISSON'] });
  const hyp = (k, n, K, N) => Math.exp(D.lnchoose(K, k) + D.lnchoose(N - K, n - k) - D.lnchoose(N, n));
  d('HYPGEOM.DIST', (ctx, a, b, c, dd, cu) => { const k = Math.trunc(num(ctx, a)); const n = Math.trunc(num(ctx, b)); const K = Math.trunc(num(ctx, c)); const N = Math.trunc(num(ctx, dd)); if (k < 0 || k > n || k > K || n > N || K > N || n - k > N - K) throw ERR.NUM; if (!bool(ctx, cu)) return hyp(k, n, K, N); let s = 0; for (let i = Math.max(0, n - N + K); i <= k; i++) s += hyp(i, n, K, N); return s; }, { min: 5, max: 5, ...L });
  d('HYPGEOMDIST', (ctx, a, b, c, dd) => { const k = Math.trunc(num(ctx, a)); const n = Math.trunc(num(ctx, b)); const K = Math.trunc(num(ctx, c)); const N = Math.trunc(num(ctx, dd)); if (k < 0 || k > n || k > K || n > N || K > N) throw ERR.NUM; return hyp(k, n, K, N); }, { min: 4, max: 4, ...L });
  d('CONFIDENCE.NORM', (ctx, a, s, n) => { const al = prob(num(ctx, a), true); const sd = pos(num(ctx, s)); const N = Math.trunc(num(ctx, n)); if (N < 1) throw ERR.NUM; return (D.normsinv(1 - al / 2) * sd) / Math.sqrt(N); }, { min: 3, max: 3, ...L, alias: ['CONFIDENCE'] });
  d('CONFIDENCE.T', (ctx, a, s, n) => { const al = prob(num(ctx, a), true); const sd = pos(num(ctx, s)); const N = Math.trunc(num(ctx, n)); if (N < 2) throw ERR.DIV0; return (tinv(1 - al / 2, N - 1) * sd) / Math.sqrt(N); }, { min: 3, max: 3, ...L });

  /* ---------- έλεγχοι ---------- */
  d('T.TEST', (ctx, a1, a2, tl, ty) => {
    const tails = int(ctx, tl); const type = int(ctx, ty); if (![1, 2].includes(tails) || ![1, 2, 3].includes(type)) throw ERR.NUM;
    let t; let df;
    if (type === 1) { const X = flat(ctx, a1); const Y = flat(ctx, a2); if (X.length !== Y.length) throw ERR.NA; const dlist = []; X.forEach((x, i) => { if (typeof x === 'number' && typeof Y[i] === 'number') dlist.push(x - Y[i]); }); need(dlist, 2); const m = mean(dlist); const s = Math.sqrt(varS(dlist)); t = m / (s / Math.sqrt(dlist.length)); df = dlist.length - 1; }
    else { const X = need(nums(ctx, [a1]), 2); const Y = need(nums(ctx, [a2]), 2); const n1 = X.length; const n2 = Y.length; const v1 = varS(X); const v2 = varS(Y); const m1 = mean(X); const m2 = mean(Y);
      if (type === 2) { df = n1 + n2 - 2; const sp = ((n1 - 1) * v1 + (n2 - 1) * v2) / df; t = (m1 - m2) / Math.sqrt(sp * (1 / n1 + 1 / n2)); }
      else { const a = v1 / n1; const b = v2 / n2; t = (m1 - m2) / Math.sqrt(a + b); df = (a + b) ** 2 / (a * a / (n1 - 1) + b * b / (n2 - 1)); } }
    const at = Math.abs(t); const x = df / (df + at * at); const p1 = 0.5 * D.betai(x, df / 2, 0.5);
    return tails * p1;
  }, { min: 4, max: 4, cat, alias: ['TTEST'] });
  d('F.TEST', (ctx, a, b) => { const X = need(nums(ctx, [a]), 2); const Y = need(nums(ctx, [b]), 2); const v1 = varS(X); const v2 = varS(Y); if (!v1 || !v2) throw ERR.DIV0; const f = v1 / v2; const p = D.fcdf(f, X.length - 1, Y.length - 1); return 2 * Math.min(p, 1 - p); }, { min: 2, max: 2, cat, alias: ['FTEST'] });
  d('CHISQ.TEST', (ctx, a, e) => { const O = arr(ctx, a); const E = arr(ctx, e); if (O.rows !== E.rows || O.cols !== E.cols) throw ERR.NA; let x2 = 0; for (let r = 0; r < O.rows; r++) for (let c = 0; c < O.cols; c++) { const o = O.data[r][c]; const ex = E.data[r][c]; if (typeof o !== 'number' || typeof ex !== 'number') continue; if (ex === 0) throw ERR.DIV0; x2 += (o - ex) ** 2 / ex; } const df = O.rows > 1 && O.cols > 1 ? (O.rows - 1) * (O.cols - 1) : O.rows * O.cols - 1; if (df < 1) throw ERR.NA; return 1 - D.chicdf(x2, df); }, { min: 2, max: 2, cat, alias: ['CHITEST'] });
  d('Z.TEST', (ctx, a, x, s) => { const l = need(nums(ctx, [a]), 1, ERR.NA); const sd = s === undefined || s === MISSING ? Math.sqrt(varS(l)) : num(ctx, s); return 1 - D.normsdist((mean(l) - num(ctx, x)) / (sd / Math.sqrt(l.length))); }, { min: 2, max: 3, cat, alias: ['ZTEST'] });
  void gamma; void combin; void checkNum; void scalar;
}
