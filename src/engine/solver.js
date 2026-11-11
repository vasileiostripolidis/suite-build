// Αναζήτηση στόχου και Επίλυση (Solver): γραμμικός προγραμματισμός (Simplex δύο φάσεων με διακλάδωση για ακέραιους)
// και μη γραμμική βελτιστοποίηση (ποινές + BFGS με αριθμητικές παραγώγους). Καθαρή JS· οι τιμές υπολογίζονται μέσω συναρτήσεων.

/** Αναζήτηση στόχου: βρίσκει x ώστε f(x) = goal. f: (x) → αριθμός ή null. */
export function goalSeek(f, x0, goal, { maxIter = 100, tol = 0.001 } = {}) {
  const g = (x) => { const v = f(x); return typeof v === 'number' && Number.isFinite(v) ? v - goal : NaN; };
  let a = x0; let fa = g(a); if (Number.isNaN(fa)) return { ok: false, x: x0 };
  if (Math.abs(fa) <= tol) return { ok: true, x: a, iter: 0 };
  let b = x0 === 0 ? 0.01 : x0 * 1.01; let fb = g(b); let it = 0;
  // τέμνουσα με προστασία
  for (; it < maxIter; it++) {
    if (Number.isNaN(fb)) { b = (a + b) / 2; fb = g(b); continue; }
    if (Math.abs(fb) <= tol) return { ok: true, x: b, iter: it };
    const d = fb - fa; if (d === 0) break;
    let c = b - (fb * (b - a)) / d; if (!Number.isFinite(c)) break;
    if (Math.abs(c - b) > 1e6 * (Math.abs(b) + 1)) c = b + Math.sign(c - b) * 1e6 * (Math.abs(b) + 1);
    a = b; fa = fb; b = c; fb = g(b);
  }
  // διχοτόμηση: αναζήτηση διαστήματος με αλλαγή προσήμου
  let lo = x0; let flo = g(lo); let step = Math.max(1, Math.abs(x0)) * 0.1; let hi = null; let fhi;
  for (let k = 0; k < 60 && hi == null; k++) { for (const s of [1, -1]) { const x = x0 + s * step; const fx = g(x); if (!Number.isNaN(fx) && Math.sign(fx) !== Math.sign(flo)) { hi = x; fhi = fx; break; } } step *= 2; }
  if (hi == null) return { ok: Math.abs(fb) <= tol, x: Number.isNaN(fb) ? x0 : b, iter: it };
  for (let k = 0; k < 200; k++) { const m = (lo + hi) / 2; const fm = g(m); if (Math.abs(fm) <= tol || Math.abs(hi - lo) < 1e-12) return { ok: true, x: m, iter: it + k }; if (Math.sign(fm) === Math.sign(flo)) { lo = m; flo = fm; } else { hi = m; fhi = fm; } }
  void fhi; return { ok: false, x: (lo + hi) / 2 };
}

/* ======================= Simplex (δύο φάσεων) ======================= */
/**
 * max c·x με A x (≤ | ≥ | =) b, x ≥ 0. rows: [{ a:[...], op:'<='|'>='|'=', b }]
 * Επιστρέφει { status: 'optimal'|'infeasible'|'unbounded', x, value }.
 */
export function simplex(c, rows, { maxIter = 5000 } = {}) {
  const n = c.length; const m = rows.length; const EPS = 1e-9;
  // κανονικοποίηση b ≥ 0
  const R = rows.map((r) => (r.b < 0 ? { a: r.a.map((x) => -x), op: r.op === '<=' ? '>=' : r.op === '>=' ? '<=' : '=', b: -r.b } : { ...r, a: [...r.a] }));
  const nSlack = R.filter((r) => r.op !== '=').length; const nArt = R.filter((r) => r.op !== '<=').length;
  const W = n + nSlack + nArt; const T = Array.from({ length: m + 1 }, () => new Float64Array(W + 1)); const basis = new Array(m);
  let s = n; let a = n + nSlack; const art = [];
  R.forEach((r, i) => {
    for (let j = 0; j < n; j++) T[i][j] = r.a[j] || 0; T[i][W] = r.b;
    if (r.op === '<=') { T[i][s] = 1; basis[i] = s++; }
    else if (r.op === '>=') { T[i][s++] = -1; T[i][a] = 1; basis[i] = a; art.push(a++); }
    else { T[i][a] = 1; basis[i] = a; art.push(a++); }
  });
  const pivot = (pr, pc) => { const row = T[pr]; const pv = row[pc]; for (let j = 0; j <= W; j++) row[j] /= pv; for (let i = 0; i <= m; i++) { if (i === pr) continue; const f = T[i][pc]; if (Math.abs(f) < EPS) continue; const ri = T[i]; for (let j = 0; j <= W; j++) ri[j] -= f * row[j]; } basis[pr] = pc; };
  const run = (allowed) => {
    for (let it = 0; it < maxIter; it++) {
      // Bland: πρώτη στήλη με αρνητικό κόστος
      let pc = -1; for (let j = 0; j < W; j++) if (allowed(j) && T[m][j] < -EPS) { pc = j; break; }
      if (pc < 0) return 'optimal';
      let pr = -1; let best = Infinity; for (let i = 0; i < m; i++) if (T[i][pc] > EPS) { const q = T[i][W] / T[i][pc]; if (q < best - EPS || (Math.abs(q - best) <= EPS && basis[i] < basis[pr])) { best = q; pr = i; } }
      if (pr < 0) return 'unbounded';
      pivot(pr, pc);
    }
    return 'iterLimit';
  };
  // φάση 1: ελαχιστοποίηση τεχνητών
  if (art.length) {
    T[m].fill(0); for (const j of art) T[m][j] = 1;
    for (let i = 0; i < m; i++) if (art.includes(basis[i])) for (let j = 0; j <= W; j++) T[m][j] -= T[i][j];
    run(() => true);
    if (-T[m][W] > 1e-7) return { status: 'infeasible' };
    // έξοδος τεχνητών από τη βάση
    for (let i = 0; i < m; i++) if (art.includes(basis[i])) { let pc = -1; for (let j = 0; j < n + nSlack; j++) if (Math.abs(T[i][j]) > EPS) { pc = j; break; } if (pc >= 0) pivot(i, pc); }
  }
  // φάση 2
  T[m].fill(0); for (let j = 0; j < n; j++) T[m][j] = -c[j];
  for (let i = 0; i < m; i++) { const bj = basis[i]; if (bj < n && Math.abs(T[m][bj]) > EPS) { const f = T[m][bj]; for (let j = 0; j <= W; j++) T[m][j] -= f * T[i][j]; } }
  const isArt = new Set(art); const st = run((j) => !isArt.has(j));
  if (st === 'unbounded') return { status: 'unbounded' };
  const x = new Array(n).fill(0); for (let i = 0; i < m; i++) if (basis[i] < n) x[basis[i]] = T[i][W];
  return { status: st === 'optimal' ? 'optimal' : 'iterLimit', x, value: c.reduce((s2, cj, j) => s2 + cj * x[j], 0) };
}
/** LP με ακέραιες μεταβλητές: διακλάδωση και φράγμα πάνω στο simplex. */
export function milp(c, rows, ints, { maxNodes = 2000 } = {}) {
  let best = null; let nodes = 0; const stack = [rows];
  while (stack.length && nodes++ < maxNodes) {
    const rs = stack.pop(); const res = simplex(c, rs);
    if (res.status !== 'optimal') { if (res.status === 'unbounded' && !best) return res; continue; }
    if (best && res.value <= best.value + 1e-9) continue;
    const j = ints.find((k) => Math.abs(res.x[k] - Math.round(res.x[k])) > 1e-6);
    if (j == null) { best = { ...res, x: res.x.map((v, k) => (ints.includes(k) ? Math.round(v) : v)) }; continue; }
    const e = new Array(c.length).fill(0); e[j] = 1; const v = res.x[j];
    stack.push([...rs, { a: e, op: '>=', b: Math.ceil(v) }], [...rs, { a: e, op: '<=', b: Math.floor(v) }]);
  }
  return best ? { ...best, status: 'optimal' } : { status: 'infeasible' };
}

/* ======================= Μοντέλο φύλλου ======================= */
/**
 * model: { n, x0, objective(x)→αριθμός, sense:'max'|'min'|'value', target, constraints:[{ lhs(x)→[αριθμοί], op:'<='|'>='|'=', rhs(x)→[αριθμοί] }],
 *          ints:[δείκτες], bins:[δείκτες], nonneg, method:'auto'|'simplex'|'grg' }
 */
export function solveModel(model) {
  const { n, x0 } = model; const ints = [...new Set([...(model.ints || []), ...(model.bins || [])])];
  const evalAll = (x) => { const o = model.objective(x); const cs = model.constraints.map((k) => ({ l: k.lhs(x), r: k.rhs(x), op: k.op })); return { o, cs }; };
  const method = model.method || 'auto';
  if (method === 'evo') return evolutionary(model, evalAll, ints);
  // γραμμικότητα: συντελεστές από διαφορές και έλεγχος σε τυχαία σημεία
  const base = evalAll(x0); if (typeof base.o !== 'number' || !Number.isFinite(base.o)) return { status: 'error', message: 'Το κελί στόχου δεν περιέχει αριθμητική τιμή.' };
  const grads = []; for (let j = 0; j < n; j++) { const x = [...x0]; x[j] += 1; grads.push(evalAll(x)); }
  const coef = (pick) => grads.map((g) => pick(g) - pick(base));
  const objC = coef((e) => e.o);
  const rowsDef = []; model.constraints.forEach((k, ci) => { const L = base.cs[ci].l; for (let t = 0; t < L.length; t++) { const a = grads.map((g) => g.cs[ci].l[t] - base.cs[ci].l[t] - (g.cs[ci].r[t] - base.cs[ci].r[t])); const b0 = base.cs[ci].r[t] - base.cs[ci].l[t] + a.reduce((s, aj, j) => s + aj * x0[j], 0); rowsDef.push({ a, op: k.op, b: b0, ci, t }); } });
  let linear = true;
  if (method !== 'grg') {
    for (const scale of [3.7, -2.3, 11]) { const x = x0.map((v, j) => v + scale * (j % 2 ? 1 : -0.5)); const e = evalAll(x); const lo = base.o + objC.reduce((s, cj, j) => s + cj * (x[j] - x0[j]), 0); if (typeof e.o !== 'number' || Math.abs(e.o - lo) > 1e-6 * (1 + Math.abs(lo))) { linear = false; break; }
      for (const rd of rowsDef) { const cs = e.cs[rd.ci]; const val = cs.l[rd.t] - cs.r[rd.t]; const pred = base.cs[rd.ci].l[rd.t] - base.cs[rd.ci].r[rd.t] + rd.a.reduce((s, aj, j) => s + aj * (x[j] - x0[j]), 0); if (Math.abs(val - pred) > 1e-6 * (1 + Math.abs(pred))) { linear = false; break; } } if (!linear) break; }
  } else linear = false;
  if (method === 'simplex' && !linear) return { status: 'notLinear', message: 'Το μοντέλο δεν είναι γραμμικό· επίλεξε τη μέθοδο «GRG μη γραμμική».' };
  if (linear) {
    // μετατροπή σε max c·x, x ≥ 0 (οι ελεύθερες μεταβλητές χωρίζονται σε x⁺ − x⁻)
    const sign = model.sense === 'min' ? -1 : 1; const free = !model.nonneg; const N = free ? 2 * n : n;
    const expand = (a) => (free ? [...a, ...a.map((v) => -v)] : a);
    let rows = rowsDef.map((r) => ({ a: expand(r.a), op: r.op, b: r.b }));
    for (const j of model.bins || []) { const e = new Array(N).fill(0); e[j] = 1; if (free) e[n + j] = -1; rows.push({ a: e, op: '<=', b: 1 }); if (free) rows.push({ a: e, op: '>=', b: 0 }); }
    let cvec = expand(objC.map((v) => sign * v));
    if (model.sense === 'value') { const e = expand(objC); rows.push({ a: e, op: '=', b: model.target - base.o + objC.reduce((s, cj, j) => s + cj * x0[j], 0) }); cvec = new Array(N).fill(0); }
    const intIdx = free ? ints.flatMap((j) => [j, n + j]) : ints;
    const res = intIdx.length ? milp(cvec, rows, intIdx) : simplex(cvec, rows);
    if (res.status !== 'optimal') return { status: res.status, message: res.status === 'infeasible' ? 'Η Επίλυση δεν βρήκε εφικτή λύση.' : res.status === 'unbounded' ? 'Οι τιμές του κελιού στόχου δεν συγκλίνουν (απεριόριστο πρόβλημα).' : 'Έφτασε το όριο επαναλήψεων.' };
    const x = free ? x0.map((_, j) => res.x[j] - res.x[n + j]) : res.x.slice(0, n);
    return { status: 'optimal', x: x.map((v) => (Math.abs(v - Math.round(v)) < 1e-9 ? Math.round(v) : v)), linear: true };
  }
  return grg(model, evalAll, ints);
}
/** Μη γραμμική: ποινές για τους περιορισμούς + BFGS με αριθμητική κλίση, σε κύκλους με αυξανόμενη ποινή. */
function grg(model, evalAll, ints) {
  const { n } = model; const sign = model.sense === 'min' ? 1 : model.sense === 'max' ? -1 : 0;
  const viol = (e) => { let v = 0; for (const c of e.cs) for (let t = 0; t < c.l.length; t++) { const d = c.l[t] - c.r[t]; if (c.op === '<=' && d > 0) v += d * d; else if (c.op === '>=' && d < 0) v += d * d; else if (c.op === '=') v += d * d; } return v; };
  const clamp = (x) => x.map((v, j) => { let y = model.nonneg ? Math.max(0, v) : v; if ((model.bins || []).includes(j)) y = Math.min(1, Math.max(0, y)); return y; });
  let mu = 10; let x = clamp([...model.x0]);
  const F = (xx) => { const e = evalAll(xx); if (typeof e.o !== 'number' || !Number.isFinite(e.o)) return Infinity; const obj = model.sense === 'value' ? (e.o - model.target) ** 2 : sign * e.o; return obj + mu * viol(e); };
  for (let outer = 0; outer < 8; outer++) {
    x = bfgs(F, x, clamp, 200);
    const e = evalAll(x); if (viol(e) < 1e-10) { if (outer >= 2) break; }
    mu *= 10;
  }
  if (ints.length) { // στρογγυλοποίηση και τοπική βελτίωση των υπολοίπων
    for (const j of ints) x[j] = Math.round(x[j]);
    const fixed = new Set(ints); const Fsub = (xx) => F(xx.map((v, j) => (fixed.has(j) ? x[j] : v))); x = bfgs(Fsub, x, (xx) => clamp(xx.map((v, j) => (fixed.has(j) ? x[j] : v))), 200);
  }
  const e = evalAll(x); const ok = viol(e) < 1e-6;
  return { status: ok ? 'optimal' : 'infeasible', x, linear: false, message: ok ? null : 'Η Επίλυση δεν βρήκε εφικτή λύση.', local: true };
}
function bfgs(F, x0, project, maxIter) {
  const n = x0.length; let x = project([...x0]); let fx = F(x); if (!Number.isFinite(fx)) return x;
  const grad = (p, fp) => p.map((v, j) => { const h = 1e-6 * Math.max(1, Math.abs(v)); const q = [...p]; q[j] = v + h; const f1 = F(project(q)); q[j] = v - h; const f2 = F(project(q)); return Number.isFinite(f1) && Number.isFinite(f2) ? (f1 - f2) / (2 * h) : Number.isFinite(f1) ? (f1 - fp) / h : 0; });
  let g = grad(x, fx); let H = Array.from({ length: n }, (_, i) => Array.from({ length: n }, (_, j) => (i === j ? 1 : 0)));
  for (let it = 0; it < maxIter; it++) {
    const d = H.map((row) => -row.reduce((s, h, j) => s + h * g[j], 0)); let dg = d.reduce((s, v, j) => s + v * g[j], 0);
    if (dg >= 0) { for (let i = 0; i < n; i++) for (let j = 0; j < n; j++) H[i][j] = i === j ? 1 : 0; for (let j = 0; j < n; j++) d[j] = -g[j]; dg = -g.reduce((s, v) => s + v * v, 0); }
    if (Math.sqrt(g.reduce((s, v) => s + v * v, 0)) < 1e-8) break;
    let t = 1; let xn; let fn;
    for (let k = 0; k < 40; k++) { xn = project(x.map((v, j) => v + t * d[j])); fn = F(xn); if (fn <= fx + 1e-4 * t * dg) break; t *= 0.5; }
    if (!(fn < fx)) break;
    const gn = grad(xn, fn); const s = xn.map((v, j) => v - x[j]); const y = gn.map((v, j) => v - g[j]); const sy = s.reduce((a, v, j) => a + v * y[j], 0);
    if (sy > 1e-12) { const Hy = H.map((row) => row.reduce((a, h, j) => a + h * y[j], 0)); const yHy = y.reduce((a, v, j) => a + v * Hy[j], 0); for (let i = 0; i < n; i++) for (let j = 0; j < n; j++) H[i][j] += ((sy + yHy) * s[i] * s[j]) / (sy * sy) - (Hy[i] * s[j] + s[i] * Hy[j]) / sy; }
    const conv = Math.abs(fx - fn) < 1e-12 * (1 + Math.abs(fx)); x = xn; fx = fn; g = gn; if (conv) break;
  }
  return x;
}

/**
 * Εξελικτική μέθοδος (όπως το «Evolutionary» του Excel): γενετικός αλγόριθμος με όρια από τους περιορισμούς
 * (μεταβλητή ≤/≥ σταθερά) ή, όπου λείπουν, γύρω από τις αρχικές τιμές. Για μη ομαλά προβλήματα (IF, VLOOKUP, ABS…).
 */
export function evolutionary(model, evalAll, ints = [], { pop = 60, gens = 400, seed = 12345 } = {}) {
  const { n, x0 } = model; let st = seed >>> 0; const rnd = () => { st = (st * 1664525 + 1013904223) >>> 0; return st / 4294967296; };
  const gauss = () => { let u = 0; let v = 0; while (!u) u = rnd(); while (!v) v = rnd(); return Math.sqrt(-2 * Math.log(u)) * Math.cos(2 * Math.PI * v); };
  const lo = x0.map((v) => (model.nonneg ? 0 : v - 10 * Math.max(1, Math.abs(v)))); const hi = x0.map((v) => v + 10 * Math.max(1, Math.abs(v)));
  for (const b of model.bounds || []) { if (b.lo != null) lo[b.j] = Math.max(lo[b.j], b.lo); if (b.hi != null) hi[b.j] = Math.min(hi[b.j], b.hi); }
  for (const j of model.bins || []) { lo[j] = 0; hi[j] = 1; }
  const isInt = new Set(ints); const fix = (x) => x.map((v, j) => { let y = Math.min(hi[j], Math.max(lo[j], v)); if (isInt.has(j)) y = Math.round(y); return y; });
  const sign = model.sense === 'min' ? 1 : model.sense === 'max' ? -1 : 0;
  const viol = (e) => { let v = 0; for (const c of e.cs) for (let t = 0; t < c.l.length; t++) { const d = c.l[t] - c.r[t]; if (c.op === '<=' && d > 1e-9) v += d; else if (c.op === '>=' && d < -1e-9) v -= d; else if (c.op === '=' && Math.abs(d) > 1e-9) v += Math.abs(d); } return v; };
  const score = (x) => { const e = evalAll(x); if (typeof e.o !== 'number' || !Number.isFinite(e.o)) return { f: Infinity, v: Infinity, x }; const f = model.sense === 'value' ? Math.abs(e.o - model.target) : sign * e.o; return { f, v: viol(e), x }; };
  const better = (a, b) => (a.v < 1e-7 && b.v < 1e-7 ? a.f < b.f : a.v < b.v); // πρώτα εφικτότητα, μετά στόχος
  let P = [score(fix([...x0]))]; while (P.length < pop) P.push(score(fix(x0.map((_, j) => lo[j] + rnd() * (hi[j] - lo[j])))));
  let best = P.reduce((a, b) => (better(b, a) ? b : a)); let stall = 0;
  for (let g = 0; g < gens && stall < 80; g++) {
    const sigma = 0.15 * Math.pow(0.995, g); const next = [best];
    const pick = () => { const a = P[Math.floor(rnd() * P.length)]; const b = P[Math.floor(rnd() * P.length)]; return better(a, b) ? a : b; };
    while (next.length < pop) {
      const a = pick(); const b = pick(); const w = rnd();
      const child = a.x.map((v, j) => { let y = rnd() < 0.5 ? v * w + b.x[j] * (1 - w) : (rnd() < 0.5 ? v : b.x[j]); if (rnd() < 0.3) y += gauss() * sigma * (hi[j] - lo[j] || 1); return y; });
      next.push(score(fix(child)));
    }
    P = next; const nb = P.reduce((a, b) => (better(b, a) ? b : a)); if (better(nb, best) && (best.v - nb.v > 1e-9 || best.f - nb.f > 1e-9 * (1 + Math.abs(best.f)))) { best = nb; stall = 0; } else stall++;
  }
  // τοπική βελτίωση (συντεταγμένες) γύρω από τη λύση
  let step = 0.01; for (let k = 0; k < 60 && step > 1e-6; k++) { let imp = false; for (let j = 0; j < n; j++) for (const d of [1, -1]) { const x = [...best.x]; x[j] += d * step * (hi[j] - lo[j] || 1); const c = score(fix(x)); if (better(c, best)) { best = c; imp = true; } } if (!imp) step /= 2; }
  const ok = best.v < 1e-6;
  return { status: ok ? 'optimal' : 'infeasible', x: best.x, linear: false, evo: true, local: true, message: ok ? null : 'Η εξελικτική μέθοδος δεν βρήκε εφικτή λύση.' };
}
