// Νεότεροι τύποι γραφημάτων του Excel (καταρράκτης, ιστόγραμμα, Pareto, πλαίσιο-απολήξεις, χάρτης δέντρου, χωνί,
// μετοχές) και γραμμές τάσης. Σχεδίαση σε canvas (και σε PdfContext για εκτύπωση/PDF).

/** Γραμμή τάσης: { type:'linear'|'exp'|'log'|'poly'|'power'|'movingAvg', order, period } → { f(x), eq, r2 } ή null. */
export function fitTrend(xs, ys, t) {
  const pts = []; for (let i = 0; i < ys.length; i++) if (typeof ys[i] === 'number' && typeof xs[i] === 'number') pts.push([xs[i], ys[i]]);
  if (pts.length < 2) return null;
  const n = pts.length; const r2of = (f) => { const my = pts.reduce((s, p) => s + p[1], 0) / n; let ss = 0; let st = 0; for (const [x, y] of pts) { ss += (y - f(x)) ** 2; st += (y - my) ** 2; } return st ? 1 - ss / st : 1; };
  const lin = (P) => { let sx = 0; let sy = 0; let sxx = 0; let sxy = 0; for (const [x, y] of P) { sx += x; sy += y; sxx += x * x; sxy += x * y; } const d = P.length * sxx - sx * sx; if (!d) return null; const b = (P.length * sxy - sx * sy) / d; const a = (sy - b * sx) / P.length; return [a, b]; };
  const f4 = (v) => +v.toPrecision(4);
  switch (t.type) {
    case 'exp': { if (pts.some((p) => p[1] <= 0)) return null; const ab = lin(pts.map(([x, y]) => [x, Math.log(y)])); if (!ab) return null; const A = Math.exp(ab[0]); const B = ab[1]; const f = (x) => A * Math.exp(B * x); return { f, eq: `y = ${f4(A)}e^${f4(B)}x`, r2: r2of(f) }; }
    case 'log': { if (pts.some((p) => p[0] <= 0)) return null; const ab = lin(pts.map(([x, y]) => [Math.log(x), y])); if (!ab) return null; const f = (x) => ab[0] + ab[1] * Math.log(x); return { f, eq: `y = ${f4(ab[1])}ln(x) ${ab[0] < 0 ? '−' : '+'} ${f4(Math.abs(ab[0]))}`, r2: r2of(f) }; }
    case 'power': { if (pts.some((p) => p[0] <= 0 || p[1] <= 0)) return null; const ab = lin(pts.map(([x, y]) => [Math.log(x), Math.log(y)])); if (!ab) return null; const A = Math.exp(ab[0]); const f = (x) => A * x ** ab[1]; return { f, eq: `y = ${f4(A)}x^${f4(ab[1])}`, r2: r2of(f) }; }
    case 'poly': {
      const k = Math.max(2, Math.min(6, t.order || 2)); if (n <= k) return null;
      // κανονικές εξισώσεις (Vandermonde) με απαλοιφή Gauss
      const M = Array.from({ length: k + 1 }, () => new Array(k + 2).fill(0));
      for (const [x, y] of pts) for (let i = 0; i <= k; i++) { for (let j = 0; j <= k; j++) M[i][j] += x ** (i + j); M[i][k + 1] += y * x ** i; }
      for (let i = 0; i <= k; i++) { let p = i; for (let r = i + 1; r <= k; r++) if (Math.abs(M[r][i]) > Math.abs(M[p][i])) p = r; [M[i], M[p]] = [M[p], M[i]]; if (!M[i][i]) return null; for (let r = 0; r <= k; r++) if (r !== i) { const q = M[r][i] / M[i][i]; for (let c = i; c <= k + 1; c++) M[r][c] -= q * M[i][c]; } }
      const c = M.map((row, i) => row[k + 1] / row[i]); const f = (x) => c.reduce((s, ci, i) => s + ci * x ** i, 0);
      const eq = 'y = ' + c.map((ci, i) => [ci, i]).reverse().filter(([ci]) => Math.abs(ci) > 1e-10).map(([ci, i], j) => `${j ? (ci < 0 ? ' − ' : ' + ') : ci < 0 ? '−' : ''}${f4(Math.abs(ci))}${i > 1 ? `x${'⁰¹²³⁴⁵⁶'[i]}` : i === 1 ? 'x' : ''}`).join('');
      return { f, eq, r2: r2of(f) };
    }
    case 'movingAvg': { const p = Math.max(2, t.period || 2); return { moving: p, eq: '', r2: null }; }
    default: { const ab = lin(pts); if (!ab) return null; const f = (x) => ab[0] + ab[1] * x; const z = Math.abs(ab[0]) < 1e-10 * (1 + Math.abs(ab[1])); return { f, eq: `y = ${f4(ab[1])}x${z ? '' : ` ${ab[0] < 0 ? '−' : '+'} ${f4(Math.abs(ab[0]))}`}`, r2: r2of(f) }; }
  }
}
export const TREND_TYPES = { linear: 'Γραμμική', exp: 'Εκθετική', log: 'Λογαριθμική', poly: 'Πολυωνυμική', power: 'Δύναμης', movingAvg: 'Κινητός μέσος όρος' };

const font = (sz, b) => `${b ? '600 ' : ''}${sz}px "Segoe UI", Calibri, Carlito, Arial, sans-serif`;
/** Τετραμόρια (μέθοδος «εξαιρετική» όπως στο Excel: QUARTILE.EXC, με πτώση σε INC για λίγα στοιχεία). */
export function quartiles(vals) {
  const a = vals.filter((v) => typeof v === 'number').sort((x, y) => x - y); const n = a.length; if (!n) return null;
  const q = (p) => { let h = (n + 1) * p; if (h < 1 || h > n) h = (n - 1) * p + 1; const lo = Math.floor(h); const fr = h - lo; return a[Math.max(0, lo - 1)] + fr * ((a[Math.min(n - 1, lo)] ?? a[n - 1]) - a[Math.max(0, lo - 1)]); };
  const q1 = q(0.25); const med = q(0.5); const q3 = q(0.75); const iqr = q3 - q1;
  const inl = a.filter((v) => v >= q1 - 1.5 * iqr && v <= q3 + 1.5 * iqr);
  return { q1, med, q3, lo: inl[0] ?? a[0], hi: inl[inl.length - 1] ?? a[n - 1], mean: a.reduce((s, v) => s + v, 0) / n, out: a.filter((v) => v < q1 - 1.5 * iqr || v > q3 + 1.5 * iqr) };
}
/** Κάδοι ιστογράμματος (κανόνας Scott ή δοσμένο πλάτος/πλήθος). */
export function histogramBins(vals, o = {}) {
  const a = vals.filter((v) => typeof v === 'number').sort((x, y) => x - y); if (!a.length) return [];
  const lo = a[0]; const hi = a[a.length - 1]; let w = o.binWidth;
  if (!w && o.bins) w = (hi - lo) / o.bins || 1;
  if (!w) { const m = a.reduce((s, v) => s + v, 0) / a.length; const sd = Math.sqrt(a.reduce((s, v) => s + (v - m) ** 2, 0) / Math.max(1, a.length - 1)); w = sd ? (3.49 * sd) / Math.cbrt(a.length) : 1; }
  const nb = Math.max(1, Math.min(200, Math.ceil((hi - lo) / w) || 1)); const out = [];
  for (let i = 0; i < nb; i++) { const a0 = lo + i * w; const b0 = i === nb - 1 ? hi : lo + (i + 1) * w; out.push({ a: a0, b: b0, n: 0 }); }
  for (const v of a) { let i = Math.floor((v - lo) / w); if (i >= nb) i = nb - 1; if (i > 0 && v === out[i].a && o.closed !== 'l') i--; out[i].n++; }
  return out;
}

/** Τύποι που σχεδιάζονται εδώ. */
export const EXTRA = new Set(['waterfall', 'histogram', 'pareto', 'boxWhisker', 'treemap', 'funnel', 'stockHLC', 'stockOHLC']);

/** Κοινό πλαίσιο αξόνων: επιστρέφει { plot, vy, yS } αφού σχεδιάσει πλέγμα/ετικέτες τιμών. */
function valueAxis(ctx, box, lo, hi, niceScale, o, fmt, { pct = false, right = null } = {}) {
  const yS = niceScale(Math.min(0, lo), Math.max(0, hi)); ctx.font = font(11);
  const lab = (t) => (pct ? `${Math.round(t * 100)}%` : fmt(t, 'axis'));
  const yw = Math.max(...yS.ticks.map((t) => ctx.measureText(lab(t)).width));
  const plot = { l: box.left + yw + 8, t: box.top + 6, r: box.right - (right ? right + 10 : 10), b: box.bottom - 20 };
  const vy = (v) => plot.b - ((v - yS.min) / (yS.max - yS.min || 1)) * (plot.b - plot.t);
  ctx.fillStyle = '#595959'; ctx.lineWidth = 1;
  for (const t of yS.ticks) { const y = Math.round(vy(t)) + 0.5; if (o.grid !== false) { ctx.strokeStyle = '#d9d9d9'; ctx.beginPath(); ctx.moveTo(plot.l, y); ctx.lineTo(plot.r, y); ctx.stroke(); } ctx.textAlign = 'right'; ctx.textBaseline = 'middle'; ctx.fillText(lab(t), plot.l - 6, y); }
  return { plot, vy, yS };
}
function catLabels(ctx, plot, labels) {
  const n = labels.length; if (!n) return; const cw = (plot.r - plot.l) / n; ctx.font = font(11); ctx.fillStyle = '#595959'; ctx.textAlign = 'center'; ctx.textBaseline = 'top';
  const step = Math.max(1, Math.ceil(Math.max(...labels.map((t) => ctx.measureText(String(t)).width)) / Math.max(1, cw - 4)));
  labels.forEach((t, i) => { if (i % step === 0) ctx.fillText(String(t), plot.l + cw * (i + 0.5), plot.b + 4, cw * step - 2); });
}

/** Σχεδίαση ειδικού τύπου μέσα στο box. */
export function drawExtra(ctx, box, ch, { pal, fmt, niceScale, o }) {
  const type = ch.type; const s0 = ch.series[0] || { vals: [] }; const cats = ch.cats || [];
  if (type === 'waterfall') {
    const vals = s0.vals.map((v) => (typeof v === 'number' ? v : 0)); const totals = new Set(o.totals || cats.map((c, i) => (/σύνολο|total|σύνολα|υπόλοιπο/i.test(String(c)) ? i : -1)).filter((i) => i >= 0));
    let run = 0; const bars = vals.map((v, i) => { if (totals.has(i)) { run = v; return { a: 0, b: v, kind: 'total' }; } const a = run; run += v; return { a, b: run, kind: v >= 0 ? 'up' : 'down' }; });
    const lo = Math.min(0, ...bars.map((x) => Math.min(x.a, x.b))); const hi = Math.max(0, ...bars.map((x) => Math.max(x.a, x.b)));
    const { plot, vy } = valueAxis(ctx, box, lo, hi, niceScale, o, fmt); const cw = (plot.r - plot.l) / (bars.length || 1); const bw = cw * 0.6;
    const col = { up: o.upColor || '#4472c4', down: o.downColor || '#ed7d31', total: o.totalColor || '#a5a5a5' };
    bars.forEach((x, i) => { const X = plot.l + cw * i + (cw - bw) / 2; const y1 = vy(x.a); const y2 = vy(x.b); ctx.fillStyle = col[x.kind]; ctx.fillRect(X, Math.min(y1, y2), bw, Math.max(1, Math.abs(y2 - y1)));
      if (i < bars.length - 1) { ctx.strokeStyle = '#a6a6a6'; ctx.lineWidth = 1; ctx.beginPath(); ctx.moveTo(X + bw, Math.round(vy(x.b)) + 0.5); ctx.lineTo(X + cw, Math.round(vy(x.b)) + 0.5); ctx.stroke(); }
      if (o.labels !== false) { ctx.fillStyle = '#404040'; ctx.font = font(10.5); ctx.textAlign = 'center'; ctx.textBaseline = 'bottom'; ctx.fillText(fmt(vals[i], s0.fmtKey), X + bw / 2, Math.min(y1, y2) - 2); } });
    catLabels(ctx, plot, cats); return [{ label: 'Αύξηση', color: col.up }, { label: 'Μείωση', color: col.down }, { label: 'Σύνολο', color: col.total }];
  }
  if (type === 'histogram' || (type === 'pareto' && !cats.some((c) => typeof c === 'string' && c !== ''))) {
    const bins = histogramBins(s0.vals, o); const counts = bins.map((b) => b.n); const labels = bins.map((b, i) => `${i === 0 ? '[' : '('}${fmt(+b.a.toPrecision(6), 'cat')}, ${fmt(+b.b.toPrecision(6), 'cat')}]`);
    return bars(ctx, box, counts, labels, type === 'pareto', { pal, fmt, niceScale, o, gap: 0.02 });
  }
  if (type === 'pareto') {
    const items = cats.map((c, i) => [String(c ?? ''), typeof s0.vals[i] === 'number' ? s0.vals[i] : 0]); const agg = new Map(); for (const [c, v] of items) agg.set(c, (agg.get(c) || 0) + v);
    const sorted = [...agg].sort((a, b) => b[1] - a[1]); return bars(ctx, box, sorted.map((x) => x[1]), sorted.map((x) => x[0]), true, { pal, fmt, niceScale, o, gap: 0.15 });
  }
  if (type === 'boxWhisker') {
    const st = ch.series.map((s) => quartiles(s.vals)).filter(Boolean); if (!st.length) return null;
    const lo = Math.min(...st.map((q) => Math.min(q.lo, ...q.out))); const hi = Math.max(...st.map((q) => Math.max(q.hi, ...q.out)));
    const { plot, vy } = valueAxis(ctx, box, lo, hi, niceScale, o, fmt); const n = ch.series.length; const cw = (plot.r - plot.l) / n; const bw = Math.min(70, cw * 0.5);
    ch.series.forEach((s, i) => { const q = st[i]; if (!q) return; const cx = plot.l + cw * (i + 0.5); const c = s.color || pal[i % pal.length]; ctx.strokeStyle = '#404040'; ctx.lineWidth = 1;
      ctx.beginPath(); ctx.moveTo(cx, vy(q.hi)); ctx.lineTo(cx, vy(q.q3)); ctx.moveTo(cx, vy(q.q1)); ctx.lineTo(cx, vy(q.lo)); ctx.moveTo(cx - bw / 4, vy(q.hi)); ctx.lineTo(cx + bw / 4, vy(q.hi)); ctx.moveTo(cx - bw / 4, vy(q.lo)); ctx.lineTo(cx + bw / 4, vy(q.lo)); ctx.stroke();
      ctx.fillStyle = c; ctx.fillRect(cx - bw / 2, vy(q.q3), bw, vy(q.q1) - vy(q.q3)); ctx.strokeRect(cx - bw / 2, vy(q.q3), bw, vy(q.q1) - vy(q.q3));
      ctx.strokeStyle = '#ffffff'; ctx.lineWidth = 2; ctx.beginPath(); ctx.moveTo(cx - bw / 2, vy(q.med)); ctx.lineTo(cx + bw / 2, vy(q.med)); ctx.stroke();
      ctx.strokeStyle = '#404040'; ctx.lineWidth = 1.5; const my = vy(q.mean); ctx.beginPath(); ctx.moveTo(cx - 4, my - 4); ctx.lineTo(cx + 4, my + 4); ctx.moveTo(cx + 4, my - 4); ctx.lineTo(cx - 4, my + 4); ctx.stroke();
      for (const v of q.out) { ctx.beginPath(); ctx.arc(cx, vy(v), 3, 0, Math.PI * 2); ctx.fillStyle = '#fff'; ctx.fill(); ctx.strokeStyle = c; ctx.stroke(); } });
    catLabels(ctx, plot, ch.series.map((s) => s.name)); return null;
  }
  if (type === 'treemap') {
    const items = cats.map((c, i) => ({ label: String(c ?? ''), v: typeof s0.vals[i] === 'number' && s0.vals[i] > 0 ? s0.vals[i] : 0, i })).filter((x) => x.v > 0).sort((a, b) => b.v - a.v);
    const rects = squarify(items, { x: box.left, y: box.top, w: box.right - box.left, h: box.bottom - box.top });
    for (const r of rects) { ctx.fillStyle = s0.pointColors?.[r.i] || pal[r.i % pal.length]; ctx.fillRect(r.x, r.y, r.w, r.h); ctx.strokeStyle = '#ffffff'; ctx.lineWidth = 2; ctx.strokeRect(r.x, r.y, r.w, r.h);
      if (r.w > 30 && r.h > 16) { ctx.save(); ctx.beginPath(); ctx.rect(r.x, r.y, r.w, r.h); ctx.clip(); ctx.fillStyle = '#ffffff'; ctx.font = font(11.5, true); ctx.textAlign = 'left'; ctx.textBaseline = 'top'; ctx.fillText(r.label, r.x + 5, r.y + 4); if (o.labels !== false && r.h > 32) { ctx.font = font(10.5); ctx.fillText(fmt(r.v, s0.fmtKey), r.x + 5, r.y + 19); } ctx.restore(); } }
    return null;
  }
  if (type === 'funnel') {
    const vals = s0.vals.map((v) => (typeof v === 'number' ? Math.max(0, v) : 0)); const n = vals.length; if (!n) return null; const max = Math.max(...vals) || 1;
    ctx.font = font(11); const lw = Math.min((box.right - box.left) * 0.3, Math.max(...cats.map((c) => ctx.measureText(String(c ?? '')).width)) + 10);
    const L = box.left + lw; const W = box.right - L - 4; const rh = (box.bottom - box.top) / n;
    vals.forEach((v, i) => { const w = (v / max) * W; const y = box.top + rh * i; ctx.fillStyle = s0.color || pal[0]; ctx.fillRect(L + (W - w) / 2, y + rh * 0.12, w, rh * 0.76); ctx.fillStyle = '#595959'; ctx.textAlign = 'right'; ctx.textBaseline = 'middle'; ctx.fillText(String(cats[i] ?? ''), L - 6, y + rh / 2, lw - 8); if (o.labels !== false) { ctx.fillStyle = w > 40 ? '#ffffff' : '#404040'; ctx.textAlign = 'center'; ctx.fillText(fmt(v, s0.fmtKey), L + W / 2, y + rh / 2); } });
    return null;
  }
  if (type === 'stockHLC' || type === 'stockOHLC') {
    const ohlc = type === 'stockOHLC'; const S = ch.series; const need = ohlc ? 4 : 3; if (S.length < need) { ctx.fillStyle = '#7f7f7f'; ctx.font = font(12); ctx.textAlign = 'center'; ctx.textBaseline = 'middle'; ctx.fillText(ohlc ? 'Χρειάζονται 4 σειρές: Άνοιγμα, Υψηλή, Χαμηλή, Κλείσιμο.' : 'Χρειάζονται 3 σειρές: Υψηλή, Χαμηλή, Κλείσιμο.', (box.left + box.right) / 2, (box.top + box.bottom) / 2); return null; }
    const [O, H, Lo, C] = ohlc ? S : [null, S[0], S[1], S[2]]; const n = Math.max(...S.map((s) => s.vals.length));
    let lo = Infinity; let hi = -Infinity; for (const s of S.slice(0, need)) for (const v of s.vals) if (typeof v === 'number') { lo = Math.min(lo, v); hi = Math.max(hi, v); }
    if (!Number.isFinite(lo)) return null; const pad = (hi - lo) * 0.05; const { plot, vy } = valueAxis(ctx, box, lo - pad, hi + pad, (a, b) => { const sc = niceScale(a, b); return sc; }, o, fmt);
    const cw = (plot.r - plot.l) / (n || 1);
    for (let i = 0; i < n; i++) {
      const cx = plot.l + cw * (i + 0.5); const h = H.vals[i]; const l = Lo.vals[i]; const c = C.vals[i]; const op = O?.vals[i];
      if (typeof h === 'number' && typeof l === 'number') { ctx.strokeStyle = '#404040'; ctx.lineWidth = 1; ctx.beginPath(); ctx.moveTo(Math.round(cx) + 0.5, vy(h)); ctx.lineTo(Math.round(cx) + 0.5, vy(l)); ctx.stroke(); }
      if (ohlc && typeof op === 'number' && typeof c === 'number') { const up = c >= op; const bw = Math.max(3, cw * 0.5); ctx.fillStyle = up ? '#ffffff' : '#404040'; ctx.strokeStyle = '#404040'; const y1 = vy(Math.max(op, c)); const y2 = vy(Math.min(op, c)); ctx.fillRect(cx - bw / 2, y1, bw, Math.max(1, y2 - y1)); ctx.strokeRect(cx - bw / 2 + 0.5, y1 + 0.5, bw - 1, Math.max(1, y2 - y1)); }
      else if (typeof c === 'number') { ctx.strokeStyle = '#404040'; ctx.lineWidth = 1.5; ctx.beginPath(); ctx.moveTo(cx, vy(c)); ctx.lineTo(cx + Math.max(3, cw * 0.25), vy(c)); ctx.stroke(); }
    }
    catLabels(ctx, plot, cats); return null;
  }
  return null;
}
function bars(ctx, box, vals, labels, pareto, { pal, fmt, niceScale, o, gap }) {
  ctx.font = font(11); const rw = pareto ? ctx.measureText('100%').width + 8 : 0;
  const { plot, vy } = valueAxis(ctx, box, 0, Math.max(0, ...vals), niceScale, o, fmt, { right: rw });
  const n = vals.length; const cw = (plot.r - plot.l) / (n || 1); const bw = cw * (1 - gap);
  vals.forEach((v, i) => { const x = plot.l + cw * i + (cw - bw) / 2; const y = vy(v); ctx.fillStyle = pal[0]; ctx.fillRect(x, y, bw, plot.b - y); if (o.labels) { ctx.fillStyle = '#404040'; ctx.font = font(10.5); ctx.textAlign = 'center'; ctx.textBaseline = 'bottom'; ctx.fillText(fmt(v), x + bw / 2, y - 2); } });
  if (pareto) {
    const tot = vals.reduce((s, v) => s + v, 0) || 1; let acc = 0; const py = (p) => plot.b - p * (plot.b - plot.t);
    ctx.fillStyle = '#595959'; ctx.font = font(11); ctx.textAlign = 'left'; ctx.textBaseline = 'middle'; for (const p of [0, 0.2, 0.4, 0.6, 0.8, 1]) ctx.fillText(`${Math.round(p * 100)}%`, plot.r + 6, py(p));
    ctx.strokeStyle = pal[1]; ctx.lineWidth = 2.25; ctx.beginPath(); vals.forEach((v, i) => { acc += v; const x = plot.l + cw * (i + 0.5); const y = py(acc / tot); if (i) ctx.lineTo(x, y); else ctx.moveTo(x, y); }); ctx.stroke();
    acc = 0; vals.forEach((v, i) => { acc += v; const x = plot.l + cw * (i + 0.5); ctx.fillStyle = pal[1]; ctx.beginPath(); ctx.arc(x, py(acc / tot), 3.2, 0, Math.PI * 2); ctx.fill(); });
  }
  catLabels(ctx, plot, labels);
  return pareto ? [{ label: 'Τιμές', color: pal[0] }, { label: 'Αθροιστικό %', color: pal[1], line: true }] : null;
}
/** Χάρτης δέντρου: τετραγωνοποιημένη διάταξη (Bruls κ.ά.). */
function squarify(items, r) {
  const out = []; const tot = items.reduce((s, x) => s + x.v, 0); if (!tot || r.w <= 0 || r.h <= 0) return out;
  const scale = (r.w * r.h) / tot; let rest = items.map((x) => ({ ...x, a: x.v * scale })); let rc = { ...r };
  const worst = (row, side) => { const s = row.reduce((t, x) => t + x.a, 0); const mx = Math.max(...row.map((x) => x.a)); const mn = Math.min(...row.map((x) => x.a)); return Math.max((side * side * mx) / (s * s), (s * s) / (side * side * mn)); };
  while (rest.length) {
    const side = Math.min(rc.w, rc.h); const row = [rest[0]]; let i = 1;
    while (i < rest.length && worst([...row, rest[i]], side) <= worst(row, side)) { row.push(rest[i]); i++; }
    rest = rest.slice(i); const s = row.reduce((t, x) => t + x.a, 0);
    if (rc.w >= rc.h) { const w = s / rc.h; let y = rc.y; for (const x of row) { const h = x.a / w; out.push({ ...x, x: rc.x, y, w, h }); y += h; } rc = { x: rc.x + w, y: rc.y, w: rc.w - w, h: rc.h }; }
    else { const h = s / rc.w; let x0 = rc.x; for (const x of row) { const w = x.a / h; out.push({ ...x, x: x0, y: rc.y, w, h }); x0 += w; } rc = { x: rc.x, y: rc.y + h, w: rc.w, h: rc.h - h }; }
  }
  return out;
}
