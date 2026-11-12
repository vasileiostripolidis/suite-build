// Σχεδίαση γραφημάτων σε canvas (χωρίς εξωτερικές βιβλιοθήκες).
import { EXTRA as EXTRA_T, drawExtra, fitTrend } from './extra.js';
// Είσοδος: { type, title, series:[{ name, vals, xs, sizes, kind, axis, color }], cats, opts:{ legend, labels, grid, xTitle, yTitle, palette, fmt } }
export const PALETTES = {
  office: ['#4472c4', '#ed7d31', '#a5a5a5', '#ffc000', '#5b9bd5', '#70ad47', '#264478', '#9e480e', '#636363', '#997300', '#255e91', '#43682b'],
  green: ['#2e7d4f', '#5aa469', '#94c973', '#c7e59f', '#1f5c3a', '#3f8f5c', '#76b37e', '#a9d38e'],
  warm: ['#c0504d', '#f79646', '#ffc000', '#9bbb59', '#8064a2', '#4bacc6', '#953735', '#b65708'],
  mono: ['#2f5597', '#4472c4', '#8faadc', '#b4c7e7', '#1f3864', '#3a5ea8', '#6d8fd0', '#a1b8e2'],
  gray: ['#404040', '#7f7f7f', '#a6a6a6', '#d9d9d9', '#262626', '#595959', '#8c8c8c', '#bfbfbf'],
};
/** Τύποι γραφημάτων (16 + συνδυασμός). */
export const CHART_TYPES = [
  ['colClustered', 'Ομαδοποιημένες στήλες', 'Στήλες'], ['colStacked', 'Σωρευμένες στήλες', 'Στήλες'], ['colPercent', 'Σωρευμένες στήλες 100%', 'Στήλες'],
  ['barClustered', 'Ομαδοποιημένες ράβδοι', 'Ράβδοι'], ['barStacked', 'Σωρευμένες ράβδοι', 'Ράβδοι'], ['barPercent', 'Σωρευμένες ράβδοι 100%', 'Ράβδοι'],
  ['line', 'Γραμμή', 'Γραμμή'], ['lineMarkers', 'Γραμμή με δείκτες', 'Γραμμή'], ['lineStacked', 'Σωρευμένη γραμμή', 'Γραμμή'],
  ['area', 'Περιοχή', 'Περιοχή'], ['areaStacked', 'Σωρευμένη περιοχή', 'Περιοχή'],
  ['pie', 'Πίτα', 'Πίτα'], ['doughnut', 'Ντόνατ', 'Πίτα'],
  ['scatter', 'Διασπορά', 'Διασπορά'], ['scatterLines', 'Διασπορά με γραμμές', 'Διασπορά'], ['bubble', 'Φυσαλίδες', 'Διασπορά'],
  ['radar', 'Ραντάρ', 'Ραντάρ'], ['radarFilled', 'Ραντάρ με γέμισμα', 'Ραντάρ'],
  ['combo', 'Συνδυασμός: στήλες και γραμμή', 'Συνδυασμός'],
  ['histogram', 'Ιστόγραμμα', 'Στατιστικά'], ['pareto', 'Pareto', 'Στατιστικά'], ['boxWhisker', 'Πλαίσιο και απολήξεις', 'Στατιστικά'],
  ['waterfall', 'Καταρράκτης', 'Καταρράκτης'], ['funnel', 'Χωνί', 'Καταρράκτης'],
  ['treemap', 'Χάρτης δέντρου', 'Ιεραρχία'],
  ['stockHLC', 'Μετοχές: Υψηλή–Χαμηλή–Κλείσιμο', 'Μετοχές'], ['stockOHLC', 'Μετοχές: Άνοιγμα–Υψηλή–Χαμηλή–Κλείσιμο', 'Μετοχές'],
];
export { EXTRA } from './extra.js';
export const isPie = (t) => t === 'pie' || t === 'doughnut';
export const isXY = (t) => t === 'scatter' || t === 'scatterLines' || t === 'bubble';
const isBar = (t) => t.startsWith('bar');
const stackMode = (t) => (/Percent$/.test(t) ? 'percent' : /Stacked$/.test(t) ? 'stacked' : null);

/** «Ωραίες» υποδιαιρέσεις άξονα. */
export function niceScale(min, max, maxTicks = 7) {
  if (!Number.isFinite(min) || !Number.isFinite(max)) { min = 0; max = 1; }
  if (min === max) { if (min === 0) { max = 1; } else if (min > 0) { min = 0; } else { max = 0; } }
  const range = niceNum(max - min, false); const step = niceNum(range / (maxTicks - 1), true);
  const lo = Math.floor(min / step) * step; const hi = Math.ceil(max / step) * step;
  const ticks = []; for (let v = lo; v <= hi + step / 2; v += step) ticks.push(+v.toPrecision(12));
  return { min: lo, max: hi, step, ticks };
}
function niceNum(x, round) { const e = Math.floor(Math.log10(x || 1)); const f = x / 10 ** e; let nf; if (round) nf = f < 1.5 ? 1 : f < 3 ? 2 : f < 7 ? 5 : 10; else nf = f <= 1 ? 1 : f <= 2 ? 2 : f <= 5 ? 5 : 10; return nf * 10 ** e; }

export function renderChart(ctx, W, H, ch, { selectedSeries = -1 } = {}) {
  const o = ch.opts || {}; const pal = PALETTES[o.palette] || PALETTES.office; const fmt = o.fmt || ((v) => String(+(+v).toPrecision(10)));
  const font = (sz, b) => `${b ? '600 ' : ''}${sz}px "Segoe UI", Calibri, Carlito, Arial, sans-serif`;
  ctx.save(); ctx.fillStyle = o.bg || '#ffffff'; ctx.fillRect(0, 0, W, H);
  const type = ch.type; const series = ch.series.map((s, i) => ({ ...s, color: s.color || pal[i % pal.length] }));
  const cats = ch.cats || [];
  let top = 8; let left = 8; let right = W - 8; let bottom = H - 8;
  // τίτλος
  if (ch.title) { ctx.fillStyle = '#404040'; ctx.font = font(15, true); ctx.textAlign = 'center'; ctx.textBaseline = 'top'; ctx.fillText(ch.title, W / 2, top + 2, W - 20); top += 26; }
  if (EXTRA_T.has(type)) {
    const box = { left, top, right, bottom: bottom - (type === 'waterfall' || type === 'pareto' || (type === 'histogram' && false) ? 22 : 0) };
    let leg = null; try { leg = drawExtra(ctx, box, { ...ch, series }, { pal, fmt, niceScale, o }); } catch (e) { console.warn(e); }
    if (leg && (o.legend ?? 'bottom') !== 'none') { ctx.font = font(11.5); let x = W / 2 - leg.reduce((a, it) => a + ctx.measureText(it.label).width + 26, 0) / 2; for (const it of leg) { drawSwatch(ctx, it, x, bottom - 14, 10); ctx.fillStyle = '#404040'; ctx.textAlign = 'left'; ctx.textBaseline = 'middle'; ctx.fillText(it.label, x + 14, bottom - 9); x += ctx.measureText(it.label).width + 26; } }
    ctx.restore(); return;
  }
  // υπόμνημα
  const legendItems = isPie(type) ? cats.map((c, i) => ({ label: String(c ?? ''), color: (series[0]?.pointColors?.[i]) || pal[i % pal.length] })) : series.map((s) => ({ label: String(s.name ?? ''), color: s.color, line: s.kind === 'line' || (!s.kind && /^line|scatterLines|radar$/.test(type)) }));
  const lp = o.legend ?? 'right';
  if (lp !== 'none' && legendItems.length && !(series.length === 1 && !isPie(type) && lp === 'auto')) {
    ctx.font = font(11.5); const sw = 10; const pad = 6;
    if (lp === 'right' || lp === 'left') {
      const w = Math.min(W * 0.35, Math.max(...legendItems.map((it) => ctx.measureText(it.label).width)) + sw + pad * 3); const lh = 17; const total = legendItems.length * lh; let y = Math.max(top, (top + bottom) / 2 - total / 2);
      const x0 = lp === 'right' ? right - w : left + pad;
      for (const it of legendItems) { if (y + lh > bottom) break; drawSwatch(ctx, it, x0 + pad, y + 3, sw); ctx.fillStyle = '#404040'; ctx.textAlign = 'left'; ctx.textBaseline = 'middle'; ctx.fillText(it.label, x0 + pad + sw + 5, y + 8, w - sw - pad * 2); y += lh; }
      if (lp === 'right') right -= w + 4; else left += w + 4;
    } else {
      const items = legendItems.map((it) => ({ ...it, w: ctx.measureText(it.label).width + sw + 16 })); const rows = []; let row = []; let rw = 0;
      for (const it of items) { if (rw + it.w > right - left && row.length) { rows.push([row, rw]); row = []; rw = 0; } row.push(it); rw += it.w; } if (row.length) rows.push([row, rw]);
      const lh = 17; const total = rows.length * lh; let y = lp === 'top' ? top : bottom - total;
      for (const [r, w] of rows) { let x = (left + right) / 2 - w / 2; for (const it of r) { drawSwatch(ctx, it, x, y + 3, sw); ctx.fillStyle = '#404040'; ctx.textAlign = 'left'; ctx.textBaseline = 'middle'; ctx.fillText(it.label, x + sw + 5, y + 8); x += it.w; } y += lh; }
      if (lp === 'top') top += total + 4; else bottom -= total + 4;
    }
  }
  if (!series.length || series.every((s) => !(s.vals || []).some((v) => typeof v === 'number'))) { ctx.fillStyle = '#999'; ctx.font = font(12); ctx.textAlign = 'center'; ctx.textBaseline = 'middle'; ctx.fillText('Δεν υπάρχουν αριθμητικά δεδομένα', W / 2, (top + bottom) / 2); ctx.restore(); return; }
  if (isPie(type)) { drawPie(ctx, { left, top, right, bottom }, series[0], cats, type === 'doughnut', o, fmt, pal); ctx.restore(); return; }
  if (type === 'radar' || type === 'radarFilled') { drawRadar(ctx, { left, top, right, bottom }, series, cats, type === 'radarFilled', o, fmt, font); ctx.restore(); return; }
  // άξονες: εύρος τιμών
  const xy = isXY(type); const bar = isBar(type); const stack = stackMode(type);
  const prim = series.filter((s) => s.axis !== 'secondary'); const sec = series.filter((s) => s.axis === 'secondary');
  const range = (list) => {
    let lo = Infinity; let hi = -Infinity;
    if (stack && list === prim) { const n = Math.max(...list.map((s) => s.vals.length)); for (let i = 0; i < n; i++) { let pos = 0; let neg = 0; let tot = 0; for (const s of list) { const v = s.vals[i]; if (typeof v !== 'number') continue; if (v >= 0) pos += v; else neg += v; tot += Math.abs(v); } if (stack === 'percent') { lo = Math.min(lo, tot ? (neg / tot) * 100 : 0); hi = Math.max(hi, tot ? (pos / tot) * 100 : 0); } else { lo = Math.min(lo, neg); hi = Math.max(hi, pos); } } }
    else for (const s of list) for (const v of s.vals) if (typeof v === 'number') { lo = Math.min(lo, v); hi = Math.max(hi, v); }
    if (!Number.isFinite(lo)) { lo = 0; hi = 1; }
    if (stack === 'percent' && list === prim) { lo = Math.max(-100, Math.min(0, lo)); hi = Math.min(100, Math.max(0, hi)); }
    const isLine = !bar && !type.startsWith('col') && !type.startsWith('area') && type !== 'combo';
    if (!isLine || lo > 0 && hi / lo > 3) lo = Math.min(0, lo); if (hi < 0) hi = 0;
    return niceScale(lo, hi);
  };
  const yS = range(prim.length ? prim : series); const y2S = sec.length ? range(sec) : null;
  let xS = null; if (xy) { let lo = Infinity; let hi = -Infinity; for (const s of series) (s.xs || []).forEach((v, i) => { if (typeof v === 'number' && typeof s.vals[i] === 'number') { lo = Math.min(lo, v); hi = Math.max(hi, v); } }); xS = niceScale(lo === Infinity ? 0 : lo, hi === -Infinity ? 1 : hi); }
  // περιθώρια για τις ετικέτες των αξόνων
  ctx.font = font(11); const valLabel = (v) => (stack === 'percent' ? `${v}%` : fmt(v, 'axis'));
  const yLabW = Math.max(...yS.ticks.map((t) => ctx.measureText(valLabel(t)).width)); const y2LabW = y2S ? Math.max(...y2S.ticks.map((t) => ctx.measureText(fmt(t, 'axis2')).width)) : 0;
  const catLabels = xy ? xS.ticks.map((t) => fmt(t, 'x')) : cats.map((c) => (c == null ? '' : typeof c === 'number' ? fmt(c, 'cat') : String(c)));
  if (o.yTitle) left += 18; if (o.xTitle) bottom -= 18; if (y2S && o.y2Title) right -= 18;
  let plot;
  if (bar) { const catW = Math.min(W * 0.3, Math.max(0, ...catLabels.map((t) => ctx.measureText(t).width)) + 8); plot = { l: left + catW, t: top + 4, r: right - 8, b: bottom - 18 }; }
  else plot = { l: left + yLabW + 8, t: top + 6, r: right - (y2S ? y2LabW + 10 : 10), b: bottom - 20 };
  // περιστροφή ετικετών κατηγοριών αν δεν χωρούν
  const n = xy ? 0 : Math.max(cats.length, ...series.map((s) => s.vals.length));
  let rot = false; if (!bar && !xy && n) { const cw = (plot.r - plot.l) / n; const maxW = Math.max(0, ...catLabels.map((t) => ctx.measureText(t).width)); if (maxW > cw - 4) { rot = true; plot.b = bottom - Math.min(70, maxW * 0.72 + 12); } }
  const W2 = plot.r - plot.l; const H2 = plot.b - plot.t; if (W2 < 20 || H2 < 20) { ctx.restore(); return; }
  const vy = (v, sc = yS) => plot.b - ((v - sc.min) / (sc.max - sc.min || 1)) * H2;
  const vx = (v) => plot.l + ((v - yS.min) / (yS.max - yS.min || 1)) * W2; // για ράβδους: οι τιμές οριζόντια
  // πλέγμα και ετικέτες τιμών
  ctx.lineWidth = 1; ctx.font = font(11); ctx.fillStyle = '#595959';
  for (const t of yS.ticks) {
    if (bar) { const x = Math.round(vx(t)) + 0.5; if (o.grid !== false) { ctx.strokeStyle = '#d9d9d9'; ctx.beginPath(); ctx.moveTo(x, plot.t); ctx.lineTo(x, plot.b); ctx.stroke(); } ctx.textAlign = 'center'; ctx.textBaseline = 'top'; ctx.fillText(valLabel(t), x, plot.b + 4); }
    else { const y = Math.round(vy(t)) + 0.5; if (o.grid !== false) { ctx.strokeStyle = '#d9d9d9'; ctx.beginPath(); ctx.moveTo(plot.l, y); ctx.lineTo(plot.r, y); ctx.stroke(); } ctx.textAlign = 'right'; ctx.textBaseline = 'middle'; ctx.fillText(valLabel(t), plot.l - 6, y); }
  }
  if (y2S) for (const t of y2S.ticks) { const y = Math.round(vy(t, y2S)) + 0.5; ctx.textAlign = 'left'; ctx.textBaseline = 'middle'; ctx.fillText(fmt(t, 'axis2'), plot.r + 6, y); }
  // άξονας κατηγοριών
  ctx.strokeStyle = '#bfbfbf';
  if (xy) { for (const t of xS.ticks) { const x = plot.l + ((t - xS.min) / (xS.max - xS.min || 1)) * W2; if (o.grid !== false && o.xgrid) { ctx.strokeStyle = '#ececec'; ctx.beginPath(); ctx.moveTo(Math.round(x) + 0.5, plot.t); ctx.lineTo(Math.round(x) + 0.5, plot.b); ctx.stroke(); } ctx.textAlign = 'center'; ctx.textBaseline = 'top'; ctx.fillText(fmt(t, 'x'), x, plot.b + 4); } ctx.strokeStyle = '#bfbfbf'; ctx.beginPath(); ctx.moveTo(plot.l, Math.round(vy(Math.max(yS.min, Math.min(yS.max, 0)))) + 0.5); ctx.lineTo(plot.r, Math.round(vy(Math.max(yS.min, Math.min(yS.max, 0)))) + 0.5); ctx.stroke(); }
  else if (bar) { const zx = Math.round(vx(Math.max(yS.min, Math.min(yS.max, 0)))) + 0.5; ctx.beginPath(); ctx.moveTo(zx, plot.t); ctx.lineTo(zx, plot.b); ctx.stroke(); const ch2 = H2 / (n || 1); catLabels.forEach((t, i) => { ctx.textAlign = 'right'; ctx.textBaseline = 'middle'; ctx.fillText(t, plot.l - 6, plot.b - ch2 * (i + 0.5), plot.l - left - 8); }); }
  else { const zy = Math.round(vy(Math.max(yS.min, Math.min(yS.max, 0)))) + 0.5; ctx.beginPath(); ctx.moveTo(plot.l, zy); ctx.lineTo(plot.r, zy); ctx.stroke(); const cw = W2 / (n || 1); const step = rot ? Math.max(1, Math.ceil(n / Math.max(1, Math.floor(W2 / 14)))) : 1; catLabels.forEach((t, i) => { if (i % step) return; const x = plot.l + cw * (i + 0.5); if (rot) { ctx.save(); ctx.translate(x, plot.b + 4); ctx.rotate(-Math.PI / 4); ctx.textAlign = 'right'; ctx.textBaseline = 'middle'; ctx.fillText(t, 0, 0); ctx.restore(); } else { ctx.textAlign = 'center'; ctx.textBaseline = 'top'; ctx.fillText(t, x, plot.b + 4, cw); } }); }
  // τίτλοι αξόνων
  ctx.fillStyle = '#595959'; ctx.font = font(11.5, true);
  if (o.xTitle) { ctx.textAlign = 'center'; ctx.textBaseline = 'bottom'; ctx.fillText(o.xTitle, (plot.l + plot.r) / 2, H - 6 - (lp === 'bottom' ? (H - 8 - bottom - 18) : 0)); }
  if (o.yTitle) { ctx.save(); ctx.translate(left - 6, (plot.t + plot.b) / 2); ctx.rotate(-Math.PI / 2); ctx.textAlign = 'center'; ctx.textBaseline = 'top'; ctx.fillText(o.yTitle, 0, -10); ctx.restore(); }
  // σειρές
  ctx.save(); ctx.beginPath(); ctx.rect(plot.l - 1, plot.t - 6, W2 + 2, H2 + 12); ctx.clip();
  const kindOf = (s) => s.kind || (type.startsWith('col') || type === 'combo' ? 'col' : bar ? 'bar' : type.startsWith('line') ? 'line' : type.startsWith('area') ? 'area' : xy ? 'xy' : 'col');
  const colSeries = series.filter((s) => kindOf(s) === 'col' || kindOf(s) === 'bar');
  const labels = [];
  // στήλες/ράβδοι
  if (colSeries.length) {
    const cw = (bar ? H2 : W2) / (n || 1); const gap = cw * 0.35; const groupW = cw - gap; const per = stack ? groupW : groupW / colSeries.length;
    const posAcc = new Array(n).fill(0); const negAcc = new Array(n).fill(0); const tot = new Array(n).fill(0);
    if (stack === 'percent') for (let i = 0; i < n; i++) for (const s of colSeries) { const v = s.vals[i]; if (typeof v === 'number') tot[i] += Math.abs(v); }
    colSeries.forEach((s, si) => {
      const sc = s.axis === 'secondary' && y2S ? y2S : yS;
      for (let i = 0; i < n; i++) {
        let v = s.vals[i]; if (typeof v !== 'number') continue; const raw = v; if (stack === 'percent') v = tot[i] ? (v / tot[i]) * 100 : 0;
        let base = 0; if (stack) { if (v >= 0) { base = posAcc[i]; posAcc[i] += v; } else { base = negAcc[i]; negAcc[i] += v; } }
        ctx.fillStyle = s.pointColors?.[i] || s.color; ctx.globalAlpha = selectedSeries >= 0 && selectedSeries !== series.indexOf(s) ? 0.45 : 1;
        if (bar) { const y = plot.b - cw * (i + 1) + gap / 2 + (stack ? 0 : per * si); const x1 = vx(base); const x2 = vx(base + v); ctx.fillRect(Math.min(x1, x2), y, Math.abs(x2 - x1), per - (stack ? 0 : 1)); if (o.labels) labels.push([fmt(raw, s.fmtKey), Math.max(x1, x2) + 3, y + per / 2, 'left']); }
        else { const x = plot.l + cw * i + gap / 2 + (stack ? 0 : per * si); const y1 = vy(base, sc); const y2 = vy(base + v, sc); ctx.fillRect(x, Math.min(y1, y2), per - (stack ? 0 : 1), Math.abs(y2 - y1)); if (o.labels) labels.push([fmt(raw, s.fmtKey), x + per / 2, stack ? (y1 + y2) / 2 : Math.min(y1, y2) - 3, 'center', stack ? 'middle' : 'bottom']); }
      }
    });
    ctx.globalAlpha = 1;
  }
  // περιοχές (σωρευμένες από κάτω προς τα πάνω)
  const areaSeries = series.filter((s) => kindOf(s) === 'area'); const acc = new Array(n).fill(0); const cw = W2 / (n || 1);
  areaSeries.forEach((s) => {
    const pts = []; for (let i = 0; i < n; i++) { const v = typeof s.vals[i] === 'number' ? s.vals[i] : 0; const base = stack ? acc[i] : 0; pts.push([plot.l + cw * (i + 0.5), vy(base + v), vy(base)]); if (stack) acc[i] += v; }
    if (!pts.length) return; ctx.fillStyle = s.color; ctx.globalAlpha = stack ? 0.9 : 0.75; ctx.beginPath(); ctx.moveTo(pts[0][0], pts[0][2]); for (const p of pts) ctx.lineTo(p[0], p[1]); for (let i = pts.length - 1; i >= 0; i--) ctx.lineTo(pts[i][0], pts[i][2]); ctx.closePath(); ctx.fill(); ctx.globalAlpha = 1;
  });
  // γραμμές
  const lineAcc = new Array(n).fill(0);
  series.filter((s) => kindOf(s) === 'line').forEach((s) => {
    const sc = s.axis === 'secondary' && y2S ? y2S : yS; ctx.strokeStyle = s.color; ctx.lineWidth = 2.25; ctx.lineJoin = 'round'; ctx.beginPath(); let started = false; const pts = [];
    for (let i = 0; i < n; i++) { let v = s.vals[i]; if (typeof v !== 'number') { if (!o.gapsAsZero) { started = false; continue; } v = 0; } const base = type === 'lineStacked' ? lineAcc[i] : 0; if (type === 'lineStacked') lineAcc[i] += v; const x = plot.l + cw * (i + 0.5); const y = vy(base + v, sc); if (!started) { ctx.moveTo(x, y); started = true; } else ctx.lineTo(x, y); pts.push([x, y, s.vals[i]]); }
    ctx.stroke(); if (type === 'lineMarkers' || s.markers) for (const [x, y] of pts) marker(ctx, x, y, s.color);
    if (o.labels) for (const [x, y, v] of pts) labels.push([fmt(v, s.fmtKey), x, y - 6, 'center', 'bottom']);
  });
  // διασπορά / φυσαλίδες
  if (xy) {
    let maxSize = 0; if (type === 'bubble') for (const s of series) for (const z of s.sizes || []) if (typeof z === 'number') maxSize = Math.max(maxSize, Math.abs(z));
    const px = (v) => plot.l + ((v - xS.min) / (xS.max - xS.min || 1)) * W2;
    series.forEach((s) => {
      const pts = []; (s.xs || []).forEach((xv, i) => { const yv = s.vals[i]; if (typeof xv === 'number' && typeof yv === 'number') pts.push([px(xv), vy(yv), i]); });
      if (type === 'scatterLines') { const sorted = [...pts]; ctx.strokeStyle = s.color; ctx.lineWidth = 2; ctx.beginPath(); sorted.forEach(([x, y], k) => (k ? ctx.lineTo(x, y) : ctx.moveTo(x, y))); ctx.stroke(); }
      for (const [x, y, i] of pts) {
        if (type === 'bubble') { const z = Math.abs(s.sizes?.[i] ?? 1); const r = maxSize ? 4 + Math.sqrt(z / maxSize) * Math.min(W2, H2) * 0.12 : 6; ctx.fillStyle = s.color; ctx.globalAlpha = 0.7; ctx.beginPath(); ctx.arc(x, y, r, 0, Math.PI * 2); ctx.fill(); ctx.globalAlpha = 1; ctx.strokeStyle = '#ffffff'; ctx.lineWidth = 1; ctx.stroke(); }
        else marker(ctx, x, y, s.color);
        if (o.labels) labels.push([fmt(s.vals[i], s.fmtKey), x, y - 7, 'center', 'bottom']);
      }
    });
  }
  // γραμμές τάσης
  if (!bar) series.forEach((s) => {
    if (!s.trend) return; const xsx = xy ? s.xs || [] : s.vals.map((_, i) => i + 1); const fit = fitTrend(xsx, s.vals, s.trend); if (!fit) return;
    const sc = s.axis === 'secondary' && y2S ? y2S : yS; const X = (xv) => (xy ? plot.l + ((xv - xS.min) / (xS.max - xS.min || 1)) * W2 : plot.l + (W2 / (n || 1)) * (xv - 0.5));
    ctx.save(); ctx.strokeStyle = s.trend.color || s.color; ctx.lineWidth = 1.6; ctx.setLineDash?.([6, 4]); ctx.beginPath();
    if (fit.moving) { const p = fit.moving; let st = false; for (let i = p - 1; i < s.vals.length; i++) { const w = s.vals.slice(i - p + 1, i + 1); if (w.some((v) => typeof v !== 'number')) { st = false; continue; } const m = w.reduce((a, v) => a + v, 0) / p; const x = X(xsx[i]); const y = vy(m, sc); if (st) ctx.lineTo(x, y); else { ctx.moveTo(x, y); st = true; } } }
    else { const nums = xsx.filter((v) => typeof v === 'number'); const a = Math.min(...nums) - (s.trend.backward || 0); const b = Math.max(...nums) + (s.trend.forward || 0); const steps = 60; for (let k = 0; k <= steps; k++) { const xv = a + ((b - a) * k) / steps; const yv = fit.f(xv); if (!Number.isFinite(yv)) continue; const x = X(xv); const y = vy(yv, sc); if (k) ctx.lineTo(x, y); else ctx.moveTo(x, y); } }
    ctx.stroke(); ctx.restore();
    const txt = [s.trend.showEq && fit.eq, s.trend.showR2 && fit.r2 != null && `R² = ${(+fit.r2.toPrecision(4))}`].filter(Boolean);
    if (txt.length) { ctx.font = font(10.5); ctx.fillStyle = '#404040'; ctx.textAlign = 'right'; ctx.textBaseline = 'top'; txt.forEach((t, k) => ctx.fillText(t, plot.r - 4, plot.t + 4 + k * 14)); }
  });
  ctx.restore();
  // ετικέτες δεδομένων
  ctx.font = font(10.5); ctx.fillStyle = '#404040';
  for (const [t, x, y, al, bl] of labels) { ctx.textAlign = al; ctx.textBaseline = bl || 'middle'; ctx.fillText(t, x, y); }
  ctx.restore();
}
function drawSwatch(ctx, it, x, y, s) { if (it.line) { ctx.strokeStyle = it.color; ctx.lineWidth = 2.5; ctx.beginPath(); ctx.moveTo(x, y + s / 2); ctx.lineTo(x + s, y + s / 2); ctx.stroke(); } else { ctx.fillStyle = it.color; ctx.fillRect(x, y, s, s); } }
function marker(ctx, x, y, c) { ctx.fillStyle = c; ctx.beginPath(); ctx.arc(x, y, 3.6, 0, Math.PI * 2); ctx.fill(); ctx.strokeStyle = '#ffffff'; ctx.lineWidth = 1; ctx.stroke(); }
function drawPie(ctx, box, s, cats, hole, o, fmt, pal) {
  const vals = (s?.vals || []).map((v) => (typeof v === 'number' && v > 0 ? v : 0)); const tot = vals.reduce((a, v) => a + v, 0); if (!tot) return;
  const cx = (box.left + box.right) / 2; const cy = (box.top + box.bottom) / 2; const R = Math.max(10, Math.min(box.right - box.left, box.bottom - box.top) / 2 - 10);
  let a = -Math.PI / 2;
  vals.forEach((v, i) => {
    const da = (v / tot) * Math.PI * 2; ctx.fillStyle = s.pointColors?.[i] || pal[i % pal.length]; ctx.beginPath(); ctx.moveTo(cx, cy); ctx.arc(cx, cy, R, a, a + da); ctx.closePath(); ctx.fill(); ctx.strokeStyle = '#ffffff'; ctx.lineWidth = 1.5; ctx.stroke();
    if (o.labels !== false && da > 0.12) { const m = a + da / 2; const rr = hole ? R * 0.78 : R * 0.65; ctx.fillStyle = '#ffffff'; ctx.font = '600 11px "Segoe UI", Calibri, Arial, sans-serif'; ctx.textAlign = 'center'; ctx.textBaseline = 'middle'; ctx.fillText(o.labels === 'value' ? fmt(s.vals[i]) : `${Math.round((v / tot) * 100)}%`, cx + Math.cos(m) * rr, cy + Math.sin(m) * rr); }
    a += da;
  });
  if (hole) { ctx.fillStyle = o.bg || '#ffffff'; ctx.beginPath(); ctx.arc(cx, cy, R * 0.55, 0, Math.PI * 2); ctx.fill(); }
  void cats;
}
function drawRadar(ctx, box, series, cats, filled, o, fmt, font) {
  const n = Math.max(cats.length, ...series.map((s) => s.vals.length)); if (n < 3) return;
  const cx = (box.left + box.right) / 2; const cy = (box.top + box.bottom) / 2 + 4; const R = Math.max(10, Math.min(box.right - box.left, box.bottom - box.top) / 2 - 24);
  let hi = 0; let lo = 0; for (const s of series) for (const v of s.vals) if (typeof v === 'number') { hi = Math.max(hi, v); lo = Math.min(lo, v); }
  const sc = niceScale(lo, hi, 5); const ang = (i) => -Math.PI / 2 + (i / n) * Math.PI * 2; const rad = (v) => ((v - sc.min) / (sc.max - sc.min || 1)) * R;
  ctx.strokeStyle = '#d9d9d9'; ctx.lineWidth = 1; ctx.font = font(10); ctx.fillStyle = '#7f7f7f';
  for (const t of sc.ticks) { ctx.beginPath(); for (let i = 0; i <= n; i++) { const a = ang(i % n); const r = rad(t); const x = cx + Math.cos(a) * r; const y = cy + Math.sin(a) * r; if (i) ctx.lineTo(x, y); else ctx.moveTo(x, y); } ctx.stroke(); ctx.textAlign = 'right'; ctx.textBaseline = 'middle'; ctx.fillText(fmt(t, 'axis'), cx - 3, cy - rad(t)); }
  ctx.fillStyle = '#595959'; ctx.font = font(11);
  for (let i = 0; i < n; i++) { const a = ang(i); ctx.beginPath(); ctx.moveTo(cx, cy); ctx.lineTo(cx + Math.cos(a) * R, cy + Math.sin(a) * R); ctx.stroke(); ctx.textAlign = Math.abs(Math.cos(a)) < 0.2 ? 'center' : Math.cos(a) > 0 ? 'left' : 'right'; ctx.textBaseline = Math.sin(a) > 0.2 ? 'top' : Math.sin(a) < -0.2 ? 'bottom' : 'middle'; ctx.fillText(String(cats[i] ?? ''), cx + Math.cos(a) * (R + 6), cy + Math.sin(a) * (R + 6)); }
  for (const s of series) { ctx.beginPath(); for (let i = 0; i <= n; i++) { const v = s.vals[i % n]; const r = rad(typeof v === 'number' ? v : sc.min); const a = ang(i % n); const x = cx + Math.cos(a) * r; const y = cy + Math.sin(a) * r; if (i) ctx.lineTo(x, y); else ctx.moveTo(x, y); } if (filled) { ctx.fillStyle = s.color; ctx.globalAlpha = 0.35; ctx.fill(); ctx.globalAlpha = 1; } ctx.strokeStyle = s.color; ctx.lineWidth = 2; ctx.stroke(); }
}
