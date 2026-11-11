// Μοντέλο γραφήματος: δημιουργία από περιοχή και ανάγνωση των δεδομένων από τις αναφορές.
// Γράφημα: { id, type, anchor:{r,c,dx,dy}, w, h, title, titleRef, series:[{ name, cat, val, x, size, kind, axis, color }], opts }
// Οι αναφορές είναι κείμενα «='Φύλλο'!$A$2:$A$9» (ή σκέτο κείμενο για ονόματα σειρών) και ενημερώνονται όπως οι τύποι.
import { parse } from '../engine/parser.js';
import { isArr, isRef, isErr, numberToText } from '../engine/values.js';
import { colName } from '../engine/address.js';
import { format } from '../engine/numfmt.js';
import { isXY, isPie } from './render.js';
import { computePivot } from '../core/pivot.js';

const q = (name) => (/^[A-Za-z_Ͱ-Ͽ][\w.Ͱ-Ͽ]*$/.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`);
export const refText = (wb, si, r1, c1, r2, c2) => `=${q(wb.sheets[si].name)}!$${colName(c1)}$${r1 + 1}${r1 === r2 && c1 === c2 ? '' : `:$${colName(c2)}$${r2 + 1}`}`;

/** Τιμές μιας αναφοράς («=Φ!$A$1:$A$5» ή «={1,2,3}»). Επιστρέφει { vals, si, r1, c1 } ή κείμενο για ονόματα. */
export function readRef(wb, ref) {
  if (ref == null || ref === '') return { vals: [] };
  if (!String(ref).startsWith('=')) return { vals: [ref], text: true };
  let ast; try { ast = parse(String(ref).slice(1)); } catch { return { vals: [] }; }
  let v; try { const ctx = { ev: wb.ev, wb, si: 0, r: 0, c: 0, scope: null }; v = wb.ev.eval(ast, ctx); } catch { return { vals: [] }; }
  const out = []; let pos = null;
  if (isRef(v)) { pos = { si: v.sheet, r1: v.r1, c1: v.c1 }; const d = wb.ev.deref(v); if (isArr(d)) { for (let i = 0; i < d.rows; i++) for (let j = 0; j < d.cols; j++) out.push(d.get(i, j)); } else out.push(d); }
  else if (isArr(v)) { for (let i = 0; i < v.rows; i++) for (let j = 0; j < v.cols; j++) out.push(v.get(i, j)); }
  else out.push(v);
  return { vals: out.map((x) => (isErr(x) ? null : x)), ...pos };
}
/** Μορφή αριθμών της πρώτης τιμής μιας αναφοράς (για άξονες και ετικέτες). */
function numFmtOf(wb, r) { if (r.si == null) return null; const sh = wb.sheets[r.si]; const cell = sh?.cells.get(r.r1 * 16384 + r.c1); return wb.styles[cell?.s || 0]?.numFmt || null; }

/** Δεδομένα έτοιμα για σχεδίαση. */
/** Δεδομένα συγκεντρωτικού γραφήματος: κατηγορίες = ετικέτες γραμμών, σειρές = στήλες τιμών (χωρίς σύνολα). */
export function pivotChartData(wb, chart) {
  const pv = wb.sheets.flatMap((sh) => sh.pivots || []).find((p) => p.id === chart.pivot); if (!pv) return null;
  const res = computePivot(wb, pv); if (res.error || !res.cells?.length) return { cats: [], series: [], name: pv.name };
  const C = res.cells; const nRH = res.nRH || 1; const hdr = res.hdrRow ?? 0; const top = res.top || 0;
  const rowsIdx = []; for (let r = 0; r < C.length; r++) if ((C[r] || []).some((x) => x?.k === 'val')) rowsIdx.push(r);
  const colsIdx = []; const w = Math.max(0, ...C.map((row) => row?.length || 0)); for (let c = nRH; c < w; c++) if (rowsIdx.some((r) => C[r]?.[c]?.k === 'val')) colsIdx.push(c);
  const label = (v) => (v == null ? '' : typeof v === 'number' ? numberToText(v) : String(v));
  const cats = rowsIdx.map((r) => { const parts = []; for (let c = 0; c < nRH; c++) { const x = C[r]?.[c]; if (x && x.v != null && x.v !== '') parts.push(label(x.v)); } return parts.join(' - '); });
  const series = colsIdx.map((c) => { const parts = []; for (let r = top; r <= hdr; r++) { const x = C[r]?.[c]; if (x && x.v != null && x.v !== '' && x.k !== 'corner' && x.k !== 'rowHdr' && x.k !== 'colHdr') parts.push(label(x.v)); } const vals = rowsIdx.map((r) => { const v = C[r]?.[c]?.v; return typeof v === 'number' ? v : null; }); return { name: parts.join(' - ') || (res.vals?.[0] ? (res.vals[0].name || 'Σύνολο') : 'Σύνολο'), vals }; });
  return { cats, series, name: pv.name, numFmt: pv.values?.[0]?.numFmt || null };
}
export function resolve(wb, chart) {
  if (chart.pivot) {
    const d = pivotChartData(wb, chart) || { cats: [], series: [] }; const fmtV = d.numFmt;
    const fmt = (v) => (typeof v !== 'number' ? (v == null ? '' : String(v)) : fmtV ? safeFormat(v, fmtV) : numberToText(+v.toPrecision(10)));
    const series = d.series.map((s, i) => ({ ...s, color: chart.series?.[i]?.color, trend: chart.series?.[i]?.trend, kind: chart.type === 'combo' ? (i === d.series.length - 1 && d.series.length > 1 ? 'line' : 'col') : undefined, xs: isXY(chart.type) ? s.vals.map((_, k) => k + 1) : undefined }));
    const title = chart.hideTitle ? '' : chart.title ?? (series.length === 1 ? 'Σύνολο' : '');
    return { type: chart.type, title, series: isPie(chart.type) ? series.slice(0, 1) : series, cats: d.cats, opts: { ...(chart.opts || {}), fmt }, pivot: true };
  }
  const series = []; let cats = []; let catFmt = null;
  chart.series.forEach((s, i) => {
    const val = readRef(wb, s.val); const nameR = readRef(wb, s.name); const cat = readRef(wb, s.cat);
    const vals = val.vals.map((v) => (typeof v === 'number' ? v : v === true ? 1 : v === false ? 0 : null));
    const o = { name: nameR.vals.length ? textOf(nameR.vals[0]) : `Σειρά${i + 1}`, vals, kind: s.kind, axis: s.axis, color: s.color, fmtKey: numFmtOf(wb, val), trend: s.trend, pointColors: s.pointColors };
    if (isXY(chart.type)) { const xr = readRef(wb, s.x || s.cat); o.xs = xr.vals.length ? xr.vals.map((v) => (typeof v === 'number' ? v : null)) : vals.map((_, k) => k + 1); if (xr.vals.some((v) => typeof v !== 'number' && v != null)) o.xs = vals.map((_, k) => k + 1); o.xFmt = numFmtOf(wb, xr); if (chart.type === 'bubble') o.sizes = readRef(wb, s.size).vals.map((v) => (typeof v === 'number' ? v : null)); }
    if (!cats.length && cat.vals.length) { cats = cat.vals; catFmt = numFmtOf(wb, cat); }
    series.push(o);
  });
  if (!cats.length) { const n = Math.max(0, ...series.map((s) => s.vals.length)); cats = Array.from({ length: n }, (_, k) => k + 1); }
  else if (catFmt) cats = cats.map((v) => (typeof v === 'number' ? safeFormat(v, catFmt) : v));
  const valFmt = series[0]?.fmtKey; const xFmt = series[0]?.xFmt;
  const title = chart.titleRef ? textOf(readRef(wb, chart.titleRef).vals[0]) : chart.title ?? (series.length === 1 && !chart.noAutoTitle ? series[0].name : '');
  const fmt = (v, key) => { if (typeof v !== 'number') return v == null ? '' : String(v); const f = key === 'x' ? xFmt : key && key !== 'axis' && key !== 'axis2' && key !== 'cat' ? key : valFmt; return f ? safeFormat(v, f) : numberToText(+v.toPrecision(12)); };
  return { type: chart.type, title: chart.hideTitle ? '' : title, series, cats: cats.map(textOrNum), opts: { ...(chart.opts || {}), fmt } };
}
const textOf = (v) => (v == null ? '' : typeof v === 'number' ? numberToText(v) : String(v));
const textOrNum = (v) => (v == null ? '' : v);
function safeFormat(v, f) { try { return format(v, f).text; } catch { return numberToText(v); } }

/**
 * Γράφημα από περιοχή (όπως το Excel): σειρές στις στήλες αν υπάρχουν περισσότερες γραμμές από στήλες.
 * Η πρώτη γραμμή/στήλη γίνεται ονόματα/κατηγορίες όταν περιέχει κείμενο (ή το πάνω αριστερό κελί είναι κενό).
 */
export function fromRange(wb, si, g, type = 'colClustered', byRows = null) {
  const val = (r, c) => wb.getValue(si, r, c);
  const rows = g.r2 - g.r1 + 1; const cols = g.c2 - g.c1 + 1;
  const corner = val(g.r1, g.c1);
  const isText = (v) => typeof v === 'string' && v !== '';
  let headRow = false; for (let c = g.c1 + (cols > 1 ? 1 : 0); c <= g.c2; c++) if (isText(val(g.r1, c))) { headRow = true; break; }
  let headCol = false; for (let r = g.r1 + (rows > 1 ? 1 : 0); r <= g.r2; r++) if (isText(val(r, g.c1))) { headCol = true; break; }
  if (corner == null && rows > 1 && cols > 1) { headRow = true; headCol = true; }
  if (isXY(type)) { headCol = false; }
  if (rows === 1) headRow = false; if (cols === 1) headCol = false;
  const dataR1 = g.r1 + (headRow ? 1 : 0); const dataC1 = g.c1 + (headCol ? 1 : 0);
  const nR = g.r2 - dataR1 + 1; const nC = g.c2 - dataC1 + 1;
  const inCols = byRows == null ? nR >= nC || isXY(type) : !byRows;
  const series = [];
  if (isXY(type)) {
    // πρώτη στήλη: τιμές X· οι υπόλοιπες: Y (στη διασπορά φυσαλίδων: X, Y, μέγεθος)
    const xC = dataC1; const xRef = refText(wb, si, dataR1, xC, g.r2, xC);
    if (type === 'bubble') { for (let c = xC + 1; c + 1 <= g.c2; c += 2) series.push({ name: headRow ? refText(wb, si, g.r1, c, g.r1, c) : `Σειρά${series.length + 1}`, x: xRef, val: refText(wb, si, dataR1, c, g.r2, c), size: refText(wb, si, dataR1, c + 1, g.r2, c + 1) }); }
    else if (cols === 1) series.push({ name: 'Σειρά1', val: refText(wb, si, dataR1, xC, g.r2, xC) });
    else for (let c = xC + 1; c <= g.c2; c++) series.push({ name: headRow ? refText(wb, si, g.r1, c, g.r1, c) : `Σειρά${series.length + 1}`, x: xRef, val: refText(wb, si, dataR1, c, g.r2, c) });
  } else if (inCols) {
    const cat = headCol ? refText(wb, si, dataR1, g.c1, g.r2, g.c1) : null;
    for (let c = dataC1; c <= g.c2; c++) series.push({ name: headRow ? refText(wb, si, g.r1, c, g.r1, c) : `Σειρά${c - dataC1 + 1}`, cat, val: refText(wb, si, dataR1, c, g.r2, c) });
  } else {
    const cat = headRow ? refText(wb, si, g.r1, dataC1, g.r1, g.c2) : null;
    for (let r = dataR1; r <= g.r2; r++) series.push({ name: headCol ? refText(wb, si, r, g.c1, r, g.c1) : `Σειρά${r - dataR1 + 1}`, cat, val: refText(wb, si, r, dataC1, r, g.c2) });
  }
  if (isPie(type) || ['waterfall', 'funnel', 'treemap', 'pareto', 'histogram'].includes(type)) series.splice(1);
  if (type === 'combo' && series.length > 1) { series.forEach((s, i) => { s.kind = i === series.length - 1 ? 'line' : 'col'; }); if (series.length === 2) series[1].axis = 'secondary'; }
  return { type, series, opts: { legend: isPie(type) || series.length > 1 ? 'right' : 'none', grid: true }, byRows: !inCols, source: refText(wb, si, g.r1, g.c1, g.r2, g.c2) };
}
