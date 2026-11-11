// Συγκεντρωτικοί πίνακες: υπολογισμός (χωρίς DOM) και εγγραφή του αποτελέσματος στα κελιά του φύλλου.
//
// Ορισμός (αποθηκεύεται στο sh.pivots):
// { id, name, source: "='Φύλλο1'!$A$1:$D$99" | "=Πίνακας1", at:{r,c},
//   rows:[πεδία], cols:[πεδία], filters:[{field, values:null|[τιμές]}],
//   values:[{field, fn, name, show, numFmt}],
//   hidden:{πεδίο:[στοιχεία που κρύβονται]}, sort:{πεδίο:'asc'|'desc'},
//   groups:{πεδίο:{by:'years'|'quarters'|'months'} | {start,end,step}}, dateFilters:{πεδίο:{from,to}} (χρονολόγιο, σειριακές ημερομηνίες),
//   opts:{layout:'compact'|'tabular', subtotals, grandRows, grandCols, style, rowHeaders, colHeaders, bandRows, emptyText},
//   out:{r1,c1,r2,c2} (περιοχή εξόδου) }
import { parse } from '../engine/parser.js';
import { isRef, isErr, compare, fromSerial, ERR_BY_CODE } from '../engine/values.js';
import { key, MAX_COLS } from '../engine/address.js';
import { intern } from './styles.js';
import { isModelSource, modelSource, modelBase, measureMap, evalMeasure } from './model.js';

export const FNS = {
  sum: 'Άθροισμα', count: 'Πλήθος', average: 'Μέσος όρος', max: 'Μέγιστο', min: 'Ελάχιστο', product: 'Γινόμενο',
  countNums: 'Πλήθος αριθμών', stdDev: 'Τυπική απόκλιση', stdDevp: 'Τυπική απόκλιση πληθυσμού', var: 'Διακύμανση', varp: 'Διακύμανση πληθυσμού',
};
export const SHOW = { normal: 'Χωρίς υπολογισμό', pctGrand: '% του γενικού συνόλου', pctCol: '% του συνόλου στήλης', pctRow: '% του συνόλου γραμμής', pctParent: '% του συνόλου γονικής γραμμής', running: 'Τρέχον σύνολο σε', rank: 'Κατάταξη από το μεγαλύτερο στο μικρότερο' };
export const GROUPS = { years: 'Έτη', quarters: 'Τρίμηνα', months: 'Μήνες' };
export const MONTH_NAMES = ['Ιαν', 'Φεβ', 'Μαρ', 'Απρ', 'Μαΐ', 'Ιουν', 'Ιουλ', 'Αυγ', 'Σεπ', 'Οκτ', 'Νοε', 'Δεκ'];
const MONTHS = MONTH_NAMES;
export const valueLabel = (v) => v.name || `${FNS[v.fn || 'sum']} από ${v.field}`;
export const BLANK = '(κενό)';
/** Κλειδί σύγκρισης στοιχείου (χωρίς διάκριση πεζών/κεφαλαίων, όπως στο Excel). */
export const itemKey = (v) => (v == null || v === '' ? '\u0000' : isErr(v) ? 'e' + v.code : typeof v === 'string' ? 's' + v.toLowerCase() : typeof v === 'boolean' ? 'b' + v : 'n' + v);
export const itemLabel = (v) => (v == null || v === '' ? BLANK : isErr(v) ? v.code : v);
const sortCmp = (a, b) => { const ea = a == null || a === ''; const eb = b == null || b === ''; if (ea || eb) return ea === eb ? 0 : ea ? 1 : -1; if (isErr(a) || isErr(b)) return isErr(a) === isErr(b) ? 0 : isErr(a) ? 1 : -1; return compare(a, b); };

/* ---------- προέλευση ---------- */
/** Επιλύει την προέλευση σε περιοχή {si, r1,c1,r2,c2} (με κεφαλίδα) ή null. */
export function sourceRange(wb, source) {
  let ast; try { ast = parse(String(source || '').replace(/^=/, '')); } catch { return null; }
  let v; try { v = wb.ev.eval(ast, { ev: wb.ev, wb, si: 0, r: 0, c: 0, scope: null }); } catch { return null; }
  if (!isRef(v)) return null;
  // «=Πίνακας1» επιστρέφει μόνο τα δεδομένα· προστίθεται η γραμμή κεφαλίδων
  const t = wb.tables.find((x) => x.sheet === v.sheet && x.c1 === v.c1 && x.c2 === v.c2 && x.r1 + 1 === v.r1 && x.header !== false);
  const g = { si: v.sheet, r1: t ? t.r1 : v.r1, c1: v.c1, r2: t && t.totals ? t.r2 - 1 : v.r2, c2: v.c2 };
  if (t && v.r2 === t.r2 - 1) g.r2 = v.r2;
  if (g.r2 - g.r1 > 20000) { const sh = wb.sheets[g.si]; let last = g.r1; for (const k of sh.cells.keys()) { const r = Math.floor(k / MAX_COLS); const c = k % MAX_COLS; if (c >= g.c1 && c <= g.c2 && r > last && r <= g.r2) last = r; } g.r2 = last; }
  return g;
}
/** Δεδομένα προέλευσης: { fields, recs, g, dates:Set(πεδία με ημερομηνίες) } */
export function readSource(wb, source) {
  if (isModelSource(source)) return modelSource(wb, modelBase(source));
  const g = sourceRange(wb, source); if (!g || g.r2 <= g.r1 && g.c2 < g.c1) return null;
  const fields = [];
  for (let c = g.c1; c <= g.c2; c++) { let n = wb.getValue(g.si, g.r1, c); n = n == null || n === '' ? `Στήλη${c - g.c1 + 1}` : String(isErr(n) ? n.code : n).trim(); const base = n; let k = 2; while (fields.some((f) => f.toLowerCase() === n.toLowerCase())) n = base + k++; fields.push(n); }
  const recs = []; const sh = wb.sheets[g.si];
  for (let r = g.r1 + 1; r <= g.r2; r++) { const rec = new Array(fields.length); let any = false; for (let c = g.c1; c <= g.c2; c++) { const x = wb.getValue(g.si, r, c); rec[c - g.c1] = x; if (x != null && x !== '') any = true; } if (any) recs.push(rec); }
  // στήλες ημερομηνιών: μορφή αριθμού του πρώτου αριθμητικού κελιού
  const dates = new Set();
  for (let c = g.c1; c <= g.c2; c++) for (let r = g.r1 + 1; r <= Math.min(g.r2, g.r1 + 50); r++) { const v = wb.getValue(g.si, r, c); if (typeof v !== 'number') continue; const cell = sh.cells.get(key(r, c)); const fmt = wb.styles[cell?.s || 0]?.numFmt || cell?.guess || ''; if (/[dy]/i.test(fmt.replace(/"[^"]*"|\[[^\]]*\]/g, '')) && !/^0/.test(fmt)) dates.add(fields[c - g.c1]); break; }
  return { fields, recs, g, dates };
}

/* ---------- ομαδοποίηση ---------- */
/** Μετατρέπει μια τιμή στο στοιχείο της ομάδας της: { k, v (ετικέτα), s (κλειδί ταξινόμησης) } */
function grouper(grp) {
  if (!grp) return null;
  if (grp.by) return (x) => {
    if (typeof x !== 'number') return { v: x, s: x };
    const d = fromSerial(x); const y = d.y; const m = d.m;
    if (grp.by === 'years') return { v: String(y), s: y };
    if (grp.by === 'quarters') { const q = Math.floor((m - 1) / 3) + 1; return { v: `Τρ${q}`, s: q }; }
    if (grp.by === 'months') return { v: MONTHS[m - 1], s: m };
    return { v: MONTHS[m - 1], s: m };
  };
  const { start = 0, step = 10 } = grp; const end = grp.end ?? Infinity;
  return (x) => {
    if (typeof x !== 'number') return { v: x, s: x };
    if (x < start) return { v: `<${start}`, s: -Infinity };
    if (x > end) return { v: `>${end}`, s: Infinity };
    const lo = start + Math.floor((x - start) / step) * step; const hi = lo + step - (Number.isInteger(step) && Number.isInteger(start) ? 1 : 0);
    return { v: `${round(lo)}-${round(Math.min(hi, end))}`, s: lo };
  };
}
const round = (x) => Math.round(x * 1e9) / 1e9;

/** Στοιχεία ενός πεδίου (μοναδικά, ταξινομημένα), μετά την ομαδοποίηση: [{k, v}] */
export function fieldItems(src, field, pv) {
  const i = src.fields.indexOf(field); if (i < 0) return [];
  const gr = grouper(pv?.groups?.[field]); const m = new Map();
  for (const r of src.recs) { const it = gr ? gr(r[i]) : { v: r[i], s: r[i] }; const k = gr ? itemKey(it.v) : itemKey(r[i]); if (!m.has(k)) m.set(k, { k, v: it.v, s: it.s }); }
  return [...m.values()].sort((a, b) => sortCmp(a.s, b.s));
}

/* ---------- υπολογιζόμενα πεδία ---------- */
// { name, formula: "= 'Ποσό' * 0,24" }: ο τύπος εφαρμόζεται στα αθροίσματα των πεδίων (όπως στο Excel).
const reEsc = (t) => t.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
/** Πεδία της προέλευσης που αναφέρει ο τύπος (με τη σειρά που εμφανίζονται στο src.fields). */
export function calcRefs(formula, fields) { const f = String(formula || ''); return fields.filter((n) => new RegExp(`'${reEsc(n)}'|(^|[^\\p{L}\\p{N}_'])${reEsc(n)}(?![\\p{L}\\p{N}_])`, 'iu').test(f)); }
/** Αντικατάσταση των πεδίων με αριθμούς και υπολογισμός με τη μηχανή τύπων. */
export function evalCalc(wb, calc, sums) {
  let f = String(calc.formula || '').replace(/^\s*=/, '');
  const order = calc.refs.map((n, i) => [n, i]).sort((a, b) => b[0].length - a[0].length);
  for (const [n, i] of order) { const num = `(${+(sums[i] ?? 0)})`; f = f.replace(new RegExp(`'${reEsc(n)}'`, 'giu'), num).replace(new RegExp(`(^|[^\\p{L}\\p{N}_])${reEsc(n)}(?![\\p{L}\\p{N}_])`, 'giu'), (m, pre) => pre + num); }
  try { const v = wb.ev.eval(parse(f), { ev: wb.ev, wb, si: 0, r: 0, c: 0, scope: null }); return isRef(v) ? null : v; } catch { return ERR_BY_CODE['#NAME?']; }
}

/* ---------- αθροιστές ---------- */
const newAcc = () => ({ cnt: 0, n: 0, sum: 0, sq: 0, prod: 1, min: Infinity, max: -Infinity });
function addAcc(a, x) {
  if (x == null || x === '') return; a.cnt++;
  if (typeof x !== 'number') return; a.n++; a.sum += x; a.sq += x * x; a.prod *= x; if (x < a.min) a.min = x; if (x > a.max) a.max = x;
}
function finish(a, fn) {
  if (!a) return null;
  switch (fn) {
    case 'count': return a.cnt;
    case 'countNums': return a.n;
    case 'average': return a.n ? a.sum / a.n : null;
    case 'max': return a.n ? a.max : 0;
    case 'min': return a.n ? a.min : 0;
    case 'product': return a.n ? a.prod : 0;
    case 'stdDev': case 'var': { if (a.n < 2) return null; const v = Math.max(0, (a.sq - a.sum * a.sum / a.n) / (a.n - 1)); return fn === 'var' ? v : Math.sqrt(v); }
    case 'stdDevp': case 'varp': { if (!a.n) return null; const v = Math.max(0, (a.sq - a.sum * a.sum / a.n) / a.n); return fn === 'varp' ? v : Math.sqrt(v); }
    default: return a.sum;
  }
}

/* ---------- υπολογισμός ---------- */
/**
 * Υπολογίζει τον συγκεντρωτικό πίνακα. Επιστρέφει { cells:[[{v,k,…}]], w, h, … } ή { error }.
 * Είδη κελιών (k): filterLbl, filter, corner, colHdr, colLbl, rowHdr, valHdr, rowLbl, groupLbl, sub, grand, val, subVal, grandVal, grandCol, blank
 */
export function computePivot(wb, pv) {
  const src = readSource(wb, pv.source); if (!src) return { error: 'Η αναφορά προέλευσης δεδομένων δεν είναι έγκυρη.' };
  if (!src.fields.length) return { error: 'Η περιοχή προέλευσης δεν έχει στήλες.' };
  const fi = (f) => src.fields.indexOf(f);
  const rows = (pv.rows || []).filter((f) => fi(f) >= 0); const cols = (pv.cols || []).filter((f) => fi(f) >= 0);
  const calcs = new Map((pv.calcFields || []).map((c) => [c.name, { ...c, refs: calcRefs(c.formula, src.fields) }]));
  const measures = src.model ? measureMap(wb) : new Map(); const mctx = { fields: src.fields, measures };
  const vals = (pv.values || []).filter((v) => fi(v.field) >= 0 || calcs.has(v.field) || measures.has(String(v.field).toLowerCase()));
  const o = { layout: 'compact', subtotals: true, grandRows: true, grandCols: true, rowHeaders: true, colHeaders: true, ...(pv.opts || {}) };
  const compact = o.layout !== 'tabular';
  const groupers = {}; for (const f of src.fields) groupers[f] = grouper(pv.groups?.[f]);
  // στοιχείο εγγραφής για ένα πεδίο: { k, v, s }
  const itemOf = (rec, f) => { const x = rec[fi(f)]; const g = groupers[f]; if (!g) return { k: itemKey(x), v: x, s: x }; const it = g(x); return { k: itemKey(it.v), v: it.v, s: it.s }; };
  // φίλτρα: κρυμμένα στοιχεία + φίλτρα αναφοράς (επιτρεπόμενα στοιχεία)
  const hide = []; for (const [f, list] of Object.entries(pv.hidden || {})) if (fi(f) >= 0 && list?.length) hide.push([f, new Set(list.map(itemKey))]);
  const allow = []; for (const flt of pv.filters || []) if (fi(flt.field) >= 0 && flt.values) allow.push([flt.field, new Set(flt.values.map(itemKey))]);
  const dfs = Object.entries(pv.dateFilters || {}).filter(([f, d]) => fi(f) >= 0 && d && (d.from != null || d.to != null)).map(([f, d]) => [fi(f), d.from ?? -Infinity, d.to ?? Infinity]);
  const recs = src.recs.filter((r) => hide.every(([f, s]) => !s.has(itemOf(r, f).k)) && allow.every(([f, s]) => s.has(itemOf(r, f).k)) && dfs.every(([i, a, b]) => typeof r[i] === 'number' && r[i] >= a && r[i] < b + 1));

  // συσσώρευση για κάθε πρόθεμα διαδρομής γραμμών × στηλών
  const acc = new Map(); const nodes = { row: new Map(), col: new Map() };
  const addNode = (axis, path, it) => { const m = nodes[axis]; const pk = path.join('\u0001'); if (!m.has(pk)) m.set(pk, new Map()); const ch = m.get(pk); if (!ch.has(it.k)) ch.set(it.k, it); };
  for (const rec of recs) {
    const rp = rows.map((f) => itemOf(rec, f)); const cp = cols.map((f) => itemOf(rec, f));
    for (let i = 0; i < rp.length; i++) addNode('row', rp.slice(0, i).map((x) => x.k), rp[i]);
    for (let j = 0; j < cp.length; j++) addNode('col', cp.slice(0, j).map((x) => x.k), cp[j]);
    for (let i = 0; i <= rp.length; i++) {
      const rk = rp.slice(0, i).map((x) => x.k).join('\u0001');
      for (let j = 0; j <= cp.length; j++) {
        const ck = cp.slice(0, j).map((x) => x.k).join('\u0001'); const id = rk + '\u0002' + ck;
        let a = acc.get(id); if (!a) acc.set(id, (a = vals.map((v) => (fi(v.field) < 0 && measures.has(String(v.field).toLowerCase()) ? { mrecs: [] } : calcs.has(v.field) ? { calc: calcs.get(v.field), subs: calcs.get(v.field).refs.map(newAcc) } : newAcc()))));
        vals.forEach((v, q) => { if (a[q].mrecs) a[q].mrecs.push(rec); else if (a[q].calc) a[q].calc.refs.forEach((f, ri) => addAcc(a[q].subs[ri], rec[fi(f)])); else addAcc(a[q], rec[fi(v.field)]); });
      }
    }
  }
  const value = (rpath, cpath, q) => { const a = acc.get(rpath.join('\u0001') + '\u0002' + cpath.join('\u0001')); if (!a) return null; if (a[q].mrecs) { try { return evalMeasure(measures.get(String(vals[q].field).toLowerCase()), a[q].mrecs, mctx); } catch { return ERR_BY_CODE['#VALUE!']; } } if (a[q].calc) return evalCalc(wb, a[q].calc, a[q].subs.map((x) => x.sum)); return finish(a[q], vals[q].fn || 'sum'); };
  const children = (axis, path, field) => { const m = nodes[axis].get(path.join('\u0001')); if (!m) return []; const arr = [...m.values()].sort((a, b) => sortCmp(a.s, b.s)); return pv.sort?.[field] === 'desc' ? arr.reverse() : arr; };

  // γραμμές: [{ t:'item'|'group'|'sub'|'grand', path:[κλειδιά], items:[στοιχεία], d }]
  const rLines = [];
  const walkRows = (path, items, d) => {
    for (const it of children('row', path, rows[d])) {
      const p = [...path, it.k]; const its = [...items, it]; const leaf = d === rows.length - 1;
      if (leaf) { rLines.push({ t: 'item', path: p, items: its, d }); continue; }
      if (compact) rLines.push({ t: 'group', path: p, items: its, d, vals: o.subtotals });
      walkRows(p, its, d + 1);
      if (!compact && o.subtotals) rLines.push({ t: 'sub', path: p, items: its, d });
    }
  };
  if (rows.length) walkRows([], [], 0);
  if (rows.length && o.grandRows) rLines.push({ t: 'grand', path: [], items: [], d: 0 });
  if (!rows.length) rLines.push({ t: 'total', path: [], items: [], d: 0 });
  // στήλες: [{ t:'item'|'sub'|'grand'|'total', path, items, d }]
  const cLeaves = [];
  const walkCols = (path, items, d) => {
    for (const it of children('col', path, cols[d])) {
      const p = [...path, it.k]; const its = [...items, it];
      if (d === cols.length - 1) { cLeaves.push({ t: 'item', path: p, items: its, d }); continue; }
      walkCols(p, its, d + 1);
      if (o.subtotals) cLeaves.push({ t: 'sub', path: p, items: its, d });
    }
  };
  if (cols.length) walkCols([], [], 0);
  if (cols.length && o.grandCols) cLeaves.push({ t: 'grand', path: [], items: [], d: 0 });
  if (!cols.length) cLeaves.push({ t: 'total', path: [], items: [], d: 0 });

  const nV = vals.length; const multiV = nV > 1; const nVc = Math.max(1, nV);
  const nRH = compact ? 1 : Math.max(1, rows.length); // στήλες ετικετών γραμμών
  const cells = []; const put = (r, c, v, k, extra) => { (cells[r] ||= [])[c] = { v, k, ...extra }; };
  // περιοχή φίλτρων αναφοράς
  let top = 0;
  const flts = (pv.filters || []).filter((f) => fi(f.field) >= 0);
  if (flts.length) {
    flts.forEach((f, i) => put(i, 0, f.field, 'filterLbl', { field: f.field, axis: 'filter' }) || put(i, 1, !f.values ? '(Όλα)' : f.values.length === 1 ? itemLabel(f.values[0]) : '(Πολλά στοιχεία)', 'filter', { field: f.field, axis: 'filter' }));
    top = flts.length + 1;
  }
  if (!rows.length && !cols.length && !nV) return { cells, w: 3, h: top, src, empty: true };
  // κεφαλίδες
  const nHdr = cols.length ? 1 + cols.length + (multiV ? 1 : 0) : 1;
  const hdrRow = top + nHdr - 1; // γραμμή με «Ετικέτες γραμμών» / ονόματα πεδίων
  if (cols.length) {
    put(top, 0, nV === 1 ? valueLabel(vals[0]) : nV ? '' : '', 'corner');
    for (let c = 1; c < nRH; c++) put(top, c, null, 'corner');
    put(top, nRH, o.colHeaders ? (compact ? 'Ετικέτες στηλών' : cols[0]) : '', 'colHdr', { field: cols[0], axis: 'col' });
  }
  const rowHdrText = (i) => (!o.rowHeaders ? '' : compact ? 'Ετικέτες γραμμών' : rows[i]);
  if (rows.length) { if (compact) put(hdrRow, 0, rowHdrText(0), 'rowHdr', { field: rows[0], axis: 'row' }); else rows.forEach((f, i) => put(hdrRow, i, rowHdrText(i), 'rowHdr', { field: f, axis: 'row' })); }
  else for (let c = 0; c < nRH; c++) if (!cells[hdrRow]?.[c]) put(hdrRow, c, null, 'rowHdr');
  // στήλες τιμών
  const colDefs = []; for (const L of cLeaves) for (let q = 0; q < nVc; q++) colDefs.push({ L, q });
  colDefs.forEach((d, j) => {
    const c = nRH + j; const { L, q } = d; const firstOfLeaf = q === 0;
    if (cols.length) {
      for (let lvl = 0; lvl < cols.length; lvl++) {
        const r = top + 1 + lvl; let text = null; let k = 'colLbl';
        if (firstOfLeaf) {
          if (L.t === 'grand') { if (lvl === 0) text = 'Γενικό σύνολο'; k = 'grandHdr'; }
          else if (L.t === 'sub') { if (lvl === L.d) text = `${itemLabel(L.items[L.d].v)} Σύνολο`; k = 'colLbl'; }
          else if (lvl < L.items.length) { const prev = colDefs[j - nVc]?.L; const same = prev && prev.t === 'item' && L.path.slice(0, lvl + 1).every((x, i) => prev.path[i] === x); if (!same || lvl === L.items.length - 1) text = itemLabel(L.items[lvl].v); }
        }
        put(r, c, text, k, text != null && L.t === 'item' ? { field: cols[lvl], axis: 'col' } : undefined);
      }
      if (multiV) put(hdrRow, c, L.t === 'item' ? valueLabel(vals[q]) : `Σύνολο ${valueLabel(vals[q])}`, 'valHdr');
    } else put(hdrRow, c, nV ? valueLabel(vals[q]) : null, 'valHdr');
  });
  if (cols.length && nV <= 1) for (let c = nRH; c < nRH + colDefs.length; c++) if (!cells[hdrRow]?.[c]) put(hdrRow, c, cells[hdrRow - 0]?.[c]?.v ?? null, 'colLbl');
  // σώμα
  const grand = vals.map((_, q) => value([], [], q));
  let r = hdrRow + 1; const firstData = r;
  const prevItems = [];
  for (const L of rLines) {
    if (L.t === 'grand') put(r, 0, 'Γενικό σύνολο', 'grand');
    else if (L.t === 'total') put(r, 0, nV === 1 && !cols.length ? 'Σύνολο' : nV === 1 ? valueLabel(vals[0]) : 'Σύνολο', 'rowLbl');
    else if (L.t === 'sub') put(r, L.d, `${itemLabel(L.items[L.d].v)} Σύνολο`, 'sub');
    else if (compact) put(r, 0, itemLabel(L.items[L.d].v), L.t === 'group' ? 'groupLbl' : 'rowLbl', { indent: L.d, field: rows[L.d], axis: 'row' });
    else L.items.forEach((it, d) => { const same = prevItems[d] === L.path.slice(0, d + 1).join('\u0001'); if (!same || d === L.items.length - 1) put(r, d, itemLabel(it.v), d < L.items.length - 1 ? 'groupLbl' : 'rowLbl', { field: rows[d], axis: 'row' }); });
    if (L.t === 'item' && !compact) for (let d = 0; d < L.items.length; d++) prevItems[d] = L.path.slice(0, d + 1).join('\u0001');
    if (L.t === 'sub') prevItems.length = 0;
    for (let c = 0; c < nRH; c++) if (!cells[r]?.[c]) put(r, c, null, L.t === 'grand' ? 'grand' : L.t === 'sub' ? 'sub' : 'blank');
    const withVals = L.t !== 'group' || L.vals;
    colDefs.forEach((d, j) => {
      const kind = L.t === 'grand' ? 'grandVal' : d.L.t === 'grand' ? 'grandCol' : L.t === 'sub' || L.t === 'group' || d.L.t === 'sub' ? 'subVal' : 'val';
      if (!nV || !withVals) { put(r, nRH + j, null, L.t === 'group' ? 'subVal' : kind); return; }
      const vdef = vals[d.q]; let v = value(L.path, d.L.path, d.q); const show = vdef.show || 'normal';
      if (v != null && show === 'pctGrand') v = grand[d.q] ? v / grand[d.q] : null;
      else if (v != null && show === 'pctCol') { const t = value([], d.L.path, d.q); v = t ? v / t : null; }
      else if (v != null && show === 'pctRow') { const t = value(L.path, [], d.q); v = t ? v / t : null; }
      else if (v != null && show === 'pctParent') { const t = value(L.path.slice(0, Math.max(0, L.path.length - 1)), d.L.path, d.q); v = t ? v / t : null; }
      const pct = show.startsWith('pct');
      put(r, nRH + j, v == null ? (o.emptyText ?? null) : v, kind, { fmt: pct ? '0.00%' : vdef.numFmt, q: d.q, rp: L.t === 'grand' || L.t === 'total' ? [] : L.items.map((it, i) => [rows[i], it.v]), cp: d.L.items.map((it, i) => [cols[i], it.v]), pct });
    });
    r++;
  }
  // τρέχον σύνολο και κατάταξη (στα στοιχεία του τελευταίου επιπέδου)
  colDefs.forEach((d, j) => {
    const show = vals[d.q]?.show; if (show !== 'running' && show !== 'rank') return;
    const list = []; for (let rr = firstData; rr < r; rr++) { const x = cells[rr]?.[nRH + j]; if (x?.k === 'val' && typeof x.v === 'number') list.push(x); }
    if (show === 'running') { let acc2 = 0; for (const x of list) { acc2 += x.v; x.v = acc2; } } else { const sorted = list.map((x) => x.v).sort((a, b) => b - a); for (const x of list) x.v = sorted.indexOf(x.v) + 1; }
    if (show === 'running') for (let rr = firstData; rr < r; rr++) { const x = cells[rr]?.[nRH + j]; if (x && x.k !== 'val') x.v = null; }
  });
  const w = nRH + colDefs.length;
  return { cells, w, h: r, src, top, hdrRow, firstData, nRH, rows, cols, vals, flts };
}

/** GETPIVOTDATA: τιμή για συγκεκριμένο πεδίο τιμών και ζεύγη (πεδίο, στοιχείο). */
export function pivotValue(wb, pv, dataField, pairs) {
  const src = readSource(wb, pv.source); if (!src) return undefined;
  const norm = (s) => String(s).trim().toLowerCase();
  const q = (pv.values || []).findIndex((v) => norm(valueLabel(v)) === norm(dataField) || norm(v.field) === norm(dataField)); if (q < 0) return undefined;
  const fi = (f) => src.fields.findIndex((x) => norm(x) === norm(f));
  const want = []; for (const [f, item] of pairs) { const i = fi(f); if (i < 0) return undefined; const name = src.fields[i]; if (![...(pv.rows || []), ...(pv.cols || [])].includes(name)) return undefined; want.push([name, itemKey(item)]); }
  const res = computePivot(wb, { ...pv, rows: want.map((w) => w[0]), cols: [], values: [pv.values[q]], opts: { ...(pv.opts || {}), layout: 'tabular', subtotals: false } });
  if (res.error) return undefined;
  if (!want.length) { for (const row of res.cells) for (const x of row || []) if (x && (x.k === 'grandVal' || (x.k === 'val' && !res.rows.length))) return x.v; return undefined; }
  for (const row of res.cells) for (const x of row || []) if (x && x.k === 'val' && x.rp.length === want.length && x.rp.every(([f, v], i) => f === want[i][0] && itemKey(v) === want[i][1])) return x.v;
  return undefined;
}

/* ---------- στυλ ---------- */
export const PIVOT_STYLES = {
  light16: { name: 'Ανοιχτό μπλε', hdr: '#dde9f6', line: '#9bc2e6', accent: '#1f4e79' },
  light15: { name: 'Ανοιχτό πορτοκαλί', hdr: '#fbe2d5', line: '#f4b183', accent: '#843c0c' },
  light14: { name: 'Ανοιχτό πράσινο', hdr: '#e2efda', line: '#a9d08e', accent: '#375623' },
  light1: { name: 'Ανοιχτό γκρι', hdr: '#ededed', line: '#a6a6a6', accent: '#000000' },
  medium9: { name: 'Μεσαίο μπλε', hdr: '#4472c4', line: '#4472c4', accent: '#ffffff', dark: true },
  medium7: { name: 'Μεσαίο πράσινο', hdr: '#70ad47', line: '#70ad47', accent: '#ffffff', dark: true },
  none: { name: 'Κανένα', hdr: null, line: '#bfbfbf', accent: '#000000' },
};
function styleFor(kind, st, band) {
  const hdrFill = st.hdr ? { color: st.hdr } : undefined; const hdrFont = { b: true, ...(st.dark ? { color: '#ffffff' } : {}) };
  const line = (w) => ({ style: w || 'thin', color: st.line });
  switch (kind) {
    case 'filterLbl': return { font: { b: true } };
    case 'corner': case 'colHdr': case 'colLbl': case 'grandHdr': return { font: hdrFont, fill: hdrFill };
    case 'rowHdr': case 'valHdr': return { font: hdrFont, fill: hdrFill, border: { b: line() } };
    case 'groupLbl': case 'sub': case 'subVal': case 'grandCol': return { font: { b: true }, fill: band };
    case 'grand': case 'grandVal': return { font: hdrFont, fill: hdrFill, border: { t: line('double') } };
    default: return band ? { fill: band } : {};
  }
}
const clean = (o) => { if (!o || typeof o !== 'object') return o; const out = {}; for (const [k, v] of Object.entries(o)) { if (v === undefined) continue; const c = typeof v === 'object' ? clean(v) : v; if (typeof c === 'object' && !Object.keys(c).length) continue; out[k] = c; } return out; };

/* ---------- εγγραφή ---------- */
/** Περιοχή που θα καταλάβει η έξοδος (για έλεγχο επικάλυψης). */
export const outRange = (pv, res) => (res?.empty ? { r1: pv.at.r, c1: pv.at.c, r2: pv.at.r + res.h + 17, c2: pv.at.c + 2 } : res && !res.error && res.h ? { r1: pv.at.r, c1: pv.at.c, r2: pv.at.r + res.h - 1, c2: pv.at.c + Math.max(1, res.w) - 1 } : null);
/** Κελιά με περιεχόμενο μέσα στην περιοχή που δεν ανήκουν στην τρέχουσα έξοδο του πίνακα. */
export function overlapCells(wb, si, pv, range) {
  if (!range) return 0; const sh = wb.sheets[si]; let n = 0; const o = pv.out;
  for (let r = range.r1; r <= range.r2; r++) for (let c = range.c1; c <= range.c2; c++) { if (o && r >= o.r1 && r <= o.r2 && c >= o.c1 && c <= o.c2) continue; const cell = sh.cells.get(key(r, c)); if (cell && (cell.v != null && cell.v !== '' || cell.f)) n++; }
  return n;
}
/** Γράφει το αποτέλεσμα στο φύλλο μέσω του Doc (με αναίρεση). Πρέπει να καλείται μέσα σε doc.change. */
export function writePivot(doc, wb, si, pv, res) {
  const sh = wb.sheets[si];
  if (pv.out) for (let r = pv.out.r1; r <= pv.out.r2; r++) for (let c = pv.out.c1; c <= pv.out.c2; c++) if (sh.cells.has(key(r, c))) doc.put(si, r, c, null);
  if (!res || res.error) { pv.out = null; return null; }
  if (res.empty) { // κενός πίνακας: περιοχή-υπόδειξη όπως στο Excel
    const { r: R, c: C } = pv.at; const top = res.h; const s = intern(wb, { fill: { color: '#eef3f9' }, font: { color: '#44546a' } }); const sb = intern(wb, { fill: { color: '#eef3f9' }, font: { color: '#1f4e79', b: true } });
    for (let r = 0; r < res.h; r++) for (const [c, x] of (res.cells[r] || []).entries()) if (x) doc.put(si, R + r, C + c, { v: x.v, s: x.k === 'filterLbl' ? intern(wb, { font: { b: true } }) : 0 });
    for (let r = 0; r < 18; r++) for (let c = 0; c < 3; c++) doc.put(si, R + top + r, C + c, { v: null, s });
    doc.put(si, R + top + 1, C, { v: pv.name || 'Συγκεντρωτικός πίνακας', s: sb });
    doc.put(si, R + top + 3, C, { v: 'Για να δημιουργήσετε αναφορά,', s }); doc.put(si, R + top + 4, C, { v: 'επιλέξτε πεδία από τη λίστα', s }); doc.put(si, R + top + 5, C, { v: '«Πεδία συγκεντρωτικού πίνακα».', s });
    pv.out = { r1: R, c1: C, r2: R + top + 17, c2: C + 2 }; return pv.out;
  }
  if (!res.h) { pv.out = null; return null; }
  const st = PIVOT_STYLES[pv.opts?.style || 'light16'] || PIVOT_STYLES.light16; const band = pv.opts?.bandRows && st.hdr ? { color: st.hdr } : undefined;
  const cache = new Map();
  const sIdx = (kind, x, banded) => {
    let s = styleFor(kind, st, banded ? band : undefined);
    if (x?.fmt) s = { ...s, numFmt: x.fmt };
    if (x?.indent) s = { ...s, align: { h: 'left', indent: x.indent } };
    s = clean(s); const k = JSON.stringify(s); if (!cache.has(k)) cache.set(k, Object.keys(s).length ? intern(wb, s) : 0); return cache.get(k);
  };
  const { r: R, c: C } = pv.at; let item = 0;
  for (let r = 0; r < res.h; r++) {
    const row = res.cells[r]; if (!row) continue;
    const isItem = row.some((x) => x && (x.k === 'val' || x.k === 'rowLbl')); const banded = isItem && item++ % 2 === 1;
    for (let c = 0; c < row.length; c++) { const x = row[c]; if (!x) continue; const s = sIdx(x.k, x, banded); if (x.v == null && !s) continue; doc.put(si, R + r, C + c, { v: x.v ?? null, s }); }
  }
  pv.out = outRange(pv, res);
  return pv.out;
}

/** Επόμενο ελεύθερο όνομα «Συγκεντρωτικός ΠίνακαςN». */
export function nextPivotName(wb) { const used = new Set(); for (const sh of wb.sheets) for (const p of sh.pivots || []) used.add(p.name.toLowerCase()); let i = 1; while (used.has(`συγκεντρωτικόςπίνακας${i}`)) i++; return `ΣυγκεντρωτικόςΠίνακας${i}`; }
/** Ο συγκεντρωτικός πίνακας που περιέχει το κελί. */
export function pivotAt(wb, si, r, c) { return (wb.sheets[si]?.pivots || []).find((p) => p.out && r >= p.out.r1 && r <= p.out.r2 && c >= p.out.c1 && c <= p.out.c2) || null; }
/** Συγκεντρωτικοί πίνακες που τέμνονται με τις περιοχές: { partial:[...], full:[...] } */
export function pivotsHit(wb, si, ranges) {
  const partial = []; const full = [];
  for (const p of wb.sheets[si]?.pivots || []) { const o = p.out; if (!o) continue; const hit = ranges.some((g) => !(g.r2 < o.r1 || g.r1 > o.r2 || g.c2 < o.c1 || g.c1 > o.c2)); if (!hit) continue; const cover = ranges.some((g) => g.r1 <= o.r1 && g.r2 >= o.r2 && g.c1 <= o.c1 && g.c2 >= o.c2); (cover ? full : partial).push(p); }
  return { partial, full };
}
