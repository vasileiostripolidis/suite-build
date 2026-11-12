// Εσωτερική μορφή βιβλίου (JSON): για αυτόματη ανάκτηση και για το ιστορικό αναίρεσης δομικών αλλαγών.
import { Workbook } from '../engine/workbook.js';
import { key, keyRow, keyCol } from '../engine/address.js';
import { isErr, isArr, ERR_BY_CODE } from '../engine/values.js';
import { safeParse } from '../engine/workbook.js';

const encV = (v) => (isErr(v) ? { e: v.code } : isArr(v) ? null : v);
const decV = (v) => (v && typeof v === 'object' && v.e ? ERR_BY_CODE[v.e] : v);

export function sheetToJSON(sh) {
  const cells = [];
  for (const [k, c] of sh.cells) { const o = {}; if (c.f != null) o.f = c.f; else if (c.v != null) o.v = encV(c.v); if (c.s) o.s = c.s; if (c.q) o.q = 1; if (c.dt) o.dt = c.dt; if (c.keepCached) { o.k = 1; o.c = encV(c.cached); } if (Object.keys(o).length) cells.push([keyRow(k), keyCol(k), o]); }
  return { name: sh.name, hidden: sh.hidden, cells, rows: [...sh.rows], cols: [...sh.cols], merges: sh.merges, props: sh.props, cf: sh.cf, validations: sh.validations, comments: [...sh.comments], charts: sh.charts, sparklines: sh.sparklines, pivots: sh.pivots, slicers: sh.slicers, shapes: sh.shapes };
}
/** Αντίγραφο των ιδιοτήτων βιβλίου (ώστε τα στιγμιότυπα αναίρεσης να μη μοιράζονται αντικείμενα). */
const cloneProps = (p) => { try { return structuredClone(p); } catch { return JSON.parse(JSON.stringify(p || {})); } };
export function workbookToJSON(wb) {
  return { v: 1, sheets: wb.sheets.map(sheetToJSON), names: [...wb.names.values()].map((n) => ({ name: n.name, formula: n.formula, sheet: n.sheet, comment: n.comment })), tables: cloneProps(wb.tables), styles: cloneProps(wb.styles), props: cloneProps(wb.props), active: wb.active ?? 0, media: wb.media, queries: cloneProps(wb.queries || []), model: cloneProps(wb.model || null) };
}
export function loadSheet(sh, j) {
  sh.name = j.name; sh.hidden = !!j.hidden; sh.cells = new Map(); sh.spill = new Map(); sh.spills = new Map();
  for (const [r, c, o] of j.cells) { const cell = { v: decV(o.v ?? null), f: o.f ?? null, s: o.s }; if (o.q) cell.q = true; if (o.dt) cell.dt = o.dt; if (o.k) { cell.keepCached = true; cell.cached = decV(o.c); } if (cell.f != null) cell.ast = safeParse(cell.f); sh.cells.set(key(r, c), cell); }
  sh.rows = new Map(j.rows || []); sh.cols = new Map(j.cols || []); sh.merges = j.merges || []; sh.props = j.props || {}; sh.cf = j.cf || []; sh.validations = j.validations || []; sh.comments = new Map(j.comments || []); sh.charts = j.charts || []; sh.sparklines = j.sparklines || []; sh.pivots = j.pivots || []; sh.slicers = j.slicers || []; sh.shapes = j.shapes || [];
}
export function workbookFromJSON(j, wb = new Workbook()) {
  wb.sheets = []; wb.names = new Map();
  for (const s of j.sheets) { const sh = wb.addSheet(s.name); loadSheet(sh, s); }
  wb.styles = j.styles?.length ? j.styles : [{}]; wb._styleIndex = null; wb.tables = j.tables || []; wb.props = { ...wb.props, ...(j.props || {}) };
  for (const n of j.names || []) wb.names.set((n.sheet == null ? '' : n.sheet + '!') + n.name.toLowerCase(), { ...n, ast: safeParse(n.formula) });
  wb.active = j.active || 0; wb.media = j.media || {}; wb.queries = j.queries || []; if (j.model) wb.model = j.model; else delete wb.model;
  wb.reindexAll(); wb.recalcAll();
  return wb;
}
/** Αντικατάσταση όλου του περιεχομένου ενός βιβλίου (για αναίρεση δομικών αλλαγών). */
export function restoreWorkbook(wb, j) {
  const listeners = wb.listeners; workbookFromJSON(j, wb); wb.listeners = listeners; wb.emit({ type: 'sheets' }); wb.emit({ type: 'recalc' });
}
