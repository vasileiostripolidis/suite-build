// Πίνακες δεδομένων «What-If» (όπως το {=TABLE(γραμμή,στήλη)} του Excel).
// Ορισμός στο sheet.props.dataTables: [{ id, r1, c1, r2, c2, row: 'B1'|null, col: 'A1'|null }] — (r1,c1)…(r2,c2) είναι όλος ο πίνακας
// (με τη γραμμή/στήλη τιμών και τους τύπους). Τα αποτελέσματα είναι κελιά με { v, dt: id }.
import { key, parseA1, colName } from '../engine/address.js';

export const resultArea = (t) => ({ r1: t.r1 + 1, c1: t.c1 + 1, r2: t.r2, c2: t.c2 });
export const MAX_CELLS = 20000;
/** Κείμενο στη γραμμή τύπων για τα κελιά αποτελέσματος. */
export const tableFormula = (t) => `{=TABLE(${t.row || ''},${t.col || ''})}`;

/** Υπολογισμός όλων των πινάκων δεδομένων ενός φύλλου. Επιστρέφει το πλήθος των κελιών που υπολογίστηκαν. */
export function computeTables(wb, si) {
  const sh = wb.sheets[si]; const list = sh?.props.dataTables || []; if (!list.length) return 0; let n = 0;
  for (const t of list) n += computeOne(wb, si, t);
  return n;
}
function computeOne(wb, si, t) {
  const sh = wb.sheets[si]; const A = resultArea(t); const cells = (A.r2 - A.r1 + 1) * (A.c2 - A.c1 + 1); if (cells <= 0 || cells > MAX_CELLS) return 0;
  const rowIn = t.row ? parseA1(t.row.replace(/\$/g, '')) : null; const colIn = t.col ? parseA1(t.col.replace(/\$/g, '')) : null; if (!rowIn && !colIn) return 0;
  const two = !!(rowIn && colIn);
  // τιμές προς δοκιμή και κελιά-τύποι
  const valAt = (r, c) => { const x = sh.cell(r, c); return x?.f != null ? wb.getValue(si, r, c) : x?.v ?? null; };
  const saved = []; const save = (p) => { if (!p) return; const k = key(p.r, p.c); const x = sh.cells.get(k); saved.push({ p, x: x ? { v: x.v, f: x.f, s: x.s, q: x.q } : null }); };
  save(rowIn); save(colIn);
  const setIn = (p, v) => { const cur = sh.cells.get(key(p.r, p.c)); wb.setCell(si, p.r, p.c, { v, s: cur?.s }); };
  const results = [];
  wb.batch++;
  try {
    for (let r = A.r1; r <= A.r2; r++) for (let c = A.c1; c <= A.c2; c++) {
      let fr; let fc;
      if (two) { setIn(rowIn, valAt(t.r1, c)); setIn(colIn, valAt(r, t.c1)); fr = t.r1; fc = t.c1; }
      else if (colIn) { setIn(colIn, valAt(r, t.c1)); fr = t.r1; fc = c; } // τιμές σε στήλη, τύποι στην πρώτη γραμμή
      else { setIn(rowIn, valAt(t.r1, c)); fr = r; fc = t.c1; } // τιμές σε γραμμή, τύποι στην πρώτη στήλη
      wb.recalc(); const v = wb.getValue(si, fr, fc); results.push([r, c, v && typeof v === 'object' && !v.code ? null : v]);
    }
  } finally {
    for (const { p, x } of saved) wb.setCell(si, p.r, p.c, x ? { v: x.v, f: x.f, s: x.s } : { v: null, f: null });
    wb.batch--;
  }
  for (const [r, c, v] of results) { const k = key(r, c); const cur = sh.cells.get(k); sh.cells.set(k, { v, f: null, s: cur?.s, dt: t.id }); }
  wb.recalc();
  // τα κελιά αποτελέσματος αλλάζουν τιμή: ενημέρωση όσων εξαρτώνται από αυτά
  wb.markDependents(si, A.r1, A.c1, A.r2, A.c2); wb.recalc();
  return results.length;
}
export const refText = (p) => (p ? `$${colName(p.c)}$${p.r + 1}` : null);
