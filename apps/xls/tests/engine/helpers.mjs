import { Workbook } from '../../src/engine/workbook.js';
import { colIndex } from '../../src/engine/address.js';
import { isErr, isArr, ERR_BY_CODE } from '../../src/engine/values.js';
import assert from 'node:assert/strict';

export function addr(a) { const m = /^([A-Z]+)(\d+)$/.exec(a); return [+m[2] - 1, colIndex(m[1])]; }
/** Νέο βιβλίο με δεδομένα: { 'A1': 1, 'B2': '=A1*2', ... } */
export function book(cells = {}, sheets = ['Sheet1']) {
  const wb = new Workbook(); for (const s of sheets) wb.addSheet(s);
  wb.transact(() => { for (const [k, v] of Object.entries(cells)) { const [sh, a] = k.includes('!') ? k.split('!') : [sheets[0], k]; const [r, c] = addr(a); wb.setInput(wb.sheetIndex(sh), r, c, typeof v === 'string' ? v : v == null ? '' : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : String(v)); } });
  wb.get = (a, sh = 0) => { const [r, c] = addr(a); return wb.getValue(sh, r, c); };
  wb.set = (a, v, sh = 0) => { const [r, c] = addr(a); wb.setInput(sh, r, c, v); };
  return wb;
}
let scratch = null;
/** Υπολογισμός τύπου σε προσωρινό κελί (ZZ1000) ενός βιβλίου. */
export function calc(f, wb = (scratch ||= book())) {
  const [r, c] = addr('ZZ1000'); wb.setInput(0, r, c, f.startsWith('=') ? f : '=' + f);
  const cell = wb.sheets[0].cell(r, c); const v = cell.v; wb.setInput(0, r, c, ''); return v;
}
/** Σύγκριση με ανοχή για αριθμούς. */
export function near(actual, expected, tol = 1e-9, msg) {
  if (typeof expected === 'number') {
    assert.equal(typeof actual, 'number', `${msg || ''}: αναμενόταν αριθμός, ήρθε ${String(actual?.code ?? actual)}`);
    const t = Math.max(tol, Math.abs(expected) * tol);
    assert.ok(Math.abs(actual - expected) <= t, `${msg || ''}: ${actual} ≠ ${expected}`);
  } else if (expected && expected.code) {
    assert.ok(isErr(actual), `${msg || ''}: αναμενόταν ${expected.code}, ήρθε ${actual}`); assert.equal(actual.code, expected.code, msg);
  } else assert.deepEqual(actual, expected, msg);
}
export const err = (code) => ERR_BY_CODE[code];
export function arr(v) { assert.ok(isArr(v), 'αναμενόταν πίνακας'); return v.data; }
/** Πίνακας περιπτώσεων: [[τύπος, αναμενόμενο, ανοχή?], …] */
export function cases(t, list, wb) { for (const [f, exp, tol] of list) near(calc(f, wb), exp, tol ?? 1e-8, f); }
