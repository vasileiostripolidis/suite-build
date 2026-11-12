// Ταξινόμηση, φίλτρα, κατάργηση διπλοτύπων.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '../../src/engine/workbook.js';
import { Doc } from '../../src/core/doc.js';
import { sortRange, applyFilter, unfilterRows, removeDuplicates, compareValues } from '../../src/core/sorting.js';

function book(rows) { const wb = new Workbook(); wb.addSheet('Φ'); wb.transact(() => rows.forEach((row, r) => row.forEach((v, c) => { if (v !== null) wb.setInput(0, r, c, String(v)); }))); return { wb, doc: new Doc(wb) }; }
const col = (wb, c, n) => Array.from({ length: n }, (_, r) => { const v = wb.getValue(0, r, c); return v && v.code ? v.code : v; });

test('σειρά τιμών όπως στο Excel', () => {
  const vals = ['β', 3, true, 'Α', 1, 'α', false];
  assert.deepEqual([...vals].sort((a, b) => compareValues(a, b)), [1, 3, 'Α', 'α', 'β', false, true]);
});
test('ταξινόμηση με κεφαλίδα, δύο κλειδιά, κενά στο τέλος, τύποι που ακολουθούν', () => {
  const { wb, doc } = book([['Όνομα', 'Ομάδα', 'Ποσό', 'Διπλό'], ['Γιώργος', 'Β', 30, '=C2*2'], ['Άννα', 'Α', 10, '=C3*2'], ['Βασίλης', 'Β', 20, '=C4*2'], ['Δέσποινα', null, 5, '=C5*2'], ['Έλενα', 'Α', 40, '=C6*2']]);
  sortRange(doc, wb, 0, { r1: 0, c1: 0, r2: 5, c2: 3 }, [{ index: 1 }, { index: 2, desc: true }], { header: true });
  assert.deepEqual(col(wb, 0, 6), ['Όνομα', 'Έλενα', 'Άννα', 'Γιώργος', 'Βασίλης', 'Δέσποινα']);
  assert.deepEqual(col(wb, 3, 6), ['Διπλό', 80, 20, 60, 40, 10]);
  assert.equal(wb.getInput(0, 1, 3), '=C2*2');
  doc.undo(); assert.deepEqual(col(wb, 0, 3), ['Όνομα', 'Γιώργος', 'Άννα']);
});
test('φίλτρο τιμών, προσαρμοσμένο, 10 πρώτα, αφαίρεση', () => {
  const { wb, doc } = book([['Είδος', 'Τιμή'], ['Καφές', 3], ['Τσάι', 2], ['Καφές', 5], ['Νερό', 1], ['Χυμός', 4]]);
  const af = { r1: 0, c1: 0, r2: 5, c2: 1, cols: { 0: { values: ['Καφές'] } } };
  let res = applyFilter(doc, wb, 0, af); assert.deepEqual(res, { shown: 2, total: 5 });
  assert.equal(wb.sheets[0].rows.get(2).hidden, true); assert.equal(wb.sheets[0].rows.get(1), undefined);
  af.cols = { 1: { custom: { and: true, conds: [{ op: 'greaterThanOrEqual', val: '2' }, { op: 'lessThan', val: '5' }] } } };
  res = applyFilter(doc, wb, 0, af); assert.equal(res.shown, 3);
  af.cols = { 0: { custom: { conds: [{ op: 'equal', val: '*ά*' }] } } }; res = applyFilter(doc, wb, 0, af); assert.equal(res.shown, 1); // μόνο «Τσάι» έχει «ά»
  af.cols = { 1: { top10: { val: 2 } } }; res = applyFilter(doc, wb, 0, af); assert.equal(res.shown, 2);
  unfilterRows(doc, wb, 0); assert.equal([...wb.sheets[0].rows.values()].filter((x) => x.hidden).length, 0);
});
test('κατάργηση διπλοτύπων', () => {
  const { wb, doc } = book([['Α', 'Β'], ['x', 1], ['X', 1], ['y', 2], ['x', 2], ['y', 2]]);
  const r = removeDuplicates(doc, wb, 0, { r1: 0, c1: 0, r2: 5, c2: 1 }, [0, 1], true);
  assert.deepEqual(r, { removed: 2, kept: 3 });
  assert.deepEqual(col(wb, 0, 6), ['Α', 'x', 'y', 'x', null, null]);
});
