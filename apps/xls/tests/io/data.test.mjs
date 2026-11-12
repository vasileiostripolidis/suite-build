// Επικύρωση δεδομένων, αυτόματα φίλτρα και πίνακες σε .xlsx.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { Workbook } from '../../src/engine/workbook.js';
import { writeXLSX, readXLSX } from '../../src/io/xlsx.js';
import { isValid, listItems } from '../../src/core/validate.js';

const R = (r1, c1, r2, c2) => ({ r1, c1, r2, c2 });
const sortKeys = (x) => JSON.parse(JSON.stringify(x, (k, v) => (v && typeof v === 'object' && !Array.isArray(v) ? Object.fromEntries(Object.entries(v).sort(([a], [b]) => (a < b ? -1 : 1))) : v)));

test('επικύρωση: πλήρης κύκλος και έλεγχος τιμών', () => {
  const wb = new Workbook(); wb.addSheet('Δ');
  wb.transact(() => { ['Είδος', 'Καφές', 'Τσάι', 'Νερό'].forEach((v, i) => wb.setInput(0, i, 0, v)); wb.setInput(0, 1, 3, 'Ναι'); wb.setInput(0, 2, 3, 'Ίσως'); wb.setInput(0, 1, 4, '5'); wb.setInput(0, 2, 4, '11'); wb.setInput(0, 3, 4, '2.5'); wb.setInput(0, 1, 5, 'Τσάι'); wb.setInput(0, 2, 5, 'Γάλα'); });
  wb.sheets[0].validations = [
    { type: 'list', ranges: [R(1, 3, 10, 3)], formulas: ['"Ναι,Όχι"'], allowBlank: true, dropdown: true, prompt: { show: true, title: 'Τ', text: 'Μ' }, error: { show: true, style: 'warning', title: '', text: '' } },
    { type: 'whole', operator: 'between', ranges: [R(1, 4, 10, 4)], formulas: ['1', '10'], allowBlank: false, dropdown: true, prompt: { show: false, title: '', text: '' }, error: { show: true, style: 'stop', title: '', text: '' } },
    { type: 'list', ranges: [R(1, 5, 5, 5)], formulas: ['$A$2:$A$4'], allowBlank: true, dropdown: false, prompt: { show: true, title: '', text: '' }, error: { show: true, style: 'stop', title: '', text: '' } },
  ];
  assert.deepEqual([1, 2].map((r) => isValid(wb, 0, r, 3)), [true, false]);
  assert.deepEqual([1, 2, 3, 4].map((r) => isValid(wb, 0, r, 4)), [true, false, false, false]); // κενό χωρίς «παράβλεψη κενών» → μη έγκυρο
  assert.deepEqual(listItems(wb, 0, wb.sheets[0].validations[2], 1, 5), ['Καφές', 'Τσάι', 'Νερό']);
  assert.deepEqual([1, 2].map((r) => isValid(wb, 0, r, 5)), [true, false]);
  const back = readXLSX(writeXLSX(wb)).wb;
  assert.deepEqual(sortKeys(back.sheets[0].validations), sortKeys(wb.sheets[0].validations));
});
test('αυτόματο φίλτρο με κριτήρια: πλήρης κύκλος, και αρχείο του LibreOffice', () => {
  const { wb } = readXLSX(readFileSync(new URL('../fixtures/dv-libreoffice.xlsx', import.meta.url)));
  assert.deepEqual(wb.sheets[0].props.autoFilter, { r1: 0, c1: 0, r2: 4, c2: 1, cols: { 0: { values: ['Καφές'] }, 1: { custom: { and: true, conds: [{ op: 'greaterThan', val: '2' }, { op: 'contains', val: '5' }] } } } });
  assert.equal(wb.sheets[0].validations.length, 4);
  const back = readXLSX(writeXLSX(wb)).wb; assert.deepEqual(back.sheets[0].props.autoFilter, wb.sheets[0].props.autoFilter);
});
test('πίνακας: επιλογές στυλ, φίλτρο και γραμμή συνόλων', () => {
  const wb = new Workbook(); wb.addSheet('Π');
  wb.transact(() => { [['Είδος', 'Ποσό'], ['α', '1'], ['β', '2'], ['Σύνολο', '=SUBTOTAL(109,[Ποσό])']].forEach((row, r) => row.forEach((v, c) => wb.setInput(0, r, c, v))); });
  wb.tables = [{ name: 'Πωλήσεις', sheet: 0, r1: 0, c1: 0, r2: 3, c2: 1, header: true, totals: true, columns: ['Είδος', 'Ποσό'], style: 'TableStyleLight9', rowStripes: false, colStripes: true, firstCol: true, filter: true, filterCols: { 0: { values: ['α'] } } }];
  wb.reindexAll(); wb.recalcAll(); assert.equal(wb.getValue(0, 3, 1), 3);
  const back = readXLSX(writeXLSX(wb)).wb; const t = back.tables[0];
  assert.equal(t.name, 'Πωλήσεις'); assert.equal(t.style, 'TableStyleLight9'); assert.equal(t.totals, true);
  assert.equal(t.rowStripes, false); assert.equal(t.colStripes, true); assert.equal(t.firstCol, true);
  assert.deepEqual(t.filterCols, { 0: { values: ['α'] } }); assert.equal(back.getValue(0, 3, 1), 3);
});

test('δομημένες αναφορές: πλήρης μορφή για .xlsx, κανονικές αναφορές για .ods', async () => {
  const { qualifyStructRefs: q, expandStructRefs: e } = await import('../../src/io/structref.js');
  assert.equal(q('SUBTOTAL(109,[Ποσό])', 'Π1'), 'SUBTOTAL(109,Π1[Ποσό])');
  assert.equal(q('[@Ποσό]*2&"[x]"', 'Π1'), 'Π1[[#This Row],[Ποσό]]*2&"[x]"');
  assert.equal(q('SUM(Τ[[#All],[Α]:[Β]])', 'Π1'), 'SUM(Τ[[#All],[Α]:[Β]])');
  const wb = new Workbook(); wb.addSheet('Π'); wb.tables = [{ name: 'Τ', sheet: 0, r1: 0, c1: 0, r2: 3, c2: 1, header: true, totals: false, columns: ['Α', 'Β'] }];
  assert.equal(e(wb, 0, 2, 1, '[@Α]*2+SUM(Τ[Β])'), '$A$3*2+SUM($B$2:$B$4)');
  // ανάγνωση: «Τ[[#This Row],[Α]]» μέσα στον πίνακα γίνεται «[@Α]»
  wb.transact(() => { [['Α', 'Β'], ['1', '=[@Α]*2'], ['2', '=[@Α]*2'], ['3', '=[@Α]*2']].forEach((row, r) => row.forEach((v, c) => wb.setInput(0, r, c, v))); });
  const back = readXLSX(writeXLSX(wb)).wb; assert.equal(back.getInput(0, 2, 1), '=[@Α]*2'); assert.equal(back.getValue(0, 2, 1), 4);
});
