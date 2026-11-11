import { test } from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '../../src/engine/workbook.js';
import { readXLSX, writeXLSX, fileFormula, cleanFormula, colWidthToPx, pxToColWidth } from '../../src/io/xlsx.js';
import { intern } from '../../src/core/styles.js';
import { colIndex } from '../../src/engine/address.js';

const A = (a) => { const m = /^([A-Z]+)(\d+)$/.exec(a); return [+m[2] - 1, colIndex(m[1])]; };
export function sample() {
  const wb = new Workbook(); wb.addSheet('Πωλήσεις'); wb.addSheet('Data 2');
  const set = (si, a, v) => { const [r, c] = A(a); wb.setInput(si, r, c, v); };
  wb.transact(() => {
    set(0, 'A1', 'Προϊόν'); set(0, 'B1', 'Ποσότητα'); set(0, 'C1', 'Τιμή'); set(0, 'D1', 'Σύνολο');
    const rows = [['Καφές', 12, 3.5], ['Τσάι', 7, 2.25], ['Νερό', 40, 0.5]];
    rows.forEach(([n, q, p], i) => { set(0, `A${i + 2}`, n); set(0, `B${i + 2}`, String(q)); set(0, `C${i + 2}`, String(p)); set(0, `D${i + 2}`, `=B${i + 2}*C${i + 2}`); });
    set(0, 'D5', '=SUM(D2:D4)'); set(0, 'A6', 'TRUE'); set(0, 'B6', '=1/0'); set(0, 'C6', '2024-03-05'); set(0, 'D6', '=XLOOKUP("Τσάι",A2:A4,D2:D4)');
    set(0, 'A8', '=SEQUENCE(3,2)'); set(0, 'D8', '=LET(x,5,y,x*2,x+y)'); set(0, 'D9', '=TEXTJOIN(", ",TRUE,A2:A4)'); set(0, 'D10', "='Data 2'!A1*2");
    set(0, 'E1', "'0123"); set(0, 'E2', 'πολλές\nγραμμές'); set(0, 'G1', '=FILTER(B2:B4,B2:B4>10)'); set(0, 'E4', '=NORM.S.DIST(1,TRUE)');
    set(1, 'A1', '21'); set(1, 'B1', '=Πωλήσεις!D5');
  });
  const bold = intern(wb, { font: { b: true, color: '#FF0000', size: 14, name: 'Arial' }, fill: { color: '#FFFF00' }, align: { h: 'center', wrap: true }, border: { b: { style: 'medium', color: '#0000FF' } } });
  const money = intern(wb, { numFmt: '#,##0.00 €' }); const date = intern(wb, { numFmt: 'd/m/yyyy' }); const pct = intern(wb, { numFmt: '0.0%' });
  for (const a of ['A1', 'B1', 'C1', 'D1']) { const [r, c] = A(a); wb.sheets[0].cell(r, c).s = bold; }
  for (const a of ['D2', 'D3', 'D4', 'D5']) { const [r, c] = A(a); wb.sheets[0].cell(r, c).s = money; }
  { const [r, c] = A('C6'); wb.sheets[0].cell(r, c).s = date; } { const [r, c] = A('E4'); wb.sheets[0].cell(r, c).s = pct; }
  wb.sheets[0].cols.set(0, { w: 120 }); wb.sheets[0].cols.set(4, { w: 40, hidden: true }); wb.sheets[0].rows.set(0, { h: 30 }); wb.sheets[0].rows.set(9, { hidden: true });
  wb.sheets[0].merges.push({ r1: 11, c1: 0, r2: 11, c2: 3 }); { const [r, c] = A('A12'); wb.setInput(0, r, c, 'Συγχωνευμένο'); }
  wb.sheets[0].props.freeze = { r: 1, c: 1 }; wb.sheets[0].props.tabColor = '#70AD47'; wb.sheets[1].hidden = true; wb.sheets[1].props.showGrid = false;
  wb.defineName('Σύνολο', "=Πωλήσεις!$D$5"); wb.defineName('Τοπικό', '=Data 2!$A$1'.replace('Data 2', "'Data 2'"), 1);
  wb.recalcAll();
  return wb;
}
test('μετατροπές μονάδων', () => { assert.equal(colWidthToPx(9.140625), 64); assert.equal(colWidthToPx(pxToColWidth(120)), 120); assert.equal(colWidthToPx(pxToColWidth(37)), 37); });
test('προθέματα συναρτήσεων στο αρχείο', () => {
  assert.equal(fileFormula('XLOOKUP(1,A:A,B:B)+SUM(1)'), '_xlfn.XLOOKUP(1,A:A,B:B)+SUM(1)');
  assert.equal(fileFormula('FILTER(A1:A3,A1:A3>1)'), '_xlfn._xlws.FILTER(A1:A3,A1:A3>1)');
  assert.equal(fileFormula('LET(x,5,x*2)'), '_xlfn.LET(_xlpm.x,5,_xlpm.x*2)');
  assert.equal(fileFormula('NORM.S.DIST(1,TRUE)+ERROR.TYPE(A1)'), '_xlfn.NORM.S.DIST(1,TRUE)+ERROR.TYPE(A1)');
  assert.equal(cleanFormula('_xlfn.LET(_xlpm.x,5,_xlpm.x*2)'), 'LET(x,5,x*2)');
});
test('γραφή και ανάγνωση .xlsx (πλήρης κύκλος)', () => {
  const wb = sample(); const bytes = writeXLSX(wb, { title: 'Δοκιμή' });
  const { wb: w2, warnings } = readXLSX(bytes);
  assert.deepEqual(warnings, []);
  assert.deepEqual(w2.sheets.map((s) => s.name), ['Πωλήσεις', 'Data 2']);
  const g = (a, si = 0) => { const [r, c] = A(a); const v = w2.getValue(si, r, c); return v && v.code ? v.code : v; };
  const f = (a, si = 0) => { const [r, c] = A(a); return w2.getFormula(si, r, c); };
  assert.equal(g('A2'), 'Καφές'); assert.equal(g('D5'), 42 + 15.75 + 20); assert.equal(f('D5'), '=SUM(D2:D4)'); assert.equal(g('A6'), true); assert.equal(g('B6'), '#DIV/0!');
  assert.equal(g('D6'), 15.75); assert.equal(g('B10'), 6); assert.equal(f('A8'), '=SEQUENCE(3,2)'); assert.equal(g('D8'), 15); assert.equal(g('D9'), 'Καφές, Τσάι, Νερό'); assert.equal(g('D10'), 42);
  assert.equal(g('E1'), '0123'); assert.equal(g('E2'), 'πολλές\nγραμμές'); assert.equal(g('G1'), 12); assert.equal(g('G2'), 40); assert.equal(f('G1'), '=FILTER(B2:B4,B2:B4>10)'); assert.equal(g('E4', 0) > 0.84, true);
  assert.equal(g('B1', 1), 77.75); assert.equal(f('B1', 1), '=Πωλήσεις!D5');
  // στυλ
  const st = (a) => { const [r, c] = A(a); return w2.styles[w2.sheets[0].cell(r, c).s || 0]; };
  assert.deepEqual(st('A1').font, { b: true, color: '#FF0000', size: 14, name: 'Arial' }); assert.equal(st('A1').fill.color, '#FFFF00'); assert.equal(st('A1').align.h, 'center'); assert.equal(st('A1').align.wrap, true); assert.deepEqual(st('A1').border.b, { style: 'medium', color: '#0000FF' });
  assert.equal(st('D2').numFmt, '#,##0.00 €'); assert.equal(st('C6').numFmt, 'd/m/yyyy'); assert.equal(st('E4').numFmt, '0.0%');
  // διάταξη
  const s0 = w2.sheets[0]; assert.equal(s0.cols.get(0).w, 120); assert.equal(s0.cols.get(4).hidden, true); assert.equal(s0.rows.get(0).h, 30); assert.equal(s0.rows.get(9).hidden, true);
  assert.deepEqual(s0.merges, [{ r1: 11, c1: 0, r2: 11, c2: 3 }]); assert.deepEqual(s0.props.freeze, { r: 1, c: 1 }); assert.equal(s0.props.tabColor, '#70AD47');
  assert.equal(w2.sheets[1].hidden, true); assert.equal(w2.sheets[1].props.showGrid, false);
  assert.equal(w2.getName('Σύνολο').formula, 'Πωλήσεις!$D$5'); assert.equal(w2.getName('Τοπικό', 1).sheet, 1);
  assert.equal(g('C6'), 45356);
});
test('επιδόσεις: 100.000 κελιά', () => {
  const wb = new Workbook(); wb.addSheet('Μεγάλο'); const sh = wb.sheets[0];
  wb.transact(() => { for (let r = 0; r < 20000; r++) { wb.setInput(0, r, 0, String(r)); wb.setInput(0, r, 1, 'κείμενο ' + (r % 100)); wb.setInput(0, r, 2, String(r * 1.5)); wb.setInput(0, r, 3, `=A${r + 1}*C${r + 1}`); wb.setInput(0, r, 4, r % 2 ? 'TRUE' : 'FALSE'); } });
  let t = Date.now(); const bytes = writeXLSX(wb); const tw = Date.now() - t;
  t = Date.now(); const { wb: w2 } = readXLSX(bytes); const tr = Date.now() - t;
  assert.equal(w2.sheets[0].cells.size, sh.cells.size); assert.equal(w2.getValue(0, 19999, 3), 19999 * 19999 * 1.5);
  console.log(`  100.000 κελιά: εγγραφή ${tw}ms, ανάγνωση ${tr}ms, μέγεθος ${(bytes.length / 1024).toFixed(0)} KB`);
  assert.ok(tw < 3000 && tr < 4000);
});

test('χρώματα θέματος (0 = φόντο, 1 = κείμενο, 3 = σκούρο 2, 4 = έμφαση 1)', async () => {
  const { readFileSync } = await import('node:fs');
  const { wb } = readXLSX(readFileSync(new URL('../fixtures/theme-colors.xlsx', import.meta.url)));
  const st = (r) => wb.styles[wb.sheets[0].cells.get(r * 16384).s || 0];
  assert.equal(st(0).font?.color, undefined); // μαύρο κείμενο = προεπιλογή
  assert.equal(st(1).fill.color, '#FFFFFF');
  assert.equal(st(2).font.color, '#4F81BD'); assert.equal(st(3).font.color, '#1F497D');
});
test('στοίχιση: περιστροφή, κατακόρυφο, σμίκρυνση, εκθέτης, κεντράρισμα στην επιλογή', () => {
  const wb = new Workbook(); wb.addSheet('Α');
  const list = [{ align: { rotate: 45, h: 'center' } }, { align: { rotate: 255 } }, { align: { shrink: true } }, { font: { va: 'superscript' } }, { align: { h: 'centerContinuous' } }];
  wb.transact(() => list.forEach((_, i) => wb.setInput(0, 0, i, 'x')));
  list.forEach((s, i) => { wb.sheets[0].cells.get(i).s = intern(wb, s); });
  const back = readXLSX(writeXLSX(wb)).wb;
  assert.deepEqual(list.map((_, i) => back.styles[back.sheets[0].cells.get(i).s]), list);
});
