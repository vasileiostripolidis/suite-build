// Συγκεντρωτικοί πίνακες: υπολογισμός, διατάξεις, «εμφάνιση ως», ομαδοποίηση, εγγραφή με αναίρεση, GETPIVOTDATA.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '../../src/engine/workbook.js';
import { Doc } from '../../src/core/doc.js';
import { computePivot, writePivot, pivotValue, fieldItems, readSource } from '../../src/core/pivot.js';

const DATA = [
  ['Περιοχή', 'Προϊόν', 'Έτος', 'Ποσό', 'Τεμάχια'],
  ['Βορράς', 'Καφές', 2024, 100, 10],
  ['Βορράς', 'Τσάι', 2024, 50, 5],
  ['Νότος', 'Καφές', 2024, 70, 7],
  ['Νότος', 'Καφές', 2025, 30, 3],
  ['Βορράς', 'Καφές', 2025, 20, 2],
  ['Νότος', 'Τσάι', 2025, 80, 8],
  ['βορράς', 'Χυμός', 2025, 10, ''],
];
function book(rows = DATA) { const wb = new Workbook(); wb.addSheet('Δεδομένα'); wb.addSheet('Αναφορά'); wb.transact(() => rows.forEach((row, r) => row.forEach((v, c) => { if (v !== null && v !== '') wb.setInput(0, r, c, String(v)); }))); return { wb, doc: new Doc(wb) }; }
const SRC = "='Δεδομένα'!$A$1:$E$8";
/** Πλέγμα τιμών για εύκολη σύγκριση (null για κενά). */
const grid = (res) => Array.from({ length: res.h }, (_, r) => Array.from({ length: res.w }, (_, c) => { const x = res.cells[r]?.[c]; return x ? x.v ?? null : null; }));

test('προέλευση: πεδία, εγγραφές, στοιχεία χωρίς διάκριση πεζών', () => {
  const { wb } = book(); const src = readSource(wb, SRC);
  assert.deepEqual(src.fields, ['Περιοχή', 'Προϊόν', 'Έτος', 'Ποσό', 'Τεμάχια']);
  assert.equal(src.recs.length, 7);
  assert.deepEqual(fieldItems(src, 'Περιοχή').map((x) => x.v), ['Βορράς', 'Νότος']);
  assert.deepEqual(fieldItems(src, 'Έτος').map((x) => x.v), [2024, 2025]);
});

test('συμπαγής διάταξη: γραμμές + στήλες + γενικά σύνολα', () => {
  const { wb } = book();
  const res = computePivot(wb, { source: SRC, at: { r: 0, c: 0 }, rows: ['Περιοχή'], cols: ['Έτος'], values: [{ field: 'Ποσό', fn: 'sum' }] });
  assert.deepEqual(grid(res), [
    ['Άθροισμα από Ποσό', 'Ετικέτες στηλών', null, null],
    ['Ετικέτες γραμμών', 2024, 2025, 'Γενικό σύνολο'],
    ['Βορράς', 150, 30, 180],
    ['Νότος', 70, 110, 180],
    ['Γενικό σύνολο', 220, 140, 360],
  ]);
});

test('δύο επίπεδα γραμμών: υποσύνολα στη γραμμή ομάδας (συμπαγής) και κάτω (πίνακας)', () => {
  const { wb } = book();
  const pv = { source: SRC, at: { r: 0, c: 0 }, rows: ['Περιοχή', 'Προϊόν'], values: [{ field: 'Ποσό' }] };
  assert.deepEqual(grid(computePivot(wb, pv)), [
    ['Ετικέτες γραμμών', 'Άθροισμα από Ποσό'],
    ['Βορράς', 180], ['Καφές', 120], ['Τσάι', 50], ['Χυμός', 10],
    ['Νότος', 180], ['Καφές', 100], ['Τσάι', 80],
    ['Γενικό σύνολο', 360],
  ]);
  const tab = computePivot(wb, { ...pv, opts: { layout: 'tabular' } });
  assert.deepEqual(grid(tab), [
    ['Περιοχή', 'Προϊόν', 'Άθροισμα από Ποσό'],
    ['Βορράς', 'Καφές', 120], [null, 'Τσάι', 50], [null, 'Χυμός', 10], ['Βορράς Σύνολο', null, 180],
    ['Νότος', 'Καφές', 100], [null, 'Τσάι', 80], ['Νότος Σύνολο', null, 180],
    ['Γενικό σύνολο', null, 360],
  ]);
  const noSub = computePivot(wb, { ...pv, opts: { layout: 'tabular', subtotals: false, grandRows: false } });
  assert.equal(noSub.h, 6);
});

test('πολλές τιμές, συναρτήσεις και «εμφάνιση ως»', () => {
  const { wb } = book();
  const res = computePivot(wb, { source: SRC, at: { r: 0, c: 0 }, rows: ['Προϊόν'], values: [{ field: 'Ποσό', fn: 'average' }, { field: 'Τεμάχια', fn: 'count' }, { field: 'Ποσό', show: 'pctGrand' }, { field: 'Ποσό', fn: 'max', name: 'Μέγ.' }] });
  const g = grid(res);
  assert.deepEqual(g[0], ['Ετικέτες γραμμών', 'Μέσος όρος από Ποσό', 'Πλήθος από Τεμάχια', 'Άθροισμα από Ποσό', 'Μέγ.']);
  assert.deepEqual(g[1].slice(0, 3), ['Καφές', 55, 4]);
  assert.ok(Math.abs(g[1][3] - 220 / 360) < 1e-12); assert.equal(res.cells[1][3].fmt, '0.00%');
  assert.deepEqual(g[3], ['Χυμός', 10, 0, 10 / 360, 10]);
  assert.deepEqual(g[4].slice(0, 3), ['Γενικό σύνολο', 360 / 7, 6]);
  const run = grid(computePivot(wb, { source: SRC, at: { r: 0, c: 0 }, rows: ['Προϊόν'], values: [{ field: 'Ποσό', show: 'running' }, { field: 'Ποσό', show: 'rank' }] }));
  assert.deepEqual(run.slice(1, 4).map((r) => r.slice(1)), [[220, 1], [350, 2], [360, 3]]);
  const pr = grid(computePivot(wb, { source: SRC, at: { r: 0, c: 0 }, rows: ['Περιοχή'], cols: ['Έτος'], values: [{ field: 'Ποσό', show: 'pctRow' }] }));
  assert.ok(Math.abs(pr[2][1] - 150 / 180) < 1e-12); assert.equal(pr[2][3], 1);
});

test('φίλτρα αναφοράς, κρυμμένα στοιχεία, ταξινόμηση φθίνουσα', () => {
  const { wb } = book();
  const res = computePivot(wb, { source: SRC, at: { r: 0, c: 0 }, rows: ['Προϊόν'], values: [{ field: 'Ποσό' }], filters: [{ field: 'Έτος', values: [2025] }], hidden: { Προϊόν: ['χυμός'] }, sort: { Προϊόν: 'desc' } });
  assert.deepEqual(grid(res), [['Έτος', 2025], [null, null], ['Ετικέτες γραμμών', 'Άθροισμα από Ποσό'], ['Τσάι', 80], ['Καφές', 50], ['Γενικό σύνολο', 130]]);
});

test('ομαδοποίηση ημερομηνιών και αριθμών', () => {
  const { wb } = book([['Ημ/νία', 'Ποσό'], ['2024-01-15', 1], ['2024-02-20', 2], ['2025-01-03', 4], ['2025-05-09', 8]]);
  const src = readSource(wb, "='Δεδομένα'!A1:B5"); assert.ok(src.dates.has('Ημ/νία'));
  const y = grid(computePivot(wb, { source: "='Δεδομένα'!A1:B5", at: { r: 0, c: 0 }, rows: ['Ημ/νία'], values: [{ field: 'Ποσό' }], groups: { 'Ημ/νία': { by: 'years' } } }));
  assert.deepEqual(y.slice(1), [['2024', 3], ['2025', 12], ['Γενικό σύνολο', 15]]);
  const m = grid(computePivot(wb, { source: "='Δεδομένα'!A1:B5", at: { r: 0, c: 0 }, rows: ['Ημ/νία'], values: [{ field: 'Ποσό' }], groups: { 'Ημ/νία': { by: 'months' } } }));
  assert.deepEqual(m.slice(1, 4), [['Ιαν', 5], ['Φεβ', 2], ['Μαΐ', 8]]);
  const n = grid(computePivot(wb, { source: "='Δεδομένα'!A1:B5", at: { r: 0, c: 0 }, rows: ['Ποσό'], values: [{ field: 'Ποσό', fn: 'count' }], groups: { Ποσό: { start: 0, end: 9, step: 5 } } }));
  assert.deepEqual(n.slice(1, 3), [['0-4', 3], ['5-9', 1]]);
});

test('εγγραφή στο φύλλο, ανανέωση μετά από αλλαγή δεδομένων, αναίρεση', () => {
  const { wb, doc } = book();
  const pv = { id: 'p1', name: 'Σ1', source: SRC, at: { r: 2, c: 1 }, rows: ['Περιοχή'], values: [{ field: 'Ποσό', numFmt: '#,##0.00' }] };
  doc.change('Συγκεντρωτικός', () => writePivot(doc, wb, 1, pv, computePivot(wb, pv)));
  assert.equal(wb.getValue(1, 2, 1), 'Ετικέτες γραμμών'); assert.equal(wb.getValue(1, 5, 2), 360);
  assert.deepEqual(pv.out, { r1: 2, c1: 1, r2: 5, c2: 2 });
  assert.equal(wb.styles[wb.sheets[1].cells.get(3 * 16384 + 2).s].numFmt, '#,##0.00');
  assert.ok(wb.styles[wb.sheets[1].cells.get(5 * 16384 + 1).s].font.b);
  wb.setInput(0, 8, 0, 'Δύση'); wb.setInput(0, 8, 3, '5');
  pv.source = "='Δεδομένα'!$A$1:$E$9";
  doc.change('Ανανέωση', () => writePivot(doc, wb, 1, pv, computePivot(wb, pv)));
  assert.equal(wb.getValue(1, 4, 1), 'Δύση'); assert.equal(wb.getValue(1, 6, 2), 365);
  // λιγότερες γραμμές: τα παλιά κελιά καθαρίζονται
  pv.hidden = { Περιοχή: ['Δύση', 'Νότος'] };
  doc.change('Φίλτρο', () => writePivot(doc, wb, 1, pv, computePivot(wb, pv)));
  assert.equal(wb.getValue(1, 4, 1), 'Γενικό σύνολο'); assert.equal(wb.getValue(1, 5, 1), null); assert.equal(wb.getValue(1, 6, 2), null);
  doc.undo(); assert.equal(wb.getValue(1, 6, 2), 365);
});

test('πίνακας ως προέλευση και GETPIVOTDATA', () => {
  const { wb } = book();
  wb.tables.push({ name: 'Πωλήσεις', sheet: 0, r1: 0, c1: 0, r2: 7, c2: 4, header: true, columns: DATA[0].map((n) => ({ name: n })) });
  const pv = { source: '=Πωλήσεις', at: { r: 0, c: 0 }, rows: ['Περιοχή', 'Προϊόν'], cols: ['Έτος'], values: [{ field: 'Ποσό' }] };
  assert.equal(readSource(wb, pv.source).recs.length, 7);
  assert.equal(pivotValue(wb, pv, 'Ποσό', []), 360);
  assert.equal(pivotValue(wb, pv, 'Άθροισμα από Ποσό', [['Περιοχή', 'Νότος']]), 180);
  assert.equal(pivotValue(wb, pv, 'Ποσό', [['Περιοχή', 'βορράς'], ['Έτος', 2025]]), 30);
  assert.equal(pivotValue(wb, pv, 'Ποσό', [['Περιοχή', 'Ανατολή']]), undefined);
  assert.equal(pivotValue(wb, pv, 'Τεμάχια', []), undefined);
});

test('κενή ή άκυρη προέλευση', () => {
  const { wb } = book();
  assert.ok(computePivot(wb, { source: '=Ανύπαρκτο', at: { r: 0, c: 0 } }).error);
  const e = computePivot(wb, { source: SRC, at: { r: 0, c: 0 }, rows: [], values: [] }); assert.equal(e.h, 0); assert.ok(e.empty);
  const only = grid(computePivot(wb, { source: SRC, at: { r: 0, c: 0 }, values: [{ field: 'Ποσό' }] }));
  assert.deepEqual(only, [[null, 'Άθροισμα από Ποσό'], ['Σύνολο', 360]]);
});

test('συνάρτηση GETPIVOTDATA σε κελί', () => {
  const { wb, doc } = book();
  const pv = { id: 'p1', name: 'Σ1', source: SRC, at: { r: 0, c: 0 }, rows: ['Περιοχή'], cols: ['Έτος'], values: [{ field: 'Ποσό' }] };
  wb.sheets[1].pivots = [pv];
  doc.change('Σ', () => writePivot(doc, wb, 1, pv, computePivot(wb, pv)));
  wb.setInput(1, 10, 0, '=GETPIVOTDATA("Ποσό",$A$1,"Περιοχή","Νότος","Έτος",2025)');
  wb.setInput(1, 11, 0, '=GETPIVOTDATA("Άθροισμα από Ποσό",A3)');
  wb.setInput(1, 12, 0, '=GETPIVOTDATA("Ποσό",Z99)');
  assert.equal(wb.getValue(1, 10, 0), 110); assert.equal(wb.getValue(1, 11, 0), 360); assert.equal(wb.getValue(1, 12, 0).code, '#REF!');
});
