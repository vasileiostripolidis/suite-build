// Γραφήματα και γραφήματα σε κελιά σε .xlsx: πλήρης κύκλος όλων των τύπων και αρχείο του LibreOffice.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { Workbook } from '../../src/engine/workbook.js';
import { writeXLSX, readXLSX } from '../../src/io/xlsx.js';
import { fromRange, resolve } from '../../src/charts/model.js';
import { CHART_TYPES } from '../../src/charts/render.js';

function book() {
  const wb = new Workbook(); wb.addSheet('Δεδομένα');
  const rows = [['Μήνας', 'Πωλήσεις', 'Κόστος', 'Μέγεθος'], ['Ιαν', 120, 80, 5], ['Φεβ', 150, 95, 9], ['Μαρ', 170, 100, 3], ['Απρ', 140, 110, 7], ['Μάι', 190, 120, 4]];
  wb.transact(() => rows.forEach((row, r) => row.forEach((v, c) => wb.setInput(0, r, c, String(v))))); return wb;
}
test('γράφημα από περιοχή: σειρές, κατηγορίες, ονόματα', () => {
  const wb = book(); const b = fromRange(wb, 0, { r1: 0, c1: 0, r2: 5, c2: 2 }, 'colClustered');
  assert.deepEqual(b.series, [{ name: '=Δεδομένα!$B$1', cat: '=Δεδομένα!$A$2:$A$6', val: '=Δεδομένα!$B$2:$B$6' }, { name: '=Δεδομένα!$C$1', cat: '=Δεδομένα!$A$2:$A$6', val: '=Δεδομένα!$C$2:$C$6' }]);
  const d = resolve(wb, { type: 'colClustered', series: b.series, opts: {} });
  assert.deepEqual(d.cats, ['Ιαν', 'Φεβ', 'Μαρ', 'Απρ', 'Μάι']); assert.deepEqual(d.series[1].vals, [80, 95, 100, 110, 120]); assert.equal(d.series[0].name, 'Πωλήσεις');
  const rowsWise = fromRange(wb, 0, { r1: 0, c1: 0, r2: 2, c2: 3 }, 'colClustered'); // 2 γραμμές δεδομένων, 3 στήλες → σειρές ανά γραμμή
  assert.equal(rowsWise.series.length, 2); assert.equal(rowsWise.series[0].val, '=Δεδομένα!$B$2:$D$2');
});
test('πλήρης κύκλος όλων των τύπων και γραφημάτων σε κελιά', () => {
  const wb = book();
  wb.sheets[0].charts = CHART_TYPES.map(([t], i) => { const g = t === 'bubble' || t.startsWith('scatter') ? { r1: 0, c1: 1, r2: 5, c2: 3 } : { r1: 0, c1: 0, r2: 5, c2: 2 }; const b = fromRange(wb, 0, g, t); return { id: 'c' + i, type: t, anchor: { r: 8 + i, c: 1, dx: 3, dy: 2 }, w: 400, h: 260, series: b.series, opts: { legend: 'bottom' }, title: 'Τ' + i }; });
  wb.sheets[0].sparklines = [{ type: 'column', color: '#4472c4', negColor: '#d00000', items: [{ r: 1, c: 5, data: '=Δεδομένα!$B$2:$B$6' }] }];
  const back = readXLSX(writeXLSX(wb)).wb; const a = wb.sheets[0].charts; const b = back.sheets[0].charts;
  assert.equal(b.length, a.length);
  a.forEach((c, i) => { const d = b[i]; const st = (x) => (x.startsWith('stock') ? 'stock' : x); assert.equal(st(d.type), st(c.type)); assert.equal(d.title, c.title); assert.deepEqual(d.anchor, c.anchor); assert.ok(Math.abs(d.w - c.w) <= 1 && Math.abs(d.h - c.h) <= 1); const noCat = ['histogram', 'boxWhisker'].includes(c.type); assert.deepEqual(d.series.map((s) => [s.name, s.val, noCat ? null : s.cat ?? s.x]), c.series.map((s) => [s.name, s.val, noCat ? null : s.cat ?? s.x])); });
  assert.deepEqual(back.sheets[0].sparklines[0].items, wb.sheets[0].sparklines[0].items);
});
test('γραφήματα γραμμένα από το LibreOffice', () => {
  const { wb } = readXLSX(readFileSync(new URL('../fixtures/charts-libreoffice.xlsx', import.meta.url)));
  assert.deepEqual(wb.sheets[0].charts.map((c) => c.type), CHART_TYPES.slice(0, 19).map((t) => t[0]));
  const d = resolve(wb, wb.sheets[0].charts[0]); assert.deepEqual(d.series[0].vals, [120, 150, 170, 140, 190]);
  assert.equal(wb.sheets[0].sparklines.length, 2);
});
