// Φάση 12: νέοι τύποι γραφημάτων (chartex), μετοχές, γραμμές τάσης σε .xlsx.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { unzipSync, strFromU8 } from 'fflate';
import { Workbook } from '../../src/engine/workbook.js';
import { writeXLSX, readXLSX } from '../../src/io/xlsx.js';
import { fitTrend, quartiles, histogramBins } from '../../src/charts/extra.js';

test('γραμμές τάσης: γραμμική, εκθετική, πολυωνυμική, R²', () => {
  const lin = fitTrend([1, 2, 3, 4], [3, 5, 7, 9], { type: 'linear' }); assert.equal(lin.eq, 'y = 2x + 1'); assert.ok(Math.abs(lin.r2 - 1) < 1e-12);
  const ex = fitTrend([0, 1, 2, 3], [1, Math.E, Math.E ** 2, Math.E ** 3], { type: 'exp' }); assert.ok(Math.abs(ex.f(4) - Math.E ** 4) < 1e-6);
  const po = fitTrend([0, 1, 2, 3, 4], [1, 2, 5, 10, 17], { type: 'poly', order: 2 }); assert.ok(Math.abs(po.f(5) - 26) < 1e-6);
  assert.equal(fitTrend([1], [1], { type: 'linear' }), null);
});
test('στατιστικά: τετραμόρια (εξαιρετική μέθοδος) και κάδοι', () => {
  const q = quartiles([1, 2, 3, 4, 5, 6, 7, 8, 9, 100]); assert.equal(q.med, 5.5); assert.equal(q.q1, 2.75); assert.deepEqual(q.out, [100]);
  const b = histogramBins([1, 2, 3, 4, 5, 6], { bins: 3 }); assert.deepEqual(b.map((x) => x.n), [2, 2, 2]);
});
test('xlsx: καταρράκτης, πλαίσιο-απολήξεις, ιστόγραμμα, Pareto, χάρτης δέντρου, χωνί (chartex)· μετοχές και γραμμή τάσης', () => {
  const wb = new Workbook(); const sh = wb.addSheet('Φύλλο1');
  const rows = [['Μήνας', 'Α', 'Β', 'Γ', 'Δ'], ['Ιαν', 10, 12, 8, 11], ['Φεβ', -3, 15, 9, 14], ['Μαρ', 5, 14, 10, 12], ['Σύνολο', 12, 13, 7, 10]];
  rows.forEach((r, i) => r.forEach((v, j) => wb.setInput(0, i, j, String(v))));
  const ser = (c) => ({ name: `=Φύλλο1!$${'ABCDE'[c]}$1`, cat: '=Φύλλο1!$A$2:$A$5', val: `=Φύλλο1!$${'ABCDE'[c]}$2:$${'ABCDE'[c]}$5` });
  const at = (r) => ({ anchor: { r, c: 6, dx: 0, dy: 0 }, w: 300, h: 200 });
  const types = ['waterfall', 'boxWhisker', 'histogram', 'pareto', 'treemap', 'funnel'];
  types.forEach((t, i) => sh.charts.push({ id: 'c' + i, type: t, series: t === 'boxWhisker' ? [ser(2), ser(3)] : [ser(1)], opts: { legend: 'none' }, ...at(i * 12) }));
  sh.charts.push({ id: 'st', type: 'stockOHLC', series: [ser(1), ser(2), ser(3), ser(4)], opts: {}, ...at(80) });
  sh.charts.push({ id: 'tl', type: 'lineMarkers', series: [{ ...ser(2), trend: { type: 'poly', order: 3, showEq: true, showR2: true } }], opts: {}, ...at(95) });
  const bytes = writeXLSX(wb); const files = unzipSync(bytes);
  const ct = strFromU8(files['[Content_Types].xml']); assert.match(ct, /chartEx1\.xml" ContentType="application\/vnd\.ms-office\.chartex\+xml"/);
  assert.match(strFromU8(files['xl/charts/chartEx1.xml']), /layoutId="waterfall"/); assert.match(strFromU8(files['xl/charts/chartEx1.xml']), /<cx:subtotals><cx:idx val="3"\/>/);
  assert.match(strFromU8(files['xl/charts/chart7.xml']), /<c:stockChart>/); assert.match(strFromU8(files['xl/charts/chart8.xml']), /<c:trendlineType val="poly"\/><c:order val="3"\/>/);
  const { wb: w2, warnings } = readXLSX(bytes);
  const got = w2.sheets[0].charts.map((c) => c.type); assert.deepEqual(got, [...types, 'stockOHLC', 'lineMarkers'], [...warnings].join(' | '));
  assert.equal(w2.sheets[0].charts[1].series.length, 2); assert.deepEqual(w2.sheets[0].charts[0].opts.totals, [3]);
  assert.deepEqual(w2.sheets[0].charts[7].series[0].trend, { type: 'poly', order: 3, showEq: true, showR2: true });
});
test('xlsx: συγκεντρωτικό με υπολογιζόμενο πεδίο, φίλτρο χρονολογίου, συγκεντρωτικό γράφημα, χρονολόγιο', async () => {
  const { computePivot } = await import('../../src/core/pivot.js');
  const { pivotChartData } = await import('../../src/charts/model.js');
  const wb = new Workbook(); wb.addSheet('Δεδομένα'); const pvSh = wb.addSheet('Σύνοψη');
  const rows = [['Ημερομηνία', 'Περιοχή', 'Ποσό', 'Κόστος'], [45301, 'Α', 100, 60], [45333, 'Β', 80, 30], [45342, 'Α', 50, 10], [45356, 'Β', 40, 20]];
  rows.forEach((r, i) => r.forEach((v, j) => wb.setInput(0, i, j, String(v))));
  const fmt = wb.styles.push({ numFmt: 'd/m/yyyy' }) - 1; for (let r = 1; r < rows.length; r++) wb.sheets[0].cell(r, 0).s = fmt;
  const pv = { id: 'p1', name: 'ΣΠ1', source: "='Δεδομένα'!$A$1:$D$5", at: { r: 2, c: 0 }, rows: ['Περιοχή'], cols: [], values: [{ field: 'Ποσό', fn: 'sum' }, { field: 'Κέρδος', fn: 'sum' }], calcFields: [{ name: 'Κέρδος', formula: "='Ποσό'-Κόστος" }], dateFilters: { Ημερομηνία: { from: 45323, to: 45351 } } };
  pvSh.pivots.push(pv);
  const res = computePivot(wb, pv); const grand = res.cells.find((r) => r?.[0]?.v === 'Γενικό σύνολο'); assert.deepEqual(grand.slice(1).map((c) => c.v), [130, 90], 'μόνο Φεβρουάριος');
  pvSh.charts.push({ id: 'c1', type: 'colClustered', pivot: 'p1', series: [], anchor: { r: 2, c: 5 }, w: 300, h: 200, opts: {} });
  pvSh.slicers.push({ id: 't1', kind: 'timeline', pivot: 'p1', field: 'Ημερομηνία', level: 'months', anchor: { r: 12, c: 0 }, w: 400, h: 120 });
  assert.deepEqual(pivotChartData(wb, pvSh.charts[0]).series.map((s) => s.vals), [[50, 80], [40, 50]]);
  const { wb: w2 } = readXLSX(writeXLSX(wb)); const p2 = w2.sheets[1].pivots[0];
  assert.deepEqual(p2.calcFields, [{ name: 'Κέρδος', formula: "='Ποσό'-Κόστος" }]); assert.deepEqual(p2.dateFilters, { Ημερομηνία: { from: 45323, to: 45351 } });
  assert.equal(w2.sheets[1].charts[0].pivot, p2.id); assert.equal(w2.sheets[1].slicers[0].kind, 'timeline'); assert.equal(w2.sheets[1].slicers[0].pivot, p2.id);
});
