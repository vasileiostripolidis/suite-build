// Συγκεντρωτικοί πίνακες και αναλυτές σε .xlsx: εγγραφή/ανάγνωση και δομή των μερών.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { unzipSync, strFromU8 } from 'fflate';
import { Workbook } from '../../src/engine/workbook.js';
import { Doc } from '../../src/core/doc.js';
import { computePivot, writePivot } from '../../src/core/pivot.js';
import { writeXLSX, readXLSX } from '../../src/io/xlsx.js';

const D = [['Περιοχή', 'Προϊόν', 'Έτος', 'Ποσό', 'Ημ/νία'], ['Βορράς', 'Καφές', 2024, 100, '2024-01-15'], ['Βορράς', 'Τσάι', 2024, 50, '2024-02-10'], ['Νότος', 'Καφές', 2024, 70, '2024-03-01'], ['Νότος', 'Καφές', 2025, 30, '2025-01-20'], ['Βορράς', 'Καφές', 2025, 20, '2025-02-11'], ['Νότος', 'Τσάι', 2025, 80, '2025-05-05']];
function book() {
  const wb = new Workbook(); wb.addSheet('Δεδομένα'); wb.addSheet('Αναφορά'); D.forEach((row, r) => row.forEach((v, c) => wb.setInput(0, r, c, String(v))));
  const doc = new Doc(wb);
  const pvs = [
    { id: 'a', name: 'ΣΠ1', source: "='Δεδομένα'!$A$1:$E$7", at: { r: 2, c: 0 }, rows: ['Περιοχή', 'Προϊόν'], cols: ['Έτος'], values: [{ field: 'Ποσό' }], filters: [], hidden: { Προϊόν: ['Τσάι'] }, sort: { Περιοχή: 'desc' }, opts: { subtotals: false } },
    { id: 'b', name: 'ΣΠ2', source: "='Δεδομένα'!$A$1:$E$7", at: { r: 2, c: 8 }, rows: ['Ημ/νία'], cols: [], values: [{ field: 'Ποσό', fn: 'average', numFmt: '#,##0.00' }, { field: 'Ποσό', show: 'pctGrand' }, { field: 'Ποσό', show: 'rank', name: 'Θέση' }], filters: [{ field: 'Περιοχή', values: ['Νότος'] }], groups: { 'Ημ/νία': { by: 'months' } }, opts: { layout: 'tabular', style: 'medium9', grandCols: false } },
  ];
  wb.sheets[1].pivots = pvs; for (const pv of pvs) doc.change('x', () => writePivot(doc, wb, 1, pv, computePivot(wb, pv)));
  wb.sheets[1].slicers = [{ id: 's1', kind: 'pivot', pivot: 'a', field: 'Προϊόν', anchor: { r: 1, c: 5, dx: 0, dy: 0 }, w: 180, h: 200, cols: 1 }];
  return wb;
}
test('μέρη .xlsx: cache με εγγραφές, ορισμός πίνακα, σχέσεις, τύποι περιεχομένου', () => {
  const files = unzipSync(writeXLSX(book())); const s = (p) => strFromU8(files[p]);
  assert.ok(files['xl/pivotTables/pivotTable1.xml'] && files['xl/pivotTables/pivotTable2.xml']);
  const cd = s('xl/pivotCache/pivotCacheDefinition1.xml');
  assert.match(cd, /refreshOnLoad="1"/); assert.match(cd, /<worksheetSource ref="A1:E7" sheet="Δεδομένα"\/>/); assert.match(cd, /recordCount="6"/);
  assert.match(s('xl/pivotCache/pivotCacheRecords1.xml'), /<r><x v="0"\/><x v="0"\/><x v="0"\/><n v="100"\/>/);
  const pt = s('xl/pivotTables/pivotTable1.xml');
  assert.match(pt, /<location ref="A3:D9" firstHeaderRow="1" firstDataRow="2" firstDataCol="1"\/>/);
  assert.match(pt, /<pivotField axis="axisRow" showAll="0" defaultSubtotal="0" sortType="descending"><items count="2">/);
  assert.match(pt, /<item h="1" x="1"\/>/); assert.match(pt, /<rowFields count="2"><field x="0"\/><field x="1"\/><\/rowFields><colFields count="1"><field x="2"\/><\/colFields>/);
  const pt2 = s('xl/pivotTables/pivotTable2.xml');
  assert.match(pt2, /<pageFields count="1"><pageField fld="0" item="1" hier="-1"\/><\/pageFields>/);
  assert.match(pt2, /subtotal="average"/); assert.match(pt2, /showDataAs="percentOfTotal"/); assert.match(pt2, /pivotShowAs="rankDescending"/); assert.match(pt2, /colGrandTotals="0"/); assert.match(pt2, /PivotStyleMedium9/);
  assert.match(pt2, /<colFields count="1"><field x="-2"\/><\/colFields>/);
  assert.match(s('xl/pivotCache/pivotCacheDefinition2.xml'), /<fieldGroup base="4"><rangePr autoStart="1" autoEnd="1" groupBy="months"/);
  assert.match(s('xl/workbook.xml'), /<pivotCaches><pivotCache cacheId="1" r:id="rIdP1"\/><pivotCache cacheId="2" r:id="rIdP2"\/><\/pivotCaches><extLst><ext uri="{BBE1A952-AA13-448e-AADC-164F8A28A991}"/);
  assert.match(s('xl/worksheets/_rels/sheet2.xml.rels'), /relationships\/pivotTable" Target="..\/pivotTables\/pivotTable1.xml"/);
  assert.match(s('[Content_Types].xml'), /pivotCacheRecords\+xml/); assert.match(s('docProps/custom.xml'), /XLS.slicers/);
});
test('ανάγνωση: ίδιος ορισμός, ίδιες τιμές, αναλυτές', () => {
  const wb = book(); const { wb: w2, warnings } = readXLSX(writeXLSX(wb));
  assert.deepEqual(warnings, []);
  const [a, b] = w2.sheets[1].pivots;
  assert.deepEqual([a.name, a.rows, a.cols, a.hidden, a.sort, a.opts.subtotals], ['ΣΠ1', ['Περιοχή', 'Προϊόν'], ['Έτος'], { Προϊόν: ['Τσάι'] }, { Περιοχή: 'desc' }, false]);
  assert.deepEqual(b.values, [{ field: 'Ποσό', fn: 'average', numFmt: '#,##0.00' }, { field: 'Ποσό', show: 'pctGrand' }, { field: 'Ποσό', show: 'rank', name: 'Θέση' }]);
  assert.deepEqual(b.filters, [{ field: 'Περιοχή', values: ['Νότος'] }]); assert.deepEqual(b.groups, { 'Ημ/νία': { by: 'months' } });
  assert.deepEqual([b.opts.layout, b.opts.style, b.opts.grandCols], ['tabular', 'medium9', false]);
  for (let r = 0; r < 12; r++) for (let c = 0; c < 12; c++) assert.equal(w2.getValue(1, r, c), wb.getValue(1, r, c), `κελί ${r},${c}`);
  assert.equal(w2.sheets[1].slicers.length, 1); assert.equal(w2.sheets[1].slicers[0].pivot, a.id);
});
