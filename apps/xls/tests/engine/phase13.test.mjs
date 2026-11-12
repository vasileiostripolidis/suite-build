// Φάση 13: παρακολούθηση αλλαγών, πρότυπα, θέματα, .xls εγγραφή, slicers/ods.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '../../src/engine/workbook.js';
import { Doc } from '../../src/core/doc.js';
import { recordEntry, undoEntry, redoEntry, pending, resolve, historyRows } from '../../src/core/track.js';
import { writeXLSX, readXLSX } from '../../src/io/xlsx.js';
import { colName } from '../../src/engine/address.js';

function tracked() {
  const wb = new Workbook(); wb.addSheet('Φύλλο1'); const doc = new Doc(wb);
  const hook = (d, e, k) => { if (d !== doc) return; if (k === 'push') recordEntry(wb, e, 'Βασίλης', '2026-11-11T10:00:00Z'); else if (k === 'undo') undoEntry(wb, e); else redoEntry(wb, e); };
  Doc.hooks.push(hook); return { wb, doc, done: () => Doc.hooks.splice(Doc.hooks.indexOf(hook), 1) };
}

test('Παρακολούθηση: καταγραφή, ομαδοποίηση ανά κελί, αναίρεση/επανάληψη, μόνο τιμές', () => {
  const { wb, doc, done } = tracked();
  doc.change('x', () => doc.input(0, 0, 0, '5')); // πριν την ενεργοποίηση: δεν καταγράφεται
  wb.props.track = { on: true, revs: [] };
  doc.change('a', () => doc.input(0, 0, 0, '7'));
  doc.change('b', () => doc.input(0, 0, 0, '9'));
  doc.change('c', () => doc.input(0, 1, 1, '=A1*2'));
  doc.change('st', () => doc.styleCell(0, 2, 2, 1)); // μόνο μορφή
  assert.equal(wb.props.track.revs.length, 3);
  const p = pending(wb); assert.equal(p.length, 2);
  assert.deepEqual([p[0].old.v, p[0].now.v, p[0].n], [5, 9, 2]);
  assert.equal(p[1].now.f, 'A1*2'); assert.equal(p[1].old, null);
  doc.undo(); doc.undo(); assert.equal(pending(wb).length, 1); doc.redo(); doc.redo(); assert.equal(pending(wb).length, 2);
  resolve(wb, p[0].ids, 'accept'); assert.equal(pending(wb).length, 1);
  const h = historyRows(wb, colName); assert.equal(h.length, 4); assert.equal(h[1][6], 'A1'); assert.equal(h[1][9], 'Αποδοχή'); assert.equal(h[3][7], '=A1*2');
  done();
});

test("Παρακολούθηση: διατηρείται στο .xlsx", () => {
  const { wb, doc, done } = tracked(); wb.props.track = { on: true, revs: [] };
  doc.change('a', () => doc.input(0, 3, 0, 'γεια')); done();
  const { wb: wb2 } = readXLSX(writeXLSX(wb));
  assert.equal(wb2.props.track.on, true); assert.equal(pending(wb2)[0].now.v, 'γεια'); assert.equal(pending(wb2)[0].user, 'Βασίλης');
});

import { writeXLS, xlsLosses } from '../../src/io/xlswrite.js';
import { readXLS } from '../../src/io/xls.js';
import { safeParse } from '../../src/engine/workbook.js';
import { intern } from '../../src/core/styles.js';

test('.xls (BIFF8): τιμές, τύποι (και πρόσθετα/_xlfn), 3Δ αναφορές, ονόματα, στυλ, συγχωνεύσεις', () => {
  const wb = new Workbook(); wb.addSheet('Δεδομένα'); wb.addSheet('Σύνολα');
  const s = intern(wb, { font: { b: true, color: '#1d6b41' }, fill: { color: '#e2efda' }, numFmt: '#,##0.00 €', border: { b: { style: 'thin', color: '#ff0000' } }, align: { h: 'center' } });
  for (let i = 1; i <= 5; i++) { wb.setInput(0, i, 0, 'Είδος ' + i); wb.setInput(0, i, 1, String(i * 10.5)); }
  wb.setCell(0, 0, 1, { v: 'Ποσό', f: null, s });
  const F = ['=SUM(B2:B6)', '=IF(B7>50,"μεγάλο","μικρό")', '=IFERROR(1/0,"x")', '=EDATE(DATE(2026,1,31),1)', '=VLOOKUP("Είδος 3",A2:B6,2,FALSE)', '=SUM(OFFSET(B2,0,0,3,1))', '=-B2%+2^3&"!"'];
  F.forEach((f, i) => wb.setInput(0, 6 + i, 1, f));
  wb.names.set('rate', { name: 'Rate', formula: 'Δεδομένα!$B$2', ast: safeParse('Δεδομένα!$B$2'), sheet: null });
  ['=Δεδομένα!B7*2', '=SUM({1,2;3,4})', '=COUNTIFS(Δεδομένα!B2:B6,">20")', '=Rate*2', '=SUM(Δεδομένα!B:B)'].forEach((f, i) => wb.setInput(1, i, 0, f));
  const sh = wb.sheets[0]; sh.merges.push({ r1: 14, c1: 0, r2: 14, c2: 2 }); sh.props.freeze = { r: 1, c: 0 }; sh.cols.set(0, { w: 150 }); sh.rows.set(3, { h: 40, level: 1 });
  wb.recalcAll();
  const bytes = writeXLS(wb); assert.deepEqual(bytes.warnings, []);
  const { wb: w2, warnings } = readXLS(bytes); assert.deepEqual(warnings, []);
  const v = (si, r, c) => w2.getValue(si, r, c); const f = (si, r, c) => w2.sheets[si].cell(r, c)?.f;
  assert.deepEqual(F.map((x, i) => '=' + f(0, 6 + i, 1)), F);
  assert.deepEqual([v(0, 6, 1), v(0, 7, 1), v(0, 8, 1), v(0, 10, 1), v(0, 11, 1), v(0, 12, 1)], [157.5, 'μεγάλο', 'x', 31.5, 63, '7.895!']);
  assert.deepEqual([v(1, 0, 0), v(1, 1, 0), v(1, 2, 0), v(1, 3, 0)], [315, 10, 4, 21]);
  assert.equal(f(1, 3, 0), 'Rate*2'); assert.equal(f(1, 4, 0), 'SUM(Δεδομένα!B:B)');
  const st = w2.styles[w2.sheets[0].cell(0, 1).s];
  assert.deepEqual([st.font.b, st.font.color, st.fill.color, st.numFmt, st.align.h, st.border.b.color], [true, '#1D6B41', '#E2EFDA', '#,##0.00 €', 'center', '#FF0000']);
  assert.deepEqual(w2.sheets[0].merges, [{ r1: 14, r2: 14, c1: 0, c2: 2 }]); assert.deepEqual(w2.sheets[0].props.freeze, { r: 1, c: 0 });
  assert.equal(w2.sheets[0].cols.get(0).w, 150); assert.equal(w2.sheets[0].rows.get(3).h, 40);
});

test('.xls: έλεγχος συμβατότητας και όρια', () => {
  const wb = new Workbook(); wb.addSheet('Α'); wb.setInput(0, 70000, 0, 'μακριά'); wb.setInput(0, 0, 300, 'δεξιά'); wb.setInput(0, 0, 0, '=SEQUENCE(3)'); wb.recalcAll();
  wb.sheets[0].cf.push({ type: 'cellIs', ranges: [] });
  const L = xlsLosses(wb); assert.ok(L.some((x) => /65\.536/.test(x))); assert.ok(L.some((x) => /υπό όρους/.test(x))); assert.ok(L.some((x) => /χύσιμο/.test(x)));
  const out = writeXLS(wb); const { wb: w2 } = readXLS(out);
  assert.equal(w2.getValue(0, 2, 0), 3); assert.equal(w2.sheets[0].cells.size, 3);
});

import { THEMES, applyTheme, themeOf, themePalette, tint } from '../../src/core/themes.js';
import { DEFAULT_FONT } from '../../src/core/styles.js';

test('Θέματα: αλλαγή χρωμάτων/γραμματοσειρών, παλέτα, διατήρηση στο .xlsx', () => {
  const wb = new Workbook(); wb.addSheet('Α');
  const s1 = intern(wb, { fill: { color: '#4472c4' }, font: { color: '#ffffff', b: true } });
  const s2 = intern(wb, { fill: { color: '#d9e2f3' } }); // απόχρωση της έμφασης 1
  const s3 = intern(wb, { fill: { color: '#123456' }, font: { name: 'Calibri' } }); // όχι χρώμα θέματος
  wb.setCell(0, 0, 0, { v: 1, f: null, s: s1 }); wb.setCell(0, 1, 0, { v: 2, f: null, s: s2 }); wb.setCell(0, 2, 0, { v: 3, f: null, s: s3 });
  const sea = THEMES.find((t) => t.id === 'sea'); applyTheme(wb, sea);
  assert.equal(themeOf(wb).id, 'sea'); assert.equal(wb.styles[s1].fill.color, '#0f6fa8'); assert.equal(wb.styles[s2].fill.color, themePalette(sea)[14]);
  assert.equal(wb.styles[s3].fill.color, '#123456'); assert.equal(wb.styles[s3].font.name, 'Calibri'); assert.equal(DEFAULT_FONT.name, 'Calibri');
  assert.equal(themePalette(THEMES[0]).length, 50); assert.equal(tint('#000000', 0.5), '#808080');
  const { wb: w2 } = readXLSX(writeXLSX(wb)); assert.equal(themeOf(w2).id, 'sea'); assert.equal(w2.styles[w2.sheets[0].cell(0, 0).s].fill.color.toLowerCase(), '#0f6fa8');
  applyTheme(wb, THEMES.find((t) => t.id === 'olive'), { colors: false }); assert.equal(themeOf(wb).minor, 'Verdana'); assert.equal(themeOf(wb).colors[4], sea.colors[4]); assert.equal(DEFAULT_FONT.name, 'Verdana');
  const { wb: w3 } = readXLSX(writeXLSX(wb)); assert.equal(themeOf(w3).minor, 'Verdana'); assert.equal(themeOf(w3).id, 'custom');
  applyTheme(wb, THEMES[0]); assert.equal(wb.props.theme, undefined); assert.equal(DEFAULT_FONT.name, 'Calibri');
});

import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';
import { computePivot, writePivot } from '../../src/core/pivot.js';

test('Αναλυτές συμβατοί με το Excel: μέρη slicerCache/slicer, ονόματα, επεκτάσεις, ανάγνωση χωρίς XLS.slicers', () => {
  const D = [['Περιοχή', 'Προϊόν', 'Ποσό'], ['Βορράς', 'Καφές', 100], ['Βορράς', 'Τσάι', 50], ['Νότος', 'Καφές', 70], ['Νότος', 'Χυμός', 30]];
  const wb = new Workbook(); wb.addSheet('Δεδομένα'); wb.addSheet('Αναφορά'); D.forEach((row, r) => row.forEach((v, c) => wb.setInput(0, r, c, String(v))));
  wb.tables.push({ name: 'Πωλήσεις', sheet: 0, r1: 0, c1: 0, r2: 4, c2: 2, header: true, totals: false, columns: D[0], style: 'TableStyleMedium2', rowStripes: true, filter: true, filterCols: { 1: { values: ['Καφές'] } } });
  const doc = new Doc(wb); const pv = { id: 'p', name: 'ΣΠ1', source: "='Δεδομένα'!$A$1:$C$5", at: { r: 2, c: 0 }, rows: ['Περιοχή'], cols: [], values: [{ field: 'Ποσό' }], filters: [], hidden: { Προϊόν: ['Τσάι'] }, opts: {} };
  wb.sheets[1].pivots = [pv]; doc.change('x', () => writePivot(doc, wb, 1, pv, computePivot(wb, pv)));
  wb.sheets[0].slicers = [{ id: 't1', kind: 'table', table: 'Πωλήσεις', field: 'Προϊόν', anchor: { r: 1, c: 5, dx: 0, dy: 0 }, w: 180, h: 200, cols: 1 }];
  wb.sheets[1].slicers = [{ id: 's1', kind: 'pivot', pivot: 'p', field: 'Προϊόν', caption: 'Είδος', anchor: { r: 1, c: 5, dx: 0, dy: 0 }, w: 180, h: 200, cols: 2 }];
  const bytes = writeXLSX(wb); const z = unzipSync(bytes); const T = (p) => strFromU8(z[p]);
  assert.ok(z['xl/slicerCaches/slicerCache1.xml'] && z['xl/slicerCaches/slicerCache2.xml'] && z['xl/slicers/slicer1.xml'] && z['xl/slicers/slicer2.xml']);
  const wbx = T('xl/workbook.xml'); assert.match(wbx, /<definedName name="Slicer_Προϊόν">#N\/A<\/definedName>/); assert.match(wbx, /x14:slicerCaches/); assert.match(wbx, /x15:slicerCaches/);
  const pc = [T('xl/slicerCaches/slicerCache1.xml'), T('xl/slicerCaches/slicerCache2.xml')].join('');
  assert.match(pc, /tableSlicerCache tableId="1" column="2"/); assert.match(pc, /<tabular pivotCacheId="1"><items count="3"><i x="0" s="1"\/><i x="1"\/><i x="2" s="1"\/>/);
  assert.match(T('xl/pivotCache/pivotCacheDefinition1.xml'), /x14:pivotCacheDefinition pivotCacheId="1"/);
  assert.match(T('xl/worksheets/sheet2.xml'), /x14:slicerList><x14:slicer r:id="rIdSlc\d"/); assert.match(T('xl/drawings/drawing2.xml'), /sle:slicer [^>]*name="Είδος"/);
  assert.match(T('[Content_Types].xml'), /application\/vnd\.ms-excel\.slicerCache\+xml/);
  // σαν αρχείο του Excel: χωρίς την ιδιότητα XLS.slicers
  delete z['docProps/custom.xml']; const z2 = zipSync(z); const { wb: w2 } = readXLSX(z2);
  const a = w2.sheets[0].slicers; const b = w2.sheets[1].slicers;
  assert.equal(a.length, 1); assert.deepEqual([a[0].kind, a[0].table, a[0].field, a[0].anchor.c], ['table', 'Πωλήσεις', 'Προϊόν', 5]);
  assert.equal(b.length, 1); assert.deepEqual([b[0].kind, b[0].field, b[0].caption, b[0].cols, b[0].pivot === w2.sheets[1].pivots[0].id], ['pivot', 'Προϊόν', 'Είδος', 2, true]);
  void strToU8;
});

import { writeODS, readODS } from '../../src/io/ods.js';

test('.ods: γραφήματα (ενσωματωμένα αντικείμενα) και συγκεντρωτικοί πίνακες (data pilot)', () => {
  const D = [['Περιοχή', 'Προϊόν', 'Ποσό'], ['Βορράς', 'Καφές', 100], ['Βορράς', 'Τσάι', 50], ['Νότος', 'Καφές', 70], ['Νότος', 'Χυμός', 30]];
  const wb = new Workbook(); wb.addSheet('Δεδομένα'); wb.addSheet('Αναφορά 1'); D.forEach((row, r) => row.forEach((v, c) => wb.setInput(0, r, c, String(v))));
  const doc = new Doc(wb); const pv = { id: 'p', name: 'ΣΠ1', source: "='Δεδομένα'!$A$1:$C$5", at: { r: 2, c: 0 }, rows: ['Περιοχή'], cols: ['Προϊόν'], values: [{ field: 'Ποσό', fn: 'max' }], filters: [], hidden: { Προϊόν: ['Τσάι'] }, opts: {} };
  wb.sheets[1].pivots = [pv]; doc.change('x', () => writePivot(doc, wb, 1, pv, computePivot(wb, pv)));
  wb.sheets[0].charts = [{ id: 'c1', type: 'barStacked', title: 'Πωλήσεις', series: [{ name: "='Δεδομένα'!$C$1", val: "='Δεδομένα'!$C$2:$C$5", cat: "='Δεδομένα'!$B$2:$B$5", color: '#ff0000' }], anchor: { r: 1, c: 5, dx: 0, dy: 0 }, w: 400, h: 250 },
    { id: 'c2', type: 'pie', series: [{ name: '', val: "='Δεδομένα'!$C$2:$C$5", cat: "='Δεδομένα'!$A$2:$A$5" }], anchor: { r: 15, c: 1, dx: 0, dy: 0 }, w: 300, h: 250 }];
  wb.recalcAll();
  const { wb: w2, warnings } = readODS(writeODS(wb)); assert.deepEqual(warnings, []);
  const [a, b] = w2.sheets[0].charts;
  assert.deepEqual([a.type, a.title, a.series[0].val, a.series[0].cat, a.series[0].color, a.anchor.r, a.anchor.c, a.w], ['barStacked', 'Πωλήσεις', '=Δεδομένα!$C$2:$C$5', '=Δεδομένα!$B$2:$B$5', '#ff0000', 1, 5, 400]);
  assert.deepEqual([b.type, b.series[0].cat, b.series[0].name], ['pie', '=Δεδομένα!$A$2:$A$5', '']);
  const p = w2.sheets[1].pivots[0];
  assert.deepEqual([p.name, p.rows, p.cols, p.values, p.hidden, p.at], ['ΣΠ1', ['Περιοχή'], ['Προϊόν'], [{ field: 'Ποσό', fn: 'max' }], { Προϊόν: ['Τσάι'] }, { r: 2, c: 0 }]);
  assert.ok(p.out);
});
