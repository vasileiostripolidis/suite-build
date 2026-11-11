// Φάση 14: Power Query (απλοποιημένο) και μοντέλο δεδομένων (Power Pivot).
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '../../src/engine/workbook.js';
import { runQuery, initialSteps, applyStep, compileColumnExpr } from '../../src/core/query.js';
import { modelSource, parseMeasure, evalMeasure, detectRelationships, checkRelationship } from '../../src/core/model.js';
import { computePivot } from '../../src/core/pivot.js';

const CSV = 'Ημερομηνία;Πελάτης;Είδος;Ποσό\n2026-01-05;Αλφα;Καφές;10,5\n2026-01-06;Βήτα;Τσάι;4\n2026-02-01;Αλφα;Καφές;7\n2026-02-03; γάμμα ;Χυμός;\n2026-02-03; γάμμα ;Χυμός;\n';
test('Power Query: CSV, αρχικά βήματα, φίλτρο, ταξινόμηση, στήλες, ομαδοποίηση', () => {
  const wb = new Workbook(); wb.addSheet('Α');
  const q = { name: 'Πωλήσεις', source: { kind: 'csv', name: 'p.csv', text: CSV } };
  q.steps = initialSteps(wb, q.source);
  assert.deepEqual(q.steps.map((s) => s.op), ['promote', 'type']);
  let t = runQuery(wb, q); assert.deepEqual(t.cols, ['Ημερομηνία', 'Πελάτης', 'Είδος', 'Ποσό']); assert.equal(t.rows.length, 5); assert.equal(t.rows[0][3], 10.5); assert.equal(typeof t.rows[0][0], 'number');
  q.steps.push({ op: 'distinct' }, { op: 'trim', col: 'Πελάτης' }, { op: 'proper', col: 'Πελάτης' }, { op: 'replace', col: 'Ποσό', find: null, with: '0' }, { op: 'filter', col: 'Ποσό', cmp: 'gt', value: 5 }, { op: 'sort', col: 'Ποσό', desc: true }, { op: 'add', name: 'ΦΠΑ', formula: 'ROUND([Ποσό]*0.24, 2)' }, { op: 'rename', col: 'Είδος', to: 'Προϊόν' });
  t = runQuery(wb, q);
  assert.deepEqual(t.cols, ['Ημερομηνία', 'Πελάτης', 'Προϊόν', 'Ποσό', 'ΦΠΑ']); assert.deepEqual(t.rows.map((r) => [r[1], r[3], r[4]]), [['Αλφα', 10.5, 2.52], ['Αλφα', 7, 1.68]]);
  const g = applyStep(runQuery(wb, q, {}, 6), { op: 'group', keys: ['Πελάτης'], aggs: [{ fn: 'sum', col: 'Ποσό', name: 'Σύνολο' }, { fn: 'count', name: 'Γραμμές' }] }, wb);
  assert.deepEqual(g.rows, [['Αλφα', 17.5, 2], ['Βήτα', 4, 1], ['Γάμμα', 0, 1]]);
  const u = applyStep({ cols: ['Χ', 'Ιαν', 'Φεβ'], rows: [['α', 1, 2], ['β', null, 3]] }, { op: 'unpivot', cols: ['Ιαν', 'Φεβ'] }, wb);
  assert.deepEqual(u.rows, [['α', 'Ιαν', 1], ['α', 'Φεβ', 2], ['β', 'Φεβ', 3]]);
  const sp = applyStep({ cols: ['Όνομα'], rows: [['Γιώργος Παπας'], ['Μαρία']] }, { op: 'split', col: 'Όνομα', delim: ' ' }, wb);
  assert.deepEqual(sp, { cols: ['Όνομα.1', 'Όνομα.2'], rows: [['Γιώργος', 'Παπας'], ['Μαρία', null]] });
  assert.throws(() => compileColumnExpr('[Άγνωστη]+1', ['Α']), /Δεν βρέθηκε/);
});
test('Power Query: συγχώνευση και προσάρτηση ερωτημάτων, προέλευση από πίνακα', () => {
  const wb = new Workbook(); wb.addSheet('Α'); [['Κωδ', 'Όνομα'], ['1', 'Καφές'], ['2', 'Τσάι']].forEach((r, i) => r.forEach((v, j) => wb.setInput(0, i, j, v)));
  wb.tables.push({ name: 'Είδη', sheet: 0, r1: 0, c1: 0, r2: 2, c2: 1, header: true, columns: ['Κωδ', 'Όνομα'] });
  wb.queries = [{ name: 'Είδη', source: { kind: 'table', name: 'Είδη' }, steps: [] }, { name: 'Κινήσεις', source: { kind: 'csv', text: 'Κωδ,Ποσ\n1,5\n2,3\n3,1\n' }, steps: [{ op: 'promote' }] }];
  const j = runQuery(wb, { name: 'Χ', source: { kind: 'query', name: 'Κινήσεις' }, steps: [{ op: 'join', with: 'Είδη', col: 'Κωδ', otherCol: 'Κωδ', take: ['Όνομα'] }] });
  assert.deepEqual(j.cols, ['Κωδ', 'Ποσ', 'Είδη.Όνομα']); assert.deepEqual(j.rows.map((r) => r[2]), ['Καφές', 'Τσάι', null]);
  const a = runQuery(wb, { name: 'Y', source: { kind: 'query', name: 'Είδη' }, steps: [{ op: 'append', with: 'Κινήσεις' }] });
  assert.deepEqual(a.cols, ['Κωδ', 'Όνομα', 'Ποσ']); assert.equal(a.rows.length, 5);
});
test('Μοντέλο δεδομένων: σχέσεις, επίπεδη προβολή, μέτρα DAX, συγκεντρωτικός από μοντέλο', () => {
  const wb = new Workbook(); wb.addSheet('Πωλήσεις'); wb.addSheet('Πελάτες');
  [['Πελάτης', 'Ποσό', 'Τεμ'], ['Π1', '100', '2'], ['Π2', '50', '1'], ['Π1', '30', '3'], ['Π3', '20', '1']].forEach((r, i) => r.forEach((v, j) => wb.setInput(0, i, j, v)));
  [['Πελάτης', 'Πόλη'], ['Π1', 'Αθήνα'], ['Π2', 'Πάτρα'], ['Π3', 'Αθήνα']].forEach((r, i) => r.forEach((v, j) => wb.setInput(1, i, j, v)));
  wb.tables.push({ name: 'Πωλήσεις', sheet: 0, r1: 0, c1: 0, r2: 4, c2: 2, header: true, columns: [] }, { name: 'Πελάτες', sheet: 1, r1: 0, c1: 0, r2: 3, c2: 1, header: true, columns: [] });
  wb.model = { tables: ['Πωλήσεις', 'Πελάτες'], rels: [], measures: [] };
  const det = detectRelationships(wb); assert.deepEqual(det, [{ from: { table: 'Πωλήσεις', col: 'Πελάτης' }, to: { table: 'Πελάτες', col: 'Πελάτης' } }]);
  assert.match(checkRelationship(wb, { from: { table: 'Πελάτες', col: 'Πελάτης' }, to: { table: 'Πωλήσεις', col: 'Πελάτης' } }), /διπλότυπες/);
  wb.model.rels = det;
  wb.model.measures = [{ name: 'Έσοδα', table: 'Πωλήσεις', formula: 'SUM(Πωλήσεις[Ποσό])' }, { name: 'Ανά τεμάχιο', table: 'Πωλήσεις', formula: 'DIVIDE([Έσοδα], SUM(Πωλήσεις[Τεμ]))' }, { name: 'Πελάτες με αγορές', table: 'Πωλήσεις', formula: 'DISTINCTCOUNT(Πωλήσεις[Πελάτης])' }];
  const src = modelSource(wb, 'Πωλήσεις'); assert.deepEqual(src.fields, ['Πωλήσεις[Πελάτης]', 'Πωλήσεις[Ποσό]', 'Πωλήσεις[Τεμ]', 'Πελάτες[Πελάτης]', 'Πελάτες[Πόλη]']); assert.equal(src.recs[1][4], 'Πάτρα');
  assert.equal(evalMeasure(parseMeasure('Έσοδα := SUM(Πωλήσεις[Ποσό]) * 2'), src.recs, { fields: src.fields, measures: new Map() }), 400);
  assert.throws(() => parseMeasure('SUMX(Πωλήσεις[Ποσό])'), /Άγνωστη συνάρτηση/);
  const pv = { id: 'm', name: 'Μ', source: '=ΜΟΝΤΕΛΟ:Πωλήσεις', at: { r: 0, c: 0 }, rows: ['Πελάτες[Πόλη]'], cols: [], values: [{ field: 'Έσοδα', name: 'Έσοδα' }, { field: 'Ανά τεμάχιο', name: 'Ανά τεμάχιο' }, { field: 'Πελάτες με αγορές', name: 'Πελάτες με αγορές' }], filters: [], opts: { layout: 'tabular' } };
  const res = computePivot(wb, pv); assert.ok(!res.error, res.error);
  const grid = res.cells.map((r) => (r || []).map((c) => c?.v)); const row = (lbl) => grid.find((r) => r[0] === lbl);
  assert.deepEqual(row('Αθήνα').slice(1, 4), [150, 25, 2]); assert.deepEqual(row('Πάτρα').slice(1, 4), [50, 50, 1]);
  assert.deepEqual(grid.find((r) => /Γενικό/.test(r[0] || '')).slice(1, 4), [200, 200 / 7, 3]);
});

import { writeXLSX, readXLSX } from '../../src/io/xlsx.js';
import { Doc } from '../../src/core/doc.js';
import { writePivot } from '../../src/core/pivot.js';
import { workbookToJSON, workbookFromJSON } from '../../src/core/serialize.js';
import { unzipSync, strFromU8 } from 'fflate';

test('Ερωτήματα, μοντέλο και συγκεντρωτικός από μοντέλο: διατήρηση σε .xlsx και στο JSON', () => {
  const wb = new Workbook(); wb.addSheet('Πωλήσεις'); wb.addSheet('Αναφορά');
  [['Πελάτης', 'Ποσό'], ['Π1', '100'], ['Π2', '50']].forEach((r, i) => r.forEach((v, j) => wb.setInput(0, i, j, v)));
  wb.tables.push({ name: 'Πωλήσεις', sheet: 0, r1: 0, c1: 0, r2: 2, c2: 1, header: true, columns: ['Πελάτης', 'Ποσό'] });
  wb.queries = [{ id: 'q1', name: 'Q', source: { kind: 'csv', name: 'a.csv', text: 'a,b\n1,"x]]>y"\n' }, steps: [{ op: 'promote' }], load: null }];
  wb.model = { tables: ['Πωλήσεις'], rels: [], measures: [{ name: 'Σύνολο', table: 'Πωλήσεις', formula: 'SUM(Πωλήσεις[Ποσό])' }] };
  const pv = { id: 'm', name: 'ΜΠ', source: '=ΜΟΝΤΕΛΟ:Πωλήσεις', at: { r: 0, c: 0 }, rows: ['Πωλήσεις[Πελάτης]'], cols: [], values: [{ field: 'Σύνολο', name: 'Σύνολο' }], filters: [], opts: {} };
  const doc = new Doc(wb); wb.sheets[1].pivots = [pv]; doc.change('x', () => writePivot(doc, wb, 1, pv, computePivot(wb, pv)));
  const bytes = writeXLSX(wb); const z = unzipSync(bytes);
  assert.ok(z['customXml/item1.xml'] && z['customXml/itemProps1.xml']); assert.ok(!Object.keys(z).some((k) => /pivotTable/.test(k)), 'ο συγκεντρωτικός μοντέλου δεν γράφεται ως pivotTable');
  assert.match(strFromU8(z['xl/_rels/workbook.xml.rels']), /relationships\/customXml" Target="\.\.\/customXml\/item1\.xml"/);
  const { wb: w2 } = readXLSX(bytes);
  assert.equal(w2.queries[0].source.text, 'a,b\n1,"x]]>y"\n'); assert.equal(w2.model.measures[0].name, 'Σύνολο');
  assert.equal(w2.sheets[1].pivots[0].source, '=ΜΟΝΤΕΛΟ:Πωλήσεις');
  const vals = []; for (let r = 0; r < 6; r++) vals.push([w2.getValue(1, r, 0), w2.getValue(1, r, 1)]);
  assert.ok(vals.some(([a, b]) => a === 'Π1' && b === 100) && vals.some(([a, b]) => /Γενικό/.test(a || '') && b === 150), JSON.stringify(vals));
  const w3 = workbookFromJSON(JSON.parse(JSON.stringify(workbookToJSON(w2)))); assert.equal(w3.queries.length, 1); assert.equal(w3.model.tables[0], 'Πωλήσεις');
});
