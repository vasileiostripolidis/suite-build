// Μορφοποίηση υπό όρους: αξιολόγηση κανόνων.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '../../src/engine/workbook.js';
import { CFEngine, inPeriod, mix } from '../../src/engine/cf.js';
import { dateSerial } from '../../src/engine/values.js';

function book(vals) { const wb = new Workbook(); wb.addSheet('Φ'); wb.transact(() => vals.forEach((v, i) => wb.setInput(0, i, 0, String(v)))); return wb; }
const R = (r1, c1, r2, c2) => ({ r1, c1, r2, c2 });
const hit = (e, r) => !!e.at(0, r, 0)?.style;

test('cellIs: μεγαλύτερο, μεταξύ, ίσο με κείμενο', () => {
  const wb = book([5, 15, 25, 'α', '']); const e = new CFEngine(wb);
  wb.sheets[0].cf = [{ type: 'cellIs', operator: 'greaterThan', formulas: ['10'], ranges: [R(0, 0, 4, 0)], style: { fill: { color: '#ff0000' } } }];
  assert.deepEqual([0, 1, 2].map((r) => hit(e, r)), [false, true, true]);
  e.invalidate(); wb.sheets[0].cf = [{ type: 'cellIs', operator: 'between', formulas: ['20', '10'], ranges: [R(0, 0, 4, 0)], style: { font: { b: true } } }];
  assert.deepEqual([0, 1, 2].map((r) => hit(e, r)), [false, true, false]);
  e.invalidate(); wb.sheets[0].cf = [{ type: 'cellIs', operator: 'equal', formulas: ['"Α"'], ranges: [R(0, 0, 4, 0)], style: { font: { b: true } } }];
  assert.equal(hit(e, 3), true); // χωρίς διάκριση πεζών/κεφαλαίων
  e.invalidate(); wb.sheets[0].cf = [{ type: 'cellIs', operator: 'lessThan', formulas: ['1'], ranges: [R(0, 0, 9, 0)], style: { font: { b: true } } }];
  assert.equal(hit(e, 8), true); // κενό κελί = 0 (όπως στο Excel)
});

test('τύπος με σχετικές και απόλυτες αναφορές', () => {
  const wb = new Workbook(); wb.addSheet('Φ');
  wb.transact(() => { [[1, 'x'], [2, 'y'], [3, 'x']].forEach(([a, b], i) => { wb.setInput(0, i, 0, String(a)); wb.setInput(0, i, 1, b); }); wb.setInput(0, 0, 3, 'x'); });
  const e = new CFEngine(wb);
  wb.sheets[0].cf = [{ type: 'expression', formulas: ['$B1=$D$1'], ranges: [R(0, 0, 2, 1)], style: { fill: { color: '#ffff00' } } }];
  assert.deepEqual([0, 1, 2].map((r) => !!e.at(0, r, 0)?.style), [true, false, true]);
  assert.equal(!!e.at(0, 2, 1)?.style, true);
});

test('κείμενο, κενά, σφάλματα, διπλότυπα', () => {
  const wb = book(['Καφές', 'καφές', 'Τσάι', '=1/0', 'Νερό']); const e = new CFEngine(wb); const all = [R(0, 0, 5, 0)];
  wb.sheets[0].cf = [{ type: 'containsText', text: 'ΚΑΦ', ranges: all, style: { font: { b: true } } }];
  assert.deepEqual([0, 1, 2].map((r) => hit(e, r)), [true, true, false]);
  e.invalidate(); wb.sheets[0].cf = [{ type: 'duplicateValues', ranges: all, style: { font: { b: true } } }];
  assert.deepEqual([0, 1, 2, 3, 5].map((r) => hit(e, r)), [true, true, false, false, false]);
  e.invalidate(); wb.sheets[0].cf = [{ type: 'uniqueValues', ranges: all, style: { font: { b: true } } }];
  assert.deepEqual([0, 2, 4].map((r) => hit(e, r)), [false, true, true]);
  e.invalidate(); wb.sheets[0].cf = [{ type: 'containsErrors', ranges: all, style: { font: { b: true } } }, { type: 'containsBlanks', ranges: all, style: { fill: { color: '#eee' } } }];
  assert.equal(hit(e, 3), true); assert.equal(e.at(0, 5, 0).style.fill.color, '#eee');
});

test('10 πρώτα, 10% τελευταία, πάνω από τον μέσο όρο', () => {
  const wb = book(Array.from({ length: 20 }, (_, i) => i + 1)); const e = new CFEngine(wb); const all = [R(0, 0, 19, 0)];
  wb.sheets[0].cf = [{ type: 'top10', rank: 3, ranges: all, style: { font: { b: true } } }];
  assert.deepEqual([16, 17, 18, 19].map((r) => hit(e, r)), [false, true, true, true]);
  e.invalidate(); wb.sheets[0].cf = [{ type: 'top10', rank: 10, percent: true, bottom: true, ranges: all, style: { font: { b: true } } }];
  assert.deepEqual([0, 1, 2].map((r) => hit(e, r)), [true, true, false]);
  e.invalidate(); wb.sheets[0].cf = [{ type: 'aboveAverage', ranges: all, style: { font: { b: true } } }];
  assert.deepEqual([9, 10].map((r) => hit(e, r)), [false, true]); // μέσος όρος 10.5
});

test('προτεραιότητα και «διακοπή αν ισχύει»', () => {
  const wb = book([50]); const e = new CFEngine(wb); const all = [R(0, 0, 0, 0)];
  wb.sheets[0].cf = [{ type: 'cellIs', operator: 'greaterThan', formulas: ['10'], ranges: all, style: { fill: { color: '#f00' } } }, { type: 'cellIs', operator: 'greaterThan', formulas: ['1'], ranges: all, style: { fill: { color: '#0f0' }, font: { b: true } } }];
  assert.deepEqual(e.at(0, 0, 0).style, { fill: { color: '#f00' }, font: { b: true } });
  e.invalidate(); wb.sheets[0].cf[0].stopIfTrue = true;
  assert.deepEqual(e.at(0, 0, 0).style, { fill: { color: '#f00' } });
});

test('κλίμακα χρωμάτων, γραμμές δεδομένων, εικονίδια', () => {
  const wb = book([0, 50, 100]); const e = new CFEngine(wb); const all = [R(0, 0, 2, 0)];
  wb.sheets[0].cf = [{ type: 'colorScale', cfvo: [{ type: 'min' }, { type: 'max' }], colors: ['#ff0000', '#00ff00'], ranges: all }];
  assert.equal(e.at(0, 0, 0).scale, '#ff0000'); assert.equal(e.at(0, 1, 0).scale, mix('#ff0000', '#00ff00', 0.5)); assert.equal(e.at(0, 2, 0).scale, '#00ff00');
  e.invalidate(); wb.sheets[0].cf = [{ type: 'dataBar', cfvo: [{ type: 'min' }, { type: 'max' }], color: '#638ec6', ranges: all }];
  assert.equal(e.at(0, 1, 0).bar.frac, 0.5);
  e.invalidate(); wb.sheets[0].cf = [{ type: 'iconSet', iconSet: '3Arrows', cfvo: [{ type: 'percent', val: 0 }, { type: 'percent', val: 33 }, { type: 'percent', val: 67 }], ranges: all }];
  assert.deepEqual([0, 1, 2].map((r) => e.at(0, r, 0).icon.idx), [0, 1, 2]);
});

test('χρονικές περίοδοι', () => {
  const today = dateSerial(2026, 11, 11); // Τετάρτη
  assert.ok(inPeriod(today - 1, 'yesterday', today));
  assert.ok(inPeriod(dateSerial(2026, 11, 8), 'thisWeek', today)); // Κυριακή
  assert.ok(!inPeriod(dateSerial(2026, 11, 15), 'thisWeek', today));
  assert.ok(inPeriod(dateSerial(2026, 10, 31), 'lastMonth', today));
  assert.ok(inPeriod(today - 6, 'last7Days', today) && !inPeriod(today - 7, 'last7Days', today));
});
