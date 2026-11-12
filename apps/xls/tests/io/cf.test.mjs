// Μορφοποίηση υπό όρους σε .xlsx: πλήρης κύκλος και αρχείο γραμμένο από το LibreOffice.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { Workbook } from '../../src/engine/workbook.js';
import { writeXLSX, readXLSX } from '../../src/io/xlsx.js';
import { CFEngine } from '../../src/engine/cf.js';

const R = (r1, c1, r2, c2) => ({ r1, c1, r2, c2 });
const lower = (x) => JSON.parse(JSON.stringify(x).replace(/#[0-9A-F]{6}/g, (m) => m.toLowerCase()));
const norm = (rules) => rules.map((r) => Object.fromEntries(Object.entries(lower(r)).sort(([a], [b]) => (a < b ? -1 : 1))));

test('πλήρης κύκλος όλων των τύπων κανόνων', () => {
  const wb = new Workbook(); wb.addSheet('Φ');
  wb.transact(() => { for (let i = 0; i < 10; i++) { wb.setInput(0, i, 0, String((i * 37) % 100)); wb.setInput(0, i, 1, ['α', 'β', 'α', '', 'γ', 'δ', 'ε', 'ζ', 'η', 'θ'][i]); } });
  const red = { fill: { color: '#ffc7ce' }, font: { color: '#9c0006' } };
  wb.sheets[0].cf = [
    { type: 'cellIs', operator: 'greaterThan', formulas: ['50'], ranges: [R(0, 0, 9, 0)], style: red, stopIfTrue: true },
    { type: 'cellIs', operator: 'between', formulas: ['10', '$A$1+30'], ranges: [R(0, 0, 9, 0)], style: { font: { b: true }, numFmt: '0.0' } },
    { type: 'expression', formulas: ['$A1>MEDIAN($A$1:$A$10)'], ranges: [R(0, 0, 9, 1)], style: { border: { b: { style: 'thin', color: '#ff0000' } } } },
    { type: 'containsText', text: 'α', ranges: [R(0, 1, 9, 1)], style: { fill: { color: '#c6efce' } } },
    { type: 'beginsWith', text: 'β', ranges: [R(0, 1, 9, 1)], style: { fill: { color: '#c6efce' } } },
    { type: 'duplicateValues', ranges: [R(0, 1, 9, 1)], style: { font: { color: '#0000ff' } } },
    { type: 'top10', rank: 20, percent: true, bottom: true, ranges: [R(0, 0, 9, 0)], style: { font: { s: true } } },
    { type: 'aboveAverage', below: true, equalAverage: true, ranges: [R(0, 0, 9, 0)], style: red },
    { type: 'containsBlanks', ranges: [R(0, 1, 9, 1)], style: { fill: { color: '#dddddd' } } },
    { type: 'timePeriod', period: 'last7Days', ranges: [R(0, 2, 9, 2)], style: red },
    { type: 'colorScale', cfvo: [{ type: 'min' }, { type: 'percentile', val: '50' }, { type: 'max' }], colors: ['#f8696b', '#ffeb84', '#63be7b'], ranges: [R(0, 0, 9, 0)] },
    { type: 'dataBar', cfvo: [{ type: 'num', val: '0' }, { type: 'max' }], color: '#638ec6', ranges: [R(0, 0, 9, 0)] },
    { type: 'iconSet', iconSet: '5Rating', reverse: true, cfvo: [{ type: 'percent', val: '0' }, { type: 'percent', val: '20' }, { type: 'percent', val: '40' }, { type: 'percent', val: '60' }, { type: 'percent', val: '80' }], ranges: [R(0, 0, 9, 0)] },
    { type: 'iconSet', iconSet: '3Stars', cfvo: [{ type: 'percent', val: '0' }, { type: 'percent', val: '33' }, { type: 'percent', val: '67' }], ranges: [R(0, 0, 9, 0)] },
  ];
  const back = readXLSX(writeXLSX(wb)).wb;
  assert.deepEqual(norm(back.sheets[0].cf), norm(wb.sheets[0].cf));
});

test('αρχείο του LibreOffice: κανόνες και αποτελέσματα', () => {
  const { wb } = readXLSX(readFileSync(new URL('../fixtures/cf-libreoffice.xlsx', import.meta.url)));
  const cf = wb.sheets[0].cf;
  assert.equal(cf.length, 12);
  assert.deepEqual(cf.map((r) => r.type), ['cellIs', 'cellIs', 'top10', 'dataBar', 'expression', 'containsText', 'duplicateValues', 'expression', 'aboveAverage', 'colorScale', 'iconSet', 'timePeriod']);
  const e = new CFEngine(wb);
  // A: 0,37,74,11,48,85,22,59,96,33 · >50 κόκκινο, 10–30 έντονα
  assert.equal(e.at(0, 2, 0).style.fill.color, '#ffc7ce');
  assert.equal(e.at(0, 3, 0).style.font.b, true);
  assert.equal(e.at(0, 0, 0).style, undefined); // 0: κανένας κανόνας στυλ
  // B: «καφ» και διπλότυπα
  assert.equal(e.at(0, 2, 1).style.fill.color.toLowerCase(), '#c6efce');
  assert.equal(e.at(0, 1, 1).style.font.color.toLowerCase(), '#0000ff'); // Τσάι ×2
  // C: κλίμακα, εικονίδια
  assert.equal(e.at(0, 0, 2).scale, '#f8696b'); assert.equal(e.at(0, 9, 2).icon.idx, 2);
});
