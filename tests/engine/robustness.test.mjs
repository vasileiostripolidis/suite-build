import { test } from 'node:test';
import assert from 'node:assert/strict';
import { book } from './helpers.mjs';
import { format } from '../../src/engine/numfmt.js';

test('καμία συνάρτηση δεν «σκάει» με εσωτερικό σφάλμα', () => {
  const wb = book({ A1: 1, A2: 'κείμενο', A3: true, A4: '#N/A', B1: 2.5, B2: -3, B3: 0, B4: 44000 });
  const names = [...new Set([...wb.functions.values()].map((d) => d.name))];
  const argsets = [[], ['1'], ['"a"'], ['A1:B4'], ['{1,2;3,4}'], ['1', '2'], ['A1:A4', '1'], ['-1', '0', '1'], ['B1:B4', 'B1:B4', '1', '1'], ['NA()'], ['1', '2', '3', '4', '5', '6', '7'], ['""', '""']];
  const bad = []; const warn = console.warn; console.warn = (...a) => bad.push(a.map(String).join(' '));
  try {
    for (const n of names) for (const as of argsets) {
      const f = `=${n}(${as.join(',')})`; const before = bad.length;
      try { wb.setInput(0, 20, 20, f); wb.getValue(0, 20, 20); } catch (e) { bad.push(`${f}: ${e.message}`); }
      if (bad.length > before) bad[bad.length - 1] = `${f}: ${bad[bad.length - 1]}`;
    }
  } finally { console.warn = warn; }
  assert.deepEqual(bad, [], bad.slice(0, 10).join('\n'));
  assert.ok(names.length >= 400, `μόνο ${names.length} συναρτήσεις`);
});
test('μορφές εμφάνισης (ελληνικά)', () => {
  assert.equal(format(44000, 'dddd d mmmm yyyy', { locale: 'el' }).text, 'Πέμπτη 18 Ιουνίου 2020');
  assert.equal(format(44000, 'mmmm', { locale: 'el' }).text, 'Ιούνιος'); assert.equal(format(-5, '[Red]0;[Blue]-0').text, '-5');
  assert.equal(format(1234.5, '#,##0.00', { locale: 'el' }).text, '1.234,50');
  assert.equal(format(-5, '[Red]0;[Blue]-0').color, '#0000FF');
  assert.equal(format(1e15, 'General').text, '1E+15');
  assert.equal(format(123456789012, 'General').text, '1.23457E+11');
  assert.equal(format(0.1 + 0.2, 'General').text, '0.3');
});
