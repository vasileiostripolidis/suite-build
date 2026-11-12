// Φάση 11: Συμπλήρωση με Flash, πίνακες δεδομένων, σενάρια/διάρθρωση σε .xlsx, εξελικτική Επίλυση.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { learn } from '../../src/core/flashfill.js';
import { computeTables } from '../../src/core/datatable.js';
import { Workbook } from '../../src/engine/workbook.js';
import { writeXLSX, readXLSX } from '../../src/io/xlsx.js';
import { solveModel } from '../../src/engine/solver.js';

test('Flash: ονόματα, email, αρχικά, αριθμοί, κεφαλαία', () => {
  const t = (rows) => learn(rows)?.values;
  assert.deepEqual(t([{ src: ['Γιώργος Παπαδόπουλος'], out: 'Γιώργος' }, { src: ['Μαρία Νικολάου'], out: null }]), ['Γιώργος', 'Μαρία']);
  assert.deepEqual(t([{ src: ['Γιώργος Παπαδόπουλος'], out: 'Παπαδόπουλος, Γ.' }, { src: ['Μαρία Νικολάου'], out: null }]), ['Παπαδόπουλος, Γ.', 'Νικολάου, Μ.']);
  assert.deepEqual(t([{ src: ['john.smith@acme.com'], out: 'John Smith' }, { src: ['ann.lee@x.org'], out: null }]), ['John Smith', 'Ann Lee']);
  assert.deepEqual(t([{ src: ['Γιώργος', 'Παπαδόπουλος'], out: 'ΓΠ' }, { src: ['Μαρία', 'Νικολάου'], out: null }]), ['ΓΠ', 'ΜΝ']);
  assert.deepEqual(t([{ src: ['Τηλ: 2610 123456'], out: '2610123456' }, { src: ['Τηλ: 210 9876543'], out: null }]), ['2610123456', '2109876543']);
  assert.deepEqual(t([{ src: ['Αθήνα'], out: 'ΑΘΗΝΑ' }, { src: ['Πάτρα'], out: null }]), ['ΑΘΗΝΑ', 'ΠΑΤΡΑ']);
  // δύο παραδείγματα αποσαφηνίζουν: τελευταία λέξη (όχι δεύτερη)
  assert.deepEqual(t([{ src: ['Ελένη Κ. Ιωάννου'], out: 'Ιωάννου' }, { src: ['Νίκος Βλάχος'], out: 'Βλάχος' }, { src: ['Άννα Μ. Ρήγα'], out: null }]), ['Ιωάννου', 'Βλάχος', 'Ρήγα']);
  assert.equal(learn([{ src: ['abc'], out: 'xyz' }, { src: ['def'], out: 'qqq' }]), null);
});

function loanBook() {
  // B1 επιτόκιο, B2 έτη, B3 ποσό, B4 = PMT · πίνακας: A7:A9 επιτόκια, B6 = =B4 (1 είσοδος στήλης)
  const wb = new Workbook(); wb.addSheet('Φύλλο1'); const s = (r, c, v) => wb.setInput(0, r, c, v);
  s(0, 1, '0.05'); s(1, 1, '10'); s(2, 1, '100000'); s(3, 1, '=PMT(B1/12,B2*12,-B3)');
  s(5, 1, '=B4'); s(6, 0, '0.03'); s(7, 0, '0.04'); s(8, 0, '0.06');
  // πίνακας 2 εισόδων: D6 = =B4, E6:F6 έτη, D7:D8 επιτόκια
  s(5, 3, '=B4'); s(5, 4, '10'); s(5, 5, '20'); s(6, 3, '0.04'); s(7, 3, '0.06');
  wb.sheets[0].props.dataTables = [{ id: 't1', r1: 5, c1: 0, r2: 8, c2: 1, row: null, col: '$B$1' }, { id: 't2', r1: 5, c1: 3, r2: 7, c2: 5, row: '$B$2', col: '$B$1' }];
  return wb;
}
const pmt = (r, n, pv) => (pv * (r / 12)) / (1 - (1 + r / 12) ** (-n * 12));
test('Πίνακας δεδομένων: μίας και δύο εισόδων', () => {
  const wb = loanBook(); computeTables(wb, 0);
  assert.ok(Math.abs(wb.getValue(0, 6, 1) - pmt(0.03, 10, 100000)) < 1e-6);
  assert.ok(Math.abs(wb.getValue(0, 8, 1) - pmt(0.06, 10, 100000)) < 1e-6);
  assert.ok(Math.abs(wb.getValue(0, 7, 5) - pmt(0.06, 20, 100000)) < 1e-6);
  assert.equal(wb.getValue(0, 0, 1), 0.05, 'η είσοδος επανέρχεται'); assert.ok(Math.abs(wb.getValue(0, 3, 1) - pmt(0.05, 10, 100000)) < 1e-6);
  assert.equal(wb.getInput(0, 6, 1), '{=TABLE(,$B$1)}'); assert.equal(wb.getInput(0, 6, 4), '{=TABLE($B$2,$B$1)}');
  // αλλαγή ποσού → νέος υπολογισμός
  wb.setInput(0, 2, 1, '200000'); computeTables(wb, 0); assert.ok(Math.abs(wb.getValue(0, 6, 1) - pmt(0.03, 10, 200000)) < 1e-6);
});
test('xlsx: πίνακες δεδομένων, σενάρια, διάρθρωση', () => {
  const wb = loanBook(); computeTables(wb, 0); const sh = wb.sheets[0];
  sh.props.scenarios = [{ name: 'Αισιόδοξο', cells: '$B$1:$B$2', values: ['0.03', '15'], comment: 'σχόλιο', locked: true }];
  for (let r = 10; r <= 12; r++) sh.rows.set(r, { level: 1, hidden: true }); sh.rows.set(13, { collapsed: true }); sh.cols.set(7, { level: 2 }); sh.props.summaryBelow = false;
  const { wb: w2 } = readXLSX(writeXLSX(wb)); const s2 = w2.sheets[0];
  assert.equal(s2.props.dataTables.length, 2); const t2 = s2.props.dataTables.find((t) => t.row);
  assert.deepEqual({ r1: t2.r1, c1: t2.c1, r2: t2.r2, c2: t2.c2, row: t2.row, col: t2.col }, { r1: 5, c1: 3, r2: 7, c2: 5, row: '$B$2', col: '$B$1' });
  assert.ok(Math.abs(w2.getValue(0, 7, 5) - pmt(0.06, 20, 100000)) < 1e-6); assert.ok(s2.cell(7, 5).dt);
  assert.deepEqual(s2.props.scenarios[0], { name: 'Αισιόδοξο', cells: '$B$1,$B$2', values: ['0.03', '15'], comment: 'σχόλιο', user: '', locked: true, hidden: undefined });
  assert.equal(s2.rows.get(11).level, 1); assert.ok(s2.rows.get(11).hidden); assert.ok(s2.rows.get(13).collapsed); assert.equal(s2.cols.get(7).level, 2); assert.equal(s2.props.summaryBelow, false);
});
test('Εξελικτική μέθοδος: μη ομαλός στόχος με όρια', () => {
  // ελαχιστοποίηση |x−3| + |y+1| + (x>4 ? 10 : 0) με 0 ≤ x ≤ 10, −5 ≤ y ≤ 5
  const f = (x) => Math.abs(x[0] - 3) + Math.abs(x[1] + 1) + (x[0] > 4 ? 10 : 0);
  const res = solveModel({ n: 2, x0: [8, 4], sense: 'min', nonneg: false, method: 'evo', ints: [], bins: [], bounds: [{ j: 0, lo: 0, hi: 10 }, { j: 1, lo: -5, hi: 5 }], objective: f, constraints: [] });
  assert.equal(res.status, 'optimal'); assert.ok(f(res.x) < 0.01, 'τιμή ' + f(res.x));
  // με περιορισμό x + y ≥ 4 (λύση στο x=3, y=1 → 2)
  const r2 = solveModel({ n: 2, x0: [0, 0], sense: 'min', nonneg: false, method: 'evo', ints: [1], bins: [], bounds: [{ j: 0, lo: 0, hi: 10 }, { j: 1, lo: -5, hi: 5 }], objective: f, constraints: [{ op: '>=', lhs: (x) => [x[0] + x[1]], rhs: () => [4] }] });
  assert.equal(r2.status, 'optimal'); assert.ok(f(r2.x) < 2.05 && r2.x[0] + r2.x[1] >= 4 - 1e-6, JSON.stringify(r2.x)); assert.equal(r2.x[1], Math.round(r2.x[1]));
});
