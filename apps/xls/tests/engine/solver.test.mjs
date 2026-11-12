// Αναζήτηση στόχου και Επίλυση.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { goalSeek, simplex, milp, solveModel } from '../../src/engine/solver.js';

const near = (a, b, t = 1e-6) => assert.ok(Math.abs(a - b) <= t, `${a} ≉ ${b}`);
test('αναζήτηση στόχου', () => {
  near(goalSeek((x) => x * x, 1, 2).x, Math.SQRT2, 1e-3);
  near(goalSeek((x) => 1000 * (1 + x) ** 5, 0.01, 1500).x, 1.5 ** 0.2 - 1, 1e-6);
  const pmt = (r) => (10000 * r) / (1 - (1 + r) ** -60); near(goalSeek(pmt, 0.01, 200).x, 0.00618341, 1e-6);
});
test('simplex: κλασικό πρόβλημα παραγωγής', () => {
  // max 3x + 5y, x ≤ 4, 2y ≤ 12, 3x + 2y ≤ 18 → (2, 6), 36
  const r = simplex([3, 5], [{ a: [1, 0], op: '<=', b: 4 }, { a: [0, 2], op: '<=', b: 12 }, { a: [3, 2], op: '<=', b: 18 }]);
  assert.equal(r.status, 'optimal'); near(r.x[0], 2); near(r.x[1], 6); near(r.value, 36);
});
test('simplex: ισότητες, ≥, μη εφικτό, απεριόριστο', () => {
  const r = simplex([-1, -1], [{ a: [1, 1], op: '>=', b: 2 }, { a: [1, -1], op: '=', b: 1 }]); // min x+y
  assert.equal(r.status, 'optimal'); near(r.x[0], 1.5); near(r.x[1], 0.5);
  assert.equal(simplex([1], [{ a: [1], op: '<=', b: 1 }, { a: [1], op: '>=', b: 2 }]).status, 'infeasible');
  assert.equal(simplex([1, 1], [{ a: [1, -1], op: '<=', b: 1 }]).status, 'unbounded');
});
test('ακέραιος προγραμματισμός', () => {
  // max 5x + 4y, 6x + 4y ≤ 24, x + 2y ≤ 6, ακέραιοι → (4,0)=20 ή (3,1)=19 … βέλτιστο 20
  const r = milp([5, 4], [{ a: [6, 4], op: '<=', b: 24 }, { a: [1, 2], op: '<=', b: 6 }], [0, 1]);
  assert.equal(r.status, 'optimal'); near(r.value, 20);
});
test('μοντέλο φύλλου: γραμμικό (με συναρτήσεις) και μη γραμμικό', () => {
  const lin = solveModel({ n: 2, x0: [0, 0], objective: ([x, y]) => 3 * x + 5 * y, sense: 'max', nonneg: true, constraints: [{ lhs: ([x]) => [x], op: '<=', rhs: () => [4] }, { lhs: ([, y]) => [2 * y], op: '<=', rhs: () => [12] }, { lhs: ([x, y]) => [3 * x + 2 * y], op: '<=', rhs: () => [18] }] });
  assert.equal(lin.status, 'optimal'); assert.equal(lin.linear, true); near(lin.x[0], 2); near(lin.x[1], 6);
  // ελάχιστο (x-3)² + (y+1)² με x + y ≥ 4 → (4.5? ) λύση: προβολή του (3,-1) στο x+y=4 → (4,0)
  const nl = solveModel({ n: 2, x0: [0, 0], objective: ([x, y]) => (x - 3) ** 2 + (y + 1) ** 2, sense: 'min', nonneg: false, constraints: [{ lhs: ([x, y]) => [x + y], op: '>=', rhs: () => [4] }] });
  assert.equal(nl.status, 'optimal'); assert.equal(nl.linear, false); near(nl.x[0], 4, 1e-3); near(nl.x[1], 0, 1e-3);
  // τιμή στόχου
  const tv = solveModel({ n: 1, x0: [1], objective: ([x]) => x * x * x, sense: 'value', target: 27, constraints: [] });
  near(tv.x[0], 3, 1e-3);
});
