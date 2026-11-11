// Διάταξη σελίδας: σελιδοποίηση, προσαρμογή σε σελίδες, αλλαγές σελίδας, κεφαλίδες/υποσέλιδα.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { paginate, pageSetup, pageSize, hfRuns, splitHF, joinHF } from '../../src/core/print.js';

const sizes = (w = 64, h = 20) => ({ colW: () => w, rowH: () => h });
const ps = (o = {}) => pageSetup({ props: { page: o } });
test('μέγεθος σελίδας και προσανατολισμός', () => {
  const a = pageSize(ps()); assert.ok(Math.abs(a.w - 793.7) < 0.1 && Math.abs(a.h - 1122.5) < 0.1);
  const l = pageSize(ps({ orientation: 'landscape', paper: 'Letter' })); assert.deepEqual([Math.round(l.w), Math.round(l.h)], [1056, 816]);
});
test('σελιδοποίηση: κάτω και μετά δεξιά, αλλαγές σελίδας, κρυφές γραμμές', () => {
  // A4 κατακόρυφο, κανονικά περιθώρια: πλάτος 793.7-134.4 = 659.3 → 10 στήλες των 64· ύψος 1122.5-144 = 978.5 → 48 γραμμές των 20
  const r = paginate(ps(), sizes(), { r1: 0, c1: 0, r2: 99, c2: 13 });
  assert.deepEqual(r.cols, [[0, 9], [10, 13]]); assert.deepEqual(r.rows, [[0, 47], [48, 95], [96, 99]]);
  assert.deepEqual(r.pages.slice(0, 4).map((p) => [p.r1, p.c1]), [[0, 0], [48, 0], [96, 0], [0, 10]]);
  const over = paginate(ps({ order: 'over' }), sizes(), { r1: 0, c1: 0, r2: 99, c2: 13 }); assert.deepEqual(over.pages.slice(0, 3).map((p) => [p.r1, p.c1]), [[0, 0], [0, 10], [48, 0]]);
  const brk = paginate(ps(), sizes(), { r1: 0, c1: 0, r2: 99, c2: 3 }, {}, { rows: new Set([10, 30]) }); assert.deepEqual(brk.rows, [[0, 9], [10, 29], [30, 77], [78, 99]]);
  const hid = paginate(ps(), { colW: () => 64, rowH: (r) => (r < 50 ? 0 : 20) }, { r1: 0, c1: 0, r2: 99, c2: 0 }); assert.deepEqual(hid.rows, [[0, 97], [98, 99]]);
});
test('τίτλοι: λιγότερος χώρος σε κάθε σελίδα', () => { const r = paginate(ps(), sizes(), { r1: 0, c1: 0, r2: 99, c2: 0 }, { rows: [0, 1] }); assert.deepEqual(r.rows[0], [0, 45]); });
test('κλίμακα και προσαρμογή σε σελίδες', () => {
  assert.equal(paginate(ps({ scale: 50 }), sizes(), { r1: 0, c1: 0, r2: 99, c2: 13 }).pages.length, 2);
  const f = paginate(ps({ fitW: 1, fitH: null }), sizes(), { r1: 0, c1: 0, r2: 149, c2: 13 }); assert.equal(f.cols.length, 1); assert.ok(f.scale < 0.74 && f.scale > 0.7, String(f.scale));
  const one = paginate(ps({ fitW: 1, fitH: 1 }), sizes(), { r1: 0, c1: 0, r2: 149, c2: 13 }); assert.equal(one.pages.length, 1);
  const small = paginate(ps({ fitW: 1, fitH: 1 }), sizes(), { r1: 0, c1: 0, r2: 5, c2: 2 }); assert.equal(small.scale, 1); // δεν μεγεθύνει
  // στην προσαρμογή αγνοούνται οι χειροκίνητες αλλαγές
  assert.equal(paginate(ps({ fitW: 1, fitH: 1 }), sizes(), { r1: 0, c1: 0, r2: 9, c2: 0 }, {}, { rows: new Set([5]) }).pages.length, 1);
});
test('κεφαλίδες/υποσέλιδα: τμήματα, πεδία, μορφή', () => {
  assert.deepEqual(splitHF('&LΑριστερά&CΣελίδα &P&RΔεξιά'), { l: 'Αριστερά', c: 'Σελίδα &P', r: 'Δεξιά' });
  assert.equal(joinHF({ l: 'Α', c: '', r: '&D' }), '&LΑ&R&D');
  const ctx = { page: 2, pages: 5, date: '1/1/2026', time: '10:00', file: 'Βιβλίο.xlsx', sheet: 'Φ1' };
  assert.equal(hfRuns('Σελίδα &P από &N — &A (&F) &&', ctx).map((r) => r.text).join(''), 'Σελίδα 2 από 5 — Φ1 (Βιβλίο.xlsx) &');
  const runs = hfRuns('&"Arial,Bold"&14Τίτλος&B κανονικά', ctx);
  assert.deepEqual(runs.map((r) => [r.text, r.font, !!r.b, r.size]), [['Τίτλος', 'Arial', true, 14], [' κανονικά', 'Arial', false, 14]]);
  assert.equal(hfRuns('&P+1', ctx)[0].text, '3');
});
