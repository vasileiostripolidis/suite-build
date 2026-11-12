// Ανάγνωση .xls (BIFF8). Τα αρχεία δοκιμής γράφτηκαν από LibreOffice 24.2 και xlwt (δύο ανεξάρτητα προγράμματα).
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { readXLS, readCFB } from '../../src/io/xls.js';
const fx = (n) => readFileSync(new URL('../fixtures/' + n, import.meta.url));
const val = (wb, si, r, c) => { const v = wb.getValue(si, r, c); return v && v.code ? v.code : v; };
const cell = (wb, si, r, c) => wb.sheets[si].cells.get(r * 16384 + c);

test('μη έγκυρο αρχείο δίνει κατανοητό σφάλμα', () => {
  assert.throws(() => readCFB(new Uint8Array(600)), /Excel 97/);
});

test('LibreOffice: τύποι, στυλ, συγχωνεύσεις, κρυφά, ονόματα', () => {
  const { wb } = readXLS(fx('sample.xls'));
  assert.deepEqual(wb.sheets.map((s) => s.name), ['Πωλήσεις', 'Data 2']);
  assert.equal(wb.sheets[1].hidden, true);
  assert.equal(cell(wb, 0, 1, 3).f, 'B2*C2'); assert.equal(val(wb, 0, 4, 3), 77.75);
  assert.equal(cell(wb, 0, 9, 3).f, "'Data 2'!A1*2"); assert.equal(val(wb, 1, 0, 1), 77.75);
  assert.equal(cell(wb, 0, 3, 4).f, 'NORM.S.DIST(1,TRUE)'); // _xlfn. αφαιρείται
  assert.equal(cell(wb, 0, 8, 3).f, 'TEXTJOIN(", ",TRUE,A2:A4)'); assert.equal(val(wb, 0, 8, 3), 'Καφές, Τσάι, Νερό');
  assert.equal(val(wb, 0, 1, 4), 'πολλές\nγραμμές'); assert.equal(val(wb, 0, 0, 4), '0123');
  const h = wb.styles[cell(wb, 0, 0, 0).s];
  assert.equal(h.font.b, true); assert.equal(h.font.size, 14); assert.equal(h.font.color, '#FF0000'); assert.equal(h.fill.color, '#FFFF00');
  assert.equal(h.align.h, 'center'); assert.equal(h.border.b.style, 'medium');
  assert.equal(wb.styles[cell(wb, 0, 5, 2).s].numFmt, 'm/d/yyyy'); // το LibreOffice (αγγλικές ρυθμίσεις) τη γράφει ως προσαρμοσμένη μορφή 168
  assert.deepEqual(wb.sheets[0].merges, [{ r1: 11, r2: 11, c1: 0, c2: 3 }]);
  assert.equal(wb.sheets[0].cols.get(0).w, 120); assert.equal(wb.sheets[0].cols.get(4).hidden, true);
  assert.equal(wb.sheets[0].rows.get(9).hidden, true); assert.equal(wb.sheets[0].props.tabColor, '#70AD47');
  const names = [...wb.names.values()].map((n) => n.name + '=' + n.formula).sort();
  assert.deepEqual(names, ['Σύνολο=Πωλήσεις!$D$5', "Τοπικό='Data 2'!$A$1"]);
});

test('LibreOffice: 50 τύποι δίνουν τα ίδια αποτελέσματα με τη μηχανή', () => {
  const exp = JSON.parse(fx('formulas.expected.json'));
  const { wb } = readXLS(fx('formulas.xls'));
  // το LibreOffice 24.2 δεν έχει XLOOKUP/FILTER/UNIQUE/SORT/SEQUENCE/LET· τα γράφει ως σφάλμα
  const unsupported = /^(XLOOKUP|FILTER|UNIQUE|SORT|SEQUENCE|LET)\(/;
  let n = 0;
  exp.forEach(([f, v], i) => {
    if (unsupported.test(f)) return; n++;
    const got = val(wb, 0, i, 1); assert.ok(cell(wb, 0, i, 1).f, f);
    if (typeof v === 'number') assert.ok(Math.abs(v - got) < 1e-9, `${f}: ${v} ≠ ${got}`); else assert.equal(got, v, f);
  });
  assert.equal(n, 50);
});

test('κοινόχρηστοι τύποι (SHRFMLA) με σχετικές και απόλυτες αναφορές', () => {
  const exp = JSON.parse(fx('shared.expected.json'));
  const { wb } = readXLS(fx('shared.xls'));
  assert.equal(cell(wb, 0, 30, 1).f, 'A31*2+$A$1+SUM(A$1:A31)');
  exp.forEach(([b, c], r) => { assert.equal(val(wb, 0, r, 1), b); assert.equal(val(wb, 0, r, 2), c); });
});

test('xlwt: RK/MULRK, ημερομηνίες, 3Δ αναφορές, σταθεροποίηση', () => {
  const { wb, warnings } = readXLS(fx('xlwt.xls'));
  assert.deepEqual(warnings, []);
  assert.deepEqual(wb.sheets[0].props.freeze, { r: 1, c: 1 });
  assert.equal(val(wb, 0, 201, 1), 30150); assert.equal(val(wb, 0, 203, 1), 7.5);
  assert.equal(cell(wb, 0, 204, 1).f, 'Άλλο!A1+1'); assert.equal(val(wb, 0, 204, 1), 42);
  assert.equal(val(wb, 0, 207, 1), 46); assert.equal(val(wb, 0, 208, 1), 134);
  assert.equal(val(wb, 0, 210, 1), 'ναι'); assert.equal(val(wb, 0, 212, 1), 'Είδος 2');
  assert.equal(val(wb, 0, 220, 1), true); assert.equal(val(wb, 0, 221, 1), 123456789); assert.equal(val(wb, 0, 222, 1), -0.25);
  assert.equal(val(wb, 0, 1, 2), 45293); assert.equal(wb.styles[cell(wb, 0, 1, 2).s].numFmt, 'dd/mm/yyyy');
  assert.equal(wb.sheets[0].cols.get(0).w, 140); assert.equal(wb.sheets[0].rows.get(0).h, 40);
  assert.deepEqual(wb.sheets[0].merges, [{ r1: 223, r2: 224, c1: 0, c2: 2 }]);
});
