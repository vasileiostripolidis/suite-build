// ODS: μετατροπή σύνταξης τύπων και πλήρης κύκλος εγγραφής/ανάγνωσης.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { odfToExcel, excelToOdf, readODS, writeODS } from '../../src/io/ods.js';
import { sample } from './xlsx.test.mjs';

test('σύνταξη τύπων ODF ↔ Excel', () => {
  assert.equal(odfToExcel('of:=SUM([.A1:.B2];[.C3])'), 'SUM(A1:B2,C3)');
  assert.equal(odfToExcel("of:=['Data 2'.A1]*2"), "'Data 2'!A1*2");
  assert.equal(odfToExcel('of:=SUM({1;2|3;4})'), 'SUM({1,2;3,4})');
  assert.equal(odfToExcel('of:=COM.MICROSOFT.TEXTJOIN(",";1;[.A1:.A3])'), 'TEXTJOIN(",",1,A1:A3)');
  for (const f of ['SUM(A1:B2,C3)', "'Data 2'!A1*2", 'IF(A1>2,"α;β",{1,2;3,4})', 'Πωλήσεις!$D$5+1']) assert.equal(odfToExcel(excelToOdf(f)), f);
});

test('πλήρης κύκλος writeODS → readODS', () => {
  const wb = sample(); wb.recalcAll();
  const { wb: w2 } = readODS(writeODS(wb));
  assert.deepEqual(w2.sheets.map((s) => s.name), wb.sheets.map((s) => s.name));
  assert.equal(w2.sheets[1].hidden, true);
  for (const [k, c] of wb.sheets[0].cells) {
    const r = Math.floor(k / 16384); const col = k % 16384; const a = wb.getValue(0, r, col); const b = w2.getValue(0, r, col);
    if (c.f && /XLOOKUP|SEQUENCE|LET|FILTER/.test(c.f)) continue;
    assert.deepEqual(b && b.code ? b.code : b, a && a.code ? a.code : a, `${r},${col} ${c.f || ''}`);
  }
  assert.deepEqual(w2.sheets[0].merges, wb.sheets[0].merges);
  const st = w2.styles[w2.sheets[0].cells.get(0).s]; assert.equal(st.font.b, true); assert.equal(st.fill.color, '#FFFF00');
  assert.ok([...w2.names.values()].some((n) => n.name === 'Σύνολο'));
});
