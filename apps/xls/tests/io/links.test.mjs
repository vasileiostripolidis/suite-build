// Σύνδεσμοι σε κελιά: αποθήκευση και ανάγνωση .xlsx (εξωτερικοί με σχέση, εσωτερικοί με location).
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { unzipSync, strFromU8 } from 'fflate';
import { Workbook } from '../../src/engine/workbook.js';
import { writeXLSX, readXLSX } from '../../src/io/xlsx.js';

test('σύνδεσμοι: διατηρούνται στο .xlsx', () => {
  const wb = new Workbook(); wb.addSheet('Φύλλο1'); wb.addSheet('Σύνοψη');
  wb.setInput(0, 0, 0, 'Ιστοσελίδα'); wb.setInput(0, 1, 0, 'Email'); wb.setInput(0, 2, 0, 'Σύνοψη');
  wb.sheets[0].props.links = [{ r: 0, c: 0, target: 'https://example.com/a?b=1&c=2' }, { r: 1, c: 0, target: 'mailto:info@example.com' }, { r: 2, c: 0, target: "#'Σύνοψη'!B3" }];
  const bytes = writeXLSX(wb);
  const files = unzipSync(bytes);
  const sx = strFromU8(files['xl/worksheets/sheet1.xml']); const rels = strFromU8(files['xl/worksheets/_rels/sheet1.xml.rels']);
  assert.match(sx, /<hyperlinks>.*<hyperlink ref="A1" r:id="rIdHl1"\/>.*<hyperlink ref="A3" location="'Σύνοψη'!B3"\/>/);
  assert.match(rels, /TargetMode="External"/); assert.match(rels, /https:\/\/example\.com\/a\?b=1&amp;c=2/);
  // σειρά στοιχείων: hyperlinks πριν από pageMargins (όπως ορίζει το σχήμα)
  assert.ok(sx.indexOf('<hyperlinks>') < sx.indexOf('<pageMargins'));
  const back = readXLSX(bytes).wb.sheets[0].props.links;
  assert.deepEqual(back.map((l) => [l.r, l.c, l.target]), [[0, 0, 'https://example.com/a?b=1&c=2'], [1, 0, 'mailto:info@example.com'], [2, 0, "#'Σύνοψη'!B3"]]);
});
