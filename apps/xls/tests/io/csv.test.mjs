import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readCSV, writeCSV, decodeText, detectSeparator, parseCSV } from '../../src/io/csv.js';
import { intern } from '../../src/core/styles.js';

const val = (wb, r, c) => wb.getValue(0, r, c);
test('ελληνικό CSV από το Excel (;, υποδιαστολή «,», Windows-1253)', () => {
  const text = 'Όνομα;Ποσό;Ημερομηνία;Ποσοστό\r\nΚαφές;1.234,56;5/3/2024;12,5%\r\n"Τσάι; πράσινο";7,25;31/12/2023;3%\r\n';
  // κωδικοποίηση Windows-1253 (χωρίς BOM), όπως τα αποθηκεύει το ελληνικό Excel
  const map = new Map(); for (let b = 0; b < 256; b++) map.set(new TextDecoder('windows-1253').decode(new Uint8Array([b])), b);
  const bytes = new Uint8Array([...text].map((ch) => map.get(ch) ?? 63));
  const { wb, info } = readCSV(bytes);
  assert.equal(info.sep, ';'); assert.equal(info.decimalComma, true); assert.match(info.encoding, /1253/);
  assert.equal(val(wb, 0, 0), 'Όνομα'); assert.equal(val(wb, 1, 1), 1234.56); assert.equal(val(wb, 1, 2), 45356); assert.equal(val(wb, 1, 3), 0.125); assert.equal(val(wb, 2, 0), 'Τσάι; πράσινο'); assert.equal(val(wb, 2, 1), 7.25); assert.equal(val(wb, 2, 2), 45291);
});
test('αγγλικό CSV σε UTF-8 με BOM, νέες γραμμές μέσα σε πεδία', () => {
  const text = '﻿name,amount,ok\n"multi\nline",1,234.5,TRUE\nx,"1,000",FALSE\n';
  const { wb, info } = readCSV(new TextEncoder().encode(text));
  assert.equal(info.sep, ','); assert.equal(val(wb, 1, 0), 'multi\nline'); assert.equal(val(wb, 1, 1), 1); assert.equal(val(wb, 1, 2), 234.5); assert.equal(val(wb, 1, 3), true); assert.equal(val(wb, 2, 1), '1,000');
});
test('TSV και ανίχνευση διαχωριστικού', () => {
  assert.equal(detectSeparator('a\tb\tc\n1\t2\t3\n'), '\t'); assert.equal(detectSeparator('a|b|c\n1|2|3\n'), '|'); assert.equal(detectSeparator('a;b\n1,5;2,5\n'), ';');
  assert.deepEqual(parseCSV('a,"b,""c"""\n', ','), [['a', { q: 'b,"c"' }]]);
});
test('εξαγωγή CSV: τιμές όπως εμφανίζονται, εισαγωγικά, BOM, ελληνική μορφή', () => {
  const { wb } = readCSV(null, { text: 'a,b\n1.5,"x,y"\n' });
  const s = intern(wb, { numFmt: '0.00' }); wb.sheets[0].cells.get(16384).s = s;
  const out = new TextDecoder('utf-8', { ignoreBOM: true }).decode(writeCSV(wb, 0)); assert.equal(out, '﻿a,b\r\n1.50,"x,y"\r\n');
  const gr = new TextDecoder().decode(writeCSV(wb, 0, { sep: ';', decimalComma: true, bom: false })); assert.equal(gr, 'a;b\r\n1,50;x,y\r\n');
  assert.equal(decodeText(new Uint8Array([0xff, 0xfe, 0x41, 0])).text, 'A');
});
