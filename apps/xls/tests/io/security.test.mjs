// Φάση 9: κρυπτογραφικά, προστασία, αρχεία με κωδικό, σχόλια/σημειώσεις και έργο VBA σε .xlsx/.xlsm.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import { unzipSync, strFromU8 } from 'fflate';
import { sha1, sha512, hmacSha512, AES } from '../../src/core/crypto.js';
import { hashPassword, checkPassword, legacyHash, defaultAllow } from '../../src/core/protect.js';
import { encryptOffice, decryptOffice, isEncrypted } from '../../src/io/encrypt.js';
import { Workbook } from '../../src/engine/workbook.js';
import { writeXLSX, readXLSX } from '../../src/io/xlsx.js';
import { Interp } from '../../src/vba/interp.js';
import { createExcel } from '../../src/vba/excelom.js';

const hex = (b) => Buffer.from(b).toString('hex');
test('SHA-1, SHA-512, HMAC, AES ίδια με το node:crypto', () => {
  for (const n of [0, 55, 56, 111, 112, 128, 1000]) { const m = crypto.randomBytes(n); assert.equal(hex(sha512(m)), crypto.createHash('sha512').update(m).digest('hex')); assert.equal(hex(sha1(m)), crypto.createHash('sha1').update(m).digest('hex')); }
  const k = crypto.randomBytes(64); const m = crypto.randomBytes(300); assert.equal(hex(hmacSha512(k, m)), crypto.createHmac('sha512', k).update(m).digest('hex'));
  for (const kl of [16, 32]) { const key = crypto.randomBytes(kl); const iv = crypto.randomBytes(16); const data = crypto.randomBytes(64); const c = crypto.createCipheriv(`aes-${kl * 8}-cbc`, key, iv); c.setAutoPadding(false); const ref = Buffer.concat([c.update(data), c.final()]); const a = new AES(new Uint8Array(key)); assert.equal(hex(a.cbcEncrypt(data, iv)), ref.toString('hex')); assert.equal(hex(a.cbcDecrypt(new Uint8Array(ref), iv)), hex(data)); }
});
test('κωδικοί προστασίας: SHA-512 με αλάτι και παλιός 16-bit', () => {
  const h = hashPassword('μυστικό', { spin: 1000 }); assert.ok(checkPassword('μυστικό', h)); assert.ok(!checkPassword('Μυστικό', h));
  assert.equal(legacyHash('test'), 'CBEB'); assert.ok(checkPassword('test', { legacy: 'CBEB' }));
});
test('αρχείο με κωδικό: κρυπτογράφηση/αποκρυπτογράφηση (Agile AES-256)', () => {
  const wb = new Workbook(); wb.addSheet('Α'); wb.setInput(0, 0, 0, 'Κρυφό'); const zip = writeXLSX(wb);
  const enc = encryptOffice(zip, 'Κωδ!κός', { spin: 1000 }); assert.ok(isEncrypted(enc)); assert.ok(!isEncrypted(zip));
  assert.equal(readXLSX(decryptOffice(enc, 'Κωδ!κός')).wb.getValue(0, 0, 0), 'Κρυφό');
  assert.throws(() => decryptOffice(enc, 'λάθος'), (e) => e.password === true);
});
test('προστασία φύλλου και βιβλίου σε .xlsx', () => {
  const wb = new Workbook(); wb.addSheet('Φ'); wb.setInput(0, 0, 0, 'x');
  wb.sheets[0].props.protection = { on: true, pw: hashPassword('α', { spin: 100 }), allow: { ...defaultAllow(), sort: true, formatCells: true } };
  wb.props.protection = { structure: true, pw: { legacy: 'CBEB' } };
  const b = writeXLSX(wb); const x = strFromU8(unzipSync(b)['xl/worksheets/sheet1.xml']);
  assert.match(x, /<sheetProtection algorithmName="SHA-512" hashValue="[^"]+" saltValue="[^"]+" spinCount="100" sheet="1" formatCells="0" sort="0" objects="1" scenarios="1"\/>/);
  assert.match(strFromU8(unzipSync(b)['xl/workbook.xml']), /<workbookProtection workbookPassword="CBEB" lockStructure="1"\/>/);
  const r = readXLSX(b).wb; assert.deepEqual(r.sheets[0].props.protection.allow, { ...defaultAllow(), sort: true, formatCells: true }); assert.ok(checkPassword('α', r.sheets[0].props.protection.pw)); assert.ok(r.props.protection.structure); assert.ok(checkPassword('test', r.props.protection.pw));
});
test('σημειώσεις και σχόλια με απαντήσεις σε .xlsx', () => {
  const wb = new Workbook(); wb.addSheet('Φ'); wb.setInput(0, 0, 0, 'a');
  wb.sheets[0].comments = new Map([[0, { type: 'note', author: 'Βασίλης', text: 'Σημείωση', visible: true }], [16384 * 3 + 2, { type: 'thread', author: 'Μαρία', date: '2026-11-11T10:00:00', text: 'Ερώτηση;', replies: [{ author: 'Γιάννης', date: '2026-11-11T11:00:00', text: 'Απάντηση.' }], done: true }]]);
  const b = writeXLSX(wb); const f = unzipSync(b);
  assert.ok(f['xl/comments1.xml'] && f['xl/drawings/vmlDrawing1.vml'] && f['xl/threadedComments/threadedComment1.xml'] && f['xl/persons/person.xml']);
  assert.match(strFromU8(f['xl/worksheets/sheet1.xml']), /<legacyDrawing r:id="rIdVml"\/>/);
  assert.match(strFromU8(f['xl/drawings/vmlDrawing1.vml']), /visibility:visible[\s\S]*<x:Visible\/>/);
  const c = readXLSX(b).wb.sheets[0].comments;
  assert.deepEqual([c.get(0).type, c.get(0).author, c.get(0).text, c.get(0).visible], ['note', 'Βασίλης', 'Σημείωση', true]);
  const t = c.get(16384 * 3 + 2); assert.deepEqual([t.type, t.author, t.text, t.done, t.replies[0].author, t.replies[0].text], ['thread', 'Μαρία', 'Ερώτηση;', true, 'Γιάννης', 'Απάντηση.']);
});
test('VBA: μοντέλο του Excel και αποθήκευση σε .xlsm', async () => {
  const wb = new Workbook(); wb.addSheet('Δ'); wb.addSheet('Φ2'); let si = 0;
  const code = 'Sub Τεστ()\n  Dim i\n  For i = 1 To 5\n    Cells(i, 1) = i * i\n  Next\n  Range("B1").Formula = "=SUM(A1:A5)"\n  Range("C1").Value = Range("A1").End(xlDown).Row\n  Sheets("Φ2").Range("A1").Value = WorksheetFunction.Max(Range("A1:A5"))\n  Range("D1:E2").Value = 7\n  Range("A1").Offset(1, 3).Resize(1, 2).Interior.Color = RGB(255, 0, 0)\nEnd Sub';
  wb.vba = { modules: [{ name: 'Module1', type: 'module', code }], enabled: true };
  const X = createExcel({ wb, active: () => si, setActive: (s) => { si = s; }, sel: () => ({ r: 0, c: 0, ranges: [{ r1: 0, c1: 0, r2: 0, c2: 0 }] }), select() {}, status() {}, changed() {}, calculate: () => wb.recalcAll(), offsetFormula: (f) => f });
  const I = new Interp({ global: (n, a) => X.global(n, a), create() { throw new Error('όχι'); }, msgBox: async () => 1, inputBox: async () => '', debugPrint() {} });
  I.load(wb.vba.modules); await I.init(); await I.run('Τεστ');
  assert.deepEqual([0, 1, 4].map((r) => wb.getValue(0, r, 0)), [1, 4, 25]); assert.equal(wb.getValue(0, 0, 1), 55); assert.equal(wb.getValue(0, 0, 2), 5); assert.equal(wb.getValue(1, 0, 0), 25); assert.equal(wb.getValue(0, 1, 4), 7);
  assert.equal(wb.styles[wb.sheets[0].cells.get(16384 + 3).s].fill.color, '#ff0000');
  const b = writeXLSX(wb, { macros: true }); const f = unzipSync(b);
  assert.ok(f['xl/vbaProject.bin']); assert.match(strFromU8(f['[Content_Types].xml']), /macroEnabled\.main\+xml/); assert.match(strFromU8(f['xl/workbook.xml']), /codeName="ThisWorkbook"/);
  const r = readXLSX(b).wb; assert.equal(r.vba.enabled, false); assert.match(r.vba.modules.find((m) => m.name === 'Module1').code, /Sub Τεστ\(\)/);
  assert.ok(!f2(writeXLSX(wb))['xl/vbaProject.bin']);
});
const f2 = (b) => unzipSync(b);
