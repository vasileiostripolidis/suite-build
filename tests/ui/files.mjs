// Δοκιμές αρχείων στη διεπαφή (έκδοση browser): μεταφορά-απόθεση, άνοιγμα, αποθήκευση ως/λήψη, ερώτηση για αλλαγές, συγχωνεύσεις.
// Χρήση: node tests/ui/files.mjs <φάκελος fixtures> <φάκελος λήψεων> <αρχείο csv>
import puppeteer from 'puppeteer-core';
import { readFileSync, readdirSync, rmSync, mkdirSync, existsSync } from 'node:fs';
const [FX, DL, CSV] = process.argv.slice(2);
rmSync(DL, { recursive: true, force: true }); mkdirSync(DL, { recursive: true });
const b = await puppeteer.launch({ executablePath: '/usr/bin/google-chrome', args: ['--no-sandbox'], headless: 'new' });
const p = await b.newPage(); await p.setViewport({ width: 1400, height: 860 }); const errs = []; p.on('pageerror', (e) => errs.push(e.message)); p.on('console', (m) => { if (m.type() === 'error') errs.push(m.text()); });
p.on('dialog', (d) => d.accept());
const cdp = await p.createCDPSession(); await cdp.send('Browser.setDownloadBehavior', { behavior: 'allow', downloadPath: DL });
await p.goto('http://localhost:4175/'); await new Promise((r) => setTimeout(r, 1000));
await p.evaluate(() => indexedDB.deleteDatabase('xls-recovery')); await p.reload(); await new Promise((r) => setTimeout(r, 1200));
const wait = (ms) => new Promise((r) => setTimeout(r, ms)); const res = []; const ok = (n, c, x = '') => res.push(`${c ? '✅' : '❌'} ${n} ${x}`);
const drop = (name, b64) => p.evaluate((name, b64) => { const bytes = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0)); const dt = new DataTransfer(); dt.items.add(new File([bytes], name)); document.getElementById('gridWrap').dispatchEvent(new DragEvent('drop', { dataTransfer: dt, bubbles: true, cancelable: true })); }, name, b64);
const state = () => p.evaluate(() => { const { S } = window.__xls; return { sheets: S.wb.sheets.map((s) => s.name), name: document.getElementById('docName').textContent, title: document.title, st: document.getElementById('saveState').textContent, dirty: !!S.dirty, file: S.file }; });

// 1. μεταφορά αρχείου .xls
await drop('δείγμα.xls', readFileSync(FX + '/sample.xls').toString('base64')); await wait(800);
let s = await state();
ok('απόθεση .xls ανοίγει το βιβλίο', s.sheets.join() === 'Πωλήσεις,Data 2' && s.name === 'δείγμα', JSON.stringify(s));
const v = await p.evaluate(() => { const { S } = window.__xls; return [S.wb.getValue(0, 4, 3), S.si]; });
ok('τιμές τύπων', v[0] === 77.75 && v[1] === 0, JSON.stringify(v));
const notes = await p.evaluate(() => document.getElementById('fileNotes')?.textContent || '');
ok('ενημέρωση για λειτουργία συμβατότητας .xls', /Λειτουργία συμβατότητας/.test(notes), notes.slice(0, 120));
// 2. συγχωνευμένο κελί: το κείμενο κεντράρεται/εμφανίζεται σε όλο το εύρος και επιλέγεται ως ένα
await p.evaluate(() => window.__xls.selectCell(11, 0)); await wait(150);
const mr = await p.evaluate(() => window.__xls.cellRect(11, 0)); const single = await p.evaluate(() => window.__xls.cellRect(11, 1));
ok('συγχωνευμένο κελί ως ενιαίο ορθογώνιο', mr.w > single.w * 3, `${mr.w} vs ${single.w}`);
await p.screenshot({ path: DL + '/../merge.png' });
// 3. αλλαγή → ένδειξη τροποποίησης
await p.evaluate(() => window.__xls.selectCell(20, 0)); await p.keyboard.type('νέο'); await p.keyboard.press('Enter'); await wait(200);
s = await state(); ok('ένδειξη αλλαγών', s.dirty && /•/.test(s.title) && /Τροποποιήθηκε/.test(s.st), `${s.title} | ${s.st}`);
// 4. Ctrl+S σε .xls → «Αποθήκευση ως» (προεπιλογή .xls, λειτουργία συμβατότητας) → επιλογή .xlsx → λήψη
await p.keyboard.down('Control'); await p.keyboard.press('s'); await p.keyboard.up('Control'); await wait(300);
const dlgTitle = await p.evaluate(() => document.querySelector('dialog[open] .dlg-h')?.textContent);
const fmtSel = await p.evaluate(() => document.querySelector('dialog[open] select[name=fmt]')?.value);
ok('Ctrl+S σε .xls ανοίγει «Αποθήκευση ως» με .xls', dlgTitle === 'Αποθήκευση ως' && fmtSel === 'xls', `${dlgTitle} ${fmtSel}`);
await p.evaluate(() => { const d = document.querySelector('dialog[open]'); d.querySelector('select[name=fmt]').value = 'xlsx'; d.querySelector('button.primary').click(); }); await wait(1200);
const files = readdirSync(DL).filter((f) => !f.endsWith('.png'));
ok('λήψη αρχείου .xlsx', files.includes('δείγμα.xlsx'), files.join());
s = await state(); ok('μετά την αποθήκευση: καθαρό', !s.dirty && s.file?.format === 'xlsx', JSON.stringify(s.file));
if (existsSync(DL + '/δείγμα.xlsx')) {
  const { readXLSX } = await import('../../src/io/xlsx.js');
  const { wb } = readXLSX(readFileSync(DL + '/δείγμα.xlsx'));
  ok('το .xlsx ξαναδιαβάζεται', wb.getValue(0, 4, 3) === 77.75 && wb.getValue(0, 20, 0) === 'νέο' && wb.sheets[0].merges.length === 1);
}
// 5. αλλαγή και Ctrl+O → ερώτηση → Χωρίς αποθήκευση → επιλογή CSV
await p.evaluate(() => window.__xls.selectCell(21, 0)); await p.keyboard.type('x'); await p.keyboard.press('Enter'); await wait(150);
await p.keyboard.down('Control'); await p.keyboard.press('o'); await p.keyboard.up('Control'); await wait(300);
const ask = await p.evaluate(() => document.querySelector('dialog[open] .dlg-b')?.textContent || '');
ok('ερώτηση για μη αποθηκευμένες αλλαγές', /Θέλετε να αποθηκεύσετε τις αλλαγές/.test(ask), ask);
const [chooser] = await Promise.all([p.waitForFileChooser({ timeout: 5000 }), p.evaluate(() => document.querySelector('dialog[open] button[value=discard]').click())]);
await chooser.accept([CSV]); await wait(900);
s = await state();
const csv = await p.evaluate(() => { const { S } = window.__xls; const g = (r, c) => { const v = S.wb.getValue(0, r, c); return v && v.code ? v.code : v; }; return [g(1, 1), g(2, 1), g(1, 2), g(3, 0), g(3, 1), g(3, 2)]; });
ok('άνοιγμα CSV με «;» και ελληνικούς αριθμούς', s.name === 'greek' && csv[0] === 1234.5 && csv[1] === 12.5 && csv[2] === 45356 && csv[3] === 'Α;Β' && csv[4] === '=1+1' && Math.abs(csv[5] - 0.1) < 1e-12, JSON.stringify(csv));
// 6. backstage
await p.click('[data-tab="file"]'); await wait(250);
const bs = await p.evaluate(() => [...document.querySelectorAll('.bs-nav button')].map((b) => b.textContent.trim()));
ok('Αρχείο: Νέο / Άνοιγμα / Αποθήκευση / Αποθήκευση ως', ['Νέο', 'Άνοιγμα', 'Αποθήκευση', 'Αποθήκευση ως'].every((x) => bs.includes(x)), bs.join(', '));
await p.evaluate(() => [...document.querySelectorAll('.bs-nav button')].find((b) => b.dataset.k === 'saveas').click()); await wait(150);
const fmts = await p.evaluate(() => document.querySelectorAll('input[name=bsFmt]').length);
ok('σελίδα μορφών αποθήκευσης', fmts === 9, String(fmts));
await p.evaluate(() => document.querySelector('input[name=bsFmt][value=ods]').click()); await p.evaluate(() => document.querySelector('[data-act=saveas]').click()); await wait(300);
await p.evaluate(() => document.querySelector('dialog[open] button.primary').click()); await wait(1200);
ok('λήψη .ods', readdirSync(DL).includes('greek.ods'), readdirSync(DL).join());
// 7. Νέο (καθαρό βιβλίο → χωρίς ερώτηση)
await p.keyboard.down('Control'); await p.keyboard.press('n'); await p.keyboard.up('Control'); await wait(300);
s = await state(); ok('Ctrl+N νέο βιβλίο', s.sheets.join() === 'Φύλλο1' && s.name === 'Βιβλίο1' && !s.file, JSON.stringify(s));
ok('χωρίς σφάλματα JavaScript', !errs.length, errs.join(' | '));
console.log(res.join('\n')); await b.close();
