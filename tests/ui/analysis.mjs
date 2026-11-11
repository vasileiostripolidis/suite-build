// Φάση 11: διάρθρωση, μερικά σύνολα, Συμπλήρωση με Flash, πίνακας δεδομένων, σενάρια, αναφορές Επίλυσης (http://localhost:4175).
import puppeteer from 'puppeteer-core';
const b = await puppeteer.launch({ executablePath: '/usr/bin/google-chrome', args: ['--no-sandbox'], headless: 'new', protocolTimeout: 30000 });
const wait = (ms) => new Promise((r) => setTimeout(r, ms));
const p = await b.newPage(); await p.setViewport({ width: 1400, height: 860 });
const errs = []; p.on('pageerror', (e) => errs.push(e.message)); p.on('console', (m) => { if (m.type() === 'error') errs.push(m.text()); });
await p.goto('http://localhost:4175/'); await wait(1500);
let fail = 0; const ok = (c, m) => { console.log((c ? 'ok   ' : 'FAIL ') + m); if (!c) fail++; };
const discard = async () => { await wait(150); await p.evaluate(() => { const x = [...document.querySelectorAll('dialog[open] button')].find((y) => /Χωρίς αποθήκευση/.test(y.textContent)); x?.click(); }); await wait(250); };
const fresh = async () => { await p.evaluate(() => { window.__xls.commands.newBook(); }); await discard(); };
const put = (cells) => p.evaluate((cells) => { const { S } = window.__xls; S.doc.change('δοκιμή', () => { for (const [r, c, v] of cells) S.doc.input(S.si, r, c, v); }); window.__xls.commands.refreshAll(); }, cells);
const val = (r, c) => p.evaluate((r, c) => window.__xls.S.wb.getValue(window.__xls.S.si, r, c), r, c);
const go = async (a) => { await p.click('#nameBox', { clickCount: 3 }); await p.keyboard.type(a); await p.keyboard.press('Enter'); await wait(80); };
// 1. Μερικά σύνολα
await fresh();
await put([[0, 0, 'Περιοχή'], [0, 1, 'Ποσό'], [1, 0, 'Βορράς'], [1, 1, '10'], [2, 0, 'Βορράς'], [2, 1, '20'], [3, 0, 'Νότος'], [3, 1, '5'], [4, 0, 'Νότος'], [4, 1, '7'], [5, 0, 'Νότος'], [5, 1, '8']]);
await go('A1');
await p.evaluate(() => { window.__xls.commands.subtotals(); }); await wait(300);
await p.evaluate(() => document.querySelector('dialog .pbtn.primary').click()); await wait(300);
const rows = await p.evaluate(() => { const { S } = window.__xls; return Array.from({ length: 9 }, (_, r) => [S.wb.getInput(0, r, 0), S.wb.getValue(0, r, 1), S.wb.sheets[0].rows.get(r)?.level || 0]); });
ok(rows[3][0] === 'Βορράς Σύνολο' && rows[3][1] === 30 && rows[7][1] === 20 && rows[8][0] === 'Γενικό σύνολο' && rows[8][1] === 50, 'μερικά σύνολα: ' + JSON.stringify(rows.map((x) => x[1])));
ok(rows[1][2] === 2 && rows[3][2] === 1 && rows[8][2] === 0, 'επίπεδα διάρθρωσης 2/1/0');
// κουμπί επιπέδου «2» στη στήλη διάρθρωσης
const btn = await p.evaluate(() => { const r = document.querySelector('#gridScroll').getBoundingClientRect(); return { x: r.left, y: r.top }; });
await p.screenshot({ path: '/tmp/ui-outline.png' });
await p.mouse.click(btn.x + 2 + 14 + 5, btn.y + 6 + 5); await wait(200);
const hid = await p.evaluate(() => [1, 2, 3, 4, 5, 6, 7, 8].map((r) => !!window.__xls.S.wb.sheets[0].rows.get(r)?.hidden));
ok(JSON.stringify(hid) === JSON.stringify([true, true, false, true, true, true, false, false]), 'επίπεδο 2: κρύβονται οι λεπτομέρειες ' + JSON.stringify(hid));
await p.screenshot({ path: '/tmp/ui-outline2.png' });
await p.evaluate(() => window.__xls.commands.undo()); await wait(100);
// κατάργηση όλων
await p.evaluate(() => { window.__xls.commands.subtotals(); }); await wait(300);
await p.evaluate(() => document.querySelector('dialog [data-a=removeAll]').click()); await wait(300);
ok(await p.evaluate(() => window.__xls.S.wb.getInput(0, 3, 0)) === 'Νότος' && !(await p.evaluate(() => window.__xls.S.wb.sheets[0].rows.get(1)?.level)), 'κατάργηση όλων των μερικών συνόλων');
// 2. ομαδοποίηση με Shift+Alt+→ και σύμπτυξη με το «−»
await go('3:5'); await p.keyboard.down('Shift'); await p.keyboard.down('Alt'); await p.keyboard.press('ArrowRight'); await p.keyboard.up('Alt'); await p.keyboard.up('Shift'); await wait(200);
ok(await p.evaluate(() => [2, 3, 4].every((r) => window.__xls.S.wb.sheets[0].rows.get(r)?.level === 1)), 'ομαδοποίηση γραμμών 3–5');
await go('A6'); await p.evaluate(() => window.__xls.commands.hideDetail()); await wait(150);
ok(await p.evaluate(() => [2, 3, 4].every((r) => window.__xls.S.wb.sheets[0].rows.get(r)?.hidden) && window.__xls.S.wb.sheets[0].rows.get(5)?.collapsed), 'απόκρυψη λεπτομερειών');
await p.evaluate(() => window.__xls.commands.showDetail()); await wait(150);
ok(await p.evaluate(() => [2, 3, 4].every((r) => !window.__xls.S.wb.sheets[0].rows.get(r)?.hidden)), 'εμφάνιση λεπτομερειών');
// 3. Συμπλήρωση με Flash
await fresh();
await put([[0, 0, 'Ονοματεπώνυμο'], [0, 1, 'Επώνυμο'], [1, 0, 'Γιώργος Παπαδόπουλος'], [2, 0, 'Μαρία Νικολάου'], [3, 0, 'Ελένη Ιωάννου'], [1, 1, 'Παπαδόπουλος']]);
await go('B3'); await p.keyboard.down('Control'); await p.keyboard.press('e'); await p.keyboard.up('Control'); await wait(200);
ok(await val(2, 1) === 'Νικολάου' && await val(3, 1) === 'Ιωάννου' && await val(0, 1) === 'Επώνυμο', 'Ctrl+E: επώνυμα');
// 4. Πίνακας δεδομένων
await fresh();
await put([[0, 1, '0.05'], [1, 1, '10'], [2, 1, '100000'], [3, 1, '=PMT(B1/12,B2*12,-B3)'], [5, 1, '=B4'], [6, 0, '0.03'], [7, 0, '0.04']]);
await go('A6:B8'); await p.evaluate(() => { window.__xls.commands.dataTable(); }); await wait(250);
await p.evaluate(() => { document.querySelector('dialog [name=col]').value = 'B1'; document.querySelector('dialog .pbtn.primary').click(); }); await wait(500);
const pm = (r) => (100000 * (r / 12)) / (1 - (1 + r / 12) ** -120);
ok(Math.abs(await val(6, 1) - pm(0.03)) < 1e-6 && Math.abs(await val(7, 1) - pm(0.04)) < 1e-6, 'πίνακας δεδομένων με είσοδο στήλης');
await go('B3'); await p.keyboard.type('200000'); await p.keyboard.press('Enter'); await wait(600);
ok(Math.abs(await val(6, 1) - 2 * pm(0.03)) < 1e-5, 'αυτόματος επανυπολογισμός μετά από αλλαγή');
await go('B7'); ok(await p.evaluate(() => document.querySelector('#fx').value) === '{=TABLE(,$B$1)}', 'γραμμή τύπων: {=TABLE(,$B$1)}');
// 5. Σενάρια
await go('B1'); await p.evaluate(() => { window.__xls.commands.scenarios(); }); await wait(250);
await p.evaluate(() => document.querySelector('dialog [data-a=add]').click()); await wait(250);
await p.evaluate(() => { const d = document.querySelector('dialog[open]'); d.querySelector('[name=name]').value = 'Χαμηλό επιτόκιο'; d.querySelector('[name=cells]').value = '$B$1:$B$2'; d.querySelector('.pbtn.primary').click(); }); await wait(250);
await p.evaluate(() => { const d = document.querySelector('dialog[open]'); d.querySelector('[name=v0]').value = '0.02'; d.querySelector('[name=v1]').value = '15'; d.querySelector('.pbtn.primary').click(); }); await wait(300);
ok(await p.evaluate(() => document.querySelectorAll('dialog[open] .sc-list [data-i]').length) === 1, 'διαχείριση σεναρίων: 1 σενάριο');
await p.evaluate(() => document.querySelector('dialog[open] .pbtn.primary').click()); await wait(300);
ok(await val(0, 1) === 0.02 && await val(1, 1) === 15, 'εμφάνιση σεναρίου');
// 6. Επίλυση με αναφορές
await fresh();
await put([[0, 0, 'Προϊόν'], [0, 1, 'Α'], [0, 2, 'Β'], [1, 0, 'Ποσότητα'], [1, 1, '0'], [1, 2, '0'], [2, 0, 'Κέρδος'], [2, 1, '3'], [2, 2, '5'], [3, 0, 'Σύνολο'], [3, 1, '=SUMPRODUCT(B2:C2,B3:C3)'], [4, 0, 'Πόροι'], [4, 1, '=B2+2*C2'], [4, 2, '14'], [5, 0, 'Χρόνος'], [5, 1, '=3*B2-C2'], [5, 2, '0']]);
await p.evaluate(() => { window.__xls.commands.solver(); }); await wait(250);
await p.evaluate(() => { const d = document.querySelector('dialog[open]'); const set = (k, v) => { const e = d.querySelector(`[data-k=${k}]`); e.value = v; e.dispatchEvent(new Event('input')); e.dispatchEvent(new Event('change')); }; set('obj', '$B$4'); set('vars', '$B$2:$C$2'); }); await wait(100);
for (const [l, op, r] of [['$B$5', '<=', '$C$5'], ['$B$6', '>=', '$C$6'], ['$B$2', '<=', '6']]) { await p.evaluate(() => document.querySelector('dialog[open] [data-a=add]').click()); await wait(200); await p.evaluate((l, op, r) => { const d = [...document.querySelectorAll('dialog[open]')].at(-1); d.querySelector('[name=lhs]').value = l; d.querySelector('[name=op]').value = op; d.querySelector('[name=rhs]').value = r; d.querySelector('.pbtn.primary').click(); }, l, op, r); await wait(200); }
await p.evaluate(() => document.querySelector('dialog[open] .pbtn.primary').click()); await wait(800);
await p.evaluate(() => { const d = document.querySelector('dialog[open]'); d.querySelector('[name=repA]').checked = true; d.querySelector('[name=repS]').checked = true; d.querySelector('[name=repL]').checked = true; d.querySelector('.pbtn.primary').click(); }); await wait(800);
const names = await p.evaluate(() => window.__xls.S.wb.sheets.map((s) => s.name));
ok(names.includes('Αναφορά απαντήσεων 1') && names.includes('Αναφορά ευαισθησίας 1') && names.includes('Αναφορά ορίων 1'), 'αναφορές Επίλυσης: ' + names.join(', '));
const sol = await p.evaluate(() => { const S = window.__xls.S; const si = S.wb.sheets.findIndex((s) => s.name === 'Φύλλο1'); return [S.wb.getValue(si, 1, 1), S.wb.getValue(si, 1, 2), S.wb.getValue(si, 3, 1)]; });
ok(Math.abs(sol[2] - 38) < 1e-6, 'βέλτιστη λύση 38 ' + JSON.stringify(sol)); // x=6,y=4 → 18+20
const shadow = await p.evaluate(() => { const S = window.__xls.S; const si = S.wb.sheets.findIndex((s) => s.name === 'Αναφορά ευαισθησίας 1'); const sh = S.wb.sheets[si]; for (let r = 0; r < 30; r++) if (S.wb.getValue(si, r, 1) === '$B$5') return S.wb.getValue(si, r, 4); return null; });
ok(Math.abs(shadow - 2.5) < 1e-6, 'σκιώδης τιμή πόρων 2.5: ' + shadow);
ok(errs.length === 0, 'χωρίς σφάλματα JS ' + errs.join(' | '));
await b.close(); process.exit(fail ? 1 : 0);
