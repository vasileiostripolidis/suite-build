import puppeteer from 'puppeteer-core';
const b = await puppeteer.launch({ executablePath: '/usr/bin/google-chrome', args: ['--no-sandbox'], headless: 'new' });
const p = await b.newPage(); await p.setViewport({ width: 1500, height: 900 }); const errs = []; p.on('pageerror', (e) => errs.push(e.message)); p.on('console', (m) => { if (m.type() === 'error') errs.push(m.text()); });
await p.goto('http://localhost:4175/'); await new Promise((r) => setTimeout(r, 1200));
// καθαρό βιβλίο
await p.evaluate(() => indexedDB.deleteDatabase('xls-recovery')); await p.reload(); await new Promise((r) => setTimeout(r, 1200));
const wait = (ms) => new Promise((r) => setTimeout(r, ms)); const res = []; const ok = (n, c, x = '') => res.push(`${c ? '✅' : '❌'} ${n} ${x}`);
const val = (a) => p.evaluate((a) => { const m = /^([A-Z]+)(\d+)$/.exec(a); let c = 0; for (const ch of m[1]) c = c * 26 + ch.charCodeAt(0) - 64; const v = window.__xls.S.wb.getValue(window.__xls.S.si, +m[2] - 1, c - 1); return v && v.code ? v.code : v; }, a);
const inputOf = (a) => p.evaluate((a) => { const m = /^([A-Z]+)(\d+)$/.exec(a); let c = 0; for (const ch of m[1]) c = c * 26 + ch.charCodeAt(0) - 64; return window.__xls.S.wb.getInput(window.__xls.S.si, +m[2] - 1, c - 1); }, a);
const go = async (a) => { await p.click('#nameBox', { clickCount: 3 }); await p.keyboard.type(a); await p.keyboard.press('Enter'); await wait(80); };
const cellXY = (a) => p.evaluate((a) => { const m = /^([A-Z]+)(\d+)$/.exec(a); let c = 0; for (const ch of m[1]) c = c * 26 + ch.charCodeAt(0) - 64; return null; }, a);
void cellXY;
// 1. αριθμοί + τύπος με «σημείωση» βελάκια
await go('A1'); for (const x of ['5', '7', '9']) { await p.keyboard.type(x); await p.keyboard.press('Enter'); }
await p.keyboard.type('=SUM('); await p.keyboard.press('ArrowUp'); await p.keyboard.down('Shift'); await p.keyboard.press('ArrowUp'); await p.keyboard.press('ArrowUp'); await p.keyboard.up('Shift'); await p.keyboard.press('Enter');
ok('σημείωση περιοχής με βελάκια + αυτόματο κλείσιμο παρένθεσης', (await inputOf('A4')) === '=SUM(A3:A1)' || (await inputOf('A4')) === '=SUM(A1:A3)', await inputOf('A4'));
ok('άθροισμα', (await val('A4')) === 21);
// 2. αυτόματη συμπλήρωση συνάρτησης με Tab
await go('B1'); await p.keyboard.type('=aver'); await wait(80); const acShown = await p.evaluate(() => !document.getElementById('acList').hidden && document.querySelector('#acList .on')?.textContent);
await p.keyboard.press('Tab'); await p.keyboard.type('A1:A3'); await p.keyboard.press('Enter');
ok('αυτόματη συμπλήρωση συνάρτησης', /AVERAGE/.test(acShown || '') && (await val('B1')) === 7, `${acShown} → ${await inputOf('B1')}`);
// 3. αναίρεση/επανάληψη
await p.keyboard.down('Control'); await p.keyboard.press('z'); await p.keyboard.up('Control'); await wait(50);
const u1 = await val('B1'); await p.keyboard.down('Control'); await p.keyboard.press('y'); await p.keyboard.up('Control'); await wait(50);
ok('αναίρεση / επανάληψη', u1 == null && (await val('B1')) === 7, `${u1} → ${await val('B1')}`);
// 4. αντιγραφή / επικόλληση τύπου με σχετικές αναφορές
await go('A4'); await p.keyboard.down('Control'); await p.keyboard.press('c'); await p.keyboard.up('Control'); await go('C4'); await p.keyboard.down('Control'); await p.keyboard.press('v'); await p.keyboard.up('Control'); await wait(100);
ok('επικόλληση τύπου (σχετικές αναφορές)', (await inputOf('C4')).replace(/\s/g, '') === '=SUM(C1:C3)' || (await inputOf('C4')) === '=SUM(C3:C1)', await inputOf('C4'));
// 5. λαβή συμπλήρωσης με σύρσιμο
await go('D1'); await p.keyboard.type('Ιανουάριος'); await p.keyboard.press('Enter'); await go('D1');
const sc = await p.evaluate(() => { const r = document.getElementById('gridScroll').getBoundingClientRect(); const c = window.__xls.cellRect(0, 3); return { x: r.left + c.x + c.w - 1, y: r.top + c.y + c.h - 1, h: c.h }; });
const fx = sc.x; const fy = sc.y;
await p.mouse.move(fx, fy); await p.mouse.down(); await p.mouse.move(fx, fy + 60, { steps: 6 }); await p.mouse.up(); await wait(120);
ok('λαβή συμπλήρωσης (μήνες)', (await val('D2')) === 'Φεβρουάριος' && (await val('D4')) === 'Απρίλιος', `${await val('D2')}, ${await val('D4')}`);
// 6. έντονα + μορφή αριθμού
await go('A1'); await p.keyboard.down('Control'); await p.keyboard.press('b'); await p.keyboard.up('Control');
const bold = await p.evaluate(() => { const { S } = window.__xls; const c = S.wb.sheets[0].cells.get(0); return S.wb.styles[c.s]?.font?.b; });
ok('έντονα (Ctrl+B)', bold === true);
await p.select('#numFmt', '0.00%'); await wait(60);
const fmt = await p.evaluate(() => { const { S } = window.__xls; const c = S.wb.sheets[0].cells.get(0); return S.wb.styles[c.s]?.numFmt; });
ok('μορφή ποσοστού', fmt === '0.00%');
// 7. εισαγωγή γραμμής: οι τύποι προσαρμόζονται
await go('A2'); await p.evaluate(() => window.__xls.commands.insertRows()); await wait(80);
ok('εισαγωγή γραμμής (ο τύπος προσαρμόζεται)', (await inputOf('A5')) === '=SUM(A1:A4)' && (await val('A5')) === 21, `${await inputOf('A5')}`);
await p.keyboard.down('Control'); await p.keyboard.press('z'); await p.keyboard.up('Control'); await wait(80);
ok('αναίρεση εισαγωγής γραμμής', (await inputOf('A4')) === '=SUM(A1:A3)');
// 8. νέο φύλλο + αναφορά από άλλο φύλλο
await p.evaluate(() => window.__xls.commands.addSheet()); await wait(80);
await p.keyboard.type('=Φύλλο1!A4*2'); await p.keyboard.press('Enter');
ok('νέο φύλλο και αναφορά σε άλλο φύλλο', (await val('A1')) === 42, String(await val('A1')));
// 9. δυναμικός πίνακας
await go('C1'); await p.keyboard.type('=SEQUENCE(3,2)'); await p.keyboard.press('Enter');
ok('δυναμικός πίνακας', (await val('D3')) === 6);
// 10. Ctrl+Βέλος
await go('C1'); await p.keyboard.down('Control'); await p.keyboard.press('ArrowDown'); await p.keyboard.up('Control');
const r10 = await p.evaluate(() => window.__xls.S.sel.r); ok('Ctrl+↓ στο όριο δεδομένων', r10 === 2, String(r10));
// 11. ελληνικά με τόνους
await go('F1'); await p.keyboard.type('Άλφα ύψωμα ΐ'); await p.keyboard.press('Enter'); ok('ελληνικά με τόνους', (await val('F1')) === 'Άλφα ύψωμα ΐ');
// 12. αυτόματη ανάκτηση μετά από επαναφόρτωση
await wait(1600); await p.reload(); await wait(1500);
const back = await p.evaluate(() => [window.__xls.S.wb.sheets.length, window.__xls.S.wb.getValue(0, 3, 0)]);
ok('η εργασία επανέρχεται μετά το κλείσιμο', back[0] === 2 && back[1] === 21, JSON.stringify(back));
ok('χωρίς σφάλματα JavaScript', errs.length === 0, errs.slice(0, 5).join(' | '));
console.log(res.join('\n'));
await p.screenshot({ path: '/tmp/x2.png' });
await b.close();
