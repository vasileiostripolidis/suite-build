// Δοκιμές Φάσης 4: συγχώνευση, «Μορφή κελιών», στυλ κελιών, μορφοποίηση υπό όρους, εύρεση/αντικατάσταση.
// Χρήση: node tests/ui/format.mjs (με το preview στη θύρα 4175)
import puppeteer from 'puppeteer-core';
const b = await puppeteer.launch({ executablePath: '/usr/bin/google-chrome', args: ['--no-sandbox'], headless: 'new' });
const p = await b.newPage(); await p.setViewport({ width: 1400, height: 860 }); const errs = []; p.on('pageerror', (e) => errs.push(e.message)); p.on('console', (m) => { if (m.type() === 'error') errs.push(m.text()); });
await p.goto('http://localhost:4175/'); await new Promise((r) => setTimeout(r, 900));
await p.evaluate(() => indexedDB.deleteDatabase('xls-recovery')); await p.reload(); await new Promise((r) => setTimeout(r, 1100));
const wait = (ms) => new Promise((r) => setTimeout(r, ms)); const res = []; const ok = (n, c, x = '') => res.push(`${c ? '✅' : '❌'} ${n} ${x}`);
const go = async (a) => { await p.click('#nameBox', { clickCount: 3 }); await p.keyboard.type(a); await p.keyboard.press('Enter'); await wait(60); };
const st = (r, c) => p.evaluate((r, c) => { const { S } = window.__xls; const x = S.wb.sheets[S.si].cells.get(r * 16384 + c); return S.wb.styles[x?.s || 0]; }, r, c);
const sel = () => p.evaluate(() => JSON.stringify(window.__xls.S.sel.ranges) + ' @' + window.__xls.S.sel.r + ',' + window.__xls.S.sel.c);
// δεδομένα
await go('A1'); for (const t of ['Τίτλος', '', 'Προϊόν', 'Καφές', 'Τσάι', 'Νερό', 'Χυμός']) { if (t) await p.keyboard.type(t); await p.keyboard.press('Enter'); }
await go('B3'); for (const t of ['Ποσό', '120', '45', '300', '80']) { await p.keyboard.type(t); await p.keyboard.press('Enter'); }
await go('C3'); for (const t of ['Ημ.', '1', '2', '3', '4']) { await p.keyboard.type(t); await p.keyboard.press('Enter'); }
// 1. συγχώνευση και κέντρο
await go('A1:D1'); await p.evaluate(() => window.__xls.commands.mergeCenter()); await wait(200);
const m = await p.evaluate(() => window.__xls.S.wb.sheets[0].merges);
ok('συγχώνευση και στοίχιση στο κέντρο', m.length === 1 && m[0].c2 === 3 && (await st(0, 0)).align?.h === 'center', JSON.stringify(m));
await go('B1'); ok('επιλογή μέσα σε συγχώνευση → όλη η περιοχή', (await sel()).includes('"c2":3') && (await sel()).endsWith('@0,0'), await sel());
await go('A1'); await p.keyboard.press('ArrowRight'); ok('βέλος δεξιά βγαίνει από τη συγχώνευση', (await sel()).endsWith('@0,4'), await sel());
await go('A1'); await p.keyboard.press('ArrowDown'); ok('βέλος κάτω', (await sel()).endsWith('@1,0'), await sel());
await p.keyboard.down('Control'); await p.keyboard.press('z'); await p.keyboard.up('Control'); await wait(100);
ok('αναίρεση συγχώνευσης', (await p.evaluate(() => window.__xls.S.wb.sheets[0].merges.length)) === 0);
await p.keyboard.down('Control'); await p.keyboard.press('y'); await p.keyboard.up('Control'); await wait(100);
ok('επανάληψη συγχώνευσης', (await p.evaluate(() => window.__xls.S.wb.sheets[0].merges.length)) === 1);
// συγχώνευση με πολλές τιμές → προειδοποίηση
await go('A4:A5'); p.evaluate(() => window.__xls.commands.merge('cells')); await wait(250);
const warn = await p.evaluate(() => document.querySelector('dialog[open] .dlg-b')?.textContent || '');
ok('προειδοποίηση για απώλεια τιμών', /μόνο την πάνω αριστερή/.test(warn), warn);
await p.evaluate(() => document.querySelector('dialog[open] [data-x]').click()); await wait(150);
ok('ακύρωση → καμία αλλαγή', (await p.evaluate(() => window.__xls.S.wb.sheets[0].merges.length)) === 1);
// 2. Ctrl+1
await go('B4:B7'); await p.keyboard.down('Control'); await p.keyboard.press('1'); await p.keyboard.up('Control'); await wait(250);
ok('Ctrl+1 ανοίγει «Μορφή κελιών»', (await p.evaluate(() => document.querySelector('dialog[open] .dlg-h')?.textContent)) === 'Μορφή κελιών');
await p.select('dialog[open] [data-cat]', 'currency'); await wait(80);
const smp = await p.evaluate(() => document.querySelector('[data-sample]').textContent);
ok('δείγμα νομισματικής μορφής', /120\.00 €/.test(smp), smp);
await p.screenshot({ path: '/tmp/xls-format-fc-number.png' });
await p.click('dialog[open] [data-t="border"]'); await wait(100); await p.click('dialog[open] [data-pre="outline"]'); await wait(50);
await p.click('dialog[open] [data-t="fill"]'); await wait(80); await p.click('dialog[open] [data-pal] [data-c="#fff2cc"]');
await p.click('dialog[open] [data-t="font"]'); await wait(80); await p.select('dialog[open] [data-f="style"]', 'b');
await p.screenshot({ path: '/tmp/xls-format-fc-font.png' });
await p.click('dialog[open] button.primary'); await wait(200);
const s4 = await st(3, 1); const s7 = await st(6, 1); const s5 = await st(4, 1);
ok('μορφή αριθμού, γέμισμα, έντονα', s4.numFmt === '#,##0.00 €' && s4.fill?.color === '#fff2cc' && s4.font?.b === true, JSON.stringify(s4));
ok('περίγραμμα μόνο στο εξωτερικό', !!s4.border?.t && !s4.border?.b && !!s7.border?.b && !s5.border?.t && !!s5.border?.l && !!s5.border?.r, JSON.stringify([s4.border, s5.border, s7.border]));
await p.keyboard.down('Control'); await p.keyboard.press('z'); await p.keyboard.up('Control'); await wait(100);
ok('μία αναίρεση για όλη τη «Μορφή κελιών»', !(await st(3, 1)).numFmt && !(await st(3, 1)).border);
await p.keyboard.down('Control'); await p.keyboard.press('y'); await p.keyboard.up('Control'); await wait(100);
// 3. στυλ κελιών
await go('A3:C3'); await p.evaluate(() => { const b = document.querySelector('[data-menu="cellStylesMenu"]'); b.dispatchEvent(new MouseEvent('mousedown', { bubbles: true })); }); await wait(200);
await p.screenshot({ path: '/tmp/xls-format-styles-menu.png' });
await p.evaluate(() => [...document.querySelectorAll('.menu .menu-tile')].find((t) => t.title === 'Επικεφαλίδα 3').dispatchEvent(new MouseEvent('mousedown', { bubbles: true }))); await wait(150);
const h3 = await st(2, 0); ok('στυλ «Επικεφαλίδα 3»', h3.font?.b && h3.border?.b?.style === 'medium', JSON.stringify(h3));
// 4. μορφοποίηση υπό όρους: μεγαλύτερο από
await go('B4:B7'); await p.evaluate(() => { document.querySelector('[data-menu="cfMenu"]').dispatchEvent(new MouseEvent('mousedown', { bubbles: true })); }); await wait(150);
await p.evaluate(() => [...document.querySelectorAll('.menu button')].find((b) => b.textContent.includes('Κανόνες επισήμανσης')).dispatchEvent(new MouseEvent('mouseenter'))); await wait(150);
await p.screenshot({ path: '/tmp/xls-format-cf-menu.png' });
await p.evaluate(() => [...document.querySelectorAll('.menu button')].find((b) => b.textContent.startsWith('Μεγαλύτερο από')).dispatchEvent(new MouseEvent('mousedown', { bubbles: true }))); await wait(250);
await p.evaluate(() => { const i = document.querySelector('dialog[open] [data-v="0"]'); i.value = '100'; i.dispatchEvent(new Event('input')); }); await wait(150);
await p.screenshot({ path: '/tmp/xls-format-cf-quick.png' });
await p.click('dialog[open] button.primary'); await wait(200);
const cf = await p.evaluate(() => { const { S } = window.__xls; return [1, 2, 3, 4].map((i) => !!S.cf.at(0, 2 + i, 1)?.style); });
ok('κανόνας «Μεγαλύτερο από 100»', JSON.stringify(cf) === '[true,false,true,false]', JSON.stringify(cf));
// αλλαγή τιμής → επανυπολογισμός
await go('B5'); await p.keyboard.type('500'); await p.keyboard.press('Enter'); await wait(100);
ok('η μορφή ακολουθεί τις τιμές', await p.evaluate(() => !!window.__xls.S.cf.at(0, 4, 1)?.style));
// κλίμακα χρωμάτων στη C
await go('C4:C7'); await p.evaluate(() => { document.querySelector('[data-menu="cfMenu"]').dispatchEvent(new MouseEvent('mousedown', { bubbles: true })); }); await wait(120);
await p.evaluate(() => [...document.querySelectorAll('.menu button')].find((b) => b.textContent.includes('Κλίμακες χρωμάτων')).dispatchEvent(new MouseEvent('mouseenter'))); await wait(150);
await p.evaluate(() => [...document.querySelectorAll('.menu .menu-tile')][0].dispatchEvent(new MouseEvent('mousedown', { bubbles: true }))); await wait(150);
const sc = await p.evaluate(() => [3, 6].map((r) => window.__xls.S.cf.at(0, r, 2)?.scale));
ok('κλίμακα χρωμάτων', sc[0] === '#f8696b' && sc[1] === '#63be7b', JSON.stringify(sc));
// γραμμές δεδομένων και εικονίδια
await go('B4:B7');
await p.evaluate(() => { document.querySelector('[data-menu="cfMenu"]').dispatchEvent(new MouseEvent('mousedown', { bubbles: true })); }); await wait(120);
await p.evaluate(() => [...document.querySelectorAll('.menu button')].find((b) => b.textContent.includes('Σύνολα εικονιδίων')).dispatchEvent(new MouseEvent('mouseenter'))); await wait(150);
await p.screenshot({ path: '/tmp/xls-format-cf-icons-menu.png' });
await p.evaluate(() => [...document.querySelectorAll('.menu .menu-tile')][0].dispatchEvent(new MouseEvent('mousedown', { bubbles: true }))); await wait(150);
await p.evaluate(() => window.__xls.selectCell(10, 5)); await wait(200);
await p.screenshot({ path: '/tmp/xls-format-grid.png', clip: { x: 0, y: 230, width: 700, height: 260 } });
// διαχείριση
await p.evaluate(() => window.__xls.selectCell(3, 1)); await p.evaluate(() => { document.querySelector('[data-menu="cfMenu"]').dispatchEvent(new MouseEvent('mousedown', { bubbles: true })); }); await wait(120);
await p.evaluate(() => [...document.querySelectorAll('.menu button')].find((b) => b.textContent.includes('Διαχείριση κανόνων')).dispatchEvent(new MouseEvent('mousedown', { bubbles: true }))); await wait(250);
const rows = await p.evaluate(() => [...document.querySelectorAll('.cf-table tbody tr')].map((t) => t.cells[0].textContent));
await p.screenshot({ path: '/tmp/xls-format-cf-mgr.png' });
ok('διαχείριση κανόνων: κανόνες της επιλογής', rows.length === 2 && rows.some((x) => /μεγαλύτερο από =100/.test(x)), JSON.stringify(rows));
await p.evaluate(() => { const s = document.querySelector('dialog[open] [data-scope]'); s.value = 'sheet'; s.dispatchEvent(new Event('change')); }); await wait(80);
const rows2 = await p.evaluate(() => document.querySelectorAll('.cf-table tbody tr').length); ok('όλο το φύλλο', rows2 === 3, String(rows2));
await p.evaluate(() => { const tr = document.querySelector('.cf-table tbody tr'); tr.dispatchEvent(new MouseEvent('mousedown', { bubbles: true })); document.querySelector('dialog[open] [data-a="del"]').click(); }); await wait(80);
await p.click('dialog[open] button.primary'); await wait(150);
ok('διαγραφή κανόνα', (await p.evaluate(() => window.__xls.S.wb.sheets[0].cf.length)) === 2);
// νέος κανόνας με τύπο
await go('A4:C7'); p.evaluate(() => window.__xls.commands.cfNew?.()); await wait(50);
// 5. εύρεση/αντικατάσταση
await go('A1'); await p.keyboard.down('Control'); await p.keyboard.press('h'); await p.keyboard.up('Control'); await wait(200);
await p.evaluate(() => { const f = document.querySelector('.fr-panel [data-o=find]'); f.value = 'ά'; f.dispatchEvent(new Event('input')); const r = document.querySelector('.fr-panel [data-o=repl]'); r.value = 'Α'; r.dispatchEvent(new Event('input')); }); 
await p.evaluate(() => document.querySelector('.fr-panel [data-a=all]').click()); await wait(150);
const st1 = await p.evaluate(() => document.querySelector('.fr-panel [data-status]').textContent);
await p.screenshot({ path: '/tmp/xls-format-find.png' });
ok('εύρεση όλων (χωρίς διάκριση πεζών)', /Βρέθηκαν [1-9]/.test(st1), st1);
await p.evaluate(() => { const c = document.querySelector('.fr-panel [data-o=matchCase]'); c.checked = true; c.dispatchEvent(new Event('change')); document.querySelector('.fr-panel [data-a=repall]').click(); }); await wait(150);
const st2 = await p.evaluate(() => document.querySelector('.fr-panel [data-status]').textContent);
const vals = await p.evaluate(() => [window.__xls.S.wb.getValue(0, 4, 0), window.__xls.S.wb.getValue(0, 0, 0)]);
ok('αντικατάσταση όλων', /αντικαταστάσεις/.test(st2) && vals[0] === 'ΤσΑι', `${st2} ${JSON.stringify(vals)}`);
await p.keyboard.press('Escape');
ok('χωρίς σφάλματα JavaScript', !errs.length, errs.join(' | '));
console.log(res.join('\n')); await b.close();
