// Δοκιμές Φάσης 5: ταξινόμηση, φίλτρα, πίνακες, επικύρωση, διπλότυπα, κείμενο σε στήλες, αναζήτηση στόχου, επίλυση.
import puppeteer from 'puppeteer-core';
const b = await puppeteer.launch({ executablePath: '/usr/bin/google-chrome', args: ['--no-sandbox'], headless: 'new' });
const p = await b.newPage(); await p.setViewport({ width: 1400, height: 860 }); const errs = []; p.on('pageerror', (e) => errs.push(e.message)); p.on('console', (m) => { if (m.type() === 'error') errs.push(m.text()); });
await p.goto('http://localhost:4175/'); await new Promise((r) => setTimeout(r, 900));
await p.evaluate(() => indexedDB.deleteDatabase('xls-recovery')); await p.reload(); await new Promise((r) => setTimeout(r, 1100));
const wait = (ms) => new Promise((r) => setTimeout(r, ms)); const res = []; const ok = (n, c, x = '') => res.push(`${c ? '✅' : '❌'} ${n} ${x}`);
const go = async (a) => { await p.click('#nameBox', { clickCount: 3 }); await p.keyboard.type(a); await p.keyboard.press('Enter'); await wait(60); };
const col = (c, n, r0 = 0) => p.evaluate((c, n, r0) => Array.from({ length: n }, (_, i) => { const v = window.__xls.S.wb.getValue(window.__xls.S.si, r0 + i, c); return v && v.code ? v.code : v; }), c, n, r0);
const cmd = (name, ...a) => p.evaluate((name, a) => { window.__xls.commands[name](...a); }, name, a);
const typeCol = async (start, list) => { await go(start); for (const t of list) { await p.keyboard.type(String(t)); await p.keyboard.press('Enter'); } };
await typeCol('A1', ['Όνομα', 'Γιώργος', 'Άννα', 'Βασίλης', 'Δέσποινα', 'Έλενα', 'Άννα']);
await typeCol('B1', ['Ομάδα', 'Β', 'Α', 'Β', 'Γ', 'Α', 'Α']);
await typeCol('C1', ['Ποσό', '30', '10', '20', '5', '40', '10']);
await typeCol('D1', ['Διπλό', '=C2*2', '=C3*2', '=C4*2', '=C5*2', '=C6*2', '=C7*2']);
// 1. γρήγορη ταξινόμηση (κεφαλίδα αναγνωρίζεται)
await go('C3'); await cmd('sortDesc'); await wait(150);
ok('ταξινόμηση Ω→Α με αυτόματη κεφαλίδα', JSON.stringify(await col(2, 7)) === JSON.stringify(['Ποσό', 40, 30, 20, 10, 10, 5]), JSON.stringify(await col(2, 7)));
ok('οι τύποι ακολουθούν τη γραμμή', JSON.stringify(await col(3, 7)) === JSON.stringify(['Διπλό', 80, 60, 40, 20, 20, 10]), JSON.stringify(await col(3, 7)));
await go('A2'); await cmd('sortAsc'); await wait(150);
ok('ταξινόμηση Α→Ω (ελληνικά, τόνοι)', JSON.stringify(await col(0, 7)) === JSON.stringify(['Όνομα', 'Άννα', 'Άννα', 'Βασίλης', 'Γιώργος', 'Δέσποινα', 'Έλενα']), JSON.stringify(await col(0, 7)));
// 2. φίλτρο
await go('A1'); await p.keyboard.down('Control'); await p.keyboard.down('Shift'); await p.keyboard.press('L'); await p.keyboard.up('Shift'); await p.keyboard.up('Control'); await wait(150);
ok('Ctrl+Shift+L: φίλτρο', await p.evaluate(() => !!window.__xls.S.wb.sheets[0].props.autoFilter));
// κλικ στο κουμπί της στήλης B
const btn = await p.evaluate(() => { const r = document.getElementById('gridScroll').getBoundingClientRect(); const c = window.__xls.cellRect(0, 1); return { x: r.left + c.x + c.w - 9, y: r.top + c.y + c.h - 9 }; });
await p.mouse.click(btn.x, btn.y); await wait(200);
ok('λίστα φίλτρου με τιμές', (await p.evaluate(() => [...document.querySelectorAll('.flt-list [data-v]')].map((x) => x.dataset.v).join(','))) === 'Α,Β,Γ');
await p.screenshot({ path: '/tmp/xls-data-filter.png' });
await p.evaluate(() => { const box = document.querySelector('.flt-list'); box.querySelector('[data-all]').click(); box.querySelector('[data-v="Α"]').click(); });
await p.evaluate(() => document.querySelector('.flt-panel [data-a=ok]').click()); await wait(200);
const hidden = await p.evaluate(() => [1, 2, 3, 4, 5, 6].map((r) => !!window.__xls.S.wb.sheets[0].rows.get(r)?.hidden));
ok('φιλτράρισμα «Α»', JSON.stringify(hidden) === JSON.stringify([false, false, true, true, true, false]), JSON.stringify(hidden));
await p.evaluate(() => { window.__xls.selectCell(0, 0); }); await cmd('clearFilters'); await wait(100);
ok('απαλοιφή φίλτρου', (await p.evaluate(() => [...window.__xls.S.wb.sheets[0].rows.values()].filter((x) => x.hidden).length)) === 0);
await cmd('toggleFilter'); await wait(80);
ok('κατάργηση φίλτρου', await p.evaluate(() => !window.__xls.S.wb.sheets[0].props.autoFilter));
// 3. κατάργηση διπλοτύπων (Άννα/Α/10 εμφανίζεται δύο φορές)
await go('A2'); cmd('removeDuplicates'); await wait(250);
await p.evaluate(() => document.querySelector('dialog[open] button.primary').click()); await wait(250);
const dupMsg = await p.evaluate(() => document.querySelector('dialog[open] .dlg-b')?.textContent || '');
ok('κατάργηση διπλοτύπων', /καταργήθηκαν 1/.test(dupMsg), dupMsg); await p.evaluate(() => document.querySelector('dialog[open] button.primary').click()); await wait(100);
// 4. πίνακας
await go('A1'); await cmd('createTable'); await wait(250); await p.evaluate(() => document.querySelector('dialog[open] button.primary').click()); await wait(250);
const t = await p.evaluate(() => window.__xls.S.wb.tables[0]);
ok('δημιουργία πίνακα', t && t.name === 'Πίνακας1' && t.r2 === 5 && t.columns.join() === 'Όνομα,Ομάδα,Ποσό,Διπλό', JSON.stringify(t));
ok('καρτέλα «Σχεδίαση πίνακα»', await p.evaluate(() => !document.querySelector('[data-tab="tableDesign"]').hidden));
await p.screenshot({ path: '/tmp/xls-data-table.png' });
// αυτόματη επέκταση + υπολογιζόμενη στήλη
await go('A7'); await p.keyboard.type('Ζωή'); await p.keyboard.press('Enter'); await wait(150);
const t2 = await p.evaluate(() => window.__xls.S.wb.tables[0]); ok('αυτόματη επέκταση πίνακα', t2.r2 === 6, String(t2.r2));
ok('συνέχιση υπολογιζόμενης στήλης', (await p.evaluate(() => window.__xls.S.wb.getInput(0, 6, 3))) === '=C7*2', await p.evaluate(() => window.__xls.S.wb.getInput(0, 6, 3)));
await go('E1'); await p.keyboard.type('Φόρος'); await p.keyboard.press('Enter'); await wait(150);
ok('νέα στήλη δεξιά', (await p.evaluate(() => window.__xls.S.wb.tables[0].columns.at(-1))) === 'Φόρος');
await go('E2'); await p.keyboard.type('=[@Ποσό]*0.24'); await p.keyboard.press('Enter'); await wait(150);
const tax = await col(4, 6, 1); ok('υπολογιζόμενη στήλη με [@Ποσό]', tax.every((v, i) => typeof v === 'number') && Math.abs(tax[0] - 2.4) < 1e-9, JSON.stringify(tax));
// γραμμή συνόλων
await go('B3'); await p.evaluate(() => { const c = document.getElementById('tblTotals'); c.checked = true; c.dispatchEvent(new Event('change')); }); await wait(150);
const tot = await p.evaluate(() => [window.__xls.S.wb.getValue(0, 7, 0), window.__xls.S.wb.getInput(0, 7, 4), window.__xls.S.wb.getValue(0, 7, 4)]);
ok('γραμμή συνόλων', tot[0] === 'Σύνολο' && /SUBTOTAL\(109,\[Φόρος\]\)/.test(tot[1]) && tot[2] > 0, JSON.stringify(tot));
// 5. επικύρωση λίστας
await go('G2:G5'); cmd('validation'); await wait(250);
await p.select('dialog[open] [data-k=type]', 'list'); await wait(60);
await p.evaluate(() => { const i = document.querySelector('dialog[open] [data-k=f0]'); i.value = 'Ναι,Όχι,Ίσως'; i.dispatchEvent(new Event('input', { bubbles: true })); });
await p.click('dialog[open] [data-t=error]'); await wait(50);
await p.evaluate(() => { const i = document.querySelector('dialog[open] [data-e=text]'); i.value = 'Μόνο Ναι/Όχι/Ίσως'; i.dispatchEvent(new Event('input', { bubbles: true })); });
await p.click('dialog[open] button.primary'); await wait(150);
ok('κανόνας επικύρωσης', (await p.evaluate(() => window.__xls.S.wb.sheets[0].validations.length)) === 1);
await go('G2'); await wait(100); await p.screenshot({ path: '/tmp/xls-data-dv.png' });
const vb = await p.evaluate(() => { const r = document.getElementById('gridScroll').getBoundingClientRect(); const c = window.__xls.cellRect(1, 6); return { x: r.left + c.x + c.w + 8, y: r.top + c.y + c.h - 8 }; });
await p.mouse.click(vb.x, vb.y); await wait(150);
const items = await p.evaluate(() => [...document.querySelectorAll('.menu button')].map((b) => b.textContent));
ok('αναπτυσσόμενη λίστα', items.join() === 'Ναι,Όχι,Ίσως', items.join());
await p.evaluate(() => [...document.querySelectorAll('.menu button')][1].dispatchEvent(new MouseEvent('mousedown', { bubbles: true }))); await wait(100);
ok('επιλογή από λίστα', (await p.evaluate(() => window.__xls.S.wb.getValue(0, 1, 6))) === 'Όχι');
await go('G3'); await p.keyboard.type('Λάθος'); await p.keyboard.press('Enter'); await wait(200);
const err = await p.evaluate(() => document.querySelector('dialog[open] .dlg-b')?.textContent || '');
ok('μήνυμα σφάλματος επικύρωσης', /Μόνο Ναι\/Όχι\/Ίσως/.test(err), err);
await p.evaluate(() => document.querySelector('dialog[open] button[value=cancel]').click()); await wait(150);
ok('Άκυρο: η τιμή δεν μένει', (await p.evaluate(() => window.__xls.S.wb.getValue(0, 2, 6))) == null);
// 6. κείμενο σε στήλες
await typeCol('I1', ['Παπαδόπουλος;Γιώργος;1.234,5', 'Νικολάου;Μαρία;99']);
await go('I1:I2'); cmd('textToColumns'); await wait(250);
await p.evaluate(() => { const c = document.querySelector('dialog[open] [data-o=semi]'); c.checked = true; c.dispatchEvent(new Event('change')); });
await p.click('dialog[open] button.primary'); await wait(250);
const ttc = await p.evaluate(() => [0, 1, 2].map((c) => window.__xls.S.wb.getValue(0, 0, 8 + c)));
ok('κείμενο σε στήλες με «;» και δεκαδικό κόμμα', JSON.stringify(ttc) === JSON.stringify(['Παπαδόπουλος', 'Γιώργος', 1234.5]), JSON.stringify(ttc));
// 7. αναζήτηση στόχου: L1 = 1000, L2 = L1*1.05^5 → πόσο πρέπει L1 για L2=2000
await go('L1'); await p.keyboard.type('1000'); await p.keyboard.press('Enter'); await p.keyboard.type('=L1*1.05^5'); await p.keyboard.press('Enter');
await go('L2'); cmd('goalSeek'); await wait(250);
await p.evaluate(() => { const f = document.querySelector('dialog[open] [name=to]'); f.value = '2000'; const g = document.querySelector('dialog[open] [name=by]'); g.value = '$L$1'; });
await p.click('dialog[open] button.primary'); await wait(400); await p.click('dialog[open] button.primary'); await wait(200);
const gs = await p.evaluate(() => [window.__xls.S.wb.getValue(0, 0, 11), window.__xls.S.wb.getValue(0, 1, 11)]);
ok('αναζήτηση στόχου', Math.abs(gs[1] - 2000) < 0.01 && Math.abs(gs[0] - 2000 / 1.05 ** 5) < 0.01, JSON.stringify(gs));
// 8. επίλυση: max 3x+5y, x<=4, 2y<=12, 3x+2y<=18
await go('N1'); for (const t of ['0', '0']) { await p.keyboard.type(t); await p.keyboard.press('Tab'); }
await go('N2'); await p.keyboard.type('=3*N1+5*O1'); await p.keyboard.press('Enter'); await p.keyboard.type('=2*O1'); await p.keyboard.press('Enter'); await p.keyboard.type('=3*N1+2*O1'); await p.keyboard.press('Enter');
await go('N2'); cmd('solver'); await wait(250);
await p.evaluate(() => { const v = document.querySelector('dialog[open] [data-k=vars]'); v.value = '$N$1:$O$1'; v.dispatchEvent(new Event('input')); });
const addCons = async (lhs, op, rhs) => { await p.evaluate(() => document.querySelector('dialog[open] [data-a=add]').click()); await wait(200); await p.evaluate((lhs, op, rhs) => { const d = [...document.querySelectorAll('dialog[open]')].at(-1); d.querySelector('[name=lhs]').value = lhs; d.querySelector('[name=op]').value = op; d.querySelector('[name=rhs]').value = rhs; d.querySelector('button.primary').click(); }, lhs, op, rhs); await wait(150); };
await addCons('$N$1', '<=', '4'); await addCons('$N$3', '<=', '12'); await addCons('$N$4', '<=', '18');
await p.screenshot({ path: '/tmp/xls-data-solver.png' });
await p.evaluate(() => document.querySelector('dialog[open] button.primary').click()); await wait(800);
const sres = await p.evaluate(() => document.querySelector('dialog[open] .dlg-b')?.textContent || '');
await p.screenshot({ path: '/tmp/xls-data-solver-res.png' });
await p.evaluate(() => document.querySelector('dialog[open] button.primary').click()); await wait(200);
const sol = await p.evaluate(() => [window.__xls.S.wb.getValue(0, 0, 13), window.__xls.S.wb.getValue(0, 0, 14), window.__xls.S.wb.getValue(0, 1, 13)]);
ok('επίλυση γραμμικού προβλήματος', /βρήκε λύση/.test(sres) && Math.abs(sol[0] - 2) < 1e-6 && Math.abs(sol[1] - 6) < 1e-6 && Math.abs(sol[2] - 36) < 1e-6, JSON.stringify(sol) + ' ' + sres.slice(0, 80));
ok('χωρίς σφάλματα JavaScript', !errs.length, errs.join(' | '));
console.log(res.join('\n')); await b.close();
