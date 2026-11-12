// Φάση 14: Power Query (από CSV/πίνακα, επεξεργαστής, φόρτωση, ανανέωση) και μοντέλο δεδομένων (σχέσεις, μέτρα, συγκεντρωτικός) (http://localhost:4175).
import puppeteer from 'puppeteer-core';
import fs from 'node:fs';
const b = await puppeteer.launch({ executablePath: '/usr/bin/google-chrome', args: ['--no-sandbox'], headless: 'new', protocolTimeout: 30000 });
const wait = (ms) => new Promise((r) => setTimeout(r, ms));
const p = await b.newPage(); await p.setViewport({ width: 1400, height: 900 });
const errs = []; p.on('pageerror', (e) => errs.push(e.message)); p.on('console', (m) => { if (m.type() === 'error') errs.push(m.text()); });
await p.goto('http://localhost:4175/'); await wait(1500);
let fail = 0; const ok = (c, m) => { console.log((c ? 'ok   ' : 'FAIL ') + m); if (!c) fail++; };
const discard = async () => { await wait(150); await p.evaluate(() => { const x = [...document.querySelectorAll('dialog[open] button')].find((y) => /Χωρίς αποθήκευση/.test(y.textContent)); x?.click(); }); await wait(250); };
const fresh = async () => { await p.evaluate(() => { window.__xls.commands.newBook(); }); await discard(); };
const clickA = (sel) => p.evaluate((sel) => document.querySelector(sel).click(), sel);
const fillDlg = (vals) => p.evaluate((vals) => { const ds = [...document.querySelectorAll('dialog[open]')]; const d = ds[ds.length - 1]; for (const [k, v] of Object.entries(vals)) { const el = d.querySelector(`[name="${k}"]`); el.value = v; el.dispatchEvent(new Event('change', { bubbles: true })); } d.querySelector('.pbtn.primary').click(); }, vals);
const toastText = () => p.evaluate(() => [...document.querySelectorAll('#toasts .toast')].map((t) => t.textContent).join(' | '));

// 1. Από κείμενο/CSV
await fresh();
fs.writeFileSync('/tmp/pq-sales.csv', 'Ημερομηνία;Πελάτης;Είδος;Ποσό\n05/01/2026;Αλφα;Καφές;10,5\n06/01/2026;Βήτα;Τσάι;4\n01/02/2026;Αλφα;Καφές;7\n03/02/2026; γάμμα ;Χυμός;12\n');
const [fc] = await Promise.all([p.waitForFileChooser(), p.evaluate(() => { window.__xls.commands.pqFromCsv(); })]);
await fc.accept(['/tmp/pq-sales.csv']); await wait(500);
const st0 = await p.evaluate(() => [...document.querySelectorAll('.pq-steps li span')].map((x) => x.textContent));
ok(st0[0] === 'Προαγωγή κεφαλίδων' && /Αλλαγή τύπου/.test(st0[1] || ''), 'αρχικά βήματα: ' + st0.join(' / '));
const hdr = await p.evaluate(() => [...document.querySelectorAll('.pq-grid th[data-c]')].map((x) => x.textContent));
ok(hdr.join(',') === 'Ημερομηνία,Πελάτης,Είδος,Ποσό', 'κεφαλίδες προεπισκόπησης');
await p.screenshot({ path: '/tmp/ui-pq1.png' });
// περικοπή + Κεφαλαίο Πρώτο στο «Πελάτης»
await clickA('.pq-grid th[data-c="Πελάτης"]'); await wait(80);
await clickA('.pq-b[data-a=format]'); await wait(200); await fillDlg({}); await wait(150);
await clickA('.pq-b[data-a=format]'); await wait(200); await p.evaluate(() => { const d = [...document.querySelectorAll('dialog[open]')].pop(); d.querySelector('[value=proper]').checked = true; d.querySelector('.pbtn.primary').click(); }); await wait(150);
// φίλτρο Ποσό > 5 και ταξινόμηση φθίνουσα
await clickA('.pq-grid th[data-c="Ποσό"]'); await wait(80);
await clickA('.pq-b[data-a=filter]'); await wait(200); await fillDlg({ cmp: 'gt', value: '5' }); await wait(150);
await clickA('.pq-b[data-a=sortDesc]'); await wait(150);
// προσαρμοσμένη στήλη
await clickA('.pq-b[data-a=add]'); await wait(200); await fillDlg({ name: 'ΦΠΑ', f: 'ROUND([Ποσό]*0,24; 2)' }); await wait(200);
let prev = await p.evaluate(() => [...document.querySelectorAll('.pq-grid tbody tr')].map((tr) => [...tr.querySelectorAll('td')].slice(1).map((td) => td.textContent)));
ok(prev.length === 3 && prev[0][1] === 'Γάμμα' && prev[0][3] === '12' && prev[0][4] === '2.88' && prev[2][3] === '7', 'προεπισκόπηση μετά τα βήματα ' + JSON.stringify(prev.map((r) => [r[1], r[3], r[4]])));
// προβολή ενδιάμεσου βήματος και διαγραφή βήματος
await p.evaluate(() => document.querySelector('.pq-steps li[data-i="1"]').click()); await wait(120);
ok(await p.evaluate(() => document.querySelectorAll('.pq-grid tbody tr').length === 4), 'προβολή ενδιάμεσου βήματος (4 γραμμές)');
await p.evaluate(() => document.querySelector('.pq-steps li[data-i="7"]').click()); await wait(100);
await p.screenshot({ path: '/tmp/ui-pq2.png' });
await p.evaluate(() => { document.querySelector('.pq-name').value = 'Πωλήσεις'; document.querySelector('.pq-dlg [data-a=load]').click(); }); await wait(500);
const loaded = await p.evaluate(() => { const { S } = window.__xls; const t = S.wb.tables.find((x) => x.name === 'Πωλήσεις'); return [S.wb.sheets[S.si].name, t && [t.r1, t.c1, t.r2, t.c2], S.wb.getValue(S.si, 0, 4), S.wb.getValue(S.si, 1, 1), S.wb.getValue(S.si, 1, 4), S.wb.styles[S.wb.sheets[S.si].cell(1, 0)?.s]?.numFmt, S.wb.queries.length]; });
ok(loaded[0] === 'Πωλήσεις' && JSON.stringify(loaded[1]) === '[0,0,3,4]' && loaded[2] === 'ΦΠΑ' && loaded[3] === 'Γάμμα' && loaded[4] === 2.88 && loaded[5] === 'd/m/yyyy' && loaded[6] === 1, 'φόρτωση σε φύλλο ως πίνακας ' + JSON.stringify(loaded));
await p.screenshot({ path: '/tmp/ui-pq3.png' });
// αναίρεση φόρτωσης και επανάληψη
await p.evaluate(() => window.__xls.commands.undo()); await wait(150);
ok(await p.evaluate(() => !window.__xls.S.wb.queries?.length && !window.__xls.S.wb.tables.length), 'αναίρεση φόρτωσης');
await p.evaluate(() => window.__xls.commands.redo()); await wait(150);
// ανανέωση μετά από αλλαγή της προέλευσης (στον browser η προέλευση κρατιέται στο βιβλίο)
await p.evaluate(() => { const q = window.__xls.S.wb.queries[0]; q.source.text += '04/02/2026;Δέλτα;Καφές;30\n'; });
await p.evaluate(() => { window.__xls.commands.pqManage(); }); await wait(250);
ok(await p.evaluate(() => /Φορτώθηκε στο «Πωλήσεις»/.test(document.querySelector('.pq-list').textContent)), 'λίστα «Ερωτήματα και συνδέσεις»');
await p.evaluate(() => document.querySelector('.pq-list [data-a=refresh]').click()); await wait(400);
const ref = await p.evaluate(() => { const { S } = window.__xls; const t = S.wb.tables.find((x) => x.name === 'Πωλήσεις'); return [t.r2, S.wb.getValue(S.wb.sheetIndex('Πωλήσεις'), 1, 1), S.wb.getValue(S.wb.sheetIndex('Πωλήσεις'), 1, 3)]; });
ok(ref[0] === 4 && ref[1] === 'Δέλτα' && ref[2] === 30, 'ανανέωση ερωτήματος ' + JSON.stringify(ref));
await p.evaluate(() => document.querySelector('.pq-list-dlg [data-a=close]').click()); await wait(150);

// 2. Από πίνακα + συγχώνευση ερωτημάτων
await p.evaluate(() => { const { S } = window.__xls; S.doc.structural('δοκιμή', () => { S.wb.addSheet('Πελάτες'); const si = S.wb.sheetIndex('Πελάτες'); [['Πελάτης', 'Πόλη'], ['Αλφα', 'Αθήνα'], ['Βήτα', 'Πάτρα'], ['Γάμμα', 'Αθήνα'], ['Δέλτα', 'Βόλος']].forEach((r, i) => r.forEach((v, j) => S.wb.setCell(si, i, j, { v, f: null, s: 0 }))); S.wb.tables.push({ name: 'Πελάτες', sheet: si, r1: 0, c1: 0, r2: 4, c2: 1, header: true, totals: false, columns: ['Πελάτης', 'Πόλη'], style: 'TableStyleMedium2', rowStripes: true, filter: true, filterCols: {} }); }); window.__xls.activateSheet(S.wb.sheetIndex('Πελάτες')); window.__xls.selectCell(1, 0); });
await wait(150);
await p.evaluate(() => { window.__xls.commands.pqFromTable(); }); await wait(300);
ok(await p.evaluate(() => /πίνακας Πελάτες/.test(document.querySelector('.pq-src').textContent)), 'ερώτημα από πίνακα');
await p.evaluate(() => document.querySelector('.pq-dlg [data-a=saveOnly]').click()); await wait(300);
await p.evaluate(() => { window.__xls.commands.pqManage(); }); await wait(250);
await p.evaluate(() => { [...document.querySelectorAll('.pq-list li')].find((li) => /Πωλήσεις/.test(li.textContent)).querySelector('[data-a=edit]').click(); }); await wait(300);
await clickA('.pq-grid th[data-c="Πελάτης"]'); await wait(80);
await clickA('.pq-b[data-a=join]'); await wait(200); await fillDlg({ w: 'Πελάτες', oc: 'Πελάτης', take: 'Πόλη' }); await wait(200);
const joined = await p.evaluate(() => [...document.querySelectorAll('.pq-grid tbody tr')].map((tr) => tr.lastElementChild.textContent));
ok(JSON.stringify(joined) === JSON.stringify(['Βόλος', 'Αθήνα', 'Αθήνα', 'Αθήνα']), 'συγχώνευση με το ερώτημα «Πελάτες» ' + JSON.stringify(joined));
await p.evaluate(() => document.querySelector('.pq-dlg [data-a=load]').click()); await wait(400);
ok(await p.evaluate(() => { const { S } = window.__xls; const si = S.wb.sheetIndex('Πωλήσεις'); return S.wb.getValue(si, 0, 5) === 'Πελάτες.Πόλη' && S.wb.tables.find((x) => x.name === 'Πωλήσεις').c2 === 5; }), 'η επεξεργασία ανανεώνει τον ίδιο πίνακα');

// 3. Μοντέλο δεδομένων
await p.evaluate(() => { window.__xls.commands.dataModel(); }); await wait(300);
for (const t of ['Πωλήσεις', 'Πελάτες']) { await p.evaluate((t) => { const cb = document.querySelector(`.dm-dlg [data-t="${t}"]`); cb.checked = true; cb.dispatchEvent(new Event('change', { bubbles: true })); }, t); await wait(150); }
ok(await p.evaluate(() => window.__xls.S.wb.model.tables.length === 2), 'πίνακες στο μοντέλο');
await p.evaluate(() => document.querySelector('.dm-dlg [data-tab=rels]').click()); await wait(100);
await p.evaluate(() => document.querySelector('.dm-dlg [data-a=detect]').click()); await wait(200);
const rels = await p.evaluate(() => window.__xls.S.wb.model.rels.map((r) => `${r.from.table}[${r.from.col}]→${r.to.table}[${r.to.col}]`));
ok(JSON.stringify(rels) === JSON.stringify(['Πωλήσεις[Πελάτης]→Πελάτες[Πελάτης]']), 'αυτόματος εντοπισμός σχέσης ' + JSON.stringify(rels));
await p.evaluate(() => document.querySelector('.dm-dlg [data-tab=measures]').click()); await wait(100);
await p.evaluate(() => document.querySelector('.dm-dlg [data-a=newM]').click()); await wait(250);
await fillDlg({ name: 'Έσοδα', table: 'Πωλήσεις', f: 'SUM(Πωλήσεις[Ποσό])', fmt: '#,##0.00' }); await wait(300);
await p.evaluate(() => document.querySelector('.dm-dlg [data-a=newM]').click()); await wait(250);
await fillDlg({ name: 'Μέσο', table: 'Πωλήσεις', f: 'DIVIDE([Έσοδα]; COUNTROWS(Πωλήσεις))' }); await wait(300);
ok(await p.evaluate(() => window.__xls.S.wb.model.measures.map((m) => m.name).join() === 'Έσοδα,Μέσο'), 'μέτρα DAX ' + await toastText());
await p.screenshot({ path: '/tmp/ui-dm.png' });
await p.evaluate(() => document.querySelector('.dm-dlg [data-a=pivot]').click()); await wait(300);
await fillDlg({ b: 'Πωλήσεις' }); await wait(500);
ok(await p.evaluate(() => /ΜΟΝΤΕΛΟ:Πωλήσεις/.test(window.__xls.S.wb.sheets[window.__xls.S.si].pivots?.[0]?.source || '')), 'συγκεντρωτικός από το μοντέλο');
const fields = await p.evaluate(() => [...document.querySelectorAll('.pv-fields [data-f]')].map((x) => x.dataset.f));
ok(fields.includes('Πελάτες[Πόλη]') && fields.includes('Έσοδα') && fields.includes('Μέσο'), 'λίστα πεδίων με σχετικό πίνακα και μέτρα ' + JSON.stringify(fields) + await p.evaluate(() => JSON.stringify([window.__xls.S.wb.model, window.__xls.S.wb.sheets[window.__xls.S.si].pivots?.[0]?.source])));
for (const f of ['Πελάτες[Πόλη]', 'Έσοδα', 'Μέσο']) { await p.evaluate((f) => { const cb = document.querySelector(`.pv-fields [data-f="${f}"]`); cb.checked = true; cb.dispatchEvent(new Event('change', { bubbles: true })); }, f); await wait(250); }
const pvv = await p.evaluate(() => { const { S } = window.__xls; const out = []; for (let r = 0; r < 10; r++) out.push([S.wb.getValue(S.si, r, 0), S.wb.getValue(S.si, r, 1), S.wb.getValue(S.si, r, 2)]); return out; });
const row = (l) => pvv.find((r) => r[0] === l) || [];
ok(row('Αθήνα')[1] === 29.5 && row('Βόλος')[1] === 30 && Math.abs(row('Αθήνα')[2] - 29.5 / 3) < 1e-9 && /Γενικό/.test(pvv.find((r) => /Γενικό/.test(r[0] || ''))?.[0] || '') && pvv.find((r) => /Γενικό/.test(r[0] || ''))[1] === 59.5, 'τιμές μέτρων ανά πόλη ' + JSON.stringify(pvv.filter((r) => r[0] != null)));
await p.screenshot({ path: '/tmp/ui-dm2.png' });

ok(!errs.length, 'χωρίς σφάλματα κονσόλας ' + errs.join(' / '));
await b.close();
console.log(fail ? `${fail} αποτυχίες` : 'όλα εντάξει'); process.exit(fail ? 1 : 0);
