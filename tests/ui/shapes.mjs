// Φάση 10: σχήματα, πλαίσια κειμένου, εικόνες, SmartArt, στοιχεία ελέγχου φόρμας (http://localhost:4175).
import puppeteer from 'puppeteer-core';
const b = await puppeteer.launch({ executablePath: '/usr/bin/google-chrome', args: ['--no-sandbox'], headless: 'new', protocolTimeout: 30000 });
const wait = (ms) => new Promise((r) => setTimeout(r, ms));
const p = await b.newPage(); await p.setViewport({ width: 1400, height: 860 });
const errs = []; p.on('pageerror', (e) => errs.push(e.message)); p.on('console', (m) => { if (m.type() === 'error') errs.push(m.text()); });
await p.goto('http://localhost:4175/'); await wait(1500);
let fail = 0; const ok = (c, m) => { console.log((c ? 'ok   ' : 'FAIL ') + m); if (!c) fail++; };
const discard = async () => { await wait(150); await p.evaluate(() => { const x = [...document.querySelectorAll('dialog[open] button')].find((y) => /Χωρίς αποθήκευση/.test(y.textContent)); x?.click(); }); await wait(250); };
await p.evaluate(() => { window.__xls.commands.newBook(); }); await discard();
const shapes = () => p.evaluate(() => window.__xls.S.wb.sheets[0].shapes.map((s) => ({ kind: s.kind, geom: s.geom, text: s.text, w: s.w, h: s.h, ctl: s.ctl, anchor: s.anchor, rot: s.rot })));
const down = (sel) => p.evaluate((sel) => document.querySelector(sel).dispatchEvent(new MouseEvent('mousedown', { bubbles: true })), sel);
// 1. σχήμα με σχεδίαση και κείμενο
await p.evaluate(() => document.querySelector('[data-tab="insert"]').click()); await down('[data-menu="shapesMenu"]'); await wait(150);
await p.evaluate(() => [...document.querySelectorAll('.menu .menu-tile')].find((x) => x.title === 'Έλλειψη').dispatchEvent(new MouseEvent('mousedown', { bubbles: true }))); await wait(150);
await p.mouse.move(300, 330); await p.mouse.down(); await p.mouse.move(460, 420, { steps: 5 }); await p.mouse.up(); await wait(200);
let s = await shapes(); ok(s.length === 1 && s[0].geom === 'ellipse' && Math.abs(s[0].w - 160) < 2 && Math.abs(s[0].h - 90) < 2, 'σχεδίαση έλλειψης 160×90');
ok(await p.evaluate(() => !document.querySelector('[data-tab="shapeFormat"]').hidden), 'εμφανίζεται η καρτέλα «Μορφή σχήματος»');
await p.keyboard.press('F2'); await wait(100); await p.keyboard.type('Hello'); await p.keyboard.press('Escape'); await wait(200);
s = await shapes(); ok(s[0].text === 'Hello', 'κείμενο μέσα στο σχήμα: ' + s[0].text);
// μετακίνηση με βέλη, αναίρεση
await p.evaluate(() => { const el = document.querySelector('.shp'); el.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, clientX: 380, clientY: 375, button: 0 })); window.dispatchEvent(new MouseEvent('mouseup', { bubbles: true })); }); await wait(100);
const before = (await shapes())[0].anchor; await p.keyboard.press('ArrowRight'); await p.keyboard.press('ArrowRight'); await wait(100);
const after = (await shapes())[0].anchor; ok(Math.abs((after.dx + after.c * 64) - (before.dx + before.c * 64) - 2) < 0.6, 'μετακίνηση με βέλη (+2 px)');
await p.evaluate(() => window.__xls.commands.undo()); await p.evaluate(() => window.__xls.commands.undo()); await wait(100);
ok(JSON.stringify((await shapes())[0].anchor) === JSON.stringify(before), 'αναίρεση μετακίνησης');
// χρώμα γεμίσματος από την καρτέλα
await p.evaluate(() => { document.querySelector('[data-tab="shapeFormat"]').click(); }); await down('[data-panel="shapeFormat"] [data-menu="spFillMenu"]'); await wait(150);
await p.evaluate(() => document.querySelector('.menu .palette span[title="#ff0000"]').dispatchEvent(new MouseEvent('mousedown', { bubbles: true }))); await wait(150);
ok(await p.evaluate(() => window.__xls.S.wb.sheets[0].shapes[0].fill) === '#ff0000', 'γέμισμα κόκκινο');
await p.keyboard.press('Delete'); await wait(100); ok((await shapes()).length === 0, 'διαγραφή με Delete');
// 2. εικόνα (από αρχείο)
await p.evaluate(async () => { const r = await fetch('/logo.png'); const bl = await r.blob(); const f = new File([bl], 'λογότυπο.png', { type: 'image/png' }); const dt = new DataTransfer(); dt.items.add(f); const el = document.querySelector('#gridWrap'); el.dispatchEvent(new DragEvent('drop', { bubbles: true, cancelable: true, dataTransfer: dt, clientX: 300, clientY: 400 })); }); await wait(500);
s = await shapes(); ok(s.length === 1 && s[0].kind === 'image' && s[0].w === 256, 'εικόνα με μεταφορά αρχείου ' + JSON.stringify(s[0] && [s[0].w, s[0].h]));
ok(await p.evaluate(() => { const i = document.querySelector('.shp-img'); return i && i.complete && i.naturalWidth === 256; }), 'η εικόνα εμφανίζεται');
await p.evaluate(() => window.__xls.commands.spDelete());
// 3. SmartArt
await p.evaluate(() => { window.__xls.selectCell(1, 1); window.__xls.commands.insertSmartArt(); }); await wait(300);
await p.evaluate(() => { document.querySelector('[data-l="hierarchy"]').click(); const t = document.querySelector('.sa-text'); t.value = 'Διευθυντής\n\tΠωλήσεις\n\t\tΒόρεια\n\tΛογιστήριο'; t.dispatchEvent(new Event('input')); document.querySelector('dialog .pbtn.primary').click(); }); await wait(300);
s = await shapes(); ok(s.length === 1 && s[0].kind === 'smartart', 'SmartArt οργανόγραμμα');
ok(await p.evaluate(() => document.querySelectorAll('.shp .shp-child').length >= 4), 'απεικόνιση SmartArt: ' + await p.evaluate(() => document.querySelectorAll('.shp .shp-child').length) + ' σχήματα');
await p.screenshot({ path: '/tmp/ui-shapes-smart.png' });
await p.evaluate(() => window.__xls.commands.spDelete());
// 4. στοιχεία ελέγχου
await p.evaluate(() => { const { S } = window.__xls; S.wb.setInput(0, 0, 0, 'Μήλα'); S.wb.setInput(0, 1, 0, 'Αχλάδια'); S.wb.setInput(0, 2, 0, 'Κεράσια'); });
const addCtl = async (i, x, y) => { await p.evaluate(() => document.querySelector('[data-tab="developer"]').click()); await down('[data-menu="controlsMenu"]'); await wait(120); await p.evaluate((i) => document.querySelectorAll('.menu button')[i].dispatchEvent(new MouseEvent('mousedown', { bubbles: true })), i); await wait(120); await p.mouse.click(x, y); await wait(200); };
await addCtl(1, 400, 300); // πλαίσιο ελέγχου
await p.evaluate(() => { const S = window.__xls.S; const x = S.wb.sheets[0].shapes.at(-1); x.ctl.link = "=Φύλλο1!$C$1"; }); await p.mouse.click(900, 700); await wait(100);
await p.evaluate(() => window.__xls.commands.refreshAll()); await wait(150);
await p.mouse.click(408, 311); await wait(200);
ok(await p.evaluate(() => window.__xls.S.wb.getValue(0, 0, 2)) === true, 'πλαίσιο ελέγχου → C1 = TRUE');
await p.mouse.click(408, 311); await wait(200);
ok(await p.evaluate(() => window.__xls.S.wb.getValue(0, 0, 2)) === false, 'δεύτερο κλικ → C1 = FALSE');
await addCtl(3, 400, 380); // σύνθετο πλαίσιο
await p.evaluate(() => { const S = window.__xls.S; const x = S.wb.sheets[0].shapes.at(-1); x.ctl.link = "=Φύλλο1!$D$1"; x.ctl.range = "=Φύλλο1!$A$1:$A$3"; }); await p.mouse.click(900, 700); await p.evaluate(() => window.__xls.commands.refreshAll()); await wait(200);
ok(await p.evaluate(() => document.querySelectorAll('.ctl-combo option').length) === 4, 'σύνθετο πλαίσιο: 3 στοιχεία από A1:A3');
await p.evaluate(() => { const s = document.querySelector('.ctl-combo'); s.value = '2'; s.dispatchEvent(new Event('change', { bubbles: true })); }); await wait(200);
ok(await p.evaluate(() => window.__xls.S.wb.getValue(0, 0, 3)) === 2, 'επιλογή «Αχλάδια» → D1 = 2');
await addCtl(5, 600, 300); // κουμπί περιστροφής
await p.evaluate(() => { const S = window.__xls.S; const x = S.wb.sheets[0].shapes.at(-1); x.ctl.link = "=Φύλλο1!$E$1"; x.ctl.min = 0; x.ctl.max = 3; }); await p.mouse.click(900, 700); await p.evaluate(() => window.__xls.commands.refreshAll()); await wait(200);
for (let i = 0; i < 5; i++) { await p.evaluate(() => { const b = document.querySelector('.ctl-spin [data-d="1"]'); b.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, button: 0 })); }); await wait(80); }
ok(await p.evaluate(() => window.__xls.S.wb.getValue(0, 0, 4)) === 3, 'κουμπί περιστροφής: 5 κλικ με μέγιστο 3 → E1 = 3');
// 6. εκτύπωση: τα σχήματα σχεδιάζονται στη σελίδα
await p.evaluate(() => { window.__xls.selectCell(5, 1); window.__xls.commands.insertSmartArt(); }); await wait(300); await p.evaluate(() => document.querySelector('dialog .pbtn.primary').click()); await wait(200);
await p.evaluate(() => window.__xls.commands.openPrint()); await wait(1200);
await p.screenshot({ path: '/tmp/ui-shapes-print.png' });
const ink = await p.evaluate(() => { const c = document.querySelector('.pr-canvas canvas'); const d = c.getContext('2d').getImageData(0, 0, c.width, c.height).data; let g = 0; for (let i = 0; i < d.length; i += 4) if (d[i + 1] > d[i] + 30 && d[i + 1] > d[i + 2] + 20) g++; return g; });
ok(ink > 500, 'προεπισκόπηση εκτύπωσης με το SmartArt (πράσινα pixel: ' + ink + ')');
await p.evaluate(() => window.__xls.commands.closeBackstage());
ok(errs.length === 0, 'χωρίς σφάλματα JS ' + errs.join(' | '));
await b.close(); process.exit(fail ? 1 : 0);
