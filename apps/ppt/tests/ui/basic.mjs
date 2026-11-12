// Βασικές δοκιμές της διεπαφής (έκδοση browser με VITE_SELFTEST=1, http://localhost:4177): κείμενο, λίστες, σχήματα, θέματα, μεταβάσεις, προβολή.
import puppeteer from 'puppeteer-core';
import fs from 'node:fs';
const b = await puppeteer.launch({ executablePath: '/usr/bin/google-chrome', args: ['--no-sandbox'], headless: 'new' });
const p = await b.newPage(); await p.setViewport({ width: 1400, height: 880 });
p.on('response', (r) => { if (r.status() >= 400) console.log('404', r.url()); }); const errs = []; p.on('pageerror', (e) => errs.push(e.message)); p.on('console', (m) => { if (m.type() === 'error') errs.push(m.text()); });
const wait = (ms) => new Promise((r) => setTimeout(r, ms));
const res = []; const ok = (n, c, x = '') => res.push(`${c ? '✅' : '❌'} ${n} ${x}`);
await p.goto('http://localhost:4177/'); await wait(1200);
await p.evaluate(() => indexedDB.deleteDatabase('ppt-recovery')); await p.reload(); await wait(1200);
const box = async (sel) => p.evaluate((s) => { const r = document.querySelector(s).getBoundingClientRect(); return { x: r.x, y: r.y, w: r.width, h: r.height }; }, sel);
let st = await box('#slideCanvas');
// κλικ στον τίτλο και πληκτρολόγηση
await p.mouse.click(st.x + st.w / 2, st.y + st.h * 0.4); await wait(200);
await p.keyboard.type('Ετήσια αναφορά 2026'); await wait(300);
await p.keyboard.press('Escape'); await wait(200);
const t1 = await p.evaluate(() => window.__ppt.S.pres.slides[0].shapes[0].text.paras.map((q) => q.runs.map((r) => r.t).join('')).join('|'));
ok('πληκτρολόγηση τίτλου', t1 === 'Ετήσια αναφορά 2026', t1);
await p.mouse.click(st.x + st.w / 2, st.y + st.h * 0.62); await wait(200); await p.keyboard.type('Ομάδα έργου'); await p.keyboard.press('Escape'); await wait(200);
// νέα διαφάνεια
await p.keyboard.down('Control'); await p.keyboard.press('m'); await p.keyboard.up('Control'); await wait(400);
ok('νέα διαφάνεια (Ctrl+M)', await p.evaluate(() => window.__ppt.S.pres.slides.length === 2 && window.__ppt.S.cur === 1));
await p.mouse.click(st.x + st.w / 2, st.y + st.h * 0.15); await wait(150); await p.keyboard.type('Στόχοι'); await p.keyboard.press('Escape'); await wait(150);
await p.mouse.click(st.x + st.w / 2, st.y + st.h * 0.5); await wait(150);
await p.keyboard.type('Αύξηση πωλήσεων'); await p.keyboard.press('Enter'); await p.keyboard.press('Tab'); await p.keyboard.type('κατά 15%'); await p.keyboard.press('Enter'); await p.keyboard.down('Shift'); await p.keyboard.press('Tab'); await p.keyboard.up('Shift'); await p.keyboard.type('Νέες αγορές');
await wait(300);
const body = await p.evaluate(() => window.__ppt.S.pres.slides[1].shapes[1].text.paras.map((q) => `${q.lvl || 0}:${q.runs.map((r) => r.t).join('')}`).join('|'));
ok('λίστα με επίπεδα (Tab/Shift+Tab)', body === '0:Αύξηση πωλήσεων|1:κατά 15%|0:Νέες αγορές', body);
// έντονα σε λέξη
await p.keyboard.down('Shift'); for (let i = 0; i < 6; i++) await p.keyboard.press('ArrowLeft'); await p.keyboard.up('Shift');
await p.keyboard.down('Control'); await p.keyboard.press('b'); await p.keyboard.up('Control'); await wait(250);
const bold = await p.evaluate(() => window.__ppt.S.pres.slides[1].shapes[1].text.paras[2].runs.map((r) => `${r.t}${r.b ? '*' : ''}`).join('/'));
ok('έντονα στην επιλογή (Ctrl+B)', bold === 'Νέες /αγορές*', bold);
await p.keyboard.press('Escape'); await wait(200);
await p.screenshot({ path: '/tmp/ppt2.png' });
// σχήμα: μενού σχημάτων → σύρσιμο
await p.click('[data-tab="insert"]'); await wait(100);
await p.click('[data-panel="insert"] [data-menu="shapesMenu"]'); await wait(200);
await p.click('.menu .shape-grid button[title="Στρογγυλεμένο ορθογώνιο"]'); await wait(100);
await p.mouse.move(st.x + st.w * 0.65, st.y + st.h * 0.6); await p.mouse.down(); await p.mouse.move(st.x + st.w * 0.9, st.y + st.h * 0.85, { steps: 5 }); await p.mouse.up(); await wait(300);
const shp = await p.evaluate(() => window.__ppt.S.pres.slides[1].shapes.at(-1));
ok('σχεδίαση σχήματος', shp.geom === 'roundRect' && shp.w > 150, `${shp.geom} ${Math.round(shp.w)}x${Math.round(shp.h)}`);
await p.keyboard.press('F2'); await p.keyboard.type('Κείμενο σε σχήμα'); await wait(300); 
ok('πληκτρολόγηση σε επιλεγμένο σχήμα', await p.evaluate(() => window.__ppt.S.pres.slides[1].shapes.at(-1).text.paras[0].runs[0].t === 'Κείμενο σε σχήμα'));
// μετακίνηση με σύρσιμο (πρώτα έξοδος από την επεξεργασία κειμένου)
await p.keyboard.press('Escape'); await wait(200);
const before = await p.evaluate(() => window.__ppt.S.pres.slides[1].shapes.at(-1).x); Object.assign(st, await box('#slideCanvas'));
await p.mouse.move(st.x + st.w * 0.7, st.y + st.h * 0.65); await p.mouse.down(); await p.mouse.move(st.x + st.w * 0.6, st.y + st.h * 0.65, { steps: 6 }); await p.mouse.up(); await wait(200);
const after = await p.evaluate(() => window.__ppt.S.pres.slides[1].shapes.at(-1).x);
ok('μετακίνηση με σύρσιμο', after < before - 50, `${Math.round(before)}→${Math.round(after)}`);
// αναίρεση
await p.keyboard.down('Control'); await p.keyboard.press('z'); await p.keyboard.up('Control'); await wait(200);
ok('αναίρεση μετακίνησης', Math.abs(await p.evaluate(() => window.__ppt.S.pres.slides[1].shapes.at(-1).x) - before) < 0.5);
// θέμα
await p.click('[data-tab="design"]'); await wait(300);
await p.click('#themeGal .gal-item:nth-child(2)'); await wait(400);
ok('θέμα «Πρίσμα»', await p.evaluate(() => window.__ppt.S.pres.theme.id === 'facet'));
await p.screenshot({ path: '/tmp/ppt3.png' });
// μετάβαση
await p.click('[data-tab="transitions"]'); await wait(200); await p.click('#transGal [data-trans="push"]'); await wait(1200);
ok('μετάβαση', await p.evaluate(() => window.__ppt.S.pres.slides[1].transition?.type === 'push'));
// αποθήκευση/άνοιγμα .pptx
fs.writeFileSync('/tmp/ppt-ui.json', await p.evaluate(() => JSON.stringify(window.__ppt.S.pres)));
// προβολή
await p.keyboard.press('F5'); await wait(600);
ok('προβολή παρουσίασης', await p.evaluate(() => !!document.querySelector('.show')));
await p.screenshot({ path: '/tmp/ppt4.png' });
await p.keyboard.press('ArrowRight'); await wait(1200); await p.screenshot({ path: '/tmp/ppt5.png' });
await p.keyboard.press('Escape'); await wait(300);
ok('έξοδος από προβολή', await p.evaluate(() => !document.querySelector('.show')));
console.log(res.join('\n')); console.log(errs.join('\n') || 'no errors');
await b.close();
