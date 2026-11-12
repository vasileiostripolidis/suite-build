// Πολλαπλή επιλογή διαφανειών (Ctrl/Shift), όπως στο PowerPoint: διαγραφή, διπλότυπο, απόκρυψη, μετακίνηση, διάταξη, μετάβαση.
import puppeteer from 'puppeteer-core';
const b = await puppeteer.launch({ executablePath: '/usr/bin/google-chrome', args: ['--no-sandbox'], headless: 'new' });
const p = await b.newPage(); await p.setViewport({ width: 1400, height: 880 }); const errs = []; p.on('pageerror', (e) => errs.push(e.message));
const wait = (ms) => new Promise((r) => setTimeout(r, ms)); const res = []; const ok = (n, c, x = '') => res.push(`${c ? '✅' : '❌'} ${n} ${x}`);
await p.goto('http://localhost:4177/'); await wait(1000); await p.evaluate(() => indexedDB.deleteDatabase('ppt-recovery')); await p.reload(); await wait(1000);
// 6 διαφάνειες με τίτλους 1..6
await p.evaluate(() => { const { S, commands } = window.__ppt; for (let i = 0; i < 5; i++) commands.newSlide(); S.pres.slides.forEach((s, i) => { s.shapes[0].text.paras = [{ runs: [{ t: String(i + 1) }] }]; }); window.__ppt.goTo(0); });
await wait(300);
const titles = () => p.evaluate(() => window.__ppt.S.pres.slides.map((s) => s.shapes[0]?.text?.paras[0].runs[0].t).join(','));
const thumb = async (i, mod) => { const el = (await p.$$('#thumbs .thumb-item'))[i]; if (mod) await p.keyboard.down(mod); await el.click(); if (mod) await p.keyboard.up(mod); await wait(120); };
await thumb(1); await thumb(3, 'Control'); await thumb(5, 'Control');
ok('επιλογή 2, 4, 6 με Ctrl', (await p.evaluate(() => document.querySelectorAll('#thumbs .thumb-item.on, #thumbs .thumb-item.msel').length)) === 3);
await p.keyboard.press('Delete'); await wait(200);
ok('διαγραφή μη συνεχόμενων διαφανειών', (await titles()) === '1,3,5', await titles());
await p.evaluate(() => window.__ppt.commands.undo()); await wait(200);
ok('αναίρεση', (await titles()) === '1,2,3,4,5,6');
await thumb(1); await thumb(3, 'Shift');
await p.evaluate(() => window.__ppt.commands.duplicateSlide()); await wait(200);
ok('διπλότυπο συνεχόμενων 2–4 (Shift)', (await titles()) === '1,2,3,4,2,3,4,5,6', await titles());
await p.evaluate(() => window.__ppt.commands.undo()); await wait(200);
await thumb(0); await thumb(2, 'Control'); await p.evaluate(() => window.__ppt.commands.hideSlide()); await wait(150);
ok('απόκρυψη δύο διαφανειών', await p.evaluate(() => window.__ppt.S.pres.slides[0].hidden && window.__ppt.S.pres.slides[2].hidden && !window.__ppt.S.pres.slides[1].hidden));
await p.evaluate(() => window.__ppt.commands.setTransition('fade')); await wait(1200);
ok('μετάβαση σε δύο διαφάνειες', await p.evaluate(() => window.__ppt.S.pres.slides[0].transition?.type === 'fade' && window.__ppt.S.pres.slides[2].transition?.type === 'fade' && !window.__ppt.S.pres.slides[1].transition));
await p.evaluate(() => window.__ppt.commands.moveSlidesTo(6)); await wait(200);
ok('μετακίνηση των 1 και 3 στο τέλος', (await titles()) === '2,4,5,6,1,3', await titles());
await p.keyboard.down('Control'); await p.keyboard.press('a'); await p.keyboard.up('Control'); await wait(150);
ok('Ctrl+A στη λίστα', (await p.evaluate(() => document.querySelectorAll('#thumbs .thumb-item.on, #thumbs .thumb-item.msel').length)) === 6);
await thumb(2); ok('απλό κλικ: μία επιλογή', (await p.evaluate(() => document.querySelectorAll('#thumbs .thumb-item.msel').length)) === 0);
// κουμπί «Διαγραφή» στην Κεντρική
ok('κουμπί Διαγραφή στην Κεντρική', await p.evaluate(() => !!document.querySelector('[data-panel="home"] [data-cmd="deleteAny"]')));
ok('χωρίς σφάλματα JS', !errs.length, errs.join(' | '));
console.log(res.join('\n')); await b.close();
