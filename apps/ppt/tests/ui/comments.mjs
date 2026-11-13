// Σχόλια (Αναθεώρηση) και πρόβα χρονισμών.
import puppeteer from 'puppeteer-core';
import { writeFileSync } from 'node:fs';
const OUT = process.argv[2] || '/tmp/comments.pptx';
const b = await puppeteer.launch({ executablePath: '/usr/bin/google-chrome', args: ['--no-sandbox'] });
const p = await b.newPage(); await p.setViewport({ width: 1500, height: 900 });
const errs = []; p.on('pageerror', (e) => errs.push(e.message)); p.on('console', (m) => { if (m.type() === 'error') errs.push(m.text()); });
const wait = (ms) => new Promise((r) => setTimeout(r, ms));
const res = []; const ok = (n, c, x = '') => res.push(`${c ? '✅' : '❌'} ${n}${x ? ` — ${x}` : ''}`);
const ev = (f, ...a) => p.evaluate(f, ...a);
await p.goto('http://localhost:4177/'); await wait(1200);
await ev(() => { localStorage.removeItem('suite.userName'); return new Promise((r) => { const q = indexedDB.deleteDatabase('ppt-recovery'); q.onsuccess = q.onerror = q.onblocked = r; }); });
await p.reload(); await wait(1500);
await ev(() => document.querySelector('.tab[data-tab="review"]').click()); await wait(150);
// νέο σχόλιο: ζητά όνομα την πρώτη φορά
await p.click('[data-cmd="newComment"]'); await wait(300);
ok('πρώτο σχόλιο: ερώτηση ονόματος', await ev(() => !!document.querySelector('dialog[open] input[name="n"]')));
await ev(() => { const d = document.querySelector('dialog[open]'); d.querySelector('input[name="n"]').value = 'Βασίλειος Τ.'; d.querySelector('form').requestSubmit(); }); await wait(400);
await p.keyboard.type('Να αλλάξει ο τίτλος'); await p.keyboard.down('Control'); await p.keyboard.press('Enter'); await p.keyboard.up('Control'); await wait(200);
ok('σχόλιο δημοσιεύτηκε', await ev(() => { const c = window.__ppt.S.pres.slides[0].comments?.[0]; return c?.text === 'Να αλλάξει ο τίτλος' && c.author === 'Βασίλειος Τ.'; }));
ok('δείκτης σχολίου πάνω στη διαφάνεια', await ev(() => document.querySelectorAll('#overlay .cm-mark').length === 1));
// απάντηση
await ev(() => document.querySelector('#cmPane .cm-reply').focus()); await p.keyboard.type('Εντάξει, το αλλάζω'); await p.keyboard.press('Enter'); await wait(200);
ok('απάντηση στο σχόλιο', await ev(() => window.__ppt.S.pres.slides[0].comments[0].replies?.[0]?.text === 'Εντάξει, το αλλάζω'));
// δεύτερη διαφάνεια με σχόλιο, Επόμενο/Προηγούμενο
await ev(() => window.__ppt.commands.newSlide()); await wait(300);
await p.click('[data-cmd="newComment"]'); await wait(200); await p.keyboard.type('Δεύτερο'); await p.keyboard.down('Control'); await p.keyboard.press('Enter'); await p.keyboard.up('Control'); await wait(200);
await p.click('[data-cmd="prevComment"]'); await wait(300);
ok('Προηγούμενο: μετάβαση στη διαφάνεια 1', await ev(() => window.__ppt.S.cur === 0));
await p.click('[data-cmd="nextComment"]'); await wait(300);
ok('Επόμενο: μετάβαση στη διαφάνεια 2', await ev(() => window.__ppt.S.cur === 1));
// αποθήκευση/άνοιγμα .pptx
const bytes = await ev(async () => { const { writePptx } = await window.__ppt.pptx(); return [...writePptx(window.__ppt.S.pres).bytes]; });
writeFileSync(OUT, Buffer.from(bytes));
const back = await ev(async (arr) => { const { readPptx } = await window.__ppt.pptx(); const r = await readPptx(new Uint8Array(arr)); return r.pres.slides.map((s) => s.comments?.map((c) => [c.author, c.text, c.replies.map((x) => x.text).join('|'), Math.round(c.x)])); }, bytes);
ok('.pptx: σχόλια και απαντήσεις διατηρούνται', JSON.stringify(back) === JSON.stringify([[['Βασίλειος Τ.', 'Να αλλάξει ο τίτλος', 'Εντάξει, το αλλάζω', 12]], [['Βασίλειος Τ.', 'Δεύτερο', '', 12]]]), JSON.stringify(back));
// διαγραφή
await ev(() => document.querySelector('#cmPane .cm-card [data-a="del"]').click()); await wait(200);
ok('διαγραφή σχολίου', await ev(() => !window.__ppt.S.pres.slides[1].comments));
await ev(() => window.__ppt.commands.undo()); await wait(200);
ok('αναίρεση διαγραφής', await ev(() => window.__ppt.S.pres.slides[1].comments?.length === 1));
// πρόβα χρονισμών
await ev(() => document.querySelector('.tab[data-tab="slideshow"]').click()); await wait(100);
await p.click('[data-cmd="rehearse"]'); await wait(900);
ok('πρόβα: χρονόμετρο στην οθόνη', await ev(() => !!document.querySelector('.show-rehearse')));
await wait(1300); await p.keyboard.press('ArrowRight'); await wait(1200); await p.keyboard.press('ArrowRight'); await wait(300); await p.keyboard.press('ArrowRight'); await wait(800);
ok('πρόβα: ερώτηση διατήρησης χρονισμών', await ev(() => (document.querySelector('dialog[open]')?.textContent || '').includes('χρονισμοί')));
await ev(() => document.querySelector('dialog[open] form').requestSubmit()); await wait(300);
ok('πρόβα: χρονισμοί ανά διαφάνεια', await ev(() => { const s = window.__ppt.S.pres.slides; return s[0].transition?.advAfter >= 2 && s[1].transition?.advAfter >= 1; }), await ev(() => JSON.stringify(window.__ppt.S.pres.slides.map((s) => s.transition?.advAfter))));
ok('χωρίς σφάλματα JS', !errs.length, errs.join(' | '));
console.log(res.join('\n'));
await b.close();
