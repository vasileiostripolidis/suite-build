// Δοκιμή της καρτέλας «Κινήσεις»: εφαρμογή εφέ, χρονισμός, τμήμα κινήσεων, αποθήκευση/άνοιγμα .pptx, προβολή.
import puppeteer from 'puppeteer-core';
import { writeFileSync } from 'node:fs';
const OUT = process.argv[2] || '/tmp/anims.pptx';
const b = await puppeteer.launch({ executablePath: '/usr/bin/google-chrome', args: ['--no-sandbox'] });
const p = await b.newPage(); await p.setViewport({ width: 1500, height: 900 });
const errs = []; p.on('pageerror', (e) => errs.push(e.message)); p.on('console', (m) => { if (m.type() === 'error') errs.push(m.text()); });
const wait = (ms) => new Promise((r) => setTimeout(r, ms));
const res = []; const ok = (n, c, x = '') => res.push(`${c ? '✅' : '❌'} ${n}${x ? ` — ${x}` : ''}`);
const ev = (f, ...a) => p.evaluate(f, ...a);
await p.goto('http://localhost:4177/'); await wait(1500);
await ev(() => new Promise((r) => { const q = indexedDB.deleteDatabase('ppt-recovery'); q.onsuccess = q.onerror = q.onblocked = r; }));
await p.reload(); await wait(1500);
// περιεχόμενο: τίτλος και υπότιτλος
await ev(() => { const sl = window.__ppt.S.pres.slides[0]; sl.shapes[0].text.paras = [{ runs: [{ t: 'Τίτλος' }] }]; sl.shapes[1].text.paras = [{ runs: [{ t: 'Υπότιτλος' }] }]; window.__ppt.renderNow(); });
const [t, st] = await ev(() => window.__ppt.S.pres.slides[0].shapes.map((s) => s.id));
await ev(() => window.__ppt.commands.selectTab('animations')); await wait(200);
ok('καρτέλα «Κινήσεις» με συλλογή εφέ', await ev(() => document.querySelectorAll('#animGal [data-apply]').length >= 10));

// 1. τίτλος: Πέταγμα μέσα
await ev((id) => window.__ppt.select([id]), t); await wait(100);
await p.click('#animGal [data-apply="fly"]'); await wait(300);
ok('εφαρμογή «Πέταγμα μέσα» στον τίτλο', await ev((id) => { const a = window.__ppt.S.pres.slides[0].anims; return a.length === 1 && a[0].sp === id && a[0].fx === 'fly' && a[0].start === 'click'; }, t));
ok('σήμα «1» πάνω στο σχήμα', await ev(() => [...document.querySelectorAll('.anim-badge')].map((x) => x.textContent).join(',') === '1'));
// επιλογές εφέ: από αριστερά
await p.click('[data-menu="animDirMenu"]'); await wait(200);
await ev(() => { const it = [...document.querySelectorAll('.menu button')].find((x) => x.textContent.includes('Από αριστερά')); for (const t of ['mousedown', 'mouseup', 'click']) it.dispatchEvent(new MouseEvent(t, { bubbles: true })); }); await wait(200);
ok('επιλογές εφέ: κατεύθυνση', await ev(() => window.__ppt.S.pres.slides[0].anims[0].dir === 'l'));
// διάρκεια
await ev(() => { const i = document.querySelector('#animDur'); i.value = '0.8'; i.dispatchEvent(new Event('change')); }); await wait(100);
ok('διάρκεια 0,8 δευτ.', await ev(() => window.__ppt.S.pres.slides[0].anims[0].dur === 0.8));

// 2. υπότιτλος: Σβήσιμο, μετά το προηγούμενο
await ev((id) => window.__ppt.select([id]), st); await wait(100);
await p.click('#animGal [data-apply="fade"]'); await wait(300);
await ev(() => { const s = document.querySelector('#animStart'); s.value = 'after'; s.dispatchEvent(new Event('change')); }); await wait(100);
ok('δεύτερη κίνηση «Μετά το προηγούμενο»', await ev(() => { const a = window.__ppt.S.pres.slides[0].anims; return a.length === 2 && a[1].fx === 'fade' && a[1].start === 'after'; }));
// 3. προσθήκη κίνησης έμφασης στον τίτλο
await ev((id) => window.__ppt.select([id]), t); await wait(100);
await p.click('[data-menu="addAnimMenu"]'); await wait(200);
await ev(() => { const it = [...document.querySelectorAll('.menu button')].find((x) => x.textContent.includes('Παλμός')); for (const t of ['mousedown', 'mouseup', 'click']) it.dispatchEvent(new MouseEvent(t, { bubbles: true })); }); await wait(300);
ok('προσθήκη κίνησης (Παλμός) με κλικ', await ev(() => { const a = window.__ppt.S.pres.slides[0].anims; return a.length === 3 && a[2].fx === 'pulse' && a[2].start === 'click'; }));
ok('σήματα 1, 1, 2', await ev(() => [...document.querySelectorAll('.anim-badge')].map((x) => x.textContent).sort().join(',') === '1,1,2'));
// τμήμα κινήσεων, μετακίνηση νωρίτερα, αναίρεση
await p.click('[data-cmd="animPane"]'); await wait(200);
ok('τμήμα κινήσεων με 3 γραμμές', await ev(() => document.querySelectorAll('#animPane .ap-row').length === 3));
await ev(() => document.querySelectorAll('#animPane .ap-row')[2].click()); await wait(100);
await p.click('[data-cmd="animEarlier"]'); await wait(150);
ok('μετακίνηση νωρίτερα', await ev(() => window.__ppt.S.pres.slides[0].anims[1].fx === 'pulse'));
await ev(() => window.__ppt.commands.undo()); await wait(150);
ok('αναίρεση', await ev(() => window.__ppt.S.pres.slides[0].anims[2].fx === 'pulse'));

// 4. αποθήκευση .pptx και ξανά άνοιγμα
const bytes = await ev(async () => { const { writePptx } = await window.__ppt.pptx(); const r = writePptx(window.__ppt.S.pres); return [...r.bytes]; });
writeFileSync(OUT, Buffer.from(bytes));
const back = await ev(async (arr) => { const { readPptx } = await window.__ppt.pptx(); const r = await readPptx(new Uint8Array(arr)); return { anims: r.pres.slides[0].anims, ids: r.pres.slides[0].shapes.map((s) => s.id), losses: r.losses }; }, bytes);
ok('μετά το άνοιγμα: ίδιες κινήσεις', back.anims?.length === 3 && back.anims[0].fx === 'fly' && back.anims[0].dir === 'l' && Math.abs(back.anims[0].dur - 0.8) < 0.01 && back.anims[1].fx === 'fade' && back.anims[1].start === 'after' && back.anims[2].fx === 'pulse' && back.anims[0].sp === back.ids[0] && back.anims[1].sp === back.ids[1], JSON.stringify(back.anims?.map((a) => [a.fx, a.dir, a.start, a.dur])) + ' ' + back.losses);

// 5. προβολή: ο τίτλος και ο υπότιτλος κρυφοί στην αρχή, εμφανίζονται με κλικ
await ev(() => window.__ppt.commands.showFromStart()); await wait(800);
const px = () => ev(() => { const c = document.querySelector('.show .c1'); const x = c.getContext('2d'); const d = x.getImageData(0, 0, c.width, c.height).data; let n = 0; for (let i = 0; i < d.length; i += 4) if (d[i] < 120 && d[i + 1] < 120 && d[i + 2] < 120) n++; return n; });
const p0 = await px();
await p.keyboard.press('ArrowRight'); await wait(2000);
const p1 = await px();
ok('προβολή: κείμενο κρυφό πριν το κλικ, εμφανίζεται μετά', p0 < 50 && p1 > 300, `${p0} → ${p1}`);
ok('προβολή: η διαφάνεια δεν άλλαξε στο πρώτο κλικ', await ev(() => !!document.querySelector('.show')));
await p.keyboard.press('ArrowRight'); await wait(800); await p.keyboard.press('ArrowRight'); await wait(500);
ok('μετά από όλα τα βήματα: τέλος προβολής', await ev(() => !!document.querySelector('.show-end')));
await p.keyboard.press('Escape'); await wait(500);
// 6. Καμία: κατάργηση
await ev((id) => window.__ppt.select([id]), t); await p.click('#animGal [data-apply=""]'); await wait(200);
ok('«Καμία» αφαιρεί τις κινήσεις του σχήματος', await ev((id) => !window.__ppt.S.pres.slides[0].anims.some((a) => a.sp === id), t));
ok('χωρίς σφάλματα JS', !errs.length, errs.join(' | '));
console.log(res.join('\n'));
await b.close();
