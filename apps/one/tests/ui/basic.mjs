// Δοκιμή διεπαφής ONE (puppeteer-core + Chrome): VITE_SELFTEST=1 npx vite build && npx vite preview --port 4179
import puppeteer from 'puppeteer-core';
const URL_ = process.env.ONE_URL || 'http://localhost:4179/';
const b = await puppeteer.launch({ executablePath: '/usr/bin/google-chrome', args: ['--no-sandbox', '--lang=el-GR'] });
const p = await b.newPage(); await p.setViewport({ width: 1440, height: 900 });
const errs = []; p.on('pageerror', (e) => errs.push(e.message));
const wait = (ms) => new Promise((r) => setTimeout(r, ms));
const res = []; const ok = (n, c, x = '') => res.push(`${c ? '✅' : '❌'} ${n}${x ? ` — ${x}` : ''}`);
const ev = (f, ...a) => p.evaluate(f, ...a);
const box = (sel) => ev((s) => { const r = document.querySelector(s).getBoundingClientRect(); return { x: r.x, y: r.y, w: r.width, h: r.height }; }, sel);
await p.goto(URL_); await wait(800);
await ev(() => new Promise((r) => { const q = indexedDB.deleteDatabase('one-notebooks'); q.onsuccess = q.onerror = q.onblocked = r; localStorage.clear(); }));
await p.reload(); await wait(1500);

// 1. εκκίνηση
ok('αρχικό σημειωματάριο με σελίδα καλωσορίσματος', await ev(() => window.__one.S.book.nb.sections.length === 2 && window.__one.S.page.title === 'Καλώς ήρθατε στο ONE'));

// 2. νέα σελίδα, τίτλος
await p.keyboard.down('Control'); await p.keyboard.press('n'); await p.keyboard.up('Control'); await wait(300);
await p.keyboard.type('Λίστα αγορών'); await wait(300);
ok('νέα σελίδα με Ctrl+N και τίτλος', await ev(() => window.__one.S.page.title === 'Λίστα αγορών' && document.querySelector('#pages .item.on b').textContent === 'Λίστα αγορών'));

// 3. κλικ σε κενό σημείο → νέο πλαίσιο, πληκτρολόγηση
let cv = await box('#canvas');
await p.mouse.click(cv.x + 120, cv.y + 80); await wait(200);
await p.keyboard.type('Γάλα'); await p.keyboard.press('Enter'); await p.keyboard.type('Ψωμί'); await wait(300);
ok('κλικ στη σελίδα δημιουργεί πλαίσιο και γράφει', await ev(() => { const bl = window.__one.S.page.blocks; return bl.length === 1 && bl[0].html.includes('Γάλα') && bl[0].html.includes('Ψωμί') && bl[0].x > 60; }));

// 4. ετικέτα εκκρεμότητας (Ctrl+1) και τσεκάρισμα
await p.keyboard.down('Control'); await p.keyboard.press('1'); await p.keyboard.up('Control'); await wait(200);
ok('Ctrl+1: εκκρεμότητα', await ev(() => window.__one.S.page.blocks[0].html.includes('tag-todo')));
const todo = await ev(() => { const r = document.querySelector('.note-body .tag-todo').getBoundingClientRect(); return { x: r.x + 10, y: r.y + r.height / 2 }; });
await p.mouse.click(todo.x, todo.y); await wait(200);
ok('κλικ στο κουτάκι: ολοκληρώθηκε', await ev(() => /class="tag-todo done"/.test(window.__one.S.page.blocks[0].html)));

// 5. επικεφαλίδα
await p.keyboard.press('End'); await p.keyboard.press('Enter'); await p.keyboard.type('Για αύριο');
await p.keyboard.down('Control'); await p.keyboard.down('Alt'); await p.keyboard.press('2'); await p.keyboard.up('Alt'); await p.keyboard.up('Control'); await wait(200);
ok('Ctrl+Alt+2: επικεφαλίδα 2', await ev(() => /<h2[^>]*>Για αύριο/.test(window.__one.S.page.blocks[0].html)));

// 6. μετακίνηση πλαισίου από τη γραμμή του
const x0 = await ev(() => window.__one.S.page.blocks[0].x);
const bar = await ev(() => { const r = document.querySelector('.note-bar').getBoundingClientRect(); return { x: r.x + r.width / 2, y: r.y + 4 }; });
await p.mouse.move(bar.x, bar.y); await p.mouse.down(); await p.mouse.move(bar.x + 150, bar.y + 60, { steps: 8 }); await p.mouse.up(); await wait(200);
ok('μετακίνηση πλαισίου', await ev((x0) => window.__one.S.page.blocks[0].x > x0 + 120, x0));
await p.keyboard.down('Control'); await p.keyboard.press('z'); await p.keyboard.up('Control'); await wait(200);
ok('Ctrl+Z (μέσα στο πλαίσιο): αναιρεί πρώτα τη μετακίνηση', await ev((x0) => window.__one.S.page.blocks[0]?.x === x0 && window.__one.S.page.blocks[0].html.includes('Για αύριο'), x0));
await p.keyboard.type('!'); await p.keyboard.down('Control'); await p.keyboard.press('z'); await p.keyboard.up('Control'); await wait(200);
ok('Ctrl+Z μετά από πληκτρολόγηση: αναιρεί το κείμενο', await ev(() => !window.__one.S.page.blocks[0].html.includes('!') && window.__one.S.page.blocks.length === 1));

// 7. πίνακας με Tab
cv = await box('#canvas');
await p.mouse.click(cv.x + 120, cv.y + 300); await wait(150);
await ev(() => window.__one.commands.insertTable(2, 2)); await wait(150);
await ev(() => { const td = document.querySelector('.note:last-child td'); const r = document.createRange(); r.selectNodeContents(td); r.collapse(true); getSelection().removeAllRanges(); getSelection().addRange(r); });
for (const t of ['Α', 'Β', 'Γ', 'Δ', 'Ε']) { await p.keyboard.type(t); await p.keyboard.press('Tab'); }
await wait(200);
ok('πίνακας: Tab στο τελευταίο κελί προσθέτει γραμμή', await ev(() => { const t = document.querySelector('.note:last-child table'); return t.rows.length === 3 && t.rows[2].cells[0].textContent === 'Ε'; }));
ok('καρτέλα «Πίνακας» εμφανίζεται μέσα σε πίνακα', await ev(() => !document.querySelector('[data-tab="table"]').hidden));

// 8. μελάνι: πένα, γόμα, αναίρεση
await ev(() => window.__one.commands.selectTab('draw')); await p.click('.pen-btn[data-pen="1"]'); await wait(100);
cv = await box('#canvas');
await p.mouse.move(cv.x + 700, cv.y + 120); await p.mouse.down(); await p.mouse.move(cv.x + 820, cv.y + 180, { steps: 10 }); await p.mouse.up(); await wait(150);
ok('πένα: πινελιά', await ev(() => window.__one.S.page.ink.length === 1 && window.__one.S.page.ink[0].color === '#1f5aa6' && document.querySelectorAll('#ink path').length === 1));
await p.click('[data-tool="eraser"]'); await p.mouse.move(cv.x + 690, cv.y + 150); await p.mouse.down(); await p.mouse.move(cv.x + 830, cv.y + 150, { steps: 14 }); await p.mouse.up(); await wait(150);
ok('γόμα: σβήνει την πινελιά', await ev(() => window.__one.S.page.ink.length === 0));
await p.keyboard.press('Escape'); await ev(() => window.__one.commands.undo()); await wait(100);
ok('αναίρεση γόμας', await ev(() => window.__one.S.page.ink.length === 1));
await ev(() => window.__one.commands.selectTab('home'));

// 9. αναζήτηση σε όλα (Ctrl+E) και άνοιγμα αποτελέσματος
await p.click('#pages'); await p.keyboard.down('Control'); await p.keyboard.press('e'); await p.keyboard.up('Control'); await wait(150);
await p.keyboard.type('ιδεες'); await wait(400);
ok('αναζήτηση χωρίς τόνους', await ev(() => window.__one.S.search?.results.length >= 1 && document.querySelector('#pages .res mark') !== null));
await p.keyboard.press('Enter'); await wait(300);
ok('άνοιγμα αποτελέσματος', await ev(() => window.__one.S.page.title === 'Ιδέες'));
await p.keyboard.press('Escape'); await ev(() => window.__one.commands.closeSearch()); await ev(() => window.__one.commands.closeFind()); await wait(100);

// 10. πολλαπλή επιλογή σελίδων με Ctrl και διαγραφή, επαναφορά από τον κάδο
const pagesN = await ev(() => window.__one.S.sec.pages.length);
const items = await ev(() => [...document.querySelectorAll('#pages .item')].map((el) => { const r = el.getBoundingClientRect(); return { x: r.x + 30, y: r.y + r.height / 2, t: el.querySelector('b').textContent }; }));
await p.mouse.click(items[0].x, items[0].y); await wait(100);
await p.keyboard.down('Control'); await p.mouse.click(items[2].x, items[2].y); await p.keyboard.up('Control'); await wait(150);
ok('Ctrl+κλικ: δύο σελίδες επιλεγμένες', await ev(() => document.querySelectorAll('#pages .item.on, #pages .item.msel').length === 2));
await p.keyboard.press('Delete'); await wait(300);
ok('διαγραφή δύο σελίδων μαζί (στον κάδο)', await ev((n) => window.__one.S.sec.pages.length === n - 2 && window.__one.S.book.nb.trash.length === 2, pagesN));
await ev(() => { window.__one.commands.showTrash(); }); await wait(300);
await ev(() => document.querySelectorAll('dialog .trash input').forEach((i) => { i.checked = true; })); await p.click('dialog .pbtn.primary'); await wait(300);
ok('επαναφορά από τον κάδο', await ev((n) => window.__one.S.sec.pages.length === n && window.__one.S.book.nb.trash.length === 0, pagesN));

// 11. νέα ενότητα (Ctrl+T) και μετονομασία
await p.click('#pages'); await p.keyboard.down('Control'); await p.keyboard.press('t'); await p.keyboard.up('Control'); await wait(300);
await ev(() => { const i = document.querySelector('dialog input'); i.value = 'Ταξίδια'; }); await p.click('dialog .pbtn.primary'); await wait(200);
ok('νέα ενότητα με όνομα', await ev(() => window.__one.S.sec.name === 'Ταξίδια' && window.__one.S.book.nb.sections.length === 3));

// 12. επικόλληση HTML: καθαρισμός
await p.mouse.click((await box('#canvas')).x + 100, (await box('#canvas')).y + 60); await wait(100);
await ev(() => { const dt = new DataTransfer(); dt.setData('text/html', '<p onclick="alert(1)">Καλό <b>κείμενο</b><script>alert(2)</script><img src="x" onerror="alert(3)"><a href="javascript:alert(4)">σύνδ</a></p>'); document.activeElement.dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true })); }); await wait(200);
ok('επικόλληση: αφαιρούνται script/onclick/javascript:', await ev(() => { const h = window.__one.S.page.blocks.at(-1).html; return h.includes('<b>κείμενο</b>') && !/script|onclick|onerror|javascript:|<img/i.test(h); }));

// 13. εύρεση στη σελίδα
await ev(() => window.__one.openPage(window.__one.S.book.nb.sections[0].pages[0])); await wait(200);
await p.keyboard.down('Control'); await p.keyboard.press('f'); await p.keyboard.up('Control'); await p.keyboard.type('σελίδ'); await wait(200);
ok('εύρεση στη σελίδα', await ev(() => /από [2-9]/.test(document.querySelector('#findCount').textContent)));
await p.keyboard.press('Escape');

// 14. αποθήκευση και επαναφόρτωση
await ev(() => window.__one.flush()); await wait(300);
await p.reload(); await wait(1500);
ok('μετά την επαναφόρτωση: όλα αποθηκευμένα', await ev(() => { const nb = window.__one.S.book.nb; const pg = nb.sections.flatMap((s) => s.pages).find((x) => x.title === 'Λίστα αγορών'); return nb.sections.length === 3 && pg && pg.blocks.length >= 2 && pg.ink.length === 1 && /tag-todo done/.test(pg.blocks[0].html); }));

// 15. ζουμ και κλικ στη σωστή θέση
await ev(() => { const S = window.__one.S; const pg = S.book.nb.sections.flatMap((s) => s.pages).find((x) => x.title === 'Λίστα αγορών'); window.__one.openPage(pg); S.zoom = 1.5; }); await ev(() => window.__one.commands.zoom100 && window.__one.commands.zoomIn()); await wait(200);
const z = await ev(() => window.__one.S.zoom);
cv = await box('#canvas');
await p.mouse.click(cv.x + 600, cv.y + 450); await wait(150); await p.keyboard.type('ζουμ'); await wait(150);
ok('ζουμ: νέο πλαίσιο στη θέση του κλικ', await ev((z) => { const bl = window.__one.S.page.blocks.at(-1); return bl.html.includes('ζουμ') && Math.abs(bl.x - (600 / z - 6)) < 4 && Math.abs(bl.y - (450 / z - 10)) < 4; }, z), `zoom ${z}`);
await ev(() => window.__one.commands.zoom100());

// 16. Διαγραφή (κουμπί κορδέλας) σε πλαίσιο
const nBefore = await ev(() => window.__one.S.page.blocks.length);
await p.click('[data-cmd="deleteAny"]'); await wait(150);
ok('κουμπί Διαγραφή: διαγράφει το τρέχον πλαίσιο', await ev((n) => window.__one.S.page.blocks.length === n - 1, nBefore));

await p.screenshot({ path: process.env.SHOT || '/tmp/one-test.png' });
ok('χωρίς σφάλματα JS', !errs.length, errs.join(' | '));
console.log(res.join('\n'));
await b.close();
