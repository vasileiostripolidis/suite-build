// ONE: ενότητα με κωδικό (κρυπτογράφηση στο αποθηκευμένο), συνημμένα, ηχογράφηση, εκδόσεις σελίδας, καταμέτρηση λέξεων.
import puppeteer from 'puppeteer-core';
const b = await puppeteer.launch({ executablePath: '/usr/bin/google-chrome', args: ['--no-sandbox', '--use-fake-device-for-media-stream', '--use-fake-ui-for-media-stream'] });
const p = await b.newPage(); await p.setViewport({ width: 1440, height: 900 });
const errs = []; p.on('pageerror', (e) => errs.push(e.message)); p.on('console', (m) => { if (m.type() === 'error') errs.push(m.text()); });
const wait = (ms) => new Promise((r) => setTimeout(r, ms));
const res = []; const ok = (n, c, x = '') => res.push(`${c ? '✅' : '❌'} ${n}${x ? ` — ${x}` : ''}`);
const ev = (f, ...a) => p.evaluate(f, ...a);
const raw = () => ev(() => new Promise((r) => { const q = indexedDB.open('one-notebooks', 1); q.onsuccess = () => { const g = q.result.transaction('nb').objectStore('nb').getAll(); g.onsuccess = () => r(g.result.join('\n')); }; }));
const submit = (vals) => ev((v) => { const d = document.querySelector('dialog[open]'); for (const [k, x] of Object.entries(v)) d.querySelector(`[name="${k}"]`).value = x; d.querySelector('form').requestSubmit(); }, vals);
await p.goto('http://localhost:4179/'); await wait(800);
await ev(() => new Promise((r) => { const q = indexedDB.deleteDatabase('one-notebooks'); q.onsuccess = q.onerror = q.onblocked = r; localStorage.clear(); }));
await p.reload(); await wait(1500);

// 1. προστασία ενότητας
await ev(() => { window.__one.commands.protectSection(); }); await wait(300);
await submit({ p1: 'μυστικό1', p2: 'μυστικό1' }); await wait(1500);
ok('ενότητα με κωδικό (ξεκλείδωτη μετά τον ορισμό)', await ev(() => { const s = window.__one.S.book.nb.sections[0]; return !!s.prot?.data && s.pages.length === 2 && !Object.keys(s).includes('_key'); }));
await ev(() => window.__one.flush()); await wait(500);
const stored = await raw();
ok('στο αποθηκευμένο δεν υπάρχει το κείμενο των σελίδων', !stored.includes('Καλώς ήρθατε') && !stored.includes('Ιδέες') && stored.includes('"prot"'));
// 2. κλείδωμα / λάθος κωδικός / σωστός
await ev(() => window.__one.commands.lockAll()); await wait(800);
ok('κλείδωμα: πάνελ κωδικού, χωρίς σελίδες', await ev(() => !document.querySelector('#lockPanel').hidden && window.__one.S.book.nb.sections[0].pages.length === 0 && document.querySelector('#pageScroll').hidden));
await p.type('#lockPanel input', 'λάθος'); await p.keyboard.press('Enter'); await wait(1500);
ok('λάθος κωδικός: μήνυμα', await ev(() => document.querySelector('.lk-err').textContent.includes('Λάθος')));
await ev(() => { document.querySelector('#lockPanel input').value = ''; }); await p.type('#lockPanel input', 'μυστικό1'); await p.keyboard.press('Enter'); await wait(1500);
ok('σωστός κωδικός: οι σελίδες επιστρέφουν', await ev(() => document.querySelector('#lockPanel').hidden && window.__one.S.book.nb.sections[0].pages.length === 2 && window.__one.S.page?.title === 'Καλώς ήρθατε στο ONE'));
// 3. επαναφόρτωση: κλειδωμένη, ξεκλειδώνει
await ev(() => window.__one.flush()); await p.reload(); await wait(1800);
ok('μετά το άνοιγμα: η ενότητα είναι κλειδωμένη', await ev(() => !document.querySelector('#lockPanel').hidden));
await p.type('#lockPanel input', 'μυστικό1'); await p.keyboard.press('Enter'); await wait(1500);
ok('μετά το άνοιγμα: ξεκλείδωμα με σωστά δεδομένα', await ev(() => window.__one.S.book.nb.sections[0].pages.map((x) => x.title).join('|') === 'Καλώς ήρθατε στο ONE|Ιδέες'));
// 4. διαγραφή σελίδας σε προστατευμένη ενότητα: οριστικά (όχι στον κάδο)
await ev(() => { window.__one.openPage(window.__one.S.book.nb.sections[0].pages[1]); window.__one.deletePages(); }); await wait(300);
await ev(() => document.querySelector('dialog[open] form').requestSubmit()); await wait(300);
ok('προστατευμένη: η διαγραμμένη σελίδα δεν μπαίνει στον κάδο', await ev(() => window.__one.S.book.nb.sections[0].pages.length === 1 && window.__one.S.book.nb.trash.length === 0));

// 5. συνημμένο αρχείο με μεταφορά
await ev(() => window.__one.openPage(window.__one.S.book.nb.sections[1].pages[0])); await wait(300);
await ev(() => { const dt = new DataTransfer(); dt.items.add(new File(['γεια σου κόσμε'], 'σημείωση.txt', { type: 'text/plain' })); const r = document.querySelector('#canvas').getBoundingClientRect(); document.querySelector('#canvas').dispatchEvent(new DragEvent('drop', { dataTransfer: dt, bubbles: true, cancelable: true, clientX: r.x + 200, clientY: r.y + 100 })); }); await wait(600);
ok('συνημμένο αρχείο στη σελίδα', await ev(() => { const pg = window.__one.S.page; const f = Object.values(pg.files || {})[0]; return f?.name === 'σημείωση.txt' && atob(f.data).length > 0 && !!document.querySelector('.note-body .att[data-att]') && pg.blocks.some((x) => x.html.includes('data-att')); }));
// 6. ηχογράφηση (ψεύτικο μικρόφωνο)
await ev(() => window.__one.commands.recordAudio()); await wait(1600); await ev(() => window.__one.commands.recordAudio()); await wait(1200);
ok('ηχογράφηση: συνημμένος ήχος', await ev(() => Object.values(window.__one.S.page.files || {}).some((f) => f.mime.startsWith('audio/') && f.data.length > 100) && !!document.querySelector('.att-audio')));
// 7. εκδόσεις σελίδας
const pid = await ev(() => window.__one.S.page.id);
await ev(() => { const pg = window.__one.S.page; pg.title = 'Αλλαγμένος τίτλος'; window.__one.touch(); }); await wait(100);
await ev(() => window.__one.openPage(window.__one.S.book.nb.sections[1].pages[1])); await wait(200);
ok('έκδοση σελίδας δημιουργήθηκε', await ev((id) => window.__one.S.book.nb.sections[1].pages.find((x) => x.id === id).versions?.length === 1, pid));
await ev((id) => window.__one.openPage(window.__one.S.book.nb.sections[1].pages.find((x) => x.id === id)), pid); await wait(200);
await ev(() => { window.__one.commands.pageVersions(); }); await wait(300);
await ev(() => document.querySelector('dialog[open] .ver').click()); await wait(300);
ok('επαναφορά έκδοσης', await ev(() => window.__one.S.page.title === '' || window.__one.S.page.title === 'Εργασίες' || !window.__one.S.page.title.includes('Αλλαγμένος')), await ev(() => window.__one.S.page.title));
// 8. λέξεις
await ev(() => { window.__one.commands.wordCount(); }); await wait(300);
ok('καταμέτρηση λέξεων', await ev(() => /Λέξεις στη σελίδα/.test(document.querySelector('dialog[open]')?.textContent || '')));
await ev(() => document.querySelector('dialog[open]').close());
ok('χωρίς σφάλματα JS', !errs.length, errs.join(' | '));
console.log(res.join('\n'));
await b.close();
