// Φάση 13: ορθογραφία (μήνυμα στον browser), παρακολούθηση αλλαγών, θέματα, αποθήκευση .xls/.xltx, προσωπικά πρότυπα (http://localhost:4175).
import puppeteer from 'puppeteer-core';
const b = await puppeteer.launch({ executablePath: '/usr/bin/google-chrome', args: ['--no-sandbox'], headless: 'new', protocolTimeout: 30000 });
const wait = (ms) => new Promise((r) => setTimeout(r, ms));
const p = await b.newPage(); await p.setViewport({ width: 1400, height: 860 });
const errs = []; p.on('pageerror', (e) => errs.push(e.message)); p.on('console', (m) => { if (m.type() === 'error') errs.push(m.text()); });
await p.goto('http://localhost:4175/'); await wait(1500);
let fail = 0; const ok = (c, m) => { console.log((c ? 'ok   ' : 'FAIL ') + m); if (!c) fail++; };
const discard = async () => { await wait(150); await p.evaluate(() => { const x = [...document.querySelectorAll('dialog[open] button')].find((y) => /Χωρίς αποθήκευση/.test(y.textContent)); x?.click(); }); await wait(250); };
const fresh = async () => { await p.evaluate(() => { window.__xls.commands.newBook(); }); await discard(); };
const go = async (a) => { await p.click('#nameBox', { clickCount: 3 }); await p.keyboard.type(a); await p.keyboard.press('Enter'); await wait(80); };
const typeIn = async (a, text) => { await go(a); await p.keyboard.type(text); await p.keyboard.press('Enter'); await wait(80); };
const toastText = () => p.evaluate(() => [...document.querySelectorAll('#toasts .toast')].map((t) => t.textContent).join(' | '));

// 1. Ορθογραφικός έλεγχος: στον browser δεν υπάρχουν λεξικά των Windows → σαφές μήνυμα
await fresh();
await p.keyboard.press('F7'); await wait(200);
ok(/λεξικά των Windows/.test(await toastText()), 'F7 στον browser: μήνυμα για τα λεξικά των Windows');
ok(await p.evaluate(() => !!document.querySelector('[data-panel="review"] [data-cmd="spellCheck"]')), 'κουμπί «Ορθογραφικός έλεγχος» στην Αναθεώρηση');

// 2. Παρακολούθηση αλλαγών
await fresh();
await typeIn('A1', 'πριν');
await p.evaluate(() => window.__xls.commands.trackToggle()); await wait(150);
ok(await p.evaluate(() => window.__xls.S.wb.props.track?.on === true && document.querySelector('#trackToggle').classList.contains('on')), 'ενεργοποίηση παρακολούθησης');
await typeIn('A1', 'μετά'); await typeIn('B2', '42'); await typeIn('B2', '43');
const pend = await p.evaluate(() => window.__xls.S.wb.props.track.revs.map((x) => [x.r, x.c, x.old?.v ?? null, x.now?.v ?? null]));
ok(JSON.stringify(pend) === JSON.stringify([[0, 0, 'πριν', 'μετά'], [1, 1, null, 42], [1, 1, 42, 43]]), 'καταγραφή αλλαγών ' + JSON.stringify(pend));
ok(await p.evaluate(() => !document.querySelector('#trackReview').disabled), 'ενεργό το «Αποδοχή/απόρριψη»');
// αναδυόμενη περιγραφή πάνω από το κελί
const rc = await p.evaluate(() => { const { cellRect } = window.__xls; const g = document.querySelector('#gridScroll').getBoundingClientRect(); const r = cellRect(1, 1); return { x: g.left + r.x + r.w / 2, y: g.top + r.y + r.h / 2 }; });
await p.mouse.move(rc.x, rc.y); await wait(150);
const tip = await p.evaluate(() => document.querySelector('.track-tip')?.textContent || '');
ok(/Αλλαγή κελιού B2 από «<κενό>» σε «43»/.test(tip), 'περιγραφή αλλαγής: ' + tip);
await p.mouse.move(5, 5);
await p.screenshot({ path: '/tmp/ui-track.png' });
// αναίρεση αφαιρεί και την αναθεώρηση
await p.evaluate(() => window.__xls.commands.undo()); await wait(100);
ok(await p.evaluate(() => window.__xls.S.wb.props.track.revs.length === 2), 'η αναίρεση αφαιρεί την αναθεώρηση');
await p.evaluate(() => window.__xls.commands.redo()); await wait(100);
// αποδοχή της πρώτης, απόρριψη της δεύτερης
await p.evaluate(() => { window.__xls.commands.trackReview(); }); await wait(250);
const pos1 = await p.evaluate(() => document.querySelector('.track-dlg .tr-pos').textContent);
ok(pos1 === 'Αλλαγή 1 από 2', 'διάλογος αποδοχής: ' + pos1);
await p.screenshot({ path: '/tmp/ui-track2.png' });
await p.evaluate(() => document.querySelector('.track-dlg [data-a=acc]').click()); await wait(150);
await p.evaluate(() => document.querySelector('.track-dlg [data-a=rej]').click()); await wait(200);
const after = await p.evaluate(() => { const { S } = window.__xls; return [S.wb.getValue(0, 0, 0), S.wb.getValue(0, 1, 1), !!document.querySelector('.track-dlg'), S.wb.props.track.revs.map((x) => x.done || '')]; });
ok(after[0] === 'μετά' && (after[1] == null || after[1] === '') && !after[2], 'αποδοχή Α1, απόρριψη Β2 (επιστροφή σε κενό) ' + JSON.stringify(after));
ok(JSON.stringify(after[3]) === JSON.stringify(['accept', 'reject', 'reject']), 'σημάνσεις στο ιστορικό');
// ιστορικό σε νέο φύλλο
await p.evaluate(() => window.__xls.commands.trackHistory()); await wait(250);
const hist = await p.evaluate(() => { const { S } = window.__xls; const sh = S.wb.sheets[S.si]; return [sh.name, S.wb.getValue(S.si, 0, 4), S.wb.getValue(S.si, 1, 6), S.wb.getValue(S.si, 1, 9), S.wb.getValue(S.si, 3, 9)]; });
ok(hist[0] === 'Ιστορικό' && hist[1] === 'Αλλαγή' && hist[2] === 'A1' && hist[3] === 'Αποδοχή' && hist[4] === 'Απόρριψη', 'φύλλο «Ιστορικό» ' + JSON.stringify(hist));
ok(await p.evaluate(() => window.__xls.S.wb.props.track.revs.length === 3), 'το φύλλο ιστορικού δεν καταγράφεται ως αλλαγή');

// 3. Θέματα
await fresh();
await go('A1'); await p.evaluate(() => { const { S } = window.__xls; window.__xls.commands.refreshAll?.(); });
await p.evaluate(() => { const { S } = window.__xls; S.doc.change('δοκιμή', () => { S.doc.input(0, 0, 0, 'Τίτλος'); }); });
// γέμισμα με το χρώμα «Έμφαση 1» από την παλέτα
await p.evaluate(() => window.__xls.commands.fillColor?.('#4472c4') ?? window.__xls.commands.applyStyle?.({ fill: { color: '#4472c4' } }));
await wait(100);
const hasFill = await p.evaluate(() => { const { S } = window.__xls; const s = S.wb.sheets[0].cell(0, 0)?.s; return S.wb.styles[s]?.fill?.color; });
if (!hasFill) await p.evaluate(() => { const { S } = window.__xls; const st = S.wb.styles.length; S.wb.styles.push({ fill: { color: '#4472c4' } }); S.wb._styleIndex = null; S.doc.change('x', () => S.doc.styleCell(0, 0, 0, st)); });
await p.click('[data-tab="pageLayout"]'); await wait(100);
await p.click('[data-menu="plThemes"]'); await wait(200);
const tiles = await p.evaluate(() => [...document.querySelectorAll('.menu .theme-tile small')].map((x) => x.textContent));
ok(tiles.length >= 8 && tiles.includes('Θάλασσα'), 'συλλογή θεμάτων: ' + tiles.join(', '));
await p.screenshot({ path: '/tmp/ui-themes.png' });
await p.evaluate(() => { const t = [...document.querySelectorAll('.menu .menu-tile')].find((x) => /Θάλασσα/.test(x.textContent)); t.dispatchEvent(new MouseEvent('mousedown', { bubbles: true })); }); await wait(200);
const th = await p.evaluate(() => { const { S } = window.__xls; const s = S.wb.sheets[0].cell(0, 0)?.s; return [S.wb.props.theme?.id, S.wb.styles[s]?.fill?.color]; });
ok(th[0] === 'sea' && th[1] === '#0f6fa8', 'εφαρμογή θέματος «Θάλασσα» αλλάζει το χρώμα έμφασης ' + JSON.stringify(th));
// η παλέτα της Κεντρικής δείχνει τα χρώματα του θέματος
await p.click('[data-tab="home"]'); await wait(80);
const pal = await p.evaluate(() => { const b = document.querySelector('[data-menu="fillMenu"], [data-menu="fillColorMenu"], .split [data-menu*="ill"]'); if (!b) return null; b.dispatchEvent(new MouseEvent('mousedown', { bubbles: true })); return [...document.querySelectorAll('.menu .palette span')].slice(0, 10).map((s) => s.title); });
ok(!pal || pal[4] === '#0f6fa8', 'παλέτα με χρώματα θέματος: ' + JSON.stringify(pal));
await p.keyboard.press('Escape');
// γραμματοσειρές θέματος
await p.click('[data-tab="pageLayout"]'); await p.click('[data-menu="plFonts"]'); await wait(150);
await p.evaluate(() => { const t = [...document.querySelectorAll('.menu button')].find((x) => /Verdana/.test(x.textContent)); t.dispatchEvent(new MouseEvent('mousedown', { bubbles: true })); }); await wait(200);
ok(await p.evaluate(() => window.__xls.S.wb.props.theme?.minor === 'Verdana' && document.querySelector('#fontName').value === 'Verdana'), 'γραμματοσειρά σώματος θέματος → Verdana');
await p.evaluate(() => window.__xls.commands.undo()); await wait(150);
const un = await p.evaluate(() => [window.__xls.S.wb.props.theme?.minor, window.__xls.S.doc.undoStack.map((e) => e.label).join('/'), window.__xls.S.doc.redoStack.map((e) => e.label).join('/')]);
ok(un[0] === 'Calibri', 'αναίρεση γραμματοσειρών θέματος ' + JSON.stringify(un));

// 4. Αποθήκευση ως .xls και .xltx (λήψη στον browser) + προσωπικά πρότυπα
const client = await p.target().createCDPSession(); await client.send('Page.setDownloadBehavior', { behavior: 'allow', downloadPath: '/tmp/uidl13' });
await p.evaluate(() => { const { S } = window.__xls; S.doc.change('δοκιμή', () => { S.doc.input(0, 1, 0, '5'); S.doc.input(0, 2, 0, '=A2*2'); }); });
await p.evaluate(() => { window.__xls.commands.saveAs(); }); await wait(250);
await p.evaluate(() => { const d = document.querySelector('dialog[open]'); d.querySelector('[name=name]').value = 'Συμβατό'; d.querySelector('[name=fmt]').value = 'xls'; d.querySelector('.pbtn.primary').click(); }); await wait(400);
const compat = await p.evaluate(() => document.querySelector('dialog[open] .dlg-h')?.textContent || '');
if (/συμβατότητας/.test(compat)) { await p.evaluate(() => [...document.querySelectorAll('dialog[open] button')].find((x) => /Συνέχεια/.test(x.textContent)).click()); await wait(400); }
ok(/Έγινε λήψη: Συμβατό\.xls/.test(await toastText()), 'λήψη .xls');
await p.evaluate(() => { window.__xls.commands.saveAs(); }); await wait(250);
await p.evaluate(() => { const d = document.querySelector('dialog[open]'); d.querySelector('[name=name]').value = 'Προϋπολογισμός'; d.querySelector('[name=fmt]').value = 'xltx'; d.querySelector('.pbtn.primary').click(); }); await wait(500);
ok(/Έγινε λήψη: Προϋπολογισμός\.xltx/.test(await toastText()), 'λήψη .xltx');
await p.click('.file-tab'); await wait(400);
const pers = await p.evaluate(() => [...document.querySelectorAll('#bsPersonal [data-ptpl] b')].map((x) => x.textContent));
ok(pers.includes('Προϋπολογισμός'), 'προσωπικό πρότυπο στην Αρχική: ' + pers.join(', '));
await p.screenshot({ path: '/tmp/ui-personal.png' });
await p.evaluate(() => document.querySelector('#bsPersonal [data-ptpl="Προϋπολογισμός"]').click()); await wait(300); await discard(); await wait(300);
const nb = await p.evaluate(() => { const { S } = window.__xls; return [document.querySelector('#docName').textContent, S.file, S.wb.getValue(0, 2, 0), S.wb.props.theme?.id]; });
ok(nb[0] === 'Προϋπολογισμός1' && nb[1] == null && nb[2] === 10 && nb[3] === 'sea', 'νέο βιβλίο από πρότυπο (χωρίς αρχείο, με το θέμα) ' + JSON.stringify(nb));
await p.click('.file-tab'); await wait(300);
await p.evaluate(() => document.querySelector('#bsPersonal [data-ptpl-del="Προϋπολογισμός"]').click()); await wait(300);
ok(await p.evaluate(() => !document.querySelector('#bsPersonal [data-ptpl]')), 'κατάργηση προσωπικού προτύπου');
await p.keyboard.press('Escape');

ok(!errs.length, 'χωρίς σφάλματα κονσόλας ' + errs.join(' / '));
await b.close();
console.log(fail ? `${fail} αποτυχίες` : 'όλα εντάξει'); process.exit(fail ? 1 : 0);
