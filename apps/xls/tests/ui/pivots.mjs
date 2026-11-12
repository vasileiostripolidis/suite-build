// Δοκιμές Φάσης 7: συγκεντρωτικοί πίνακες και αναλυτές (slicers).
import puppeteer from 'puppeteer-core';
const b = await puppeteer.launch({ executablePath: '/usr/bin/google-chrome', args: ['--no-sandbox'], headless: 'new' });
const p = await b.newPage(); await p.setViewport({ width: 1400, height: 860 }); const errs = []; p.on('pageerror', (e) => errs.push(e.message)); p.on('console', (m) => { if (m.type() === 'error') errs.push(m.text()); });
await p.goto('http://localhost:4175/'); await new Promise((r) => setTimeout(r, 900));
await p.evaluate(() => indexedDB.deleteDatabase('xls-recovery')); await p.reload(); await new Promise((r) => setTimeout(r, 1100));
process.on('uncaughtException', (e) => { console.log(res.join('\n')); console.log('ΣΦΑΛΜΑ:', e.message, errs); process.exit(1); });
const wait = (ms) => new Promise((r) => setTimeout(r, ms)); const res = []; const ok = (n, c, x = '') => res.push(`${c ? '✅' : '❌'} ${n} ${x}`);
const go = async (a) => { await p.click('#nameBox', { clickCount: 3 }); await p.keyboard.type(a); await p.keyboard.press('Enter'); await wait(60); };
const cmd = (name, ...a) => p.evaluate((name, a) => { window.__xls.commands[name](...a); }, name, a);
const val = (si, a) => p.evaluate((si, a) => { const m = /^([A-Z]+)(\d+)$/.exec(a); let c = 0; for (const ch of m[1]) c = c * 26 + ch.charCodeAt(0) - 64; const v = window.__xls.S.wb.getValue(si, +m[2] - 1, c - 1); return v && v.code ? v.code : v; }, si, a);
const DATA = [['Περιοχή', 'Προϊόν', 'Έτος', 'Ποσό'], ['Βορράς', 'Καφές', 2024, 100], ['Βορράς', 'Τσάι', 2024, 50], ['Νότος', 'Καφές', 2024, 70], ['Νότος', 'Καφές', 2025, 30], ['Βορράς', 'Καφές', 2025, 20], ['Νότος', 'Τσάι', 2025, 80]];
await p.evaluate((D) => { const { S } = window.__xls; S.doc.change('x', () => D.forEach((row, r) => row.forEach((v, c) => S.doc.input(0, r, c, String(v))))); window.__xls.commands.activateSheet(0); }, DATA);
await go('B3');
// εισαγωγή σε νέο φύλλο
await p.evaluate(() => { window.__xls.commands.insertPivot(); }); await wait(250);
const srcText = await p.evaluate(() => document.querySelector('dialog[open] [name=src]').value);
ok('προεπιλεγμένη προέλευση = τρέχουσα περιοχή', srcText === '=Φύλλο1!$A$1:$D$7', srcText);
await p.click('dialog[open] .pbtn.primary'); await wait(400);
let st = await p.evaluate(() => { const { S } = window.__xls; return { si: S.si, n: S.wb.sheets.length, name: S.wb.sheets[S.si].name, pv: S.wb.sheets[S.si].pivots?.[0], pane: !document.getElementById('pivotPane').hidden, tab: !document.querySelector('[data-tab="pivotAnalyze"]').hidden }; });
ok('νέο φύλλο πριν από τα δεδομένα με κενό συγκεντρωτικό', st.n === 2 && st.si === 0 && st.pv?.name === 'ΣυγκεντρωτικόςΠίνακας1' && st.pv.out?.r1 === 2, JSON.stringify(st));
ok('παράθυρο πεδίων και καρτέλες εμφανίζονται', st.pane && st.tab);
const fieldNames = await p.evaluate(() => [...document.querySelectorAll('#pivotPane .pv-field')].map((x) => x.dataset.field));
ok('λίστα πεδίων', JSON.stringify(fieldNames) === JSON.stringify(['Περιοχή', 'Προϊόν', 'Έτος', 'Ποσό']), JSON.stringify(fieldNames));
// επιλογή πεδίων με τα κουτάκια: κείμενο → γραμμές, αριθμός → τιμές
const check = async (f) => { await p.evaluate((f) => { const cb = document.querySelector(`#pivotPane input[data-f="${f}"]`); cb.click(); }, f); await wait(250); };
await check('Περιοχή'); await check('Ποσό');
ok('Περιοχή → Γραμμές, Ποσό → Τιμές', await val(0, 'A3') === 'Ετικέτες γραμμών' && await val(0, 'B3') === 'Άθροισμα από Ποσό' && await val(0, 'A4') === 'Βορράς' && await val(0, 'B4') === 170 && await val(0, 'A6') === 'Γενικό σύνολο' && await val(0, 'B6') === 350, [await val(0, 'A4'), await val(0, 'B4'), await val(0, 'B6')].join());
await p.screenshot({ path: '/tmp/xls-pivot1.png' });
// σύρσιμο του «Έτος» στις Στήλες με το ποντίκι
const drag = async (fromSel, toSel) => {
  const a = await p.evaluate((s) => { const r = document.querySelector(s).getBoundingClientRect(); return { x: r.left + 60, y: r.top + r.height / 2 }; }, fromSel);
  const t = await p.evaluate((s) => { const r = document.querySelector(s).getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.top + r.height - 8 }; }, toSel);
  await p.mouse.move(a.x, a.y); await p.mouse.down(); await p.mouse.move(a.x + 10, a.y + 10, { steps: 3 }); await p.mouse.move(t.x, t.y, { steps: 8 }); await p.mouse.up(); await wait(300);
};
await drag('#pivotPane .pv-field[data-field="Έτος"]', '#pivotPane .pv-drop[data-area="cols"]');
let pv = await p.evaluate(() => window.__xls.S.wb.sheets[0].pivots[0]);
ok('σύρσιμο πεδίου στις Στήλες', JSON.stringify(pv.cols) === '["Έτος"]', JSON.stringify(pv.cols));
ok('τιμές μετά τις στήλες', await val(0, 'A3') === 'Άθροισμα από Ποσό' && await val(0, 'B3') === 'Ετικέτες στηλών' && await val(0, 'B4') === 2024 && await val(0, 'D4') === 'Γενικό σύνολο' && await val(0, 'B5') === 150 && await val(0, 'C6') === 110, [await val(0, 'B4'), await val(0, 'B5'), await val(0, 'C6')].join());
// δεύτερο επίπεδο γραμμών με σύρσιμο στις Γραμμές
await drag('#pivotPane .pv-field[data-field="Προϊόν"]', '#pivotPane .pv-drop[data-area="rows"]');
pv = await p.evaluate(() => window.__xls.S.wb.sheets[0].pivots[0]);
ok('δύο πεδία γραμμών', JSON.stringify(pv.rows) === '["Περιοχή","Προϊόν"]' && await val(0, 'A6') === 'Καφές' && await val(0, 'D5') === 170, JSON.stringify(pv.rows));
// αλλαγή σειράς: σύρσιμο του chip «Προϊόν» πάνω από το «Περιοχή»
await (async () => {
  const a = await p.evaluate(() => { const r = document.querySelector('#pivotPane .pv-chip[data-area="rows"][data-i="1"]').getBoundingClientRect(); return { x: r.left + 20, y: r.top + r.height / 2 }; });
  const t = await p.evaluate(() => { const r = document.querySelector('#pivotPane .pv-chip[data-area="rows"][data-i="0"]').getBoundingClientRect(); return { x: r.left + 20, y: r.top + 3 }; });
  await p.mouse.move(a.x, a.y); await p.mouse.down(); await p.mouse.move(a.x, a.y - 6, { steps: 2 }); await p.mouse.move(t.x, t.y, { steps: 6 }); await p.mouse.up(); await wait(300);
})();
pv = await p.evaluate(() => window.__xls.S.wb.sheets[0].pivots[0]);
ok('αναδιάταξη πεδίων γραμμών', JSON.stringify(pv.rows) === '["Προϊόν","Περιοχή"]', JSON.stringify(pv.rows));
// αναίρεση
await p.keyboard.down('Control'); await p.keyboard.press('z'); await p.keyboard.up('Control'); await wait(250);
pv = await p.evaluate(() => window.__xls.S.wb.sheets[0].pivots[0]);
ok('αναίρεση (Ctrl+Z)', JSON.stringify(pv.rows) === '["Περιοχή","Προϊόν"]' && await val(0, 'A5') === 'Βορράς', JSON.stringify(pv.rows));
// ρυθμίσεις πεδίου τιμών: μέσος όρος, % γενικού συνόλου
await go('C7');
await p.evaluate(() => { window.__xls.commands.pivotFieldSettings(); }); await wait(250);
await p.evaluate(() => { const d = document.querySelector('dialog[open]'); d.querySelector('[name=fn]').value = 'average'; d.querySelector('[name=fn]').dispatchEvent(new Event('change')); d.querySelector('[name=fmt]').value = '#,##0.00'; }); await wait(50);
const nm = await p.evaluate(() => document.querySelector('dialog[open] [name=name]').value);
await p.click('dialog[open] .pbtn.primary'); await wait(350);
ok('ρυθμίσεις πεδίου τιμών (μέσος όρος)', nm === 'Μέσος όρος από Ποσό' && await val(0, 'A3') === 'Μέσος όρος από Ποσό' && Math.abs(await val(0, 'D5') - 170 / 3) < 1e-9, [nm, await val(0, 'D5')].join());
// το κελί του συγκεντρωτικού δεν επεξεργάζεται
await go('B6'); await p.keyboard.type('9'); await wait(150);
ok('προστασία κελιών του συγκεντρωτικού', !(await p.evaluate(() => !!window.__xls.S.editing)) && await p.evaluate(() => [...document.querySelectorAll('.toast')].some((t) => /συγκεντρωτικού πίνακα/.test(t.textContent))));
await p.keyboard.press('Delete'); await wait(150);
ok('το Delete μέσα στον συγκεντρωτικό δεν σβήνει', (await val(0, 'A5')) === 'Βορράς');
// φίλτρο στοιχείων από το κουμπί στις «Ετικέτες γραμμών»
const btn = await p.evaluate(() => { const { cellRect } = window.__xls; const r = cellRect(4, 0); const g = document.getElementById('gridScroll').getBoundingClientRect(); return null; });
void btn;
await p.evaluate(() => { const { S } = window.__xls; S.sel.r = 4; }); // A5
const rowHdr = await p.evaluate(() => { const pv = window.__xls.S.wb.sheets[0].pivots[0]; return pv.at.r + 3; }); // γραμμή «Ετικέτες γραμμών» (A6? όχι) — υπολογίζεται παρακάτω
void rowHdr;
const hdrRow = await p.evaluate(() => { const { S } = window.__xls; for (let r = 0; r < 12; r++) if (S.wb.getValue(0, r, 0) === 'Ετικέτες γραμμών') return r; return -1; });
const bpos = await p.evaluate((r) => { const { cellRect, view } = window.__xls; const rc = cellRect(r, 0); const g = document.getElementById('gridScroll').getBoundingClientRect(); return { x: g.left + rc.x + rc.w - 8, y: g.top + rc.y + rc.h - 8 }; }, hdrRow);
await p.mouse.click(bpos.x, bpos.y); await wait(250);
const panelOk = await p.evaluate(() => !!document.querySelector('.flt-panel [data-fsel]'));
ok('κουμπί φίλτρου στις «Ετικέτες γραμμών» με επιλογή πεδίου', panelOk);
await p.evaluate(() => { const box = [...document.querySelectorAll('.flt-panel .flt-list input[data-k]')]; box.find((x) => x.parentElement.textContent.trim() === 'Νότος').click(); document.querySelector('.flt-panel [data-a=ok]').click(); }); await wait(300);
pv = await p.evaluate(() => window.__xls.S.wb.sheets[0].pivots[0]);
ok('απόκρυψη στοιχείου «Νότος»', JSON.stringify(pv.hidden) === '{"Περιοχή":["Νότος"]}' && await p.evaluate(() => { const { S } = window.__xls; for (let r = 0; r < 20; r++) if (S.wb.getValue(0, r, 0) === 'Νότος') return false; return true; }), JSON.stringify(pv.hidden));
await p.screenshot({ path: '/tmp/xls-pivot2.png' });
// σχεδίαση: διάταξη πίνακα, χωρίς μερικά σύνολα
await p.evaluate(() => { const { commands, S } = window.__xls; });
await p.evaluate(() => { document.querySelector('[data-tab="pivotDesign"]').click(); }); await wait(100);
await p.click('[data-menu="pvLayout"]'); await wait(150);
await p.evaluate(() => { [...document.querySelectorAll('.menu button')].find((b) => /μορφή πίνακα/.test(b.textContent)).dispatchEvent(new MouseEvent('mousedown', { bubbles: true })); }); await wait(350);
pv = await p.evaluate(() => window.__xls.S.wb.sheets[0].pivots[0]);
ok('διάταξη πίνακα', pv.opts.layout === 'tabular' && await p.evaluate(() => window.__xls.S.wb.getValue(0, 3, 0)) === 'Περιοχή', String(await p.evaluate(() => window.__xls.S.wb.getValue(0, 3, 0))));
// ανανέωση μετά από αλλαγή στα δεδομένα
await p.evaluate(() => { const { S, commands } = window.__xls; S.doc.change('x', () => S.doc.input(1, 1, 3, '1100')); }); await wait(100);
await p.evaluate(() => { const { S } = window.__xls; const pv = S.wb.sheets[0].pivots[0]; window.__xls.selectCell(pv.at.r + 3, pv.at.c); }); await wait(100);
await p.keyboard.down('Alt'); await p.keyboard.press('F5'); await p.keyboard.up('Alt'); await wait(400);
const found = await p.evaluate(() => { const { S } = window.__xls; for (let r = 0; r < 20; r++) for (let c = 0; c < 8; c++) if (S.wb.getValue(0, r, c) === 1100) return true; return false; });
ok('ανανέωση (Alt+F5)', found);
// GETPIVOTDATA σε κελί
await p.evaluate(() => { const { S } = window.__xls; S.doc.change('x', () => S.doc.input(0, 20, 0, '=GETPIVOTDATA("Ποσό",$A$3,"Περιοχή","Βορράς","Έτος",2025)')); }); await wait(100);
ok('GETPIVOTDATA', await val(0, 'A21') === 20, String(await val(0, 'A21')));
// λεπτομέρειες με διπλό κλικ σε τιμή
const target = await p.evaluate(() => { const { S, cellRect } = window.__xls; for (let r = 0; r < 20; r++) for (let c = 0; c < 8; c++) if (S.wb.getValue(0, r, c) === 1100) { const rc = cellRect(r, c); const g = document.getElementById('gridScroll').getBoundingClientRect(); return { x: g.left + rc.x + 10, y: g.top + rc.y + rc.h / 2 }; } return null; });
await p.mouse.click(target.x, target.y); await wait(50); await p.mouse.click(target.x, target.y, { count: 2 }); await wait(400);
st = await p.evaluate(() => { const { S } = window.__xls; const sh = S.wb.sheets[S.si]; return { name: sh.name, a1: S.wb.getValue(S.si, 0, 0), d2: S.wb.getValue(S.si, 1, 3), n: S.wb.sheets.length, t: S.wb.tables.some((t) => t.sheet === S.si) }; });
ok('εμφάνιση λεπτομερειών σε νέο φύλλο', st.n === 3 && st.a1 === 'Περιοχή' && st.d2 === 1100 && st.t, JSON.stringify(st));
await p.evaluate(() => window.__xls.commands.activateSheet(1)); await wait(150);
// αναλυτής πάνω στον συγκεντρωτικό
await p.evaluate(() => { const { S } = window.__xls; const pv = S.wb.sheets[1].pivots[0]; window.__xls.selectCell(pv.out.r1 + 3, pv.out.c1); }); await wait(100);
await p.evaluate(() => { window.__xls.commands.insertSlicer(); }); await wait(250);
await p.evaluate(() => { const d = document.querySelector('dialog[open]'); [...d.querySelectorAll('label')].find((l) => l.textContent.trim() === 'Προϊόν').querySelector('input').click(); d.querySelector('.pbtn.primary').click(); }); await wait(350);
st = await p.evaluate(() => ({ n: window.__xls.S.wb.sheets[1].slicers?.length, items: [...document.querySelectorAll('.slicer .sl-it')].map((b) => b.textContent + (b.classList.contains('on') ? '*' : '')) }));
ok('εισαγωγή αναλυτή', st.n === 1 && JSON.stringify(st.items) === '["Καφές*","Τσάι*"]', JSON.stringify(st));
await p.evaluate(() => { [...document.querySelectorAll('.slicer .sl-it')].find((b) => b.textContent === 'Τσάι').click(); }); await wait(400);
pv = await p.evaluate(() => window.__xls.S.wb.sheets[1].pivots[0]);
st = await p.evaluate(() => [...document.querySelectorAll('.slicer .sl-it')].map((b) => b.textContent + (b.classList.contains('on') ? '*' : '')));
ok('κλικ στον αναλυτή φιλτράρει τον συγκεντρωτικό', JSON.stringify(pv.hidden?.['Προϊόν']) === '["Καφές"]' && JSON.stringify(st) === '["Καφές","Τσάι*"]', JSON.stringify(pv.hidden) + JSON.stringify(st));
await p.screenshot({ path: '/tmp/xls-pivot3.png' });
await p.evaluate(() => { document.querySelector('.slicer [data-a=clear]').click(); }); await wait(400);
pv = await p.evaluate(() => window.__xls.S.wb.sheets[1].pivots[0]);
ok('απαλοιφή φίλτρου αναλυτή', !pv.hidden?.['Προϊόν']);
// αναλυτής σε πίνακα (Excel table)
await p.evaluate(() => window.__xls.commands.activateSheet(0)); await wait(150);
await go('B2');
await p.evaluate(() => { window.__xls.commands.insertSlicer(); }); await wait(250);
await p.evaluate(() => { const d = document.querySelector('dialog[open]'); [...d.querySelectorAll('label')].find((l) => l.textContent.trim() === 'Περιοχή').querySelector('input').click(); d.querySelector('.pbtn.primary').click(); }); await wait(350);
const items2 = await p.evaluate(() => [...document.querySelectorAll('.slicer .sl-it')].map((b) => b.textContent));
ok('αναλυτής σε πίνακα', JSON.stringify(items2) === '["Βορράς"]', JSON.stringify(items2));
// διπλό κλικ σε απλό κελί = επεξεργασία (τα pointer events του Chromium δεν έχουν detail)
{ const q = await p.evaluate(() => { const { cellRect } = window.__xls; const rc = cellRect(12, 1); const g = document.getElementById('gridScroll').getBoundingClientRect(); return { x: g.left + rc.x + 10, y: g.top + rc.y + rc.h / 2 }; }); await p.mouse.click(q.x, q.y, { count: 2 }); await wait(150); ok('διπλό κλικ σε κελί ξεκινά επεξεργασία', await p.evaluate(() => !!window.__xls.S.editing)); await p.keyboard.press('Escape'); }
// αποθήκευση/άνοιγμα xlsx: διατήρηση συγκεντρωτικού
await p.evaluate(() => window.__xls.commands.activateSheet(1)); await wait(100);
const rt = await p.evaluate(async () => { const { S, files } = window.__xls; const bytes = await files.serialize(S.wb, 'xlsx'); const { wb: wb2 } = await files.parseFile(bytes, 'x.xlsx'); const pv = wb2.sheets[1].pivots?.[0]; return { pv, sl: wb2.sheets[1].slicers?.length, a: wb2.getValue(1, pv?.at.r ?? 0, pv?.at.c ?? 0) }; }).catch((e) => ({ err: String(e) }));
ok('xlsx: ο συγκεντρωτικός διατηρείται', rt.pv && JSON.stringify(rt.pv.rows) === '["Περιοχή","Προϊόν"]' && JSON.stringify(rt.pv.cols) === '["Έτος"]' && rt.pv.values[0].fn === 'average' && rt.pv.opts.layout === 'tabular' && rt.sl === 1, JSON.stringify(rt).slice(0, 400));
ok('χωρίς σφάλματα κονσόλας', errs.length === 0, errs.slice(0, 3).join(' | '));
console.log(res.join('\n'));
await b.close();
