// Δοκιμές Φάσης 8: διάταξη σελίδας, προεπισκόπηση/εκτύπωση, PDF, αλλαγές σελίδας.
// Χρήση: node print.mjs <φάκελος λήψεων>
import puppeteer from 'puppeteer-core';
import { readdirSync, readFileSync, rmSync, mkdirSync } from 'fs';
import { execSync } from 'child_process';
const DL = process.argv[2] || '/tmp/uiprint'; rmSync(DL, { recursive: true, force: true }); mkdirSync(DL, { recursive: true });
const b = await puppeteer.launch({ executablePath: '/usr/bin/google-chrome', args: ['--no-sandbox'], headless: 'new' });
const p = await b.newPage(); await p.setViewport({ width: 1400, height: 860 }); const errs = []; p.on('pageerror', (e) => errs.push(e.message)); p.on('console', (m) => { if (m.type() === 'error') errs.push(m.text()); });
const cdp = await p.createCDPSession(); await cdp.send('Browser.setDownloadBehavior', { behavior: 'allow', downloadPath: DL });
await p.goto('http://localhost:4175/'); await new Promise((r) => setTimeout(r, 900));
await p.evaluate(() => indexedDB.deleteDatabase('xls-recovery')); await p.reload(); await new Promise((r) => setTimeout(r, 1100));
const res = []; const ok = (n, c, x = '') => res.push(`${c ? '✅' : '❌'} ${n} ${x}`);
process.on('uncaughtException', (e) => { console.log(res.join('\n')); console.log('ΣΦΑΛΜΑ:', e.message, errs); process.exit(1); });
const wait = (ms) => new Promise((r) => setTimeout(r, ms));
const go = async (a) => { await p.click('#nameBox', { clickCount: 3 }); await p.keyboard.type(a); await p.keyboard.press('Enter'); await wait(60); };
await p.evaluate(() => { const { S } = window.__xls; S.doc.change('x', () => { S.doc.input(0, 0, 0, 'Είδος'); S.doc.input(0, 0, 1, 'Ποσό'); for (let r = 1; r <= 130; r++) { S.doc.input(0, r, 0, 'Γραμμή ' + r); S.doc.input(0, r, 1, String(r * 10)); } }); window.__xls.commands.activateSheet(0); });
// καρτέλα «Διάταξη σελίδας»
await p.click('[data-tab="pageLayout"]'); await wait(100);
ok('καρτέλα «Διάταξη σελίδας»', await p.evaluate(() => !document.querySelector('[data-panel="pageLayout"]').hidden));
await p.click('[data-menu="plOrient"]'); await wait(120);
await p.evaluate(() => [...document.querySelectorAll('.menu button')].find((x) => /Οριζόντιος/.test(x.textContent)).dispatchEvent(new MouseEvent('mousedown', { bubbles: true }))); await wait(150);
let pg = await p.evaluate(() => window.__xls.S.wb.sheets[0].props.page);
ok('προσανατολισμός από το μενού', pg?.orientation === 'landscape', JSON.stringify(pg));
await p.keyboard.down('Control'); await p.keyboard.press('z'); await p.keyboard.up('Control'); await wait(100);
ok('αναίρεση ρύθμισης σελίδας', (await p.evaluate(() => window.__xls.S.wb.sheets[0].props.page?.orientation)) !== 'landscape');
// περιοχή εκτύπωσης από την επιλογή
await go('A1:B60'); await p.click('[data-menu="plArea"]'); await wait(120);
await p.evaluate(() => [...document.querySelectorAll('.menu button')].find((x) => /^Ορισμός/.test(x.textContent.trim())).dispatchEvent(new MouseEvent('mousedown', { bubbles: true }))); await wait(150);
ok('ορισμός περιοχής εκτύπωσης', (await p.evaluate(() => window.__xls.S.wb.names.get('0!_xlnm.print_area')?.formula)) === 'Φύλλο1!$A$1:$B$60');
// «Διαμόρφωση σελίδας»: τίτλοι, υποσέλιδο, προσαρμογή
await go('A1');
await p.evaluate(() => { window.__xls.commands.pageSetup(); }); await wait(200);
await p.evaluate(() => {
  const d = document.querySelector('dialog[open]'); d.querySelector('[name=fitMode][value=fit]').checked = true; d.querySelector('[name=fitW]').value = '1'; d.querySelector('[name=fitH]').value = '0';
  d.querySelector('[data-t=hf]').click(); d.querySelector('[name=ftC]').value = 'Σελίδα &P από &N';
  d.querySelector('[data-t=sheet]').click(); d.querySelector('[name=tRows]').value = '$1:$1'; d.querySelector('[name=grid]').checked = true;
}); await wait(50);
await p.click('dialog[open] .pbtn.primary'); await wait(200);
pg = await p.evaluate(() => ({ page: window.__xls.S.wb.sheets[0].props.page, t: window.__xls.S.wb.names.get('0!_xlnm.print_titles')?.formula }));
ok('διάλογος «Διαμόρφωση σελίδας»', pg.page.fitW === 1 && pg.page.fitH == null && pg.page.footer.c === 'Σελίδα &P από &N' && pg.page.gridlines === true && pg.t === 'Φύλλο1!$1:$1', JSON.stringify(pg));
// αλλαγή σελίδας + προεπισκόπηση αλλαγών σελίδας
await go('A31'); await p.click('[data-menu="plBreaks"]'); await wait(120);
await p.evaluate(() => [...document.querySelectorAll('.menu button')].find((x) => /^Εισαγωγή αλλαγής/.test(x.textContent.trim())).dispatchEvent(new MouseEvent('mousedown', { bubbles: true }))); await wait(150);
ok('εισαγωγή αλλαγής σελίδας', JSON.stringify(await p.evaluate(() => window.__xls.S.wb.sheets[0].props.rowBreaks)) === '[30]');
await p.evaluate(() => window.__xls.commands.viewBreakPreview()); await wait(250);
await p.screenshot({ path: '/tmp/xls-breakpreview.png' });
ok('προεπισκόπηση αλλαγών σελίδας', await p.evaluate(() => window.__xls.S.breakPreview === true));
await p.evaluate(() => window.__xls.commands.viewNormal()); await wait(100);
// Ctrl+P → σελίδα εκτύπωσης με προεπισκόπηση
await p.keyboard.down('Control'); await p.keyboard.press('p'); await p.keyboard.up('Control'); await wait(600);
const prev = await p.evaluate(() => { const c = document.querySelector('.pr-canvas canvas'); if (!c) return null; const d = c.getContext('2d').getImageData(0, 0, c.width, c.height).data; let dark = 0; for (let i = 0; i < d.length; i += 16) if (d[i] < 128) dark++; return { pages: document.querySelector('[data-pages]').textContent, dark, w: c.width, h: c.height }; });
ok('Ctrl+P: προεπισκόπηση με περιεχόμενο', prev && prev.pages === '1 από 2' && prev.dark > 200, JSON.stringify(prev));
await p.screenshot({ path: '/tmp/xls-print.png' });
await p.evaluate(() => document.querySelector('.pr-nav [data-act=next]').click()); await wait(200);
ok('επόμενη σελίδα', (await p.evaluate(() => document.querySelector('[data-pages]').textContent)) === '2 από 2');
// αλλαγή κλιμάκωσης από την προεπισκόπηση
await p.evaluate(() => { const s = document.querySelector('[data-k=fit]'); s.value = 'none'; s.dispatchEvent(new Event('change', { bubbles: true })); }); await wait(250);
ok('κλιμάκωση από την προεπισκόπηση', (await p.evaluate(() => document.querySelector('[data-pages]').textContent)) === '1 από 2' && (await p.evaluate(() => window.__xls.S.wb.sheets[0].props.page.fitW)) == null);
// εκτύπωση: ετοιμάζονται εικόνες και καλείται window.print
await p.evaluate(() => { window.__printed = 0; window.print = () => { window.__printed = document.querySelectorAll('#printHost img').length; }; document.querySelector('[data-act=print]').click(); }); await wait(2500);
ok('εκτύπωση (εικόνες σελίδων στο window.print)', (await p.evaluate(() => window.__printed)) === 2, String(await p.evaluate(() => window.__printed)));
// PDF
await p.evaluate(() => window.__xls.commands.openPrint()); await wait(400);
await p.evaluate(() => document.querySelector('[data-act=pdf]').click()); await wait(3000);
const pdfs = readdirSync(DL).filter((f) => f.endsWith('.pdf'));
ok('εξαγωγή PDF', pdfs.length === 1, pdfs.join());
if (pdfs.length) {
  const f = `${DL}/${pdfs[0]}`; const info = execSync(`pdfinfo "${f}"`).toString(); const txt = execSync(`pdftotext "${f}" -`).toString(); const fonts = execSync(`pdffonts "${f}"`).toString();
  ok('PDF: 2 σελίδες A4, ελληνικό κείμενο, υποσέλιδο', /Pages:\s+2/.test(info) && /A4/.test(info) && /Γραμμή 59/.test(txt) && /Σελίδα 2 από 2/.test(txt) && /Είδος[\s\S]*Γραμμή 31/.test(txt), info.match(/Pages.*/)?.[0]);
  ok('PDF: ενσωματωμένη γραμματοσειρά', /Carlito.*yes yes yes/.test(fonts.replace(/\s+/g, ' ')) || /CID TrueType\s+Identity-H\s+yes/.test(fonts), fonts.split('\n')[2]);
  execSync(`pdftoppm -r 50 -png -f 1 -l 1 "${f}" /tmp/xls-pdfpage`);
  void readFileSync;
}
// αποθήκευση/άνοιγμα .xlsx: διάταξη σελίδας
const rt = await p.evaluate(async () => { const { S, files } = window.__xls; const bytes = await files.serialize(S.wb, 'xlsx'); const { wb } = await files.parseFile(bytes, 'x.xlsx'); return { page: wb.sheets[0].props.page, br: wb.sheets[0].props.rowBreaks, area: wb.names.get('0!_xlnm.print_area')?.formula }; });
ok('xlsx: διάταξη σελίδας διατηρείται', rt.page?.footer?.c === 'Σελίδα &P από &N' && rt.page.gridlines && JSON.stringify(rt.br) === '[30]' && rt.area === 'Φύλλο1!$A$1:$B$60', JSON.stringify(rt));
ok('χωρίς σφάλματα κονσόλας', errs.length === 0, errs.slice(0, 3).join(' | '));
console.log(res.join('\n'));
await b.close();
