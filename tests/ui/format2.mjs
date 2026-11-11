// Δοκιμές Φάσης 4 (β): στοίχιση/περιστροφή, περιγράμματα, σμίκρυνση, εκθέτης, νέος κανόνας με τύπο.
import puppeteer from 'puppeteer-core';
const b = await puppeteer.launch({ executablePath: '/usr/bin/google-chrome', args: ['--no-sandbox'], headless: 'new' });
const p = await b.newPage(); await p.setViewport({ width: 1400, height: 860 }); const errs = []; p.on('pageerror', (e) => errs.push(e.message)); p.on('console', (m) => { if (m.type() === 'error') errs.push(m.text()); });
await p.goto('http://localhost:4175/'); await new Promise((r) => setTimeout(r, 900));
await p.evaluate(() => indexedDB.deleteDatabase('xls-recovery')); await p.reload(); await new Promise((r) => setTimeout(r, 1100));
const wait = (ms) => new Promise((r) => setTimeout(r, ms)); const res = []; const ok = (n, c, x = '') => res.push(`${c ? '✅' : '❌'} ${n} ${x}`);
const go = async (a) => { await p.click('#nameBox', { clickCount: 3 }); await p.keyboard.type(a); await p.keyboard.press('Enter'); await wait(60); };
await go('B2'); await p.keyboard.type('Περιστροφή'); await p.keyboard.press('Enter');
await go('B2'); await p.evaluate(() => { window.__xls.commands.formatCells('align'); }); await wait(250);
await p.evaluate(() => { const i = document.querySelector('dialog[open] [data-a=rotate]'); i.value = '45'; i.dispatchEvent(new Event('input')); });
await p.evaluate(() => { const s = document.querySelector('dialog[open] [data-a=h]'); s.value = 'center'; s.dispatchEvent(new Event('change')); });
await p.screenshot({ path: '/tmp/xls-format2-align.png' });
await p.click('dialog[open] button.primary'); await wait(150);
await p.evaluate(() => window.__xls.commands.setSize('row', 70)); await wait(100);
// περίγραμμα
await go('D2:F5'); await p.evaluate(() => { window.__xls.commands.formatCells('border'); }); await wait(250);
await p.click('dialog[open] [data-line="double"]'); await p.click('dialog[open] [data-pre="outline"]'); await p.click('dialog[open] [data-line="dashed"]'); await p.click('dialog[open] [data-pre="inside"]');
await p.screenshot({ path: '/tmp/xls-format2-border.png' });
await p.click('dialog[open] button.primary'); await wait(150);
// σμίκρυνση, εκθέτης, κατακόρυφο
await go('H2'); await p.keyboard.type('Πολύ μακρύ κείμενο εδώ'); await p.keyboard.press('Enter'); await go('H2'); await p.evaluate(() => { window.__xls.commands.formatCells('align'); }); await wait(200); await p.click('dialog[open] [data-a=shrink]'); await p.click('dialog[open] button.primary'); await wait(100);
await go('I2'); await p.keyboard.type('ΚΑΘΕΤΟ'); await p.keyboard.press('Enter'); await go('I2'); await p.evaluate(() => { window.__xls.commands.formatCells('align'); }); await wait(200); await p.click('dialog[open] [data-a=vert]'); await p.click('dialog[open] button.primary'); await wait(100);
await go('J2'); await p.keyboard.type('x2'); await p.keyboard.press('Enter'); await go('J2'); await p.evaluate(() => { window.__xls.commands.formatCells('font'); }); await wait(200); await p.click('dialog[open] [data-f=sup]'); await p.click('dialog[open] button.primary'); await wait(100);
// νέος κανόνας με τύπο
await go('D2:F5'); p.evaluate(() => { window.__xls.commands.cfNewRule(); }); await wait(250);
await p.click('dialog[open] [data-k="formula"]'); await wait(80);
await p.evaluate(() => { const i = document.querySelector('dialog[open] [data-expr]'); i.value = '=MOD(ROW()+COLUMN(),2)=0'; i.dispatchEvent(new Event('input')); });
await p.screenshot({ path: '/tmp/xls-format2-newrule.png' });
// μορφή για τον κανόνα
p.click('dialog[open] [data-fmt]'); await wait(300);
await p.click('dialog:last-of-type [data-t="fill"]'); await wait(80); await p.evaluate(() => { const ds = [...document.querySelectorAll('dialog[open]')]; ds.at(-1).querySelector('[data-pal] [data-c="#ffd965"]').click(); ds.at(-1).querySelector('button.primary').click(); }); await wait(200);
await p.evaluate(() => [...document.querySelectorAll('dialog[open]')].at(-1).querySelector('button.primary').click()); await wait(200);
const n = await p.evaluate(() => window.__xls.S.wb.sheets[0].cf.length); ok('νέος κανόνας με τύπο', n === 1);
const hit = await p.evaluate(() => [window.__xls.S.cf.at(0, 1, 3)?.style?.fill?.color, window.__xls.S.cf.at(0, 1, 4)?.style?.fill?.color]);
ok('ο τύπος αξιολογείται ανά κελί (D2: 2+4 άρτιο, E2: 2+5 περιττό)', hit[0] === '#ffd965' && hit[1] == null, JSON.stringify(hit));
await p.evaluate(() => window.__xls.selectCell(12, 0)); await wait(200);
await p.screenshot({ path: '/tmp/xls-format2-grid2.png', clip: { x: 0, y: 230, width: 900, height: 260 } });
ok('χωρίς σφάλματα JavaScript', !errs.length, errs.join(' | '));
console.log(res.join('\n')); await b.close();
