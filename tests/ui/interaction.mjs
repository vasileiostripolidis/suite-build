import puppeteer from 'puppeteer-core';
const b = await puppeteer.launch({ executablePath: '/usr/bin/google-chrome', args: ['--no-sandbox'], headless: 'new', protocolTimeout: 30000 });
const p = await b.newPage(); await p.setViewport({ width: 1500, height: 900 }); const errs = []; p.on('pageerror', (e) => errs.push(e.message)); p.on('console', (m) => { if (m.type() === 'error') errs.push(m.text()); });
await p.goto('http://localhost:4175/'); await new Promise((r) => setTimeout(r, 800));
await p.evaluate(() => indexedDB.deleteDatabase('xls-recovery')); await p.reload(); await new Promise((r) => setTimeout(r, 1200));
const wait = (ms) => new Promise((r) => setTimeout(r, ms)); const res = []; const ok = (n, c, x = '') => { const l = `${c ? '✅' : '❌'} ${n} ${x}`; res.push(l); console.log(l); };
const A = (a) => { const m = /^([A-Z]+)(\d+)$/.exec(a); let c = 0; for (const ch of m[1]) c = c * 26 + ch.charCodeAt(0) - 64; return [+m[2] - 1, c - 1]; };
const val = (a) => p.evaluate(([r, c]) => { const v = window.__xls.S.wb.getValue(window.__xls.S.si, r, c); return v && v.code ? v.code : v; }, A(a));
const inputOf = (a) => p.evaluate(([r, c]) => window.__xls.S.wb.getInput(window.__xls.S.si, r, c), A(a));
const go = async (a) => { await p.click('#nameBox', { clickCount: 3 }); await p.keyboard.type(a); await p.keyboard.press('Enter'); await wait(60); };
const key = async (k, mods = []) => { for (const m of mods) await p.keyboard.down(m); await p.keyboard.press(k); for (const m of mods.reverse()) await p.keyboard.up(m); await wait(40); };
const screen = (a) => p.evaluate(([r, c]) => { const s = document.getElementById('gridScroll').getBoundingClientRect(); const x = window.__xls.cellRect(r, c); return { x: s.left + x.x, y: s.top + x.y, w: x.w, h: x.h }; }, A(a));
// 1. πλάτος στήλης με σύρσιμο + αναίρεση
const b1 = await screen('B1'); const hy = b1.y - 10; // επικεφαλίδα
await p.mouse.move(b1.x + b1.w - 1, hy); await p.mouse.down(); await p.mouse.move(b1.x + b1.w + 59, hy, { steps: 5 }); await p.mouse.up(); await wait(80);
const w1 = await p.evaluate(() => window.__xls.S.wb.sheets[0].cols.get(1)?.w); ok('πλάτος στήλης με σύρσιμο', w1 >= 120 && w1 <= 126, String(w1));
await key('z', ['Control']); const w2 = await p.evaluate(() => window.__xls.S.wb.sheets[0].cols.get(1)?.w); ok('αναίρεση πλάτους', w2 == null, String(w2));
// 2. κλικ σε κελί + Shift+κλικ επιλογή + σύνολα γραμμής κατάστασης
await go('A1'); for (const x of ['1', '2', '3', '4']) { await p.keyboard.type(x); await p.keyboard.press('Enter'); }
const a1 = await screen('A1'); const a4 = await screen('A4');
await p.mouse.click(a1.x + 5, a1.y + 5); await p.keyboard.down('Shift'); await p.mouse.click(a4.x + 5, a4.y + 5); await p.keyboard.up('Shift'); await wait(150);
const agg = await p.evaluate(() => document.getElementById('stAgg').textContent); ok('σύνολα στη γραμμή κατάστασης', /Άθροισμα: 10/.test(agg) && /Μέσος όρος: 2,5/.test(agg), agg);
// 3. αυτόματη άθροιση (Alt+=) κάτω από επιλογή
await go('A5'); await key('=', ['Alt']); await wait(60); const fxv = await p.evaluate(() => document.getElementById('fx').value); await p.keyboard.press('Enter');
ok('αυτόματη άθροιση (Alt+=)', fxv === '=SUM(A1:A4)' && (await val('A5')) === 10, fxv);
// 4. κλικ σε κελί ενώ γράφεις τύπο → αναφορά
await go('C1'); await p.keyboard.type('='); const c3 = await screen('A3'); await p.mouse.click(c3.x + 5, c3.y + 5); await p.keyboard.type('*10'); await p.keyboard.press('Enter');
ok('κλικ σε κελί ενώ γράφεις τύπο', (await inputOf('C1')) === '=A3*10' && (await val('C1')) === 30, await inputOf('C1'));
// 5. F4 εναλλαγή απόλυτης αναφοράς
await go('C2'); await p.keyboard.type('=A1'); await key('F4'); await p.keyboard.press('Enter'); ok('F4 απόλυτη αναφορά', (await inputOf('C2')) === '=$A$1', await inputOf('C2'));
// 6. Ctrl+Enter σε επιλογή
await go('E1:E3'); await p.keyboard.type('=ROW()'); await key('Enter', ['Control']);
ok('Ctrl+Enter σε όλη την επιλογή', (await val('E1')) === 1 && (await val('E3')) === 3);
// 7. αποκοπή/επικόλληση: οι αναφορές ακολουθούν
await go('A3'); await key('x', ['Control']); await go('G10'); await key('v', ['Control']); await wait(100);
ok('αποκοπή/επικόλληση (ο τύπος ακολουθεί)', (await inputOf('C1')) === '=G10*10' && (await val('C1')) === 30 && (await val('A3')) == null, await inputOf('C1'));
// 8. σταθεροποίηση παραθύρων + κύλιση
await go('B3'); await p.evaluate(() => window.__xls.commands.freezePanes()); await p.evaluate(() => { document.getElementById('gridScroll').scrollTop = 2000; document.getElementById('gridScroll').scrollLeft = 600; }); await wait(150);
const fr = await p.evaluate(() => window.__xls.S.wb.sheets[0].props.freeze); const topCell = await p.evaluate(() => window.__xls.cellRect(0, 0).y);
ok('σταθεροποίηση παραθύρων', fr && fr.r === 2 && fr.c === 1 && topCell < 40, JSON.stringify(fr) + ' y=' + topCell);
await p.screenshot({ path: '/tmp/x3a.png' });
await p.evaluate(() => { window.__xls.commands.freezePanes(); document.getElementById('gridScroll').scrollTop = 0; document.getElementById('gridScroll').scrollLeft = 0; });
// 9. μενού περιβάλλοντος
const e1 = await screen('E1'); await p.mouse.click(e1.x + 5, e1.y + 5, { button: 'right' }); await wait(80);
const menu = await p.evaluate(() => [...document.querySelectorAll('.menu button')].map((b) => b.textContent.trim()).slice(0, 4)); ok('μενού περιβάλλοντος', menu.some((x) => x.startsWith('Αντιγραφή')), menu.join(' | '));
await p.keyboard.press('Escape');
// 10. εισαγωγή συνάρτησης
await go('H1'); await p.evaluate(() => { window.__xls.commands.insertFunction(); }); await wait(100); await p.type('#fnSearch', 'xlook'); await wait(50); await p.keyboard.press('Enter'); await wait(80);
const fxv2 = await p.evaluate(() => document.getElementById('fx').value); await p.keyboard.press('Escape'); ok('εισαγωγή συνάρτησης', fxv2 === '=XLOOKUP()', fxv2);
// 11. ζουμ
await p.evaluate(() => window.__xls.commands.zoomIn()); const z = await p.evaluate(() => [window.__xls.S.zoom, document.getElementById('zoomPct').textContent]); ok('ζουμ', z[0] === 1.1 && z[1] === '110%', JSON.stringify(z)); await p.evaluate(() => window.__xls.commands.zoom100());
// 12. σκούρο θέμα
await p.evaluate(() => window.__xls.commands.toggleTheme()); await wait(100); await p.screenshot({ path: '/tmp/x3b.png' }); await p.evaluate(() => window.__xls.commands.toggleTheme());
// 13. επιδόσεις: 100.000 τιμές + κύλιση
const perf = await p.evaluate(async () => {
  const { S } = window.__xls; const t0 = performance.now();
  S.wb.transact(() => { for (let r = 0; r < 20000; r++) for (let c = 0; c < 5; c++) S.wb.setInput(0, r + 100, c + 10, c === 4 ? `=SUM(K${r + 101}:N${r + 101})` : String(r * c)); });
  const t1 = performance.now(); const sc = document.getElementById('gridScroll'); const frames = [];
  for (let i = 0; i < 30; i++) { const s = performance.now(); sc.scrollTop += 400; await new Promise((r) => requestAnimationFrame(() => r())); frames.push(performance.now() - s); }
  frames.sort((a, b) => a - b); return { fill: Math.round(t1 - t0), medianFrame: Math.round(frames[15]), maxFrame: Math.round(frames[29]) };
});
ok('επιδόσεις: 100.000 κελιά (20.000 τύποι)', perf.fill < 3000 && perf.medianFrame < 34, JSON.stringify(perf));
ok('χωρίς σφάλματα JavaScript', errs.length === 0, errs.slice(0, 5).join(' | '));
await b.close();
