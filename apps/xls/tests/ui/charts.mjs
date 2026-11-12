// Δοκιμές Φάσης 6: γραφήματα και γραφήματα σε κελιά.
import puppeteer from 'puppeteer-core';
const b = await puppeteer.launch({ executablePath: '/usr/bin/google-chrome', args: ['--no-sandbox'], headless: 'new' });
const p = await b.newPage(); await p.setViewport({ width: 1400, height: 860 }); const errs = []; p.on('pageerror', (e) => errs.push(e.message)); p.on('console', (m) => { if (m.type() === 'error') errs.push(m.text()); });
await p.goto('http://localhost:4175/'); await new Promise((r) => setTimeout(r, 900));
await p.evaluate(() => indexedDB.deleteDatabase('xls-recovery')); await p.reload(); await new Promise((r) => setTimeout(r, 1100));
const wait = (ms) => new Promise((r) => setTimeout(r, ms)); const res = []; const ok = (n, c, x = '') => res.push(`${c ? '✅' : '❌'} ${n} ${x}`);
const go = async (a) => { await p.click('#nameBox', { clickCount: 3 }); await p.keyboard.type(a); await p.keyboard.press('Enter'); await wait(60); };
const cmd = (name, ...a) => p.evaluate((name, a) => { window.__xls.commands[name](...a); }, name, a);
const rows = [['Μήνας', 'Πωλήσεις', 'Κόστος'], ['Ιαν', '120', '80'], ['Φεβ', '150', '95'], ['Μαρ', '170', '100'], ['Απρ', '140', '110'], ['Μάι', '190', '120'], ['Ιουν', '210', '130']];
for (let c = 0; c < 3; c++) { await go(String.fromCharCode(65 + c) + '1'); for (const r of rows) { await p.keyboard.type(r[c]); await p.keyboard.press('Enter'); } }
await go('B3'); await cmd('insertChart', 'colClustered'); await wait(300);
const ch = await p.evaluate(() => window.__xls.S.wb.sheets[0].charts[0]);
ok('εισαγωγή γραφήματος από την τρέχουσα περιοχή', ch && ch.series.length === 2 && ch.series[0].name === "=Φύλλο1!$B$1" && ch.series[0].cat === '=Φύλλο1!$A$2:$A$7' && ch.series[1].val === '=Φύλλο1!$C$2:$C$7', JSON.stringify(ch?.series));
ok('το γράφημα εμφανίζεται', await p.evaluate(() => !!document.querySelector('.chart-box.sel canvas')));
ok('καρτέλα «Γράφημα»', await p.evaluate(() => !document.querySelector('[data-tab="chartDesign"]').hidden));
await p.screenshot({ path: '/tmp/xls-charts-col.png' });
// αλλαγή τιμής → επανασχεδίαση (το κλειδί κρυφής μνήμης αλλάζει)
const k1 = await p.evaluate(() => document.querySelector('.chart-box canvas').toDataURL().length);
await go('B7'); await p.keyboard.type('400'); await p.keyboard.press('Enter'); await wait(250);
const k2 = await p.evaluate(() => document.querySelector('.chart-box canvas').toDataURL().length);
ok('ενημέρωση με τα δεδομένα', k1 !== k2);
// επιλογή, τίτλος, υπόμνημα, ετικέτες
{ const bx = await p.evaluate(() => { const r = document.querySelector('.chart-box').getBoundingClientRect(); return { x: r.left + 40, y: r.top + 40 }; }); await p.mouse.click(bx.x, bx.y); await wait(150); }
await p.evaluate(() => { const t = document.getElementById('chTitle'); t.value = 'Πωλήσεις 2026'; t.dispatchEvent(new Event('change')); const l = document.getElementById('chLegend'); l.value = 'right'; l.dispatchEvent(new Event('change')); const d = document.getElementById('chLabels'); d.checked = true; d.dispatchEvent(new Event('change')); });
await wait(200);
const ch2 = await p.evaluate(() => window.__xls.S.wb.sheets[0].charts[0]);
ok('τίτλος, υπόμνημα, ετικέτες', ch2.title === 'Πωλήσεις 2026' && ch2.opts.legend === 'right' && ch2.opts.labels === true);
await p.screenshot({ path: '/tmp/xls-charts-col2.png' });
// μετακίνηση με σύρσιμο
const box = await p.evaluate(() => { const r = document.querySelector('.chart-box').getBoundingClientRect(); return { x: r.left + 60, y: r.top + 60 }; });
await p.mouse.move(box.x, box.y); await p.mouse.down(); await p.mouse.move(box.x + 120, box.y + 80, { steps: 5 }); await p.mouse.up(); await wait(200);
const ch3 = await p.evaluate(() => window.__xls.S.wb.sheets[0].charts[0].anchor);
ok('μετακίνηση γραφήματος', ch3.c > ch.anchor.c || ch3.r > ch.anchor.r, JSON.stringify(ch3));
// αναίρεση
await p.keyboard.down('Control'); await p.keyboard.press('z'); await p.keyboard.up('Control'); await wait(150);
{ const a = await p.evaluate(() => window.__xls.S.wb.sheets[0].charts[0].anchor); ok('αναίρεση μετακίνησης (Ctrl+Z)', a.r === 0 && a.c === 4, JSON.stringify(a)); }
// αλλαγή τύπου μέσα από το παράθυρο
await p.evaluate(() => { window.__xls.S.chartSel = window.__xls.S.wb.sheets[0].charts[0].id; window.__xls.commands.chartType(); }); await wait(300);
await p.evaluate(() => document.querySelector('dialog[open] [data-f="Πίτα"]').click()); await wait(150);
await p.screenshot({ path: '/tmp/xls-charts-gallery.png' });
await p.evaluate(() => document.querySelector('dialog[open] button.primary').click()); await wait(200);
ok('αλλαγή τύπου σε πίτα', (await p.evaluate(() => window.__xls.S.wb.sheets[0].charts[0].type)) === 'pie');
// όλοι οι τύποι σχεδιάζονται χωρίς σφάλμα
const types = await p.evaluate(async () => { const { renderChart, CHART_TYPES } = await import('/assets/' + [...document.scripts].map((s) => s.src).find((s) => /index-/.test(s)).split('/assets/')[1]).catch(() => ({})); return CHART_TYPES ? CHART_TYPES.length : 0; }).catch(() => 0);
for (const t of ['colStacked', 'colPercent', 'barClustered', 'barStacked', 'barPercent', 'line', 'lineMarkers', 'lineStacked', 'area', 'areaStacked', 'doughnut', 'scatter', 'scatterLines', 'bubble', 'radar', 'radarFilled', 'combo']) {
  await p.evaluate((t) => { const { S, commands } = window.__xls; S.chartSel = S.wb.sheets[0].charts[0].id; }, t);
  await p.evaluate((t) => { const { S } = window.__xls; const chx = S.wb.sheets[0].charts[0]; S.doc.part('x', 0, 'charts', () => { chx.type = t; if (t === 'bubble') chx.series.forEach((s) => { s.size = s.val; s.x = s.cat; }); if (/scatter/.test(t)) chx.series.forEach((s) => { s.x = s.cat; }); }); }, t); await wait(120);
}
await p.screenshot({ path: '/tmp/xls-charts-combo.png' });
ok('17 τύποι σχεδιάστηκαν χωρίς σφάλμα', !errs.length, errs.join(' | ')); void types;
// γραφήματα σε κελιά
await go('B2:C7'); await cmd('sparkLine'); await wait(250);
const sp = await p.evaluate(() => [document.querySelector('dialog[open] [name=data]').value, document.querySelector('dialog[open] [name=loc]').value]);
ok('πρόταση περιοχών για γράφημα σε κελιά', sp[0] === 'Φύλλο1!$B$2:$C$7' && sp[1] === '$D$2:$D$7', JSON.stringify(sp));
await p.evaluate(() => { const i = document.querySelector('dialog[open] [name=loc]'); i.value = '$B$9:$C$9'; i.dispatchEvent(new Event('input')); });
await p.click('dialog[open] button.primary'); await wait(200);
const sl = await p.evaluate(() => window.__xls.S.wb.sheets[0].sparklines);
ok('γραφήματα σε κελιά ανά στήλη', sl.length === 1 && sl[0].items.length === 2 && sl[0].items[0].data === '=Φύλλο1!$B$2:$B$7', JSON.stringify(sl));
await p.evaluate(() => window.__xls.S.wb.setInput && 0); await p.evaluate(() => { window.__xls.S.chartSel = null; window.__xls.selectCell(12, 0); }); await wait(150);
await p.screenshot({ path: '/tmp/xls-charts-spark.png', clip: { x: 0, y: 260, width: 520, height: 260 } });
// εισαγωγή γραμμής πάνω → οι αναφορές μετακινούνται
await go('A1'); await cmd('insertRows'); await wait(200);
const after = await p.evaluate(() => [window.__xls.S.wb.sheets[0].charts[0].series[0].val, window.__xls.S.wb.sheets[0].sparklines[0].items[0]]);
ok('οι αναφορές ακολουθούν την εισαγωγή γραμμής', after[0] === '=Φύλλο1!$B$3:$B$8' && after[1].r === 9 && after[1].data === '=Φύλλο1!$B$3:$B$8', JSON.stringify(after));
ok('χωρίς σφάλματα JavaScript', !errs.length, errs.join(' | '));
console.log(res.join('\n')); await b.close();
