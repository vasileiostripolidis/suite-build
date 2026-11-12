// Φάση 12: νέοι τύποι γραφημάτων, γραμμή τάσης, συγκεντρωτικό γράφημα, χρονολόγιο, υπολογιζόμενο πεδίο (http://localhost:4175).
import puppeteer from 'puppeteer-core';
const b = await puppeteer.launch({ executablePath: '/usr/bin/google-chrome', args: ['--no-sandbox'], headless: 'new', protocolTimeout: 30000 });
const wait = (ms) => new Promise((r) => setTimeout(r, ms));
const p = await b.newPage(); await p.setViewport({ width: 1400, height: 860 });
const errs = []; p.on('pageerror', (e) => errs.push(e.message)); p.on('console', (m) => { if (m.type() === 'error' || m.type() === 'warning') errs.push(m.text()); });
await p.goto('http://localhost:4175/'); await wait(1500);
let fail = 0; const ok = (c, m) => { console.log((c ? 'ok   ' : 'FAIL ') + m); if (!c) fail++; };
const discard = async () => { await wait(150); await p.evaluate(() => { const x = [...document.querySelectorAll('dialog[open] button')].find((y) => /Χωρίς αποθήκευση/.test(y.textContent)); x?.click(); }); await wait(250); };
await p.evaluate(() => { window.__xls.commands.newBook(); }); await discard();
const put = (cells) => p.evaluate((cells) => { const { S } = window.__xls; S.doc.change('δοκιμή', () => { for (const [r, c, v] of cells) S.doc.input(S.si, r, c, v); }); window.__xls.commands.refreshAll(); }, cells);
const go = async (a) => { await p.click('#nameBox', { clickCount: 3 }); await p.keyboard.type(a); await p.keyboard.press('Enter'); await wait(80); };
// δεδομένα: ημερομηνία, περιοχή, ποσό, κόστος
const rows = [['Ημερομηνία', 'Περιοχή', 'Ποσό', 'Κόστος']]; const regions = ['Βορράς', 'Νότος', 'Ανατολή'];
for (let i = 0; i < 24; i++) rows.push([`${1 + (i % 28)}/${1 + Math.floor(i / 2) % 12}/${2024 + (i >= 12 ? 1 : 0)}`, regions[i % 3], String(100 + ((i * 37) % 90)), String(40 + ((i * 13) % 50))]);
await put(rows.flatMap((r, i) => r.map((v, j) => [i, j, v])));
// 1. νέοι τύποι γραφημάτων
const types = ['waterfall', 'histogram', 'pareto', 'boxWhisker', 'treemap', 'funnel', 'stockHLC'];
await put([[0, 7, 'Ημ.'], [0, 8, 'Υψηλή'], [0, 9, 'Χαμηλή'], [0, 10, 'Κλείσιμο'], ...Array.from({ length: 10 }, (_, i) => [[i + 1, 7, 'Η' + (i + 1)], [i + 1, 8, String(20 + i)], [i + 1, 9, String(10 + i)], [i + 1, 10, String(15 + i)]]).flat()]);
for (const t of types) { await go(t === 'stockHLC' ? 'H1:K11' : t === 'boxWhisker' ? 'B1:D13' : 'B1:C13'); await p.evaluate((t) => window.__xls.commands.insertChart(t), t); await wait(120); }
await wait(400);
const drawn = await p.evaluate(() => [...document.querySelectorAll('.chart-box canvas')].map((c) => { const d = c.getContext('2d').getImageData(0, 0, c.width, c.height).data; let n = 0; for (let i = 0; i < d.length; i += 16) if (d[i] < 200 || d[i + 1] < 200 || d[i + 2] < 200) n++; return n; }));
ok(drawn.length === types.length && drawn.every((n) => n > 300), 'σχεδίαση 7 νέων τύπων: ' + JSON.stringify(drawn));
await p.screenshot({ path: '/tmp/ui-charts2.png' });
// 2. γραμμή τάσης
await p.evaluate(() => { const { S } = window.__xls; S.wb.sheets[0].charts = []; window.__xls.commands.refreshAll(); });
await go('C1:C13'); await p.evaluate(() => window.__xls.commands.insertChart('lineMarkers')); await wait(150);
await p.evaluate(() => { window.__xls.commands.chartTrend(); }); await wait(200);
await p.evaluate(() => { const d = document.querySelector('dialog[open]'); d.querySelector('[name=type]').value = 'linear'; d.querySelector('[name=eq]').checked = true; d.querySelector('[name=r2]').checked = true; d.querySelector('.pbtn.primary').click(); }); await wait(250);
ok(await p.evaluate(() => window.__xls.S.wb.sheets[0].charts[0].series[0].trend?.type) === 'linear', 'γραμμή τάσης στη σειρά');
// 3. συγκεντρωτικός πίνακας με υπολογιζόμενο πεδίο, συγκεντρωτικό γράφημα, χρονολόγιο
await p.evaluate(() => { const { S } = window.__xls; S.wb.sheets[0].charts = []; }); await go('A1');
await p.evaluate(() => { window.__xls.commands.insertPivot(); }); await wait(300);
await p.evaluate(() => { const d = document.querySelector('dialog[open]'); const nw = d.querySelector('input[value="new"]') || d.querySelector('[name=dest][value=new]'); nw?.click(); d.querySelector('.pbtn.primary').click(); }); await wait(500);
const pvInfo = await p.evaluate(() => { const { S } = window.__xls; const sh = S.wb.sheets[S.si]; return { si: S.si, n: sh.pivots?.length }; });
ok(pvInfo.n === 1, 'συγκεντρωτικός πίνακας σε νέο φύλλο');
await p.evaluate(() => { const { S } = window.__xls; const pv = S.wb.sheets[S.si].pivots[0]; window.__xls.selectCell(pv.at.r, pv.at.c); });
// πεδία: Περιοχή στις γραμμές, Ποσό στις τιμές
await p.evaluate(async () => { for (const f of ['Περιοχή', 'Ποσό']) { const cb = [...document.querySelectorAll('.pv-pane input[data-f]')].find((x) => x.dataset.f === f); cb.checked = true; cb.dispatchEvent(new Event('change', { bubbles: true })); await new Promise((r) => setTimeout(r, 200)); } }); await wait(300);
await p.evaluate(() => { window.__xls.commands.pivotCalcField(); }); await wait(250);
await p.evaluate(() => { const d = document.querySelector('dialog[open]'); d.querySelector('[name=name]').value = 'Κέρδος'; d.querySelector('[name=formula]').value = "= Ποσό - 'Κόστος'"; d.querySelector('.pbtn.primary').click(); }); await wait(500);
const pvv = await p.evaluate(() => { const { S } = window.__xls; const si = S.si; const sh = S.wb.sheets[si]; const pv = sh.pivots[0]; const o = pv.out; const out = []; for (let r = o.r1; r <= o.r2; r++) { const row = []; for (let c = o.c1; c <= o.c2; c++) row.push(S.wb.getValue(si, r, c)); out.push(row); } return out; });
const sum = (col) => rows.slice(1).reduce((s, r) => s + +r[col], 0);
const grand = pvv.find((r) => r[0] === 'Γενικό σύνολο');
ok(grand && grand[1] === sum(2) && grand[2] === sum(2) - sum(3), 'υπολογιζόμενο πεδίο Κέρδος = Ποσό − Κόστος ' + JSON.stringify(grand));
await p.evaluate(() => window.__xls.commands.insertPivotChart()); await wait(400);
const pc = await p.evaluate(() => { const { S } = window.__xls; const ch = S.wb.sheets[S.si].charts[0]; return ch && { pivot: !!ch.pivot }; });
ok(pc?.pivot, 'συγκεντρωτικό γράφημα');
await p.evaluate(() => { const { S } = window.__xls; const pv = S.wb.sheets[S.si].pivots[0]; window.__xls.selectCell(pv.at.r + 1, pv.at.c); });
await p.evaluate(() => { window.__xls.commands.insertTimeline(); }); await wait(250);
await p.evaluate(() => document.querySelector('dialog[open] .pbtn.primary').click()); await wait(500);
ok(await p.evaluate(() => document.querySelectorAll('.slicer.timeline .tl-cell').length) >= 12, 'χρονολόγιο με μήνες');
await p.screenshot({ path: '/tmp/ui-pivot12.png' });
// επιλογή ενός μήνα στο χρονολόγιο → φιλτράρεται ο πίνακας
const before = grand[1];
const cellPos = await p.evaluate(() => { const c = document.querySelectorAll('.slicer.timeline .tl-cell')[0].getBoundingClientRect(); return { x: c.left + c.width / 2, y: c.top + c.height - 4 }; });
await p.mouse.click(cellPos.x, cellPos.y); await wait(600);
const after = await p.evaluate(() => { const { S } = window.__xls; const si = S.si; const pv = S.wb.sheets[si].pivots[0]; const o = pv.out; for (let r = o.r1; r <= o.r2; r++) if (S.wb.getValue(si, r, o.c1) === 'Γενικό σύνολο') return [S.wb.getValue(si, r, o.c1 + 1), pv.dateFilters]; return null; });
ok(after && after[0] < before && after[1], 'φίλτρο χρονολογίου: ' + JSON.stringify(after));
await p.screenshot({ path: '/tmp/ui-pivot12b.png' });
ok(errs.length === 0, 'χωρίς σφάλματα/προειδοποιήσεις JS ' + errs.join(' | '));
await b.close(); process.exit(fail ? 1 : 0);
