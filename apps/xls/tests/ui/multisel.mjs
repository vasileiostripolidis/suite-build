// Πολλαπλή επιλογή με Ctrl (όπως στο Excel): διαγραφή/εισαγωγή γραμμών και στηλών, διαγραφή κελιών, ύψος, απόκρυψη, αντιγραφή, γράφημα.
import puppeteer from 'puppeteer-core';
const b = await puppeteer.launch({ executablePath: '/usr/bin/google-chrome', args: ['--no-sandbox'], headless: 'new' });
const p = await b.newPage(); await p.setViewport({ width: 1400, height: 860 }); const errs = []; p.on('pageerror', (e) => errs.push(e.message));
await p.goto('http://localhost:4175/'); await new Promise((r) => setTimeout(r, 900));
await p.evaluate(() => indexedDB.deleteDatabase('xls-recovery')); await p.reload(); await new Promise((r) => setTimeout(r, 1100));
const wait = (ms) => new Promise((r) => setTimeout(r, ms)); const res = []; const ok = (n, c, x = '') => res.push(`${c ? '✅' : '❌'} ${n} ${x}`);
const fill = () => p.evaluate(() => { const { S } = window.__xls; S.doc.change('δοκιμή', () => { for (let r = 0; r < 30; r++) for (let c = 0; c < 5; c++) S.doc.input(S.si, r, c, `${String.fromCharCode(65 + c)}${r + 1}`); }); });
const val = (r, c) => p.evaluate((r, c) => window.__xls.S.wb.getValue(window.__xls.S.si, r, c), r, c);
const sel = (ranges) => p.evaluate((rs) => { const { S } = window.__xls; S.sel.ranges = rs; S.sel.r = rs.at(-1).r1; S.sel.c = rs.at(-1).c1; }, ranges);
const ROWS = (a) => ({ r1: a, c1: 0, r2: a, c2: 16383 }); const COLS = (a) => ({ r1: 0, c1: a, r2: 1048575, c2: a });
await fill();
// γραμμές 12, 17, 22 με Ctrl → Διαγραφή γραμμών
await sel([ROWS(11), ROWS(16), ROWS(21)]); await p.evaluate(() => window.__xls.commands.deleteRows()); await wait(100);
ok('διαγραφή μη συνεχόμενων γραμμών 12, 17, 22', (await val(11, 0)) === 'A13' && (await val(15, 0)) === 'A18' && (await val(19, 0)) === 'A23' && (await val(10, 0)) === 'A11', `${await val(11, 0)} ${await val(15, 0)} ${await val(19, 0)}`);
await p.evaluate(() => window.__xls.commands.undo()); await wait(80);
ok('αναίρεση με μία κίνηση', (await val(11, 0)) === 'A12' && (await val(21, 0)) === 'A22');
// κελιά σε μη συνεχόμενες γραμμές (όχι ολόκληρες) → «Διαγραφή…» → ολόκληρη γραμμή
await sel([{ r1: 11, c1: 1, r2: 11, c2: 1 }, { r1: 16, c1: 2, r2: 16, c2: 2 }, { r1: 21, c1: 0, r2: 21, c2: 0 }]); await p.evaluate(() => window.__xls.commands.deleteRows()); await wait(80);
ok('διαγραφή γραμμών από κελιά με Ctrl', (await val(11, 0)) === 'A13' && (await val(19, 0)) === 'A23');
await p.evaluate(() => window.__xls.commands.undo()); await wait(80);
// στήλες B και D
await sel([COLS(1), COLS(3)]); await p.evaluate(() => window.__xls.commands.deleteCols()); await wait(80);
ok('διαγραφή μη συνεχόμενων στηλών B, D', (await val(0, 0)) === 'A1' && (await val(0, 1)) === 'C1' && (await val(0, 2)) === 'E1');
await p.evaluate(() => window.__xls.commands.undo()); await wait(80);
// εισαγωγή γραμμών πριν από την 5 και την 10
await sel([ROWS(4), ROWS(9)]); await p.evaluate(() => window.__xls.commands.insertRows()); await wait(80);
ok('εισαγωγή γραμμών σε δύο σημεία', (await val(4, 0)) == null && (await val(5, 0)) === 'A5' && (await val(10, 0)) == null && (await val(11, 0)) === 'A10');
await p.evaluate(() => window.__xls.commands.undo()); await wait(80);
// διαγραφή κελιών με μετακίνηση προς τα πάνω σε δύο περιοχές
await sel([{ r1: 2, c1: 1, r2: 2, c2: 1 }, { r1: 5, c1: 3, r2: 6, c2: 3 }]); await p.evaluate(() => window.__xls.commands.shiftCells('up')); await wait(80);
ok('διαγραφή κελιών (πάνω) σε δύο περιοχές', (await val(2, 1)) === 'B4' && (await val(5, 3)) === 'D8' && (await val(2, 3)) === 'D3');
await p.evaluate(() => window.__xls.commands.undo()); await wait(80);
// ύψος γραμμών και απόκρυψη
await sel([ROWS(2), ROWS(8)]); await p.evaluate(() => { window.__xls.commands.setSize('row', 40); }); await wait(60);
ok('ύψος σε μη συνεχόμενες γραμμές', await p.evaluate(() => { const s = window.__xls.S.wb.sheets[window.__xls.S.si]; return s.rows.get(2)?.h === 40 && s.rows.get(8)?.h === 40; }));
await sel([COLS(1), COLS(3)]); await p.evaluate(() => window.__xls.commands.hideCols()); await wait(60);
ok('απόκρυψη μη συνεχόμενων στηλών', await p.evaluate(() => { const s = window.__xls.S.wb.sheets[window.__xls.S.si]; return !!s.cols.get(1)?.hidden && !!s.cols.get(3)?.hidden && !s.cols.get(2)?.hidden; }));
await p.evaluate(() => window.__xls.commands.unhideCols()); 
// αντιγραφή A1:A3 + C1:C3 → επικόλληση στο G1 (συνεχόμενα)
await sel([{ r1: 0, c1: 0, r2: 2, c2: 0 }, { r1: 0, c1: 2, r2: 2, c2: 2 }]);
await p.focus('#cellInput'); await p.keyboard.down('Control'); await p.keyboard.press('c'); await p.keyboard.up('Control'); await wait(80);
await p.evaluate(() => window.__xls.selectCell(0, 6)); await p.focus('#cellInput'); await p.keyboard.down('Control'); await p.keyboard.press('v'); await p.keyboard.up('Control'); await wait(200);
ok('αντιγραφή μη συνεχόμενων στηλών', (await val(0, 6)) === 'A1' && (await val(2, 7)) === 'C3', `${await val(0, 6)} ${await val(2, 7)}`);
// γράφημα από A και C
await p.evaluate(() => { const { S } = window.__xls; S.doc.change('x', () => { for (let r = 1; r < 6; r++) { S.doc.input(S.si, r, 2, String(r * 10)); S.doc.input(S.si, r, 3, String(r)); } S.doc.input(S.si, 0, 2, 'Πωλήσεις'); S.doc.input(S.si, 0, 3, 'Άλλο'); }); });
await sel([{ r1: 0, c1: 0, r2: 5, c2: 0 }, { r1: 0, c1: 2, r2: 5, c2: 2 }]); await p.evaluate(() => window.__xls.commands.insertChart('colClustered')); await wait(200);
const ch = await p.evaluate(() => window.__xls.S.wb.sheets[window.__xls.S.si].charts.at(-1)?.series.map((s) => s.val));
ok('γράφημα από μη συνεχόμενες στήλες', ch?.length === 1 && /\$C\$2:\$C\$6/.test(ch[0]), JSON.stringify(ch));
ok('χωρίς σφάλματα JS', !errs.length, errs.join(' | '));
console.log(res.join('\n')); await b.close();
