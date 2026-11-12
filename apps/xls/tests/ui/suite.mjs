// Έλεγχος σουίτας: λειτουργία Προβολής, Πείτε μου, πρότυπα, σχόλια, Claude (χωρίς κλήση δικτύου), σύμπτυξη κορδέλας, ζουμ.
import puppeteer from 'puppeteer-core';
const b = await puppeteer.launch({ executablePath: '/usr/bin/google-chrome', args: ['--no-sandbox'], headless: 'new', protocolTimeout: 30000 });
const wait = (ms) => new Promise((r) => setTimeout(r, ms));
const p = await b.newPage(); await p.setViewport({ width: 1400, height: 860 });
const errs = []; p.on('pageerror', (e) => errs.push(e.message));
await p.goto('http://localhost:4175/'); await wait(2000);
const discard = async () => { await wait(150); await p.evaluate(() => { const b = [...document.querySelectorAll('dialog[open] button')].find((x) => /Χωρίς αποθήκευση/.test(x.textContent)); b?.click(); }); await wait(300); };
let fail = 0; const ok = (c, m) => { console.log((c ? 'ok   ' : 'FAIL ') + m); if (!c) fail++; };
// κενό βιβλίο
await p.evaluate(() => { window.__xls.commands.newBook(); }); await discard();
// λειτουργία προβολής: δεν επιτρέπεται επεξεργασία
await p.evaluate(() => window.__xls.commands.setMode('view')); await wait(100);
await p.keyboard.type('5'); await p.keyboard.press('Enter'); await wait(100);
ok(await p.evaluate(() => window.__xls.S.wb.getInput(0, 0, 0)) === '', 'Προβολή: η πληκτρολόγηση δεν αλλάζει το κελί');
ok(await p.evaluate(() => document.querySelector('#modeLabel').textContent) === 'Προβολή', 'ετικέτα λειτουργίας');
await p.evaluate(() => window.__xls.commands.bold()); 
ok(await p.evaluate(() => window.__xls.S.doc.undoStack.length) === 0, 'Προβολή: η μορφοποίηση μπλοκάρεται');
await p.evaluate(() => window.__xls.commands.setMode('edit')); await wait(100);
await p.evaluate(() => window.__xls.selectCell(0, 0)); await p.keyboard.type('7'); await p.keyboard.press('Enter'); await wait(100);
ok(await p.evaluate(() => window.__xls.S.wb.getInput(0, 0, 0)) === '7' || console.log(await p.evaluate(() => [window.__xls.S.wb.getInput(0, 0, 0), window.__xls.S.wb.getInput(0, 1, 0), document.activeElement.id, window.__xls.S.doc.readOnly])) , 'Επεξεργασία: η πληκτρολόγηση λειτουργεί ξανά');
// Πείτε μου → Έντονα
await p.evaluate(() => window.__xls.selectCell(0, 0));
await p.keyboard.down('Alt'); await p.keyboard.press('q'); await p.keyboard.up('Alt'); await wait(100);
ok(await p.evaluate(() => !document.querySelector('#tellMe').hidden), 'Alt+Q ανοίγει το «Πείτε μου»');
await p.keyboard.type('Έντονα'); await wait(100); await p.keyboard.press('Enter'); await wait(150);
ok(await p.evaluate(() => { const { S } = window.__xls; const c = S.wb.sheets[0].cell(0, 0); return !!S.wb.styles[c.s]?.font?.b; }), '«Πείτε μου» εκτελεί την εντολή (Έντονα)');
// σύμπτυξη κορδέλας
await p.keyboard.down('Control'); await p.keyboard.press('F1'); await p.keyboard.up('Control'); await wait(100);
ok(await p.evaluate(() => getComputedStyle(document.querySelector('#ribbon')).display === 'none'), 'Ctrl+F1 συμπτύσσει την κορδέλα');
await p.evaluate(() => document.querySelector('[data-tab="data"]').click()); await wait(100);
ok(await p.evaluate(() => getComputedStyle(document.querySelector('#ribbon')).display !== 'none'), 'κλικ σε καρτέλα την αναπτύσσει');
// πρότυπα
for (const id of ['budget', 'invoice', 'todo', 'expenses', 'schedule']) {
  await p.evaluate(() => document.querySelector('[data-tab="file"]').click()); await wait(200);
  await p.evaluate((id) => document.querySelector(`[data-tpl="${id}"]`).click(), id); await discard();
  const r = await p.evaluate(() => { const { S } = window.__xls; let errs = 0; let n = 0; for (const [, c] of S.wb.sheets[0].cells) { n++; if (c.v && typeof c.v === 'object' && c.v.code) errs++; } return { n, errs, bs: document.querySelector('#backstage').hidden }; });
  ok(r.n > 10 && r.errs === 0 && r.bs, `πρότυπο ${id}: ${r.n} κελιά, ${r.errs} σφάλματα`);
}
const tot = await p.evaluate(() => { const { S } = window.__xls; return S.wb.getValue(0, 1, 1); });
void tot;
await p.evaluate(() => { document.querySelector('[data-tab="file"]').click(); }); await wait(200);
await p.evaluate(() => document.querySelector('[data-tpl="invoice"]').click()); await discard();
ok(await p.evaluate(() => window.__xls.S.wb.getValue(0, 16, 4)) === 124, 'τιμολόγιο: πληρωτέο 124 (100 + ΦΠΑ 24%)');
// σχόλια
await p.evaluate(() => window.__xls.selectCell(2, 2)); await p.evaluate(() => window.__xls.commands.newComment()); await wait(150);
await p.keyboard.type('Έλεγχος ποσού'); await p.keyboard.down('Control'); await p.keyboard.press('Enter'); await p.keyboard.up('Control'); await wait(150);
await p.evaluate(() => window.__xls.commands.commentsPane()); await wait(200);
ok(await p.evaluate(() => document.querySelectorAll('#commentsPaneEl .cp-item').length) === 1, 'παράθυρο σχολίων: 1 σχόλιο');
// Claude: εφαρμογή απάντησης (χωρίς δίκτυο, με εικονική απάντηση)
await p.evaluate(() => { localStorage.setItem('xls.claudeKey', JSON.stringify('sk-ant-test')); window.fetch = async () => new Response(JSON.stringify({ content: [{ type: 'text', text: '{"reply":"Έτοιμο.","edits":[{"cell":"H1","value":"Σύνολο"},{"cell":"H2","value":"=SUM(1,2)"}],"format":[{"range":"H1","bold":true}]}' }] }), { status: 200 }); });
await p.evaluate(() => window.__xls.commands.claudePane()); await wait(200);
await p.type('#claudePrompt', 'Βάλε σύνολο'); await p.keyboard.press('Enter'); await wait(500);
await p.evaluate(() => document.querySelector('[data-a="apply"]').click()); await wait(200);
ok(await p.evaluate(() => window.__xls.S.wb.getValue(0, 1, 7)) === 3, 'Claude: εφαρμογή αλλαγών (H2 = 3)');
await p.evaluate(() => window.__xls.commands.undo()); await wait(100);
ok(await p.evaluate(() => window.__xls.S.wb.getInput(0, 1, 7)) === '', 'Claude: αναίρεση με ένα βήμα');
// ζουμ από τη γραμμή κατάστασης
await p.evaluate(() => { window.__xls.commands.zoomDialog(); }); await wait(150);
await p.evaluate(() => { document.querySelector('dialog input[value="75"]').click(); document.querySelector('dialog .pbtn.primary').click(); }); await wait(150);
ok(await p.evaluate(() => document.querySelector('#zoomPct').textContent) === '75%', 'παράθυρο ζουμ 75%');
ok(errs.length === 0, 'χωρίς σφάλματα JS ' + errs.join(' | '));
await b.close(); process.exit(fail ? 1 : 0);
