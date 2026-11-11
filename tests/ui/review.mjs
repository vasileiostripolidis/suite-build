// Δοκιμές Φάσης 9: σχόλια/σημειώσεις, προστασία, αρχεία με κωδικό, μακροεντολές VBA.
// Χρήση: node review.mjs <φάκελος λήψεων>
import puppeteer from 'puppeteer-core';
import { readdirSync, readFileSync, rmSync, mkdirSync } from 'fs';
import { execSync } from 'child_process';
const DL = process.argv[2] || '/tmp/uirev'; rmSync(DL, { recursive: true, force: true }); mkdirSync(DL, { recursive: true });
const b = await puppeteer.launch({ executablePath: '/usr/bin/google-chrome', args: ['--no-sandbox'], headless: 'new' });
const p = await b.newPage(); await p.setViewport({ width: 1400, height: 860 }); const errs = []; p.on('pageerror', (e) => errs.push(e.message)); p.on('console', (m) => { if (m.type() === 'error') errs.push(m.text()); });
const cdp = await p.createCDPSession(); await cdp.send('Browser.setDownloadBehavior', { behavior: 'allow', downloadPath: DL });
await p.goto('http://localhost:4175/'); await new Promise((r) => setTimeout(r, 900));
await p.evaluate(() => { indexedDB.deleteDatabase('xls-recovery'); localStorage.setItem('xls.user', 'Ελένη'); }); await p.reload(); await new Promise((r) => setTimeout(r, 1100));
const res = []; const ok = (n, c, x = '') => res.push(`${c ? '✅' : '❌'} ${n} ${x}`);
process.on('uncaughtException', (e) => { console.log(res.join('\n')); console.log('ΣΦΑΛΜΑ:', e.message, errs); process.exit(1); });
const wait = (ms) => new Promise((r) => setTimeout(r, ms));
const go = async (a) => { await p.click('#nameBox', { clickCount: 3 }); await p.keyboard.type(a); await p.keyboard.press('Enter'); await wait(60); };
const val = (a) => p.evaluate((a) => { const m = /^([A-Z]+)(\d+)$/.exec(a); let c = 0; for (const ch of m[1]) c = c * 26 + ch.charCodeAt(0) - 64; const v = window.__xls.S.wb.getValue(window.__xls.S.si, +m[2] - 1, c - 1); return v && v.code ? v.code : v; }, a);
const dlg = async (fill) => { await wait(150); await p.evaluate(fill); await wait(50); await p.click('dialog[open] .pbtn.primary'); await wait(250); };
await p.evaluate(() => { const { S } = window.__xls; S.doc.change('x', () => { for (let r = 0; r < 5; r++) { S.doc.input(0, r, 0, 'Τιμή ' + r); S.doc.input(0, r, 1, String(r * 10)); } }); });
// σημείωση
await go('B2'); await p.keyboard.down('Shift'); await p.keyboard.press('F2'); await p.keyboard.up('Shift'); await wait(200);
await p.keyboard.type('Έλεγχος ποσού'); await go('D5'); await wait(200);
let cm = await p.evaluate(() => [...window.__xls.S.wb.sheets[0].comments.values()]);
ok('νέα σημείωση (Shift+F2)', cm.length === 1 && cm[0].type === 'note' && cm[0].text === 'Έλεγχος ποσού' && cm[0].author === 'Ελένη', JSON.stringify(cm));
// σχόλιο με απάντηση
await go('A3'); await p.evaluate(() => window.__xls.commands.newComment()); await wait(200);
await p.keyboard.type('Γιατί είναι μηδέν;'); await p.evaluate(() => document.querySelector('.cm-thread [data-a=post]').click()); await wait(200);
await p.evaluate(() => { const t = document.querySelector('.cm-thread textarea'); t.value = 'Διορθώθηκε.'; document.querySelector('.cm-thread [data-a=post]').click(); }); await wait(200);
cm = await p.evaluate(() => window.__xls.S.wb.sheets[0].comments.get(2 * 16384));
ok('σχόλιο και απάντηση', cm?.type === 'thread' && cm.text === 'Γιατί είναι μηδέν;' && cm.replies?.[0]?.text === 'Διορθώθηκε.', JSON.stringify(cm));
await p.screenshot({ path: '/tmp/xls-comment.png' });
await p.keyboard.press('Escape'); await go('F8');
// ένδειξη σημείωσης και εμφάνιση στο πέρασμα του ποντικιού
const pos = await p.evaluate(() => { const { cellRect } = window.__xls; const rc = cellRect(1, 1); const g = document.getElementById('gridScroll').getBoundingClientRect(); return { x: g.left + rc.x + rc.w / 2, y: g.top + rc.y + rc.h / 2 }; });
await p.mouse.move(pos.x, pos.y); await wait(250);
ok('η σημείωση εμφανίζεται στο πέρασμα του ποντικιού', await p.evaluate(() => [...document.querySelectorAll('.cm-note')].some((x) => /Έλεγχος ποσού/.test(x.textContent) && !x.hidden)));
await p.mouse.move(5, 400); await wait(150);
// αναίρεση σχολίου
await p.keyboard.down('Control'); await p.keyboard.press('z'); await p.keyboard.up('Control'); await wait(150);
ok('αναίρεση απάντησης', (await p.evaluate(() => window.__xls.S.wb.sheets[0].comments.get(2 * 16384)?.replies?.length)) === 0);
// προστασία φύλλου με κωδικό
await p.evaluate(() => { window.__xls.commands.protectSheet(); });
await dlg(() => { document.querySelector('dialog[open] [name=pw]').value = 'κλειδί'; });
await dlg(() => { document.querySelector('dialog[open] [name=pw]').value = 'κλειδί'; }); await wait(1500);
ok('προστασία φύλλου', await p.evaluate(() => window.__xls.S.wb.sheets[0].props.protection?.on === true && !!window.__xls.S.wb.sheets[0].props.protection.pw?.hash));
await go('B3'); await p.keyboard.type('5'); await wait(150);
ok('κλειδωμένο κελί: δεν επεξεργάζεται', !(await p.evaluate(() => !!window.__xls.S.editing)) && (await val('B3')) === 20);
await p.keyboard.press('Delete'); await wait(100); ok('κλειδωμένο κελί: δεν σβήνεται', (await val('B3')) === 20);
await p.evaluate(() => window.__xls.commands.bold()); await wait(100); ok('μορφοποίηση μπλοκαρισμένη', !(await p.evaluate(() => window.__xls.S.wb.styles[window.__xls.S.wb.sheets[0].cells.get(2 * 16384 + 1)?.s || 0]?.font?.b)));
await p.evaluate(() => { window.__xls.commands.unprotectSheet(); }); await dlg(() => { document.querySelector('dialog[open] [name=pw]').value = 'λάθος'; }); await wait(1500);
const stillOn = await p.evaluate(() => window.__xls.S.wb.sheets[0].props.protection?.on); await p.evaluate(() => document.querySelector('dialog[open] .pbtn.primary')?.click()); await wait(150);
ok('λάθος κωδικός: η προστασία μένει', stillOn === true);
await p.evaluate(() => { window.__xls.commands.unprotectSheet(); }); await dlg(() => { document.querySelector('dialog[open] [name=pw]').value = 'κλειδί'; }); await wait(1500);
ok('σωστός κωδικός: κατάργηση προστασίας', (await p.evaluate(() => window.__xls.S.wb.sheets[0].props.protection?.on)) === false);
// προστασία δομής βιβλίου
await p.evaluate(() => { window.__xls.commands.protectWorkbook(); }); await dlg(() => {}); await wait(200);
await p.evaluate(() => window.__xls.commands.addSheet()); await wait(150);
ok('προστασία δομής: δεν προστίθεται φύλλο', (await p.evaluate(() => window.__xls.S.wb.sheets.length)) === 1);
await p.evaluate(() => { window.__xls.commands.protectWorkbook(); }); await wait(300);
// μακροεντολή: δημιουργία στον επεξεργαστή, εκτέλεση, αναίρεση
await p.evaluate(() => window.__xls.commands.vbaEditor()); await wait(200);
await p.evaluate(() => { const t = document.getElementById('vbeCode'); t.value = 'Sub Διπλασιασμός()\n    Dim c\n    For Each c In Range("B1:B5")\n        c.Value = c.Value * 2\n    Next\n    Range("C1").Value = WorksheetFunction.Sum(Range("B1:B5"))\n    Range("C1").Font.Bold = True\n    Debug.Print "ok"\nEnd Sub\n'; t.dispatchEvent(new Event('input')); t.setSelectionRange(10, 10); });
await p.evaluate(() => { window.__xls.__msg = 0; document.getElementById('vbeRun').click(); }); await wait(800);
ok('εκτέλεση μακροεντολής', (await val('B3')) === 40 && (await val('C1')) === 200 && (await p.evaluate(() => document.getElementById('vbeImm').textContent)) === 'ok', `${await val('B3')} ${await val('C1')}`);
await p.evaluate(() => { document.getElementById('vbeClose').click(); }); await wait(100);
await p.keyboard.down('Control'); await p.keyboard.press('z'); await p.keyboard.up('Control'); await wait(250);
ok('αναίρεση μακροεντολής σε ένα βήμα', (await val('B3')) === 20 && (await val('C1')) == null);
// μη επιτρεπτή εντολή
await p.evaluate(() => { const v = window.__xls.S.wb.vba; v.modules.find((m) => m.name === 'Module1').code += '\nSub Κακό()\n    Shell "cmd.exe"\nEnd Sub\n'; window.__xls.commands.runMacro('Κακό'); }); await wait(400);
const shellMsg = await p.evaluate(() => document.querySelector('dialog[open]')?.textContent || '');
ok('Shell απορρίπτεται', /δεν επιτρέπεται για λόγους ασφαλείας/.test(shellMsg), shellMsg.slice(0, 80));
await p.evaluate(() => document.querySelector('dialog[open] [data-x]')?.click()); await wait(150);
// .xlsm: αποθήκευση και άνοιγμα — οι μακροεντολές ανοίγουν απενεργοποιημένες με ειδοποίηση
const xlsm = await p.evaluate(async () => { const { S, files } = window.__xls; const bytes = await files.serialize(S.wb, 'xlsm'); return Array.from(bytes); });
await p.evaluate(async (arr) => { const { files } = window.__xls; await files.openBytes(new Uint8Array(arr), 'μακρο.xlsm', null); }, xlsm); await wait(500);
ok('.xlsm: οι μακροεντολές διαβάζονται και είναι απενεργοποιημένες', await p.evaluate(() => !!window.__xls.S.wb.vba?.modules.some((m) => /Διπλασιασμός/.test(m.code)) && window.__xls.S.wb.vba.enabled === false && !!document.getElementById('vbaBar')));
await p.evaluate(() => document.querySelector('#vbaBar [data-a=on]').click()); await wait(200);
ok('Ενεργοποίηση περιεχομένου', await p.evaluate(() => window.__xls.S.wb.vba.enabled === true && !document.getElementById('vbaBar')));
ok('.xlsm: σχόλια και σημειώσεις διατηρούνται', await p.evaluate(() => { const c = window.__xls.S.wb.sheets[0].comments; return c.get(16385)?.type === 'note' && c.get(2 * 16384)?.type === 'thread'; }));
// κρυπτογράφηση: αποθήκευση με κωδικό και άνοιγμα
await p.evaluate(() => { window.__xls.commands.encryptFile(); }); await dlg(() => { document.querySelector('dialog[open] [name=pw]').value = 'Μυστικό!'; }); await dlg(() => { document.querySelector('dialog[open] [name=pw]').value = 'Μυστικό!'; });
await p.evaluate(() => { window.__xls.files.saveAs('xlsx'); }); await wait(300);
await p.evaluate(() => { const d = document.querySelector('dialog[open]'); d.querySelector('[name=name]').value = 'κρυπτο'; d.querySelector('.pbtn.primary').click(); }); await wait(600);
await p.evaluate(() => [...document.querySelectorAll('dialog[open] button')].find((x) => /Συνέχεια χωρίς μακροεντολές/.test(x.textContent))?.click()); await wait(2500); // προειδοποίηση: το έργο VBA δεν μπαίνει σε .xlsx
const files = readdirSync(DL); const enc = files.find((f) => /κρυπτο\.(xlsx|xlsm)$/.test(f));
ok('αρχείο με κωδικό αποθηκεύτηκε', !!enc, files.join());
if (enc) {
  const head = readFileSync(`${DL}/${enc}`).subarray(0, 4).toString('hex'); ok('το αρχείο είναι κρυπτογραφημένο (CFB)', head === 'd0cf11e0', head);
  let py = ''; try { py = execSync(`python3 -c "import msoffcrypto,io,openpyxl;f=msoffcrypto.OfficeFile(open('${DL}/${enc}','rb'));f.load_key(password='Μυστικό!');o=io.BytesIO();f.decrypt(o,verify_integrity=True);o.seek(0);print(openpyxl.load_workbook(o).active['A1'].value)"`).toString().trim(); } catch (e) { py = String(e.message).slice(0, 200); }
  ok('αποκρυπτογράφηση με msoffcrypto (έλεγχος ακεραιότητας)', py === 'Τιμή 0', py);
  const bytes = Array.from(readFileSync(`${DL}/${enc}`));
  const opening = p.evaluate(async (arr) => window.__xls.files.openBytes(new Uint8Array(arr), 'κρυπτο.xlsx', null), bytes); await wait(500);
  await p.evaluate(() => { document.querySelector('dialog[open] [name=pw]').value = 'λάθος'; document.querySelector('dialog[open] .pbtn.primary').click(); }); await wait(1800);
  const wrong = await p.evaluate(() => /δεν είναι σωστός/.test(document.querySelector('dialog[open]')?.textContent || ''));
  await p.evaluate(() => { document.querySelector('dialog[open] [name=pw]').value = 'Μυστικό!'; document.querySelector('dialog[open] .pbtn.primary').click(); }); await opening; await wait(500);
  ok('άνοιγμα με κωδικό (λάθος → ξανά, σωστός → ανοίγει)', wrong && (await val('A1')) === 'Τιμή 0' && (await p.evaluate(() => window.__xls.files.filePassword())) === 'Μυστικό!');
}
ok('χωρίς σφάλματα κονσόλας', errs.length === 0, errs.slice(0, 3).join(' | '));
console.log(res.join('\n'));
await b.close();
