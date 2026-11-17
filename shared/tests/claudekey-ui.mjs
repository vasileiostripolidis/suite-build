// Κάρτα σύνδεσης με το Claude (DOC και XLS): καθαρισμός επικόλλησης, απόρριψη λάθος κλειδιού, σύνδεση, αλλαγή, αποσύνδεση,
// άνοιγμα της αλλαγής όταν η Anthropic απορρίπτει το κλειδί. Οι απαντήσεις της Anthropic προσομοιώνονται.
import puppeteer from 'puppeteer-core';
const GOOD = 'sk-ant-api03-' + 'A'.repeat(40); const BAD = 'sk-ant-api03-' + 'B'.repeat(40); const GOOD2 = 'sk-ant-api03-' + 'C'.repeat(40);
const b = await puppeteer.launch({ executablePath: '/usr/bin/google-chrome', args: ['--no-sandbox'] });
const res = []; const ok = (n, c, x = '') => res.push(`${c ? '✅' : '❌'} ${n}${x ? ` — ${x}` : ''}`);
const wait = (ms) => new Promise((r) => setTimeout(r, ms));
for (const [app, port] of [['doc', 4178], ['xls', 4175]]) {
  const p = await b.newPage(); await p.setViewport({ width: 1500, height: 900 });
  const errs = []; p.on('pageerror', (e) => errs.push(e.message));
  p.on('dialog', (d) => d.accept());
  await p.setRequestInterception(true);
  p.on('request', (r) => {
    if (!r.url().startsWith('https://api.anthropic.com/')) return r.continue();
    const k = r.headers()['x-api-key'];
    if (r.method() === 'OPTIONS') return r.respond({ status: 204, headers: { 'access-control-allow-origin': '*', 'access-control-allow-headers': '*', 'access-control-allow-methods': '*' } });
    const st = k === BAD ? 401 : 200;
    const body = r.url().includes('/v1/models') ? '{"data":[]}' : '{"content":[{"type":"text","text":"{\\"reply\\":\\"ΟΚ\\",\\"edits\\":[]}"}]}';
    return r.respond({ status: st, contentType: 'application/json', headers: { 'access-control-allow-origin': '*' }, body: st === 401 ? '{"error":{"message":"invalid x-api-key"}}' : body });
  });
  await p.goto(`http://localhost:${port}/`); await wait(1800);
  await p.evaluate(() => { localStorage.clear(); }); await p.reload(); await wait(1800);
  await p.evaluate(() => document.querySelector('[data-cmd="claudePane"]').click()); await wait(500);
  const card = app === 'doc' ? '#claudeSetup' : '#claudePaneEl .claude-setup';
  ok(`${app}: χωρίς κλειδί εμφανίζεται η κάρτα σύνδεσης`, await p.evaluate((c) => !!document.querySelector(`${c} .ck-in`) && !document.querySelector(c).hidden, card));
  // λάθος κομμάτι κειμένου
  await p.evaluate((c) => { const i = document.querySelector(`${c} .ck-in`); i.value = 'npm install @anthropic-ai/sdk'; i.dispatchEvent(new Event('input')); document.querySelector(`${c} [data-ck="save"]`).click(); }, card); await wait(300);
  ok(`${app}: λάθος κείμενο δεν αποθηκεύεται`, await p.evaluate((c) => document.querySelector(`${c} .ck-msg`).textContent.includes('Δεν βρέθηκε κλειδί'), card));
  // απορριπτόμενο κλειδί
  await p.evaluate((c, k) => { const i = document.querySelector(`${c} .ck-in`); i.value = k; document.querySelector(`${c} [data-ck="save"]`).click(); }, card, BAD); await wait(800);
  ok(`${app}: κλειδί που απορρίπτει η Anthropic δεν αποθηκεύεται`, await p.evaluate((c) => document.querySelector(`${c} .ck-msg`).textContent.includes('δεν δέχτηκε') && !localStorage.getItem('suite.claudeKey'), card));
  // σωστό κλειδί μέσα σε γραμμή .env
  await p.evaluate((c, k) => { const i = document.querySelector(`${c} .ck-in`); i.value = ` ANTHROPIC_API_KEY="${k}" `; i.dispatchEvent(new Event('input')); document.querySelector(`${c} [data-ck="save"]`).click(); }, card, GOOD); await wait(900);
  ok(`${app}: σύνδεση (το κλειδί βρέθηκε μέσα στη γραμμή)`, await p.evaluate((k) => localStorage.getItem('suite.claudeKey') === k, GOOD));
  ok(`${app}: μετά τη σύνδεση φαίνεται η συνομιλία`, await p.evaluate((c) => document.querySelector(c).hidden, card));
  // κουμπί κλειδιού: διαχείριση, αλλαγή
  await p.evaluate((a) => (a === 'doc' ? document.querySelector('[data-cmd="claudeKey"]') : document.querySelector('#claudePaneEl [data-key]')).click(), app); await wait(300);
  const mgr = app === 'doc' ? '#claudeKeyMgr' : '#claudePaneEl .claude-keymgr';
  ok(`${app}: κουμπί κλειδιού δείχνει το συνδεδεμένο κλειδί`, await p.evaluate((m) => !document.querySelector(m).hidden && document.querySelector(`${m} code`).textContent.endsWith('AAAA'), mgr));
  await p.evaluate((m) => document.querySelector(`${m} [data-ck="change"]`).click(), mgr); await wait(200);
  await p.evaluate((m, k) => { const i = document.querySelector(`${m} .ck-in`); i.value = k; document.querySelector(`${m} [data-ck="save"]`).click(); }, mgr, GOOD2); await wait(900);
  ok(`${app}: αλλαγή κλειδιού`, await p.evaluate((k) => localStorage.getItem('suite.claudeKey') === k, GOOD2));
  // αποσύνδεση
  await p.evaluate((a) => (a === 'doc' ? document.querySelector('[data-cmd="claudeKey"]') : document.querySelector('#claudePaneEl [data-key]')).click(), app); await wait(200);
  await p.evaluate((m) => document.querySelector(`${m} [data-ck="remove"]`).click(), mgr); await wait(500);
  ok(`${app}: αποσύνδεση → ξανά η κάρτα σύνδεσης`, await p.evaluate((c) => !localStorage.getItem('suite.claudeKey') && !document.querySelector(c).hidden, card));
  // κλειδί που ακυρώθηκε αργότερα: η αποστολή ανοίγει την αλλαγή κλειδιού
  await p.evaluate((k) => localStorage.setItem('suite.claudeKey', k), BAD); await p.reload(); await wait(1800);
  await p.evaluate(() => document.querySelector('[data-cmd="claudePane"]').click()); await wait(400);
  await p.evaluate(() => { const t = document.querySelector('#claudePrompt'); t.value = 'Γεια'; }); await p.focus('#claudePrompt'); await p.keyboard.press('Enter'); await wait(1500);
  ok(`${app}: απορριφθέν κλειδί στη χρήση → ανοίγει η αλλαγή κλειδιού`, await p.evaluate((m) => !document.querySelector(m).hidden && !!document.querySelector(`${m} .ck-in`), mgr));
  ok(`${app}: χωρίς σφάλματα JS`, !errs.length, errs.join(' | '));
  await p.close();
}
console.log(res.join('\n')); await b.close();
