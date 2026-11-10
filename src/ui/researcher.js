// Έρευνα (όπως το «Researcher» του Word, που έχει πλέον καταργηθεί εκεί): ψάχνει στο web με το Claude και
// επιστρέφει σύνοψη με αριθμημένες παραπομπές και τις πηγές. Πέρα από το Word:
// • η σύνοψη μπαίνει στο έγγραφο με πραγματικές παραπομπές και οι πηγές προστίθενται στη Βιβλιογραφία,
// • απόσπασμα από πηγή με αυτόματη παραπομπή, διάρθρωση εγγράφου (επικεφαλίδες) από το θέμα,
// • ερωτήσεις συνέχειας στο ίδιο θέμα, επιλογή γλώσσας και είδους πηγών.
import { $, ch, commands, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, setDirty, toast } from '../app/ui.js';
import { icons } from '../core/icons.js';

let R = { query: '', text: '', srcs: [], cites: [], history: [] };
const sources = () => state.page.sources || (state.page.sources = []);
const domain = (u) => { try { return new URL(u).hostname.replace(/^www\./, ''); } catch { return u; } };
const today = () => new Date().toLocaleDateString('el-GR');

function pane() {
  let p = $('#resPane');
  if (!p) {
    p = document.createElement('aside'); p.id = 'resPane'; p.className = 'side res-pane'; p.hidden = true; $('.workspace').appendChild(p);
    p.innerHTML = `<div class="side-h">Έρευνα <button class="btn sm" data-rs="close"><i data-lucide="x"></i></button></div>
      <div class="res-body">
        <div class="res-q"><input id="resQ" placeholder="Θέμα ή ερώτηση, π.χ. «ενεργειακή κρίση Ευρώπη 2025»"><button class="pill sm primary" data-rs="go">Αναζήτηση</button></div>
        <div class="ms-row small"><select id="resLang"><option value="el">Απάντηση στα ελληνικά</option><option value="en">Answer in English</option></select><select id="resKind"><option value="any">Όλες οι πηγές</option><option value="academic">Ακαδημαϊκές/επιστημονικές</option><option value="official">Επίσημες (κυβερνήσεις, οργανισμοί)</option><option value="news">Ειδησεογραφία</option></select></div>
        <div id="resOut" class="res-out"><p class="muted small">Γράψε ένα θέμα. Το DOC θα ψάξει στο διαδίκτυο, θα γράψει σύνοψη με παραπομπές και θα σου δείξει τις πηγές. Με ένα κλικ προσθέτεις κείμενο, παραπομπές και βιβλιογραφία στο έγγραφο.</p></div>
      </div>`;
    icons();
    p.addEventListener('click', onClick);
    $('#resQ').addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); research($('#resQ').value); } });
    $('#resLang').value = store.get('resLang', 'el'); $('#resKind').value = store.get('resKind', 'any');
    $('#resLang').onchange = (e) => store.set('resLang', e.target.value); $('#resKind').onchange = (e) => store.set('resKind', e.target.value);
  }
  return p;
}
function open() {
  closeMenus(); const p = pane(); p.hidden = !p.hidden;
  if (!p.hidden) { const { from, to, empty } = editor.state.selection; if (!empty && !$('#resQ').value) $('#resQ').value = editor.state.doc.textBetween(from, to, ' ').slice(0, 200); $('#resQ').focus(); }
}

async function research(q, followUp = false) {
  q = (q || '').trim(); if (!q) return;
  const out = $('#resOut'); out.innerHTML = '<p class="muted">Αναζήτηση στο διαδίκτυο και σύνταξη σύνοψης…</p>';
  const lang = store.get('resLang', 'el'); const kind = store.get('resKind', 'any');
  const KIND = { academic: 'Προτίμησε επιστημονικά άρθρα, πανεπιστήμια, ερευνητικά ιδρύματα.', official: 'Προτίμησε επίσημες πηγές: κυβερνήσεις, ΕΕ, διεθνείς οργανισμούς, στατιστικές υπηρεσίες.', news: 'Προτίμησε έγκυρα ειδησεογραφικά μέσα και πρόσφατα άρθρα.', any: '' }[kind];
  const sys = `Είσαι ερευνητής που βοηθά τον χρήστη να γράψει ένα έγγραφο. Ψάξε στο διαδίκτυο και γράψε μια περιεκτική, ουδέτερη σύνοψη του θέματος (3–6 σύντομες παράγραφοι, με υπότιτλους αν βοηθούν, σε απλό κείμενο χωρίς markdown εκτός από γραμμές που αρχίζουν με "## " για υπότιτλους). Στηρίξου μόνο σε όσα βρήκες. ${KIND} Γλώσσα απάντησης: ${lang === 'el' ? 'ελληνικά' : 'English'}.`;
  const messages = followUp && R.history.length ? [...R.history, { role: 'user', content: q }] : [{ role: 'user', content: q }];
  try {
    const { callClaudeRaw } = await import('./claude.js');
    const res = await callClaudeRaw({ system: sys, messages, tools: [{ type: 'web_search_20250305', name: 'web_search', max_uses: 6 }] });
    const blocks = res.content || [];
    // πηγές: από τα αποτελέσματα αναζήτησης και τις παραπομπές
    const srcs = []; const idxOf = (url, title, extra = {}) => { let i = srcs.findIndex((s) => s.url === url); if (i < 0) { srcs.push({ url, title: title || domain(url), ...extra, quotes: [] }); i = srcs.length - 1; } return i; };
    for (const b of blocks) if (b.type === 'web_search_tool_result' && Array.isArray(b.content)) for (const r of b.content) if (r.url) idxOf(r.url, r.title, { age: r.page_age || '' });
    let text = ''; const used = new Set();
    for (const b of blocks) {
      if (b.type !== 'text') continue;
      text += b.text;
      const nums = [...new Set((b.citations || []).filter((c) => c.url).map((c) => { const i = idxOf(c.url, c.title); if (c.cited_text) srcs[i].quotes.push(c.cited_text); used.add(i); return i + 1; }))];
      if (nums.length) text += ' ' + nums.map((n) => `[${n}]`).join('');
    }
    // κρατάμε πρώτα όσες πηγές χρησιμοποιήθηκαν
    const order = [...used, ...srcs.map((_, i) => i).filter((i) => !used.has(i))].slice(0, 15); const remap = new Map(order.map((o, k) => [o + 1, k + 1]));
    text = text.replace(/\[(\d+)\]/g, (m, n) => (remap.has(+n) ? `[${remap.get(+n)}]` : '')).replace(/\]\s*\[/g, '][');
    R = { query: q, text: text.trim(), srcs: order.map((o) => srcs[o]), history: [...messages, { role: 'assistant', content: blocks.filter((b) => b.type === 'text').map((b) => b.text).join('') || '(σύνοψη)' }] };
    render();
  } catch (e) { out.innerHTML = `<p class="err">${escHtml(e.message || String(e))}</p>`; }
}
function textHtml(t) {
  return t.split(/\n{1,}/).filter((l) => l.trim()).map((l) => (l.startsWith('## ') ? `<h4>${escHtml(l.slice(3))}</h4>` : `<p>${escHtml(l).replace(/\[(\d+)\]/g, '<sup class="res-ref" data-rs="src" data-i="$1">$1</sup>')}</p>`)).join('');
}
function render() {
  const out = $('#resOut');
  out.innerHTML = `<div class="res-sum">${textHtml(R.text)}</div>
    <div class="ms-row"><button class="pill sm primary" data-rs="insertAll">Εισαγωγή σύνοψης με παραπομπές</button><button class="pill sm" data-rs="outline">Διάρθρωση εγγράφου</button><button class="pill sm" data-rs="addAll">Όλες στη βιβλιογραφία</button></div>
    <h4>Πηγές (${R.srcs.length})</h4>
    ${R.srcs.map((s, i) => `<div class="res-src" id="resSrc${i + 1}"><div><b>${i + 1}. ${escHtml(s.title)}</b></div><div class="muted small">${escHtml(domain(s.url))}${s.age ? ' · ' + escHtml(s.age) : ''}</div>${s.quotes[0] ? `<div class="res-quote small">«${escHtml(s.quotes[0].slice(0, 220))}${s.quotes[0].length > 220 ? '…' : ''}»</div>` : ''}
      <div class="ms-row"><button class="pill sm" data-rs="cite" data-i="${i + 1}">Παραπομπή</button>${s.quotes[0] ? `<button class="pill sm" data-rs="quote" data-i="${i + 1}">Απόσπασμα</button>` : ''}<button class="pill sm" data-rs="add" data-i="${i + 1}">Στη βιβλιογραφία</button><button class="pill sm" data-rs="open" data-i="${i + 1}">Άνοιγμα</button></div></div>`).join('')}
    <div class="res-q"><input id="resFollow" placeholder="Ερώτηση συνέχειας…"><button class="pill sm" data-rs="follow">Ρώτα</button></div>`;
  $('#resFollow').addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); research($('#resFollow').value, true); } });
}
function addSource(i) {
  const s = R.srcs[i - 1]; if (!s) return null;
  let src = sources().find((x) => x.url === s.url);
  if (!src) {
    const y = (s.age.match(/\b(19|20)\d{2}\b/) || [''])[0];
    src = { id: domain(s.url).split('.')[0].replace(/[^\p{L}\d]/gu, '') + (y || '') + Math.random().toString(36).slice(2, 4), type: 'web', author: domain(s.url), title: s.title, year: y, publisher: domain(s.url), url: s.url, accessed: today() };
    sources().push(src); setDirty(true);
  }
  return src;
}
const citeNode = (src) => ({ type: 'citation', attrs: { srcId: src.id, author: src.author || '', year: src.year || '', title: src.title || '', publisher: src.publisher || '' } });
function insertSummary() {
  const content = [];
  for (const l of R.text.split(/\n+/).filter((x) => x.trim())) {
    if (l.startsWith('## ')) { content.push({ type: 'heading', attrs: { level: 2 }, content: [{ type: 'text', text: l.slice(3) }] }); continue; }
    const inl = []; let last = 0;
    for (const m of l.matchAll(/\s*((?:\[\d+\])+)/g)) {
      if (m.index > last) inl.push({ type: 'text', text: l.slice(last, m.index) + ' ' });
      for (const n of m[1].match(/\d+/g)) { const src = addSource(+n); if (src) inl.push(citeNode(src)); }
      last = m.index + m[0].length;
    }
    if (last < l.length) inl.push({ type: 'text', text: l.slice(last) });
    content.push({ type: 'paragraph', content: inl.filter((x) => x.type !== 'text' || x.text) });
  }
  ch().insertContent(content).run(); setDirty(true);
  toast('Η σύνοψη προστέθηκε με παραπομπές· οι πηγές μπήκαν στη Διαχείριση πηγών. Εισαγωγή → Βιβλιογραφία για τη λίστα.');
}
async function outline() {
  const out = $('#resOut'); const btn = out.querySelector('[data-rs="outline"]'); if (btn) btn.textContent = 'Δημιουργία…';
  try {
    const { callClaude } = await import('./claude.js');
    const t = await callClaude('Δημιούργησε διάρθρωση εγγράφου (επικεφαλίδες επιπέδου 1 και 2) για το θέμα, με βάση τη σύνοψη. Απάντησε ΜΟΝΟ με γραμμές της μορφής "# Τίτλος" ή "## Υπότιτλος". Γλώσσα: ίδια με τη σύνοψη.', [{ role: 'user', content: `Θέμα: ${R.query}\n\nΣύνοψη:\n${R.text}` }], 1500);
    const content = t.split('\n').map((l) => l.trim()).filter((l) => /^#{1,2}\s/.test(l)).flatMap((l) => [{ type: 'heading', attrs: { level: l.startsWith('## ') ? 2 : 1 }, content: [{ type: 'text', text: l.replace(/^#+\s*/, '') }] }, { type: 'paragraph' }]);
    if (!content.length) throw new Error('Δεν δημιουργήθηκε διάρθρωση.');
    ch().insertContent(content).run(); setDirty(true); toast('Η διάρθρωση προστέθηκε στο έγγραφο.');
  } catch (e) { toast(escHtml(e.message || String(e)), null, true); }
  if (btn) btn.textContent = 'Διάρθρωση εγγράφου';
}
async function onClick(e) {
  const b = e.target.closest('[data-rs]'); if (!b) return; const k = b.dataset.rs; const i = +b.dataset.i;
  if (k === 'close') { $('#resPane').hidden = true; return; }
  if (k === 'go') return research($('#resQ').value);
  if (k === 'follow') return research($('#resFollow').value, true);
  if (k === 'src') { $('#resSrc' + i)?.scrollIntoView({ behavior: 'smooth', block: 'center' }); $('#resSrc' + i)?.classList.add('flash'); setTimeout(() => $('#resSrc' + i)?.classList.remove('flash'), 900); return; }
  if (k === 'open') { const P = await import('../core/platform.js'); return P.openUrl(R.srcs[i - 1].url); }
  if (k === 'add') { addSource(i); b.textContent = '✓ Προστέθηκε'; return; }
  if (k === 'addAll') { R.srcs.forEach((_, j) => addSource(j + 1)); toast(`${R.srcs.length} πηγές προστέθηκαν στη Διαχείριση πηγών.`); return; }
  if (k === 'cite') { const src = addSource(i); if (src) ch().insertContent(citeNode(src)).run(); return; }
  if (k === 'quote') { const s = R.srcs[i - 1]; const src = addSource(i); ch().insertContent([{ type: 'text', text: `«${s.quotes[0].trim()}» ` }, citeNode(src)]).run(); return; }
  if (k === 'insertAll') return insertSummary();
  if (k === 'outline') return outline();
}

export function init() {
  commands.researcher = open;
  // κουμπί στην Αναφορές → Έρευνα
  const g = [...document.querySelectorAll('[data-panel="references"] .group')].find((x) => /Έρευνα/.test(x.querySelector(':scope > label')?.textContent || ''));
  g?.querySelector('.row')?.insertAdjacentHTML('afterbegin', '<button class="btn big" data-cmd="researcher"><i data-lucide="book-open-check"></i><span>Έρευνα</span></button>');
}
