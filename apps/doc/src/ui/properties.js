// Αρχείο → Πληροφορίες: ιδιότητες, στατιστικά, ιδιότητες για προχωρημένους, προσαρμοσμένες ιδιότητες,
// επιθεώρηση εγγράφου και έλεγχος συμβατότητας (όπως στο Word).
import { $, $$, commands, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { dialog, setDirty, toast } from '../app/ui.js';
import { icons } from '../core/icons.js';
import { listChanges, resolveChanges } from '../editor/track-changes.js';
import { listComments } from '../editor/comments.js';
import { applyDesign } from './design.js';
import { pageCount } from './home.js';
import { applyPage } from './page.js';
import * as P from '../core/platform.js';

const fmt = (ms) => (ms ? new Date(ms).toLocaleString('el-GR', { day: 'numeric', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' }) : '—');
const size = (b) => (b == null ? '—' : b < 1024 ? `${b} B` : b < 1048576 ? `${(b / 1024).toFixed(1).replace('.', ',')} KB` : `${(b / 1048576).toFixed(2).replace('.', ',')} MB`);
const props = () => state.page.props || (state.page.props = {});
const stats = () => state.page.stats || (state.page.stats = {});
const user = () => store.get('user', 'Χρήστης');

/** Νέο έγγραφο: ημερομηνία δημιουργίας και μηδενικός χρόνος επεξεργασίας. */
export function stampNewDoc() { state.page.stats = { created: Date.now(), revision: 0, editMinutes: 0 }; state.page.customProps = []; }
/** Πριν από κάθε αποθήκευση (για να γραφτούν στο αρχείο). */
export function beforeSave() {
  const s = stats();
  if (!s.created) s.created = Date.now();
  s.modified = Date.now(); s.lastSavedBy = user(); s.revision = (s.revision || 0) + 1;
  if (!props().author) props().author = user();
}
export function markPrinted() { stats().printed = Date.now(); }

/* ---------- Χρόνος επεξεργασίας: ένα λεπτό για κάθε λεπτό με δραστηριότητα ---------- */
let active = false;
function trackEditing() {
  editor.on('update', () => { active = true; });
  setInterval(() => { if (active && document.hasFocus()) { stats().editMinutes = (stats().editMinutes || 0) + 1; } active = false; }, 60000);
}

/* ---------- Σελίδα Πληροφορίες ---------- */
let fileInfo = null;
export async function renderInfo() {
  const p = props(); const s = stats(); const cc = editor.storage.characterCount;
  $('#infoName').textContent = state.name;
  $('#infoPath').textContent = state.path || (P.isDesktop ? 'Δεν έχει αποθηκευτεί ακόμα' : 'Στον browser');
  $$('#infoPathActions button').forEach((b) => { b.disabled = !state.path; });
  fileInfo = null;
  if (state.path && P.isDesktop) { try { const { invoke } = await import('@tauri-apps/api/core'); fileInfo = await invoke('file_info', { path: state.path }); } catch { /* */ } }
  const field = (k, label, ph = 'Προσθήκη…') => `<span>${label}</span><input data-prop="${k}" value="${escHtml(p[k] || '')}" placeholder="${ph}">`;
  $('#infoProps').innerHTML = `<h3>Ιδιότητες</h3><div class="info-grid">
      <span>Μέγεθος</span><b>${fileInfo ? size(fileInfo[0]) : 'Δεν έχει αποθηκευτεί'}</b>
      <span>Σελίδες</span><b>${pageCount()}</b>
      <span>Λέξεις</span><b>${cc.words().toLocaleString('el-GR')}</b>
      <span>Συνολικός χρόνος επεξεργασίας</span><b>${Math.round(s.editMinutes || 0)} λεπτά</b>
      ${field('title', 'Τίτλος', 'Προσθήκη τίτλου')}${field('keywords', 'Ετικέτες', 'Προσθήκη ετικέτας')}${field('description', 'Σχόλια', 'Προσθήκη σχολίων')}
      ${field('status', 'Κατάσταση', 'Προσθήκη κειμένου')}${field('category', 'Κατηγορίες', 'Προσθήκη κατηγορίας')}${field('subject', 'Θέμα', 'Καθορισμός θέματος')}
      ${field('hyperlinkBase', 'Βάση υπερσυνδέσεων', 'Προσθήκη κειμένου')}${field('company', 'Εταιρεία', 'Καθορισμός εταιρείας')}
      </div>
      <h3>Σχετικές ημερομηνίες</h3><div class="info-grid">
      <span>Τελευταία τροποποίηση</span><b>${fmt(s.modified || fileInfo?.[2])}</b>
      <span>Δημιουργία</span><b>${fmt(s.created || fileInfo?.[1])}</b>
      <span>Τελευταία εκτύπωση</span><b>${fmt(s.printed)}</b></div>
      <h3>Σχετικά άτομα</h3><div class="info-grid">
      ${field('manager', 'Διαχειριστής', 'Καθορισμός διαχειριστή')}${field('author', 'Συντάκτης', 'Προσθήκη συντάκτη')}
      <span>Τελευταία τροποποίηση από</span><b>${escHtml(s.lastSavedBy || '—')}</b></div>
      <button class="link-btn" data-cmd="advancedProps">Ιδιότητες για προχωρημένους…</button>`;
  $$('#infoProps [data-prop]').forEach((i) => i.addEventListener('change', () => { p[i.dataset.prop] = i.value; setDirty(true); }));
  icons();
}

/* ---------- Ιδιότητες για προχωρημένους ---------- */
async function advancedProps() {
  const p = props(); const s = stats(); const cc = editor.storage.characterCount;
  let paras = 0; let lines = 0; editor.state.doc.descendants((n) => { if (n.isTextblock && n.textContent.trim()) { paras++; } });
  $$('.ProseMirror p, .ProseMirror h1, .ProseMirror h2, .ProseMirror h3, .ProseMirror li').forEach((el) => { const lh = parseFloat(getComputedStyle(el).lineHeight) || 18; lines += Math.max(1, Math.round(el.offsetHeight / lh)); });
  const heads = []; editor.state.doc.descendants((n) => { if (n.type.name === 'heading' && n.textContent.trim()) heads.push(n); });
  const custom = state.page.customProps || (state.page.customProps = []);
  const bookmarks = []; editor.state.doc.descendants((n) => { if (n.type.name === 'bookmark') bookmarks.push(n.attrs.name); });
  const inp = (k, label) => `<label>${label}</label><input type="text" data-ap="${k}" value="${escHtml(p[k] || '')}">`;
  const customRows = () => custom.map((c, i) => `<tr><td>${escHtml(c.name)}</td><td>${escHtml(c.link ? '🔗 ' + c.link : c.type === 'bool' ? (c.value ? 'Ναι' : 'Όχι') : c.value)}</td><td>${{ text: 'Κείμενο', date: 'Ημερομηνία', number: 'Αριθμός', bool: 'Ναι ή όχι' }[c.type]}</td><td><button type="button" class="pill sm" data-del-cp="${i}">Διαγραφή</button></td></tr>`).join('') || '<tr><td colspan="4" class="muted">Δεν υπάρχουν προσαρμοσμένες ιδιότητες.</td></tr>';
  const r = await dialog(`Ιδιότητες: ${state.name}`, `
    <div class="ap-tabs"><button type="button" class="on" data-apt="g">Γενικά</button><button type="button" data-apt="s">Σύνοψη</button><button type="button" data-apt="st">Στατιστικά</button><button type="button" data-apt="c">Περιεχόμενα</button><button type="button" data-apt="cu">Προσαρμογή</button></div>
    <div class="ap-page" data-ap-page="g"><div class="stats">
      <span>Όνομα</span><b>${escHtml(state.name)}</b><span>Τύπος</span><b>${escHtml((state.name.split('.').pop() || 'docx').toUpperCase())}</b>
      <span>Θέση</span><b>${escHtml(state.path ? state.path.replace(/[\\/][^\\/]+$/, '') : '—')}</b><span>Μέγεθος</span><b>${fileInfo ? size(fileInfo[0]) : '—'}</b>
      <span>Δημιουργήθηκε</span><b>${fmt(fileInfo?.[1] || s.created)}</b><span>Τροποποιήθηκε</span><b>${fmt(fileInfo?.[2] || s.modified)}</b><span>Προσπελάστηκε</span><b>${fmt(fileInfo?.[3])}</b></div></div>
    <div class="ap-page" data-ap-page="s" hidden><div class="grid2">
      <div>${inp('title', 'Τίτλος')}</div><div>${inp('subject', 'Θέμα')}</div><div>${inp('author', 'Συντάκτης')}</div><div>${inp('manager', 'Διαχειριστής')}</div>
      <div>${inp('company', 'Εταιρεία')}</div><div>${inp('category', 'Κατηγορία')}</div><div>${inp('keywords', 'Λέξεις-κλειδιά')}</div><div>${inp('hyperlinkBase', 'Βάση υπερσυνδέσεων')}</div></div>
      <label>Σχόλια</label><textarea data-ap="description">${escHtml(p.description || '')}</textarea>
      <p class="muted small">Πρότυπο: ${escHtml(p.template || 'Normal.dotm')}</p></div>
    <div class="ap-page" data-ap-page="st" hidden><div class="stats">
      <span>Δημιουργήθηκε</span><b>${fmt(s.created)}</b><span>Τροποποιήθηκε</span><b>${fmt(s.modified)}</b><span>Εκτυπώθηκε</span><b>${fmt(s.printed)}</b>
      <span>Τελευταία αποθήκευση από</span><b>${escHtml(s.lastSavedBy || '—')}</b><span>Αριθμός αναθεώρησης</span><b>${s.revision || 0}</b><span>Συνολικός χρόνος επεξεργασίας</span><b>${Math.round(s.editMinutes || 0)} λεπτά</b>
      <span>Σελίδες</span><b>${pageCount()}</b><span>Παράγραφοι</span><b>${paras}</b><span>Γραμμές</span><b>${lines}</b><span>Λέξεις</span><b>${cc.words()}</b>
      <span>Χαρακτήρες (χωρίς κενά)</span><b>${editor.getText().replace(/\s/g, '').length}</b><span>Χαρακτήρες (με κενά)</span><b>${cc.characters()}</b></div></div>
    <div class="ap-page" data-ap-page="c" hidden><p class="muted small">Τίτλος εγγράφου και επικεφαλίδες:</p><ul class="ap-contents"><li><b>${escHtml(p.title || state.name)}</b></li>${heads.map((h) => `<li style="padding-left:${(h.attrs.level - 1) * 14}px">${escHtml(h.textContent)}</li>`).join('')}</ul></div>
    <div class="ap-page" data-ap-page="cu" hidden>
      <div class="grid2"><div><label>Όνομα</label><input type="text" id="cpName" list="cpNames"><datalist id="cpNames">${['Αριθμός εγγράφου', 'Αρχείο', 'Ελέγχθηκε από', 'Έργο', 'Ημερομηνία ολοκλήρωσης', 'Κατάσταση', 'Πελάτης', 'Προορισμός', 'Τμήμα', 'Υπεύθυνος'].map((x) => `<option value="${x}">`).join('')}</datalist></div>
      <div><label>Τύπος</label><select id="cpType"><option value="text">Κείμενο</option><option value="date">Ημερομηνία</option><option value="number">Αριθμός</option><option value="bool">Ναι ή όχι</option></select></div>
      <div><label>Τιμή</label><input type="text" id="cpValue"></div>
      <div><label><input type="checkbox" id="cpLink" ${bookmarks.length ? '' : 'disabled'}> Σύνδεση με περιεχόμενο (σελιδοδείκτη)</label><select id="cpBm" disabled>${bookmarks.map((b) => `<option>${escHtml(b)}</option>`).join('')}</select></div></div>
      <button type="button" class="pill sm primary" id="cpAdd">Προσθήκη</button>
      <table class="src ap-custom"><tr><th>Όνομα</th><th>Τιμή</th><th>Τύπος</th><th></th></tr><tbody id="cpRows">${customRows()}</tbody></table></div>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => {
    d.querySelectorAll('[data-apt]').forEach((b) => b.addEventListener('click', () => {
      d.querySelectorAll('[data-apt]').forEach((x) => x.classList.toggle('on', x === b));
      d.querySelectorAll('[data-ap-page]').forEach((pg) => { pg.hidden = pg.dataset.apPage !== b.dataset.apt; });
    }));
    const type = d.querySelector('#cpType'); const val = d.querySelector('#cpValue');
    type.addEventListener('change', () => { val.type = type.value === 'date' ? 'date' : type.value === 'number' ? 'number' : 'text'; if (type.value === 'bool') { val.type = 'text'; val.value = 'Ναι'; } });
    d.querySelector('#cpLink').addEventListener('change', (e) => { d.querySelector('#cpBm').disabled = !e.target.checked; val.disabled = e.target.checked; });
    const rerender = () => { d.querySelector('#cpRows').innerHTML = customRows(); bindDel(); };
    const bindDel = () => d.querySelectorAll('[data-del-cp]').forEach((b) => b.addEventListener('click', () => { custom.splice(+b.dataset.delCp, 1); setDirty(true); rerender(); }));
    bindDel();
    d.querySelector('#cpAdd').addEventListener('click', () => {
      const name = d.querySelector('#cpName').value.trim(); if (!name) return;
      const link = d.querySelector('#cpLink').checked ? d.querySelector('#cpBm').value : '';
      let value = val.value;
      if (link) { const el = document.getElementById('bm-' + link); value = el?.parentElement?.textContent?.trim().slice(0, 120) || ''; }
      if (type.value === 'bool') value = /^(ναι|yes|true|1)$/i.test(value.trim());
      const i = custom.findIndex((c) => c.name === name); const item = { name, type: type.value, value, link };
      if (i >= 0) custom[i] = item; else custom.push(item);
      setDirty(true); rerender(); d.querySelector('#cpName').value = ''; val.value = '';
    });
  });
  if (r !== 'ok') return;
  $$('[data-ap]').forEach((i) => { p[i.dataset.ap] = i.value; });
  setDirty(true); renderInfo();
}

/* ---------- Επιθεώρηση εγγράφου ---------- */
function inspectState() {
  const doc = editor.state.doc; let hidden = 0; let fields = 0;
  doc.descendants((n) => { if (n.isText && n.marks.some((m) => m.type.name === 'textStyle' && m.attrs.hidden)) hidden++; if (n.type.name === 'docField' || n.type.name === 'mergeField') fields++; });
  const p = props(); const personal = ['author', 'manager', 'company'].filter((k) => p[k]).length + (stats().lastSavedBy ? 1 : 0) + (state.page.customProps?.length || 0);
  return [
    { id: 'comments', title: 'Σχόλια, αναθεωρήσεις και εκδόσεις', found: listComments(doc).length + listChanges(doc).length, text: (n) => `Βρέθηκαν ${n} σχόλια/αναθεωρήσεις.` },
    { id: 'props', title: 'Ιδιότητες εγγράφου και προσωπικές πληροφορίες', found: personal + ['title', 'subject', 'keywords', 'description', 'category', 'status'].filter((k) => p[k]).length, text: () => 'Βρέθηκαν ιδιότητες εγγράφου και προσωπικά στοιχεία (συντάκτης, εταιρεία κ.ά.).' },
    { id: 'hf', title: 'Κεφαλίδες, υποσέλιδα και υδατογραφήματα', found: [state.page.header?.left, state.page.header?.right, state.page.footer?.left, state.page.footer?.right, state.page.design?.wm].filter(Boolean).length, text: () => 'Βρέθηκαν κεφαλίδες, υποσέλιδα ή υδατογράφημα.' },
    { id: 'hidden', title: 'Κρυφό κείμενο', found: hidden, text: (n) => `Βρέθηκαν ${n} τμήματα κρυφού κειμένου.` },
    { id: 'custom', title: 'Προσαρμοσμένα δεδομένα XML / πεδία', found: fields, text: (n) => `Βρέθηκαν ${n} πεδία (ημερομηνία, συγχώνευση κ.ά.).` },
  ];
}
function removeInspected(id) {
  const doc = editor.state.doc;
  if (id === 'comments') {
    resolveChanges(editor, true);
    const tr = editor.state.tr; tr.removeMark(0, editor.state.doc.content.size, editor.schema.marks.comment); editor.view.dispatch(tr);
  } else if (id === 'props') {
    const p = props(); for (const k of ['author', 'manager', 'company', 'title', 'subject', 'keywords', 'description', 'category', 'status', 'hyperlinkBase']) p[k] = '';
    stats().lastSavedBy = ''; state.page.customProps = [];
  } else if (id === 'hf') {
    state.page.header = { left: '', right: '' }; state.page.footer = { left: '', right: '' }; state.page.design.wm = ''; applyPage(); applyDesign();
  } else if (id === 'hidden') {
    const tr = editor.state.tr; const del = [];
    doc.descendants((n, pos) => { if (n.isText && n.marks.some((m) => m.type.name === 'textStyle' && m.attrs.hidden)) del.push([pos, pos + n.nodeSize]); });
    del.reverse().forEach(([a, b]) => tr.delete(a, b)); editor.view.dispatch(tr);
  } else if (id === 'custom') {
    const tr = editor.state.tr; const reps = [];
    doc.descendants((n, pos) => { if (n.type.name === 'docField' || n.type.name === 'mergeField') reps.push([pos, n]); });
    reps.reverse().forEach(([pos, n]) => { const t = n.type.name === 'mergeField' ? `«${n.attrs.name}»` : (editor.view.nodeDOM(pos)?.textContent || ''); if (t) tr.replaceWith(pos, pos + n.nodeSize, editor.schema.text(t)); else tr.delete(pos, pos + n.nodeSize); });
    editor.view.dispatch(tr);
  }
  setDirty(true);
}
async function inspectDocument() {
  const render = (d) => {
    const list = inspectState();
    d.querySelector('#inspList').innerHTML = list.map((x) => `<div class="insp ${x.found ? 'found' : ''}"><i data-lucide="${x.found ? 'circle-alert' : 'circle-check'}"></i><div><b>${x.title}</b><small>${x.found ? x.text(x.found) : 'Δεν βρέθηκαν στοιχεία.'}</small></div>${x.found ? `<button type="button" class="pill sm" data-insp-rm="${x.id}">Κατάργηση όλων</button>` : ''}</div>`).join('');
    icons();
    d.querySelectorAll('[data-insp-rm]').forEach((b) => b.addEventListener('click', () => { removeInspected(b.dataset.inspRm); render(d); }));
  };
  await dialog('Επιθεώρηση εγγράφου', '<p class="muted small">Ελέγχει το έγγραφο για κρυφά δεδομένα ή προσωπικές πληροφορίες πριν το μοιραστείς. Η κατάργηση δεν αναιρείται πάντα.</p><div id="inspList" class="insp-list"></div>', [{ label: 'Κλείσιμο', value: 'ok', primary: true }], render);
  renderInfo();
}

/* ---------- Έλεγχος συμβατότητας ---------- */
async function checkCompatibility() {
  const doc = editor.state.doc; const count = {};
  doc.descendants((n) => {
    const t = n.type.name; count[t] = (count[t] || 0) + 1;
    if (n.type.name === 'image' && n.attrs.smartart) count.smartart = (count.smartart || 0) + 1;
    if (n.isText) for (const m of n.marks) { count['m:' + m.type.name] = (count['m:' + m.type.name] || 0) + 1; if (m.type.name === 'textStyle' && m.attrs.textEffect) count.effects = (count.effects || 0) + 1; }
  });
  const rows = [
    ['equation', 'Εξισώσεις', 'Στο Word 97-2003 και στο RTF γίνονται απλό κείμενο.', ['doc', 'rtf']],
    ['smartart', 'Γραφικά SmartArt', 'Αποθηκεύονται ως εικόνες· δεν επεξεργάζονται σε παλαιότερες εκδόσεις.', ['doc', 'rtf', 'odt']],
    ['effects', 'Εφέ κειμένου (σκιά, περίγραμμα, διαβάθμιση)', 'Χάνονται σε παλαιότερες εκδόσεις, RTF και ODT.', ['doc', 'rtf', 'odt']],
    ['m:comment', 'Σχόλια', 'Χάνονται στο RTF, στην ιστοσελίδα και στο απλό κείμενο.', ['rtf', 'html', 'txt']],
    ['m:insertion', 'Παρακολούθηση αλλαγών', 'Στο RTF, στο ODT και στην ιστοσελίδα αποθηκεύεται μόνο το τελικό κείμενο.', ['rtf', 'odt', 'html']],
    ['citation', 'Παραπομπές και βιβλιογραφία', 'Γίνονται απλό κείμενο εκτός από .docx.', ['doc', 'rtf', 'odt', 'html']],
    ['toc', 'Πίνακας περιεχομένων', 'Γίνεται στατικό κείμενο στο RTF και στο ODT.', ['rtf', 'odt']],
    ['textBox', 'Πλαίσια κειμένου', 'Στο Word 97-2003 εμφανίζονται ως απλές παράγραφοι.', ['doc', 'rtf']],
    ['columns', 'Στήλες', 'Στο RTF και στο ODT οι στήλες γίνονται συνεχές κείμενο.', ['rtf', 'odt']],
    ['docField', 'Πεδία (ημερομηνία, σελίδες κ.ά.)', 'Αποθηκεύονται ως η τρέχουσα τιμή τους εκτός .docx.', ['rtf', 'odt', 'html', 'txt']],
    ['mergeField', 'Πεδία συγχώνευσης', 'Χάνεται η σύνδεση με τη λίστα παραληπτών εκτός .docx.', ['rtf', 'odt', 'html']],
  ].filter(([k]) => count[k]);
  const ver = store.get('compatTarget', 'all');
  await dialog('Έλεγχος συμβατότητας', `
    <label>Επιλογή εκδόσεων/μορφών για έλεγχο</label><select id="cmpT"><option value="all">Όλες</option><option value="doc">Word 97-2003</option><option value="rtf">RTF</option><option value="odt">OpenDocument (.odt)</option><option value="html">Ιστοσελίδα</option><option value="txt">Απλό κείμενο</option></select>
    <div id="cmpList" class="insp-list"></div>
    <p class="muted small">Οι μορφές Word 2007 και νεότερες (.docx, .docm, .dotx) κρατούν όλες τις δυνατότητες του DOC.</p>`, [{ label: 'OK', value: 'ok', primary: true }], (d) => {
    const sel = d.querySelector('#cmpT'); sel.value = ver;
    const render = () => {
      const t = sel.value; store.set('compatTarget', t);
      const list = rows.filter((r) => t === 'all' || r[3].includes(t));
      d.querySelector('#cmpList').innerHTML = list.length ? list.map(([k, title, why]) => `<div class="insp found"><i data-lucide="triangle-alert"></i><div><b>${title}</b><small>${why}</small></div><span class="muted small">${count[k]} εμφαν.</span></div>`).join('')
        : '<div class="insp"><i data-lucide="circle-check"></i><div><b>Δεν βρέθηκαν ζητήματα συμβατότητας.</b></div></div>';
      icons();
    };
    sel.addEventListener('change', render); render();
  });
}

export function init() {
  trackEditing();
  Object.assign(commands, {
    advancedProps, inspectDocument, checkCompatibility,
    copyPath: async () => { if (!state.path) return; await navigator.clipboard?.writeText(state.path); toast('Η διαδρομή αντιγράφηκε.'); },
    openFileLocation: async () => { if (!state.path || !P.isDesktop) return; try { const { revealItemInDir } = await import('@tauri-apps/plugin-opener'); await revealItemInDir(state.path); } catch (e) { toast(escHtml(String(e)), null, true); } },
  });
}
