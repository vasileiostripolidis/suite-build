// Κεντρική (συμπληρώματα): λίστες (ορισμός κουκκίδας/αρίθμησης, επανεκκίνηση/συνέχεια/τιμή, πολλαπλά επίπεδα, εσοχές λίστας,
// αρίθμηση επικεφαλίδων), κατανεμημένη στοίχιση, RTL, περίγραμμα/σκίαση χαρακτήρων, φωνητικός οδηγός, περικλειόμενοι
// χαρακτήρες, ασιατική διάταξη, στηλοθέτες, έλεγχος σελιδοποίησης.
import { acCfg } from '../editor/autocorrect.js';
import { $, $$, ch, commands, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, setDirty, toast, toggleMenu } from '../app/ui.js';
import { applyDesign } from './design.js';
import * as P from '../core/platform.js';

/* ---------- εύρεση λίστας στον κέρσορα ---------- */
function listAt(type = 'orderedList') {
  const $p = editor.state.selection.$from;
  for (let d = $p.depth; d > 0; d--) {
    const n = $p.node(d);
    if (n.type.name === type) return { node: n, pos: $p.before(d), depth: d, index: $p.index(d) };
  }
  return null;
}
/** Χωρίζει τη λίστα πριν από το τρέχον στοιχείο. Επιστρέφει τη θέση της νέας λίστας. */
function splitListHere(L, tr) {
  if (L.index === 0) return L.pos;
  let pos = L.pos + 1; for (let i = 0; i < L.index; i++) pos += L.node.child(i).nodeSize;
  tr.split(pos, 1);
  return tr.mapping.map(pos);
}
function setNumberValue(start) {
  const L = listAt(); if (!L) return toast('Τοποθέτησε τον κέρσορα σε αριθμημένη λίστα.');
  editor.chain().focus().command(({ tr }) => { const p = splitListHere(L, tr); const n = tr.doc.nodeAt(p); if (n) tr.setNodeMarkup(p, undefined, { ...n.attrs, start }); return true; }).run();
}
function continueNumbering() {
  const L = listAt(); if (!L) return toast('Τοποθέτησε τον κέρσορα σε αριθμημένη λίστα.');
  let prev = null; editor.state.doc.nodesBetween(0, L.pos, (n, pos) => { if (n.type.name === 'orderedList' && pos < L.pos) { prev = { n, pos }; return false; } return true; });
  if (!prev) return toast('Δεν υπάρχει προηγούμενη αριθμημένη λίστα.');
  const start = (prev.n.attrs.start || 1) + prev.n.childCount;
  editor.chain().focus().command(({ tr }) => { tr.setNodeMarkup(L.pos, undefined, { ...L.node.attrs, start, numFmt: prev.n.attrs.numFmt, numStyle: prev.n.attrs.numStyle }); return true; }).run();
}

/* ---------- Ορισμός νέας κουκκίδας / μορφής αρίθμησης ---------- */
const BULLETS = ['•', '◦', '▪', '■', '□', '◆', '◇', '❖', '➢', '➤', '►', '▸', '✓', '✔', '✗', '★', '☆', '♦', '♥', '→', '⇒', '–', '—', '○', '●', '◉', '❂', '✦', '✧', '☐', '☑', '☒', '❯', '»', '§', '¶'];
async function defineBullet() {
  const cur = listAt('bulletList')?.node.attrs || {};
  let img = cur.bulletImg || null;
  const r = await dialog('Ορισμός νέας κουκκίδας', `
    <label>Σύμβολο</label><div class="sym-grid">${BULLETS.map((b) => `<button type="button" data-b="${escHtml(b)}" class="${b === cur.bullet ? 'on' : ''}">${b}</button>`).join('')}</div>
    <div class="grid2"><div><label>Ή γράψε χαρακτήρα</label><input type="text" id="dbChar" maxlength="2" value="${escHtml(cur.bullet || '•')}"></div>
      <div><label>Χρώμα</label><input type="color" id="dbColor" value="${cur.bulletColor || '#000000'}" style="width:100%;height:32px"></div></div>
    <div class="ms-row"><button type="button" class="pill sm" id="dbImg">Εικόνα…</button><button type="button" class="pill sm" id="dbNoImg">Χωρίς εικόνα</button><span id="dbImgInfo" class="muted small">${img ? 'Έχει επιλεγεί εικόνα' : ''}</span></div>
    <label>Προεπισκόπηση</label><ul class="db-prev" id="dbPrev"><li>Πρώτο στοιχείο</li><li>Δεύτερο στοιχείο</li></ul>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => {
    const prev = () => { const u = d.querySelector('#dbPrev'); u.style.listStyleImage = img ? `url("${img}")` : ''; u.style.setProperty('--b', `"${d.querySelector('#dbChar').value || '•'}"`); u.style.setProperty('--c', d.querySelector('#dbColor').value); u.classList.toggle('img', !!img); };
    d.querySelectorAll('[data-b]').forEach((b) => b.addEventListener('click', () => { d.querySelector('#dbChar').value = b.dataset.b; d.querySelectorAll('[data-b]').forEach((x) => x.classList.toggle('on', x === b)); prev(); }));
    d.querySelector('#dbChar').addEventListener('input', prev); d.querySelector('#dbColor').addEventListener('input', prev);
    d.querySelector('#dbImg').addEventListener('click', async () => { const src = await P.pickImage(); if (src) { img = src; d.querySelector('#dbImgInfo').textContent = 'Έχει επιλεγεί εικόνα'; prev(); } });
    d.querySelector('#dbNoImg').addEventListener('click', () => { img = null; d.querySelector('#dbImgInfo').textContent = ''; prev(); });
    prev();
  });
  if (r !== 'ok') return;
  if (!editor.isActive('bulletList')) ch().toggleBulletList().run();
  const color = $('#dbColor').value;
  ch().updateAttributes('bulletList', { bullet: img ? null : ($('#dbChar').value || '•'), bulletImg: img, bulletColor: color === '#000000' ? null : color, listStyle: null }).run();
  const lib = store.get('customBullets', []); const ch2 = $('#dbChar').value || '•';
  if (!img && !lib.includes(ch2)) store.set('customBullets', [ch2, ...lib].slice(0, 6));
  renderBulletLib();
}
const FORMATS = [['decimal', '1, 2, 3, …'], ['decimal-leading-zero', '01, 02, 03, …'], ['lower-alpha', 'a, b, c, …'], ['upper-alpha', 'A, B, C, …'], ['lower-greek', 'α, β, γ, …'], ['lower-roman', 'i, ii, iii, …'], ['upper-roman', 'I, II, III, …'], ['greek-ordinal', '1ος, 2ος, 3ος, …'], ['greek-words', 'Ένα, Δύο, Τρία, …'], ['english-words', 'One, Two, Three, …']];
async function defineNumber() {
  const cur = listAt()?.node.attrs || {};
  const r = await dialog('Ορισμός νέας μορφής αρίθμησης', `
    <div class="grid2"><div><label>Στυλ αρίθμησης</label><select id="dnFmt">${FORMATS.map(([v, l]) => `<option value="${v}" ${v === (cur.numFmt || 'decimal') ? 'selected' : ''}>${l}</option>`).join('')}</select></div>
      <div><label>Έναρξη από</label><input type="number" id="dnStart" min="0" value="${cur.start || 1}"></div>
      <div><label>Κείμενο πριν από τον αριθμό</label><input type="text" id="dnPre" value="${escHtml(cur.numPre || '')}" placeholder="π.χ. Βήμα "></div>
      <div><label>Κείμενο μετά τον αριθμό</label><input type="text" id="dnPost" value="${escHtml(cur.numPost ?? '.')}" placeholder=". ή ) ή :"></div></div>
    <label>Προεπισκόπηση</label><div class="preview" id="dnPrev"></div>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => {
    const prev = () => { const f = d.querySelector('#dnFmt').value; const s = +d.querySelector('#dnStart').value || 1; const ex = { decimal: (n) => n, 'decimal-leading-zero': (n) => String(n).padStart(2, '0'), 'lower-alpha': (n) => 'abcdefghij'[n - 1] || n, 'upper-alpha': (n) => 'ABCDEFGHIJ'[n - 1] || n, 'lower-greek': (n) => 'αβγδεζηθικ'[n - 1] || n, 'lower-roman': (n) => ['i', 'ii', 'iii', 'iv', 'v', 'vi'][n - 1] || n, 'upper-roman': (n) => ['I', 'II', 'III', 'IV', 'V', 'VI'][n - 1] || n, 'greek-ordinal': (n) => n + 'ος', 'greek-words': (n) => ['Ένα', 'Δύο', 'Τρία', 'Τέσσερα'][n - 1] || n, 'english-words': (n) => ['One', 'Two', 'Three', 'Four'][n - 1] || n }[f];
      d.querySelector('#dnPrev').innerHTML = [0, 1, 2].map((i) => `<div>${escHtml(d.querySelector('#dnPre').value + ex(s + i) + d.querySelector('#dnPost').value)} Κείμενο</div>`).join(''); };
    d.querySelectorAll('input,select').forEach((i) => i.addEventListener('input', prev)); prev();
  });
  if (r !== 'ok') return;
  if (!editor.isActive('orderedList')) ch().toggleOrderedList().run();
  ch().updateAttributes('orderedList', { numFmt: $('#dnFmt').value, numPre: $('#dnPre').value, numPost: $('#dnPost').value, start: Math.max(0, +$('#dnStart').value || 1), numStyle: null }).run();
}
async function listIndents() {
  const kind = editor.isActive('orderedList') ? 'orderedList' : editor.isActive('bulletList') ? 'bulletList' : null;
  if (!kind) return toast('Τοποθέτησε τον κέρσορα σε λίστα.');
  const a = listAt(kind).node.attrs;
  const r = await dialog('Προσαρμογή εσοχών λίστας', `<div class="grid2">
    <div><label>Θέση ${kind === 'orderedList' ? 'αριθμού' : 'κουκκίδας'} (pt)</label><input type="number" id="liPos" value="${a.numPos ?? 0}"></div>
    <div><label>Εσοχή κειμένου (pt)</label><input type="number" id="liText" value="${a.textIndent ?? 18}"></div>
    <div><label>Ακολουθεί ο αριθμός με</label><select id="liFollow"><option value="tab">Χαρακτήρα tab</option><option value="space">Κενό διάστημα</option><option value="none">Τίποτα</option></select></div></div>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => { d.querySelector('#liFollow').value = a.follow || 'tab'; });
  if (r !== 'ok') return;
  ch().updateAttributes(kind, { numPos: +$('#liPos').value || 0, textIndent: +$('#liText').value || 0, follow: $('#liFollow').value === 'tab' ? null : $('#liFollow').value }).run();
}

/* ---------- Λίστες πολλαπλών επιπέδων ---------- */
const ML = [['decimal', '1.<br>&nbsp;1.1.<br>&nbsp;&nbsp;1.1.1.'], ['legal', '1<br>&nbsp;1.1<br>&nbsp;&nbsp;1.1.1'], ['outline', 'I.<br>&nbsp;A.<br>&nbsp;&nbsp;1.'], ['chapter', 'Κεφάλαιο 1:<br>&nbsp;1.1'], ['article', 'Άρθρο 1<br>&nbsp;Ενότητα 1.1']];
function applyMultilevel(id) {
  closeMenus();
  if (id === 'headings' || id === 'headings-chapter') {
    state.page.design.headingNumbers = state.page.design.headingNumbers === id ? null : id; applyHeadingNumbers(); setDirty(true); return;
  }
  if (!editor.isActive('orderedList')) ch().toggleOrderedList().run();
  ch().updateAttributes('orderedList', { multilevel: id, numFmt: null, numStyle: null }).run();
}
export function applyHeadingNumbers() {
  const v = state.page.design?.headingNumbers; const el = editor.view.dom;
  el.classList.toggle('heading-numbers', !!v); el.classList.toggle('hn-chapter', v === 'headings-chapter');
}
async function defineMultilevel() {
  const r = await dialog('Ορισμός νέας λίστας πολλαπλών επιπέδων', `
    <label>Βάση</label><select id="mlBase">${ML.map(([k]) => `<option value="${k}">${{ decimal: '1 / 1.1 / 1.1.1', legal: 'Νομική αρίθμηση 1.1.1', outline: 'I / A / 1 / a', chapter: 'Κεφάλαιο 1 / 1.1', article: 'Άρθρο 1 / Ενότητα 1.1' }[k]}</option>`).join('')}</select>
    <div class="grid2"><div><label>Κείμενο πριν από το 1ο επίπεδο</label><input type="text" id="mlPre" placeholder="π.χ. Μέρος "></div><div><label>Διαχωριστικό επιπέδων</label><input type="text" id="mlSep" value="."></div>
      <div><label>Μορφή 1ου επιπέδου</label><select id="mlF1">${FORMATS.slice(0, 7).map(([v, l]) => `<option value="${v}">${l}</option>`).join('')}</select></div><div><label>Μορφή 2ου επιπέδου</label><select id="mlF2">${FORMATS.slice(0, 7).map(([v, l]) => `<option value="${v}">${l}</option>`).join('')}</select></div></div>
    <div class="ms-row"><label class="tg"><input type="checkbox" id="mlHeadings"> Σύνδεση επιπέδων με τα στυλ «Επικεφαλίδα 1–3»</label></div>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r !== 'ok') return;
  if ($('#mlHeadings').checked) { state.page.design.headingNumbers = 'headings'; applyHeadingNumbers(); setDirty(true); return; }
  const id = 'c' + Date.now().toString(36);
  const defs = state.page.listDefs || (state.page.listDefs = {});
  defs[id] = { pre: $('#mlPre').value, sep: $('#mlSep').value || '.', f1: $('#mlF1').value, f2: $('#mlF2').value };
  applyListDefsCss(); applyMultilevel(id); setDirty(true);
}
export function applyListDefsCss() {
  let el = document.getElementById('listDefsCss'); if (!el) { el = document.createElement('style'); el.id = 'listDefsCss'; document.head.appendChild(el); }
  const q = (s) => `"${String(s).replace(/"/g, '\\"')}"`;
  el.textContent = Object.entries(state.page.listDefs || {}).map(([id, d]) => `.ProseMirror ol[data-ml="${id}"] > li::marker{content:${q(d.pre)} counter(ml, ${d.f1}) ${q(d.sep)} "\\00a0"}.ProseMirror ol[data-ml="${id}"] > li > ol > li::marker{content:counter(ml, ${d.f2}) ${q(d.sep)} "\\00a0"}.ProseMirror ol[data-ml="${id}"] > li > ol > li > ol > li::marker{content:counters(ml, ${q(d.sep)}) "\\00a0"}`).join('');
}
function renderBulletLib() {
  const lib = store.get('customBullets', []); const grid = $('#bulletMenu .lib-grid');
  grid?.querySelectorAll('[data-cbullet]').forEach((b) => b.remove());
  lib.forEach((c) => grid?.insertAdjacentHTML('afterbegin', `<button data-cbullet="${escHtml(c)}">${escHtml(c)}</button>`));
}

/* ---------- Στηλοθέτες ---------- */
async function tabsDialog() {
  const pa = editor.isActive('heading') ? editor.getAttributes('heading') : editor.getAttributes('paragraph');
  const tabs = [...(pa.tabs || [])];
  const row = (t, i) => `<tr><td>${(t.pos / 28.35).toFixed(2).replace('.', ',')} cm</td><td>${{ left: 'Αριστερά', center: 'Κέντρο', right: 'Δεξιά', decimal: 'Δεκαδικός', bar: 'Ράβδος' }[t.type]}</td><td>${{ none: 'Κανένας', dots: '……', dashes: '----', line: '____' }[t.leader || 'none']}</td><td><button type="button" class="pill sm" data-tdel="${i}">Απαλοιφή</button></td></tr>`;
  const r = await dialog('Στηλοθέτες', `<div class="grid2"><div><label>Θέση στηλοθέτη (cm)</label><input type="number" id="tbPos" step="0.25" min="0" value="2.5"></div><div><label>Προεπιλεγμένοι στηλοθέτες (cm)</label><input type="number" id="tbDef" step="0.25" value="${(store.get('defaultTab', 1.27))}"></div>
      <div><label>Στοίχιση</label><select id="tbType"><option value="left">Αριστερά</option><option value="center">Κέντρο</option><option value="right">Δεξιά</option><option value="decimal">Δεκαδικός</option><option value="bar">Ράβδος</option></select></div>
      <div><label>Οδηγός</label><select id="tbLead"><option value="none">1 Κανένας</option><option value="dots">2 ……</option><option value="dashes">3 ----</option><option value="line">4 ____</option></select></div></div>
    <div class="ms-row"><button type="button" class="pill sm primary" id="tbSet">Ορισμός</button><button type="button" class="pill sm" id="tbClear">Απαλοιφή όλων</button></div>
    <table class="src"><tr><th>Θέση</th><th>Στοίχιση</th><th>Οδηγός</th><th></th></tr><tbody id="tbRows">${tabs.map(row).join('')}</tbody></table>
    <p class="muted small">Πάτα Tab μέσα στην παράγραφο για να μετακινηθείς στον επόμενο στηλοθέτη (Ctrl+Tab μέσα σε κελί πίνακα).</p>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => {
    const draw = () => { d.querySelector('#tbRows').innerHTML = tabs.sort((a, b) => a.pos - b.pos).map(row).join(''); d.querySelectorAll('[data-tdel]').forEach((b) => b.addEventListener('click', () => { tabs.splice(+b.dataset.tdel, 1); draw(); })); };
    d.querySelector('#tbSet').addEventListener('click', () => { const pos = Math.round(+d.querySelector('#tbPos').value * 28.35); const i = tabs.findIndex((t) => Math.abs(t.pos - pos) < 2); const t = { pos, type: d.querySelector('#tbType').value, leader: d.querySelector('#tbLead').value }; if (i >= 0) tabs[i] = t; else tabs.push(t); draw(); });
    d.querySelector('#tbClear').addEventListener('click', () => { tabs.length = 0; draw(); });
    draw();
  });
  if (r !== 'ok') return;
  store.set('defaultTab', +$('#tbDef').value || 1.27);
  ch().setParagraphSpacing({ tabs: tabs.length ? tabs : null }).run();
}

/* ---------- Ασιατική διάταξη, φωνητικός οδηγός, περικλειόμενοι χαρακτήρες ---------- */
async function phoneticGuide() {
  const { from, to, empty } = editor.state.selection; if (empty) return toast('Επίλεξε πρώτα το κείμενο.');
  const base = editor.state.doc.textBetween(from, to, '');
  const r = await dialog('Φωνητικός οδηγός', `<div class="grid2"><div><label>Βασικό κείμενο</label><input type="text" id="rbBase" value="${escHtml(base)}"></div><div><label>Κείμενο ruby</label><input type="text" id="rbText" placeholder="φωνητική γραφή"></div></div>`, [{ label: 'Κατάργηση', value: 'remove', danger: true }, { label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r === 'ok' && $('#rbText').value.trim()) ch().insertContentAt({ from, to }, { type: 'ruby', attrs: { base: $('#rbBase').value, text: $('#rbText').value.trim() } }).run();
}
async function encloseChars() {
  const { empty } = editor.state.selection; if (empty) return toast('Επίλεξε τον χαρακτήρα (ή έως 2 χαρακτήρες).');
  const r = await dialog('Περικλειόμενοι χαρακτήρες', `<label>Περίβλημα</label><div class="ms-row">${[['circle', '◯ Κύκλος'], ['square', '□ Τετράγωνο'], ['triangle', '△ Τρίγωνο'], ['diamond', '◇ Ρόμβος'], ['', 'Κανένα']].map(([v, l], i) => `<label class="tg"><input type="radio" name="enc" value="${v}" ${i === 0 ? 'checked' : ''}> ${l}</label>`).join('')}</div>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r === 'ok') ch().setMark('textStyle', { enclose: document.querySelector('input[name="enc"]:checked')?.value || null }).run();
}
async function asianLayout(kind) {
  closeMenus();
  if (editor.state.selection.empty) return toast('Επίλεξε πρώτα το κείμενο.');
  if (kind === 'combine') return ch().setMark('textStyle', { combine: editor.getAttributes('textStyle').combine ? null : true }).run();
  if (kind === 'twoLines') return ch().setMark('textStyle', { twoLines: editor.getAttributes('textStyle').twoLines ? null : true }).run();
  if (kind === 'fit') {
    const r = await dialog('Προσαρμογή κειμένου', '<label>Νέο πλάτος κειμένου (χαρακτήρες)</label><input type="number" id="fitW" min="1" step="0.5" value="6">', [{ label: 'Κατάργηση', value: 'remove', danger: true }, { label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
    if (r === 'ok') ch().setMark('textStyle', { fitWidth: +$('#fitW').value || null }).run(); else if (r === 'remove') ch().setMark('textStyle', { fitWidth: null }).run();
  }
}

/* ---------- Ορισμός ως προεπιλογής (Γραμματοσειρά / Παράγραφος) ---------- */
async function setDefaultFont(font, size) {
  const r = await dialog('Ορισμός ως προεπιλογής', `<p>Θέλεις να ορίσεις ως προεπιλεγμένη γραμματοσειρά τη «${escHtml(font)}», ${size} pt;</p>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Μόνο αυτό το έγγραφο', value: 'doc' }, { label: 'Όλα τα έγγραφα', value: 'all', primary: true }]);
  if (r === 'cancel' || !r) return;
  state.page.design.bodyFont = font === 'Calibri' ? '' : font; state.page.design.bodySize = size; applyDesign(); setDirty(true);
  if (r === 'all') { store.set('defaultFont', font); store.set('defaultSize', size); }
}
async function setDefaultParagraph(after, lh) {
  const r = await dialog('Ορισμός ως προεπιλογής', `<p>Θέλεις να ορίσεις ως προεπιλογή διάστημα μετά ${after} pt και διάστιχο ${String(lh).replace('.', ',')};</p>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Μόνο αυτό το έγγραφο', value: 'doc' }, { label: 'Όλα τα έγγραφα', value: 'all', primary: true }]);
  if (r === 'cancel' || !r) return;
  state.page.design.pspace = `${after}|${lh}`; applyDesign(); setDirty(true);
  if (r === 'all') store.set('defaultDesign', { ...(store.get('defaultDesign', {}) || {}), pspace: state.page.design.pspace });
}

export function init() {
  applyListDefsCss(); renderBulletLib();
  editor.on('create', applyHeadingNumbers);
  $('#bulletMenu').addEventListener('click', (e) => { const b = e.target.closest('[data-cbullet]'); if (!b) return; closeMenus(); if (!editor.isActive('bulletList')) ch().toggleBulletList().run(); ch().updateAttributes('bulletList', { bullet: b.dataset.cbullet, bulletImg: null, listStyle: null }).run(); });
  document.addEventListener('click', (e) => { const b = e.target.closest('[data-ml-apply]'); if (b) applyMultilevel(b.dataset.mlApply); });
  $('#multilevelMenu').innerHTML = `<div class="menu-h">Βιβλιοθήκη λιστών</div><div class="lib-grid ml">${ML.map(([k, h]) => `<button data-ml-apply="${k}">${h}</button>`).join('')}<button data-ml-apply="headings">1 Επικεφαλίδα 1<br>&nbsp;1.1 Επικεφαλίδα 2</button><button data-ml-apply="headings-chapter">Κεφάλαιο 1 Επικεφαλίδα 1</button></div>
    <div class="menu-sep"></div><button data-cmd="defineMultilevel">Ορισμός νέας λίστας πολλαπλών επιπέδων…</button><button data-cmd="newListStyle">Ορισμός νέου στυλ λίστας…</button><button data-cmd="listIndents">Προσαρμογή εσοχών λίστας…</button>`;
  Object.assign(commands, {
    defineBullet, defineNumber, listIndents, defineMultilevel, tabsDialog, phoneticGuide, encloseChars,
    restartNumbering: () => setNumberValue(1), continueNumbering,
    setNumberingValue: async () => { const r = await dialog('Ορισμός τιμής αρίθμησης', '<label>Ορισμός τιμής σε:</label><input type="number" id="snv" min="0" value="1">', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]); if (r === 'ok') setNumberValue(+$('#snv').value || 1); },
    multilevelMenu: () => toggleMenu('#multilevelMenu'),
    newListStyle: () => { closeMenus(); commands.newStyle(); setTimeout(() => { const t = $('#msType'); if (t) { t.value = 'list'; t.dispatchEvent(new Event('input')); } }, 60); },
    alignDistributed: () => ch().setTextAlign('justify').updateAttributes(editor.isActive('heading') ? 'heading' : 'paragraph', { distributed: !editor.getAttributes(editor.isActive('heading') ? 'heading' : 'paragraph').distributed }).run(),
    dirRtl: () => ch().setParagraphSpacing({ dir: 'rtl' }).setTextAlign('right').run(),
    dirLtr: () => ch().setParagraphSpacing({ dir: null }).setTextAlign('left').run(),
    charBorder: () => ch().setMark('textStyle', { charBorder: editor.getAttributes('textStyle').charBorder ? null : true }).run(),
    charShading: () => ch().setMark('textStyle', { charShading: editor.getAttributes('textStyle').charShading ? null : true }).run(),
    asianCombine: () => asianLayout('combine'), asianTwoLines: () => asianLayout('twoLines'), asianFit: () => asianLayout('fit'),
    asianMenu: () => toggleMenu('#asianMenu'),
    setDefaultFont, setDefaultParagraph,
  });
  // Tab σε παράγραφο με στηλοθέτες: εισάγει χαρακτήρα tab
  editor.view.dom.addEventListener('keydown', (e) => {
    if (e.key !== 'Tab' || e.shiftKey || e.altKey || editor.view.dom.querySelector('.predict-ghost')) return;
    { const s = editor.state.selection; const $f = s.$from; if (acCfg.indentKeys && s.empty && $f.parentOffset === 0 && $f.parent.type.name === 'paragraph' && $f.parent.content.size && $f.depth === 1) return; }
    const inCell = editor.isActive('table'); if (inCell && !e.ctrlKey) return; if (!inCell && e.ctrlKey) return;
    if (editor.isActive('listItem') || editor.isActive('taskItem')) return;
    e.preventDefault(); ch().insertContent('\t').run();
  }, true);
  void $$; void store;
}
