// Αναθεώρηση (συμπληρώματα): προβολή «Αρχικό», χρώματα ανά συντάκτη, επιλογές παρακολούθησης (γραμμές αλλαγών, συννεφάκια,
// πλάτος, μορφοποίηση), φίλτρο σημάνσεων ανά άτομο, αποδοχή/απόρριψη όλων των εμφανιζόμενων, «… και διακοπή παρακολούθησης»,
// κλείδωμα παρακολούθησης με κωδικό, προβολή σχολίων «Δίπλα στο κείμενο» / «Λίστα», διαγραφή όλων των εμφανιζόμενων σχολίων,
// επιλογές σύγκρισης (λέξη/χαρακτήρας, πεζά-κεφαλαία, κενά) και εμφάνιση εγγράφων προέλευσης δίπλα-δίπλα.
import { $, $$, commands, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, selectTab, setDirty, setDocName, toast, toggleMenu } from '../app/ui.js';
import { listComments, updateComment } from '../editor/comments.js';
import { listChanges, resolveChanges } from '../editor/track-changes.js';
import { commentView, renderComments } from './panes.js';
import { confirmDiscard, setDocContent } from './file.js';
import * as P from '../core/platform.js';

const PALETTE = ['#c62828', '#1565c0', '#2e7d32', '#6a1b9a', '#ef6c00', '#00838f', '#ad1457', '#4e342e'];
const opts = () => ({ insMark: 'underline', delMark: 'strike', color: 'author', lines: 'left', balloons: 'never', width: 260, fmt: true, ...(store.get('trackOpts', {}) || {}) });
let hiddenAuthors = new Set();
function authors() {
  const s = new Set(); editor.state.doc.descendants((n) => { if (n.isText) for (const m of n.marks) if (['insertion', 'deletion', 'formatChange', 'comment'].includes(m.type.name)) s.add(m.attrs.author || ''); return true; });
  return [...s];
}
export function applyTrackCss() {
  const o = opts(); let el = document.getElementById('trackCss'); if (!el) { el = document.createElement('style'); el.id = 'trackCss'; document.head.appendChild(el); }
  const fixed = o.color !== 'author' ? (o.color === 'auto' ? '#c62828' : o.color) : null;
  const deco = (k) => ({ underline: 'text-decoration: underline', double: 'text-decoration: underline double', strike: 'text-decoration: line-through', dstrike: 'text-decoration: line-through double', bold: 'font-weight: 700; text-decoration: none', italic: 'font-style: italic; text-decoration: none', color: 'text-decoration: none', hidden: 'display: none', caret: 'font-size: 0; ' }[k] || '');
  let css = `.ProseMirror ins.tc-ins { ${deco(o.insMark)}; } .ProseMirror del.tc-del { ${deco(o.delMark)}; }`;
  if (o.delMark === 'caret') css += '.ProseMirror del.tc-del::before { content: "‸"; font-size: 11pt; color: var(--tc-c, #c62828); }';
  const list = authors();
  list.forEach((a, i) => { const c = fixed || PALETTE[i % PALETTE.length]; const sel = `[data-author="${CSS.escape(a)}"]`; css += `.ProseMirror ins.tc-ins${sel}, .ProseMirror del.tc-del${sel}, .ProseMirror .tc-fmt${sel} { color: ${c}; text-decoration-color: ${c}; --tc-c: ${c}; }`; });
  if (o.lines !== 'none') css += `.ProseMirror :is(p, li, h1, h2, h3, h4, td):has(ins.tc-ins, del.tc-del, .tc-fmt) { box-shadow: ${o.lines === 'right' ? '' : '-'}14px 0 0 -12px #7a7a7a; }`;
  css += [...hiddenAuthors].map((a) => { const sel = `[data-author="${CSS.escape(a)}"]`; return `.ProseMirror ins.tc-ins${sel} { color: inherit !important; text-decoration: none !important; background: none !important; } .ProseMirror del.tc-del${sel} { display: none; } .ProseMirror .tc-fmt${sel} { border: 0 !important; } .ProseMirror .comment-mark[data-comment-author="${CSS.escape(a)}"] { background: none; border: 0; }`; }).join('');
  if (o.balloons === 'always') css += '.ProseMirror del.tc-del { font-size: 0; } .ProseMirror del.tc-del::after { content: "▾"; font-size: 9pt; color: var(--tc-c, #c62828); vertical-align: super; }';
  if (!o.fmt) css += '.ProseMirror .tc-fmt { border: 0 !important; }';
  css += `.comments-pane { width: ${Math.max(180, Math.min(480, o.width))}px; }`;
  el.textContent = css;
  document.body.classList.toggle('balloons-on', o.balloons !== 'never');
}
async function trackOptions() {
  closeMenus();
  const o = opts();
  const r = await dialog('Επιλογές παρακολούθησης αλλαγών', `<label>Εμφάνιση</label><div class="ms-row"><label class="tg"><input type="checkbox" id="toCom" ${!document.body.classList.contains('hide-comments') ? 'checked' : ''}> Σχόλια</label><label class="tg"><input type="checkbox" id="toIns" ${!document.body.classList.contains('markup-final') ? 'checked' : ''}> Εισαγωγές και διαγραφές</label><label class="tg"><input type="checkbox" id="toFmt" ${o.fmt ? 'checked' : ''}> Μορφοποίηση</label></div>
    <div class="grid2"><div><label>Εισαγωγές</label><select id="toInsM"><option value="underline">Υπογράμμιση</option><option value="double">Διπλή υπογράμμιση</option><option value="bold">Έντονα</option><option value="italic">Πλάγια</option><option value="color">Μόνο χρώμα</option></select></div>
      <div><label>Διαγραφές</label><select id="toDelM"><option value="strike">Διακριτή διαγραφή</option><option value="dstrike">Διπλή διακριτή διαγραφή</option><option value="caret">Σύμβολο ‸</option><option value="hidden">Απόκρυψη</option></select></div>
      <div><label>Χρώμα</label><select id="toCol"><option value="author">Ανά συντάκτη</option><option value="auto">Αυτόματο</option><option value="#c62828">Κόκκινο</option><option value="#1565c0">Μπλε</option><option value="#2e7d32">Πράσινο</option><option value="#6a1b9a">Βιολετί</option></select></div>
      <div><label>Γραμμές αλλαγών</label><select id="toLines"><option value="left">Αριστερό περίγραμμα</option><option value="right">Δεξί περίγραμμα</option><option value="none">(κανένα)</option></select></div>
      <div><label>Χρήση συννεφάκιων</label><select id="toBal"><option value="never">Ποτέ</option><option value="always">Πάντα (διαγραφές στο περιθώριο)</option><option value="comments">Μόνο για σχόλια/μορφοποίηση</option></select></div>
      <div><label>Πλάτος παραθύρου σχολίων (px)</label><input type="number" id="toW" min="180" max="480" value="${o.width}"></div></div>
    <label>Όνομα χρήστη για τις αλλαγές</label><input type="text" id="toUser" value="${escHtml(store.get('user', ''))}">`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => { d.querySelector('#toInsM').value = o.insMark; d.querySelector('#toDelM').value = o.delMark; d.querySelector('#toCol').value = o.color; d.querySelector('#toLines').value = o.lines; d.querySelector('#toBal').value = o.balloons; });
  if (r !== 'ok') return;
  store.set('trackOpts', { insMark: $('#toInsM').value, delMark: $('#toDelM').value, color: $('#toCol').value, lines: $('#toLines').value, balloons: $('#toBal').value, width: +$('#toW').value || 260, fmt: $('#toFmt').checked });
  document.body.classList.toggle('hide-comments', !$('#toCom').checked); document.body.classList.toggle('markup-final', !$('#toIns').checked);
  if ($('#toUser').value.trim()) { store.set('user', $('#toUser').value.trim()); editor.storage.trackChanges.author = $('#toUser').value.trim(); }
  applyTrackCss();
}
function renderPeopleMenu() {
  const m = $('#peopleMenu'); if (!m) return;
  const list = authors();
  m.innerHTML = `<label><input type="checkbox" data-person="*" ${hiddenAuthors.size ? '' : 'checked'}> Όλοι οι αναθεωρητές</label><div class="menu-sep"></div>${list.map((a) => `<label><input type="checkbox" data-person="${escHtml(a)}" ${hiddenAuthors.has(a) ? '' : 'checked'}> ${escHtml(a || '(άγνωστος)')}</label>`).join('') || '<div class="muted small" style="padding:4px 10px">Δεν υπάρχουν αναθεωρητές.</div>'}`;
}
const shownAuthors = () => (hiddenAuthors.size ? new Set(authors().filter((a) => !hiddenAuthors.has(a))) : null);

/* ---------- Κλείδωμα παρακολούθησης ---------- */
async function hash(t) { const b = await crypto.subtle.digest('SHA-256', new TextEncoder().encode('doc-track:' + t)); return [...new Uint8Array(b)].map((x) => x.toString(16).padStart(2, '0')).join(''); }
async function lockTracking() {
  closeMenus();
  if (state.page.trackLock) {
    const r = await dialog('Ξεκλείδωμα παρακολούθησης', '<label>Κωδικός πρόσβασης</label><input type="password" id="tlP">', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
    if (r !== 'ok') return; if (await hash($('#tlP').value) !== state.page.trackLock) return toast('Λάθος κωδικός.', null, true);
    state.page.trackLock = null; setDirty(true); return toast('Η παρακολούθηση ξεκλειδώθηκε.');
  }
  const r = await dialog('Κλείδωμα παρακολούθησης', '<p class="muted small">Εμποδίζει άλλους να απενεργοποιήσουν την Παρακολούθηση αλλαγών.</p><label>Κωδικός πρόσβασης (προαιρετικός)</label><input type="password" id="tlP"><label>Επανεισαγωγή για επιβεβαίωση</label><input type="password" id="tlP2">', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r !== 'ok') return; if ($('#tlP').value !== $('#tlP2').value) return toast('Οι κωδικοί δεν ταιριάζουν.', null, true);
  state.page.trackLock = await hash($('#tlP').value); setDirty(true);
  if (!editor.storage.trackChanges.enabled) origToggle();
  toast('Η παρακολούθηση αλλαγών κλειδώθηκε.');
}
let origToggle = () => {};

/* ---------- Σύγκριση ---------- */
function diffChars(a, b) {
  const A = [...a]; const B = [...b]; const n = A.length; const m = B.length;
  if (n * m > 4e6) return null;
  const dp = Array.from({ length: n + 1 }, () => new Uint16Array(m + 1));
  for (let i = n - 1; i >= 0; i--) for (let j = m - 1; j >= 0; j--) dp[i][j] = A[i] === B[j] ? dp[i + 1][j + 1] + 1 : Math.max(dp[i + 1][j], dp[i][j + 1]);
  const out = []; let i = 0; let j = 0; const push = (t, s) => { const l = out[out.length - 1]; if (l && l.t === t) l.s += s; else out.push({ t, s }); };
  while (i < n && j < m) { if (A[i] === B[j]) { push('eq', A[i]); i++; j++; } else if (dp[i + 1][j] >= dp[i][j + 1]) push('del', A[i++]); else push('ins', B[j++]); }
  while (i < n) push('del', A[i++]); while (j < m) push('ins', B[j++]);
  return out;
}
async function readAsHtml(f) {
  const ext = f.name.split('.').pop().toLowerCase();
  if (['docx', 'docm', 'dotx'].includes(ext)) return (await (await import('../io/docx-import.js')).docxToHtml(f.data)).html;
  if (ext === 'doc') return (await import('../io/doc-import.js')).docToHtml(f.data);
  const t = new TextDecoder().decode(f.data);
  return /html?$/.test(ext) ? t : t.split(/\r?\n/).map((l) => `<p>${escHtml(l)}</p>`).join('');
}
async function compareAdvanced(combine = false) {
  closeMenus();
  const r = await dialog(combine ? 'Συνδυασμός εγγράφων' : 'Σύγκριση εγγράφων', `<div class="grid2"><div><label>Αρχικό έγγραφο</label><select id="cmA"><option value="cur">Το τρέχον έγγραφο</option><option value="file">Από αρχείο…</option></select></div><div><label>Αναθεωρημένο έγγραφο</label><select id="cmB"><option value="file">Από αρχείο…</option><option value="cur">Το τρέχον έγγραφο</option></select></div>
    <div><label>Επισήμανση αλλαγών αρχικού με</label><input type="text" id="cmLA" value="Αρχικό"></div><div><label>Επισήμανση αλλαγών αναθεωρημένου με</label><input type="text" id="cmLB" placeholder="(όνομα αρχείου)"></div></div>
    <details open><summary>Ρυθμίσεις σύγκρισης</summary><div class="checks2"><label><input type="checkbox" id="cmCase" checked> Αλλαγές πεζών-κεφαλαίων</label><label><input type="checkbox" id="cmWs" checked> Λευκό διάστημα</label><label><input type="checkbox" id="cmMoves" checked> Μετακινήσεις</label><label><input type="checkbox" id="cmPunct" checked> Σημεία στίξης</label></div>
    <label>Εμφάνιση αλλαγών σε επίπεδο</label><div class="ms-row"><label class="tg"><input type="radio" name="cmLvl" value="word" checked> Λέξης</label><label class="tg"><input type="radio" name="cmLvl" value="char"> Χαρακτήρα</label></div>
    <label>Εμφάνιση αλλαγών σε</label><div class="ms-row"><label class="tg"><input type="radio" name="cmIn" value="new" checked> Νέο έγγραφο</label><label class="tg"><input type="radio" name="cmIn" value="cur"> Τρέχον έγγραφο</label></div>
    <label class="tg"><input type="checkbox" id="cmSrc"> Εμφάνιση εγγράφων προέλευσης δίπλα-δίπλα</label></details>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r !== 'ok') return;
  const o = { case: $('#cmCase').checked, ws: $('#cmWs').checked, punct: $('#cmPunct').checked, lvl: document.querySelector('input[name="cmLvl"]:checked').value, src: $('#cmSrc').checked, la: $('#cmLA').value || 'Αρχικό', lb: $('#cmLB').value };
  const get = async (k) => { if (k === 'cur') return { name: state.name, html: editor.getHTML() }; const f = await P.openFile(); if (!f) return null; return { name: f.name, html: await readAsHtml(f) }; };
  const A = await get($('#cmA').value); if (!A) return; const B = await get($('#cmB').value); if (!B) return;
  const paras = (html) => { const t = document.createElement('div'); t.innerHTML = html; return [...t.querySelectorAll('p,h1,h2,h3,h4,h5,h6,li')].filter((e) => !e.querySelector('p')).map((e) => e.textContent).join('\n'); };
  let a = paras(A.html); let b = paras(B.html);
  const norm = (s) => { let x = s; if (!o.case) x = x.toLocaleLowerCase('el'); if (!o.ws) x = x.replace(/[ \t]+/g, ' '); if (!o.punct) x = x.replace(/[.,;:!?«»"'()\-–—]/g, ''); return x; };
  // σύγκριση σε κανονικοποιημένο κείμενο, εμφάνιση με το αναθεωρημένο
  let parts;
  const { diffWords } = await import('../io/diff.js');
  if (o.case && o.ws && o.punct) parts = o.lvl === 'char' ? diffChars(a, b) || diffWords(a, b) : diffWords(a, b);
  else { const pa = diffWords(norm(a), norm(b)); parts = pa.every((p) => p.t === 'eq') ? [{ t: 'eq', s: b }] : (o.lvl === 'char' ? diffChars(a, b) || diffWords(a, b) : diffWords(a, b)); }
  const auth = escHtml(o.lb || P.baseName(B.name)); const authA = escHtml(o.la);
  const out = []; let line = '';
  for (const part of parts) {
    part.s.split('\n').forEach((seg, i) => {
      if (i > 0) { out.push(`<p>${line}</p>`); line = ''; }
      if (!seg) return; const t = escHtml(seg);
      line += part.t === 'eq' ? t : part.t === 'ins' ? `<ins data-track data-author="${auth}">${t}</ins>` : `<del data-track data-author="${combine ? auth : authA}">${t}</del>`;
    });
  }
  if (line) out.push(`<p>${line}</p>`);
  if (document.querySelector('input[name="cmIn"]:checked')?.value === 'new' || true) {
    if (!(await confirmDiscard())) return;
    setDocContent(out.join('')); setDocName(combine ? 'Συνδυασμός.docx' : 'Σύγκριση.docx', null); setDirty(true);
  }
  toast(`${combine ? 'Ο συνδυασμός' : 'Η σύγκριση'} ολοκληρώθηκε: ${listChanges(editor.state.doc).length} αλλαγές.`);
  selectTab('review');
  if (o.src) showSources(A, B);
}
function showSources(A, B) {
  let ov = $('#srcDocs');
  if (!ov) { ov = document.createElement('div'); ov.id = 'srcDocs'; ov.className = 'src-docs'; document.body.appendChild(ov); }
  const clean = (h) => { const d = new DOMParser().parseFromString(h, 'text/html'); d.querySelectorAll('script,iframe,object,embed').forEach((x) => x.remove()); d.querySelectorAll('*').forEach((n) => [...n.attributes].forEach((at) => { if (/^on/i.test(at.name)) n.removeAttribute(at.name); })); return d.body.innerHTML; };
  ov.innerHTML = `<div class="sd-head"><b>Έγγραφα προέλευσης</b><label class="tg small"><input type="checkbox" id="sdSync" checked> Συγχρονισμένη κύλιση</label><button class="btn sm" id="sdClose">×</button></div><div class="sd-cols"><div class="sd-col"><div class="sd-t">Αρχικό: ${escHtml(A.name)}</div><div class="sd-doc" id="sdA">${clean(A.html)}</div></div><div class="sd-col"><div class="sd-t">Αναθεωρημένο: ${escHtml(B.name)}</div><div class="sd-doc" id="sdB">${clean(B.html)}</div></div></div>`;
  ov.hidden = false;
  $('#sdClose').onclick = () => { ov.hidden = true; };
  let lock = false; const sync = (src, dst) => src.addEventListener('scroll', () => { if (!$('#sdSync').checked || lock) return; lock = true; dst.scrollTop = (src.scrollTop / Math.max(1, src.scrollHeight - src.clientHeight)) * (dst.scrollHeight - dst.clientHeight); requestAnimationFrame(() => { lock = false; }); });
  sync($('#sdA'), $('#sdB')); sync($('#sdB'), $('#sdA'));
}

export function init() {
  applyTrackCss();
  // Ctrl+Enter δημοσιεύει σχόλιο στον διάλογο «Νέο σχόλιο»
  document.addEventListener('keydown', (e) => { if (e.key === 'Enter' && (e.ctrlKey || e.metaKey) && e.target.id === 'cText') { e.preventDefault(); document.querySelector('#dlg .pill.primary')?.click(); } }, true);
  editor.on('update', () => { clearTimeout(init._t); init._t = setTimeout(applyTrackCss, 600); });
  // προβολή «Αρχικό»
  const mv = $('#markupView');
  if (mv && !mv.querySelector('option[value="original"]')) mv.insertAdjacentHTML('beforeend', '<option value="original">Αρχικό</option>');
  mv?.addEventListener('change', (e) => { document.body.classList.toggle('markup-original', e.target.value === 'original'); });
  // μενού σημάνσεων: συγκεκριμένα άτομα, συννεφάκια, επιλογές
  $('#markupMenu')?.insertAdjacentHTML('beforeend', `<label><input type="checkbox" id="mkFmt" checked> Μορφοποίηση</label><div class="menu-sep"></div><div class="menu-h">Συννεφάκια</div><label><input type="radio" name="mkBal" value="never"> Εμφάνιση αναθεωρήσεων μέσα στο κείμενο</label><label><input type="radio" name="mkBal" value="always"> Εμφάνιση αναθεωρήσεων σε συννεφάκια</label><label><input type="radio" name="mkBal" value="comments"> Μόνο σχόλια και μορφοποίηση σε συννεφάκια</label><div class="menu-sep"></div><div class="menu-h">Συγκεκριμένα άτομα</div><div id="peopleMenu"></div><div class="menu-sep"></div><button data-cmd="trackOptions">Επιλογές παρακολούθησης αλλαγών…</button><button data-cmd="lockTracking">Κλείδωμα παρακολούθησης…</button>`);
  $('#mkFmt')?.addEventListener('change', (e) => { store.set('trackOpts', { ...opts(), fmt: e.target.checked }); applyTrackCss(); });
  $$('input[name="mkBal"]').forEach((r) => { r.checked = r.value === opts().balloons; r.addEventListener('change', () => { store.set('trackOpts', { ...opts(), balloons: r.value }); applyTrackCss(); }); });
  const mm = $('#markupMenu'); const orig = commands.markupMenu;
  commands.markupMenu = () => { renderPeopleMenu(); (orig || (() => toggleMenu('#markupMenu')))(); };
  mm?.addEventListener('change', (e) => {
    const c = e.target.closest('[data-person]'); if (!c) return;
    if (c.dataset.person === '*') hiddenAuthors = c.checked ? new Set() : new Set(authors());
    else if (c.checked) hiddenAuthors.delete(c.dataset.person); else hiddenAuthors.add(c.dataset.person);
    commentView.authors = hiddenAuthors.size ? new Set(authors().filter((a) => !hiddenAuthors.has(a))) : null;
    renderPeopleMenu(); applyTrackCss(); renderComments();
  });
  // αποδοχή/απόρριψη: μενού με «όλων των εμφανιζόμενων» και «… και διακοπή παρακολούθησης»
  const acc = $('[data-panel="review"] [data-cmd="acceptChange"]'); const rej = $('[data-panel="review"] [data-cmd="rejectChange"]');
  acc?.insertAdjacentHTML('afterend', '<div class="dropdown"><button class="btn caret" data-cmd="acceptMenu"><i data-lucide="chevron-down" class="mini"></i></button><div class="menu list-menu" id="acceptMenu"><button data-cmd="acceptChange">Αποδοχή και μετακίνηση στην επόμενη</button><button data-cmd="acceptThis">Αποδοχή αυτής της αλλαγής</button><button data-cmd="acceptShown">Αποδοχή όλων των εμφανιζόμενων αλλαγών</button><button data-cmd="acceptAll">Αποδοχή όλων των αλλαγών</button><button data-cmd="acceptAllStop">Αποδοχή όλων των αλλαγών και διακοπή παρακολούθησης</button></div></div>');
  rej?.insertAdjacentHTML('afterend', '<div class="dropdown"><button class="btn caret" data-cmd="rejectMenu"><i data-lucide="chevron-down" class="mini"></i></button><div class="menu list-menu" id="rejectMenu"><button data-cmd="rejectChange">Απόρριψη και μετακίνηση στην επόμενη</button><button data-cmd="rejectThis">Απόρριψη αυτής της αλλαγής</button><button data-cmd="rejectShown">Απόρριψη όλων των εμφανιζόμενων αλλαγών</button><button data-cmd="rejectAll">Απόρριψη όλων των αλλαγών</button><button data-cmd="rejectAllStop">Απόρριψη όλων των αλλαγών και διακοπή παρακολούθησης</button></div></div>');
  // σχόλια: προβολή και διαγραφή εμφανιζόμενων
  $('#commentsPane .side-h')?.insertAdjacentHTML('beforeend', '<span class="cv-switch"><button class="btn sm" data-cmd="commentsList" title="Λίστα">☰</button><button class="btn sm" data-cmd="commentsCtx" title="Δίπλα στο κείμενο">⇉</button><button class="btn sm" data-cmd="toggleResolved" title="Εμφάνιση/απόκρυψη επιλυμένων">✓</button></span>');
  $('[data-panel="review"] [data-cmd="deleteAllComments"]')?.insertAdjacentHTML('afterend', '<button class="btn lbl" data-cmd="deleteShownComments"><i data-lucide="eye-off"></i><span>Διαγραφή εμφανιζόμενων</span></button>');
  $('#canvas')?.addEventListener('scroll', () => { if (commentView.mode === 'ctx' && !$('#commentsPane').hidden) renderComments(); }, { passive: true });
  // κλείδωμα: η εναλλαγή παρακολούθησης ζητά κωδικό
  origToggle = commands.trackToggle;
  commands.trackToggle = async () => {
    if (state.page.trackLock && editor.storage.trackChanges.enabled) {
      const r = await dialog('Η παρακολούθηση είναι κλειδωμένη', '<label>Κωδικός πρόσβασης για απενεργοποίηση</label><input type="password" id="tlU">', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
      if (r !== 'ok') return; if (await hash($('#tlU').value) !== state.page.trackLock) return toast('Λάθος κωδικός.', null, true);
      state.page.trackLock = null; setDirty(true);
    }
    origToggle();
  };
  const atCursor = (accept) => { const { from, to, empty } = editor.state.selection; let range = { from, to }; if (empty) { const c = listChanges(editor.state.doc).find((x) => x.from <= from && x.to >= from); if (!c) return toast('Ο κέρσορας δεν βρίσκεται σε αλλαγή.'); range = c; } resolveChanges(editor, accept, range); };
  Object.assign(commands, {
    trackOptions, lockTracking,
    acceptMenu: () => toggleMenu('#acceptMenu'), rejectMenu: () => toggleMenu('#rejectMenu'),
    acceptThis: () => { closeMenus(); atCursor(true); }, rejectThis: () => { closeMenus(); atCursor(false); },
    acceptShown: () => { closeMenus(); const n = resolveChanges(editor, true, null, shownAuthors()); toast(n ? `Έγινε αποδοχή ${n} εμφανιζόμενων αλλαγών.` : 'Δεν υπάρχουν αλλαγές.'); },
    rejectShown: () => { closeMenus(); const n = resolveChanges(editor, false, null, shownAuthors()); toast(n ? `Έγινε απόρριψη ${n} εμφανιζόμενων αλλαγών.` : 'Δεν υπάρχουν αλλαγές.'); },
    acceptAllStop: () => { closeMenus(); if (state.page.trackLock) return toast('Η παρακολούθηση είναι κλειδωμένη.'); resolveChanges(editor, true); if (editor.storage.trackChanges.enabled) origToggle(); },
    rejectAllStop: () => { closeMenus(); if (state.page.trackLock) return toast('Η παρακολούθηση είναι κλειδωμένη.'); resolveChanges(editor, false); if (editor.storage.trackChanges.enabled) origToggle(); },
    commentsList: () => { commentView.mode = 'list'; renderComments(); }, commentsCtx: () => { commentView.mode = 'ctx'; renderComments(); },
    toggleResolved: () => { commentView.showResolved = !commentView.showResolved; renderComments(); },
    deleteShownComments: () => { const shown = listComments(editor.state.doc).filter((c) => !commentView.authors || commentView.authors.has(c.author || '')); shown.forEach((c) => updateComment(editor, c.id, null)); renderComments(); toast(`Διαγράφηκαν ${shown.length} σχόλια.`); },
    compare: () => compareAdvanced(false), combine: () => compareAdvanced(true),
  });
}
