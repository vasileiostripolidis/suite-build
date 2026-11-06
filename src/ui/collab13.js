// Συνεργασία/cloud — τοπικές εναλλακτικές για ό,τι στο Word απαιτεί cloud της Microsoft:
// • Ιστορικό εκδόσεων: σε κάθε αποθήκευση κρατιέται αντίγραφο στον υπολογιστή (IndexedDB), με προβολή, σύγκριση και επαναφορά.
// • Ετικέτες ευαισθησίας (τοπικές): Δημόσιο / Γενικό / Εμπιστευτικό / Αυστηρά εμπιστευτικό, με οπτικές σημάνσεις (κεφαλίδα, υδατογράφημα)
//   και ιδιότητα «Classification» στο .docx. (Η κρυπτογράφηση Purview/IRM δεν είναι δυνατή χωρίς Microsoft 365.)
import { $, commands, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, fmtDate, setDirty, toast } from '../app/ui.js';
import { icons } from '../core/icons.js';
import { applyDesign } from './design.js';
import { applyPage } from './page.js';

/* =================== IndexedDB =================== */
const DB = 'doc-versions'; const ST = 'v';
const db = () => new Promise((res, rej) => { const r = indexedDB.open(DB, 1); r.onupgradeneeded = () => { const s = r.result.createObjectStore(ST, { keyPath: 'id', autoIncrement: true }); s.createIndex('key', 'key'); }; r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); });
const tx = async (mode, fn) => { const d = await db(); return new Promise((res, rej) => { const t = d.transaction(ST, mode); const out = fn(t.objectStore(ST)); t.oncomplete = () => res(out?.result ?? out); t.onerror = () => rej(t.error); }); };
const docKey = () => state.path || ('name:' + (state.name || 'Χωρίς τίτλο').replace(/\.[^.]+$/, ''));
const MAX_PER_DOC = 25;
export async function addVersion(bytes, note = '') {
  if (!store.get('keepVersions', true) || !bytes?.byteLength) return;
  if (bytes[0] === 0xd0 && bytes[1] === 0xcf) return; // κρυπτογραφημένο: δεν κρατάμε αποκρυπτογραφημένα αντίγραφα
  const key = docKey();
  try {
    const list = await listVersions(key);
    const last = list[0]; if (last && last.size === bytes.byteLength && Date.now() - last.t < 60000) return; // ίδια αποθήκευση
    await tx('readwrite', (s) => s.add({ key, t: Date.now(), size: bytes.byteLength, author: state.page.props?.author || store.get('userName', ''), note, data: new Blob([bytes]) }));
    const old = (await listVersions(key)).slice(MAX_PER_DOC); if (old.length) await tx('readwrite', (s) => old.forEach((v) => s.delete(v.id)));
  } catch (e) { console.warn('versions', e); }
}
export function listVersions(key = docKey()) {
  return tx('readonly', (s) => s.index('key').getAll(key)).then((l) => (l || []).sort((a, b) => b.t - a.t));
}
const getVersion = (id) => tx('readonly', (s) => s.get(id));

async function versionText(v) {
  const buf = await v.data.arrayBuffer(); const { docxToHtml } = await import('../io/docx-import.js'); const { html } = await docxToHtml(buf);
  const d = document.createElement('div'); d.innerHTML = html; return { html, text: [...d.querySelectorAll('p,h1,h2,h3,h4,h5,h6,li,td')].filter((e) => !e.querySelector('p')).map((e) => e.textContent).join('\n') };
}
async function versionsPane() {
  closeMenus();
  let p = $('#versionsPane');
  if (!p) { p = document.createElement('aside'); p.id = 'versionsPane'; p.className = 'side versions-pane'; $('.workspace').appendChild(p); p.addEventListener('click', onPaneClick); }
  if (!p.hidden && p.dataset.open === '1') { p.hidden = true; p.dataset.open = '0'; return; }
  p.hidden = false; p.dataset.open = '1';
  const list = await listVersions();
  p.innerHTML = `<div class="side-h">Ιστορικό εκδόσεων <button class="btn sm" data-vp="close"><i data-lucide="x"></i></button></div>
    <p class="muted small" style="padding:0 14px">Οι εκδόσεις κρατιούνται σε αυτόν τον υπολογιστή σε κάθε αποθήκευση (έως ${MAX_PER_DOC} ανά έγγραφο).</p>
    <div class="vp-list">${list.length ? list.map((v, i) => `<div class="vp-row" data-vid="${v.id}"><div><b>${escHtml(fmtDate(v.t))}</b>${i === 0 ? ' <span class="muted small">(τελευταία)</span>' : ''}<br><span class="muted small">${escHtml(v.author || '')} · ${Math.max(1, Math.round(v.size / 1024))} KB${v.note ? ' · ' + escHtml(v.note) : ''}</span></div>
      <div class="vp-acts"><button class="pill sm" data-vp="view">Άνοιγμα</button><button class="pill sm" data-vp="cmp">Σύγκριση</button><button class="pill sm" data-vp="restore">Επαναφορά</button></div></div>`).join('') : '<p class="muted small" style="padding:0 14px">Δεν υπάρχουν ακόμη εκδόσεις. Αποθήκευσε το έγγραφο για να δημιουργηθεί η πρώτη.</p>'}</div>
    <div class="ms-row" style="padding:8px 14px"><button class="pill sm" data-vp="snap">Αποθήκευση έκδοσης τώρα</button><label class="tg small"><input type="checkbox" id="vpKeep" ${store.get('keepVersions', true) ? 'checked' : ''}> Διατήρηση εκδόσεων</label></div>`;
  $('#vpKeep').onchange = (e) => store.set('keepVersions', e.target.checked);
  icons();
}
async function onPaneClick(e) {
  const b = e.target.closest('[data-vp]'); if (!b) return; const act = b.dataset.vp;
  if (act === 'close') { $('#versionsPane').hidden = true; $('#versionsPane').dataset.open = '0'; return; }
  if (act === 'snap') { const bytes = await window.__grafidaSerialize?.(); if (bytes) { await addVersion(bytes, 'χειροκίνητα'); $('#versionsPane').dataset.open = '0'; versionsPane(); } return; }
  const id = +b.closest('[data-vid]').dataset.vid; const v = await getVersion(id); if (!v) return;
  if (act === 'view') {
    const { html } = await versionText(v);
    dialog(`Έκδοση ${fmtDate(v.t)}`, `<div class="version-view">${html}</div>`, [{ label: 'Κλείσιμο', value: 'cancel' }, { label: 'Επαναφορά αυτής της έκδοσης', value: 'restore', primary: true }]).then((r) => { if (r === 'restore') restore(v); });
  }
  if (act === 'cmp') {
    const { text } = await versionText(v); const cur = (() => { const d = document.createElement('div'); d.innerHTML = editor.getHTML(); return [...d.querySelectorAll('p,h1,h2,h3,h4,h5,h6,li,td')].filter((x) => !x.querySelector('p')).map((x) => x.textContent).join('\n'); })();
    const { diffWords } = await import('../io/diff.js'); const parts = diffWords(text, cur);
    const ins = parts.filter((p) => p.t === 'ins').length; const del = parts.filter((p) => p.t === 'del').length;
    const body = parts.map((p) => { const t = escHtml(p.s).replace(/\n/g, '<br>'); return p.t === 'eq' ? t : p.t === 'ins' ? `<ins class="vc-ins">${t}</ins>` : `<del class="vc-del">${t}</del>`; }).join('');
    dialog(`Σύγκριση: ${fmtDate(v.t)} → τρέχον`, `<p class="muted small">${ins} προσθήκες · ${del} διαγραφές σε σχέση με την έκδοση.</p><div class="version-view">${body}</div>`, [{ label: 'Κλείσιμο', value: 'ok', primary: true }]);
  }
  if (act === 'restore') restore(v);
}
async function restore(v) {
  const r = await dialog('Επαναφορά έκδοσης', `<p>Να αντικατασταθεί το τρέχον περιεχόμενο με την έκδοση της ${escHtml(fmtDate(v.t))};</p><p class="muted small">Η τρέχουσα κατάσταση κρατιέται πρώτα ως νέα έκδοση, ώστε να μπορείς να γυρίσεις πίσω.</p>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Επαναφορά', value: 'ok', primary: true }]);
  if (r !== 'ok') return;
  const cur = await window.__grafidaSerialize?.(); if (cur) await addVersion(cur, 'πριν από επαναφορά');
  const { loadFile } = await import('./file.js'); const keepPath = state.path; const keepName = state.name;
  await loadFile({ name: keepName.replace(/\.[^.]+$/, '') + '.docx', path: keepPath, data: await v.data.arrayBuffer() });
  setDirty(true); toast('Έγινε επαναφορά της έκδοσης. Αποθήκευσε για να την κρατήσεις.');
  if ($('#versionsPane')) { $('#versionsPane').dataset.open = '0'; versionsPane(); }
}

/* =================== Ετικέτες ευαισθησίας (τοπικές) =================== */
const LABELS = {
  '': { name: 'Χωρίς ετικέτα' },
  public: { name: 'Δημόσιο', color: '#2e7d32' },
  general: { name: 'Γενικό', color: '#1b5cb8' },
  confidential: { name: 'Εμπιστευτικό', color: '#e65100', mark: 'ΕΜΠΙΣΤΕΥΤΙΚΟ' },
  secret: { name: 'Αυστηρά εμπιστευτικό', color: '#b71c1c', mark: 'ΑΥΣΤΗΡΑ ΕΜΠΙΣΤΕΥΤΙΚΟ', wm: true },
};
function applySensitivity(k) {
  closeMenus(); const L = LABELS[k] || LABELS['']; const prev = state.page.sens || {};
  // αφαίρεση παλιών σημάνσεων
  if (prev.headerSet && state.page.header?.right === prev.headerSet) state.page.header = { ...state.page.header, right: prev.headerPrev || '' };
  if (prev.wmSet && state.page.design.wm === prev.wmSet) state.page.design.wm = prev.wmPrev || '';
  const sens = { key: k };
  if (L.mark) { state.page.header = { left: '', right: '', ...(state.page.header || {}) }; sens.headerPrev = state.page.header.right; sens.headerSet = `${L.mark}`; state.page.header.right = sens.headerSet; }
  if (L.wm) { sens.wmPrev = state.page.design.wm || ''; sens.wmSet = L.mark; state.page.design.wm = L.mark; }
  state.page.sens = k ? sens : null;
  const cp = (state.page.customProps || []).filter((p) => p.name !== 'Classification'); if (k) cp.push({ name: 'Classification', type: 'text', value: L.name }); state.page.customProps = cp;
  applyPage(); applyDesign(); setDirty(true); renderBadge();
  toast(k ? `Εφαρμόστηκε η ετικέτα «${escHtml(L.name)}».` : 'Η ετικέτα καταργήθηκε.');
}
function renderBadge() {
  const k = state.page.sens?.key || ''; let b = $('#stSens');
  if (!b) { $('#stProtect')?.insertAdjacentHTML('afterend', '<button class="st-item st-sens" id="stSens" data-cmd="sensitivityMenu" hidden></button>'); b = $('#stSens'); }
  b.hidden = !k; if (k) { b.textContent = '● ' + LABELS[k].name; b.style.color = LABELS[k].color; }
}
function sensitivityMenu() {
  let m = $('#sensMenu');
  if (!m) { document.body.insertAdjacentHTML('beforeend', `<div class="menu list-menu" id="sensMenu">${Object.entries(LABELS).map(([k, L]) => `<button data-sens="${k}"><span class="sens-dot" style="background:${L.color || 'transparent'}"></span>${L.name}</button>`).join('')}<div class="menu-sep"></div><div class="menu-h" style="white-space:normal;max-width:260px">Τοπικές ετικέτες: σήμανση στην κεφαλίδα/υδατογράφημα και ιδιότητα Classification. Δεν κρυπτογραφούν το αρχείο.</div></div>`); m = $('#sensMenu'); m.addEventListener('click', (e) => { const b = e.target.closest('[data-sens]'); if (b) { m.classList.remove('open'); applySensitivity(b.dataset.sens); } }); }
  const anchor = $('#stSens:not([hidden])') || $('[data-cmd="sensitivityMenu"]'); const r = anchor?.getBoundingClientRect() || { left: 200, bottom: 200, top: 200 };
  m.classList.toggle('open'); Object.assign(m.style, { position: 'fixed', left: r.left + 'px', top: (r.top > innerHeight / 2 ? r.top - m.offsetHeight - 4 : r.bottom + 4) + 'px' });
}

export function init() {
  window.addEventListener('doc-saved', (e) => addVersion(e.detail?.bytes));
  window.addEventListener('doc-opened', () => renderBadge());
  // κουμπιά: Αρχείο→Πληροφορίες έχει δικό του κουμπί· εδώ στην Αναθεώρηση
  const panel = document.querySelector('[data-panel="review"]');
  panel?.insertAdjacentHTML('beforeend', '<div class="group"><div class="row"><button class="btn big" data-cmd="versionsPane"><i data-lucide="history"></i><span>Ιστορικό εκδόσεων</span></button><button class="btn big" data-cmd="sensitivityMenu"><i data-lucide="shield-check"></i><span>Ευαισθησία</span></button></div><label>Εκδόσεις</label></div>');
  icons();
  Object.assign(commands, { versionsPane, sensitivityMenu, setSensitivity: applySensitivity });
}
