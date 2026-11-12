// Αρχείο (Backstage): Αρχική με αναζήτηση, Νέο με κατηγορίες προτύπων, Άνοιγμα με πρόσφατα/καρφιτσωμένα/φακέλους/θέσεις,
// άνοιγμα μόνο για ανάγνωση, ως αντίγραφο, με επιδιόρθωση, μετονομασία από τη γραμμή τίτλου, σχόλια και «Τι νέο υπάρχει».
import { $, $$, commands, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { dialog, setDirty, setDocName, toast } from '../app/ui.js';
import { icons } from '../core/icons.js';
import { CATEGORIES, TEMPLATES, personalTemplates, removePersonalTemplate, savePersonalTemplate } from './templates.js';
import { applyPage } from './page.js';
import { confirmDiscard, loadFile, closeBackstage, setDocContent } from './file.js';
import { CHANGELOG } from '../core/changelog.js';
import * as P from '../core/platform.js';

const dirName = (p) => (p || '').replace(/[\\/][^\\/]+$/, '');
const recentMax = () => Math.max(0, +store.get('recentN', 12) || 0);

/* ---------------- Πρόσφατα & καρφιτσωμένα ---------------- */
export const getRecent = () => store.get('recent', []);
export function addRecent(f) {
  if (!f.path) return;
  const old = getRecent(); const prev = old.find((r) => r.path === f.path);
  const list = old.filter((r) => r.path !== f.path);
  list.unshift({ name: f.name, path: f.path, at: Date.now(), pinned: !!prev?.pinned });
  // τα καρφιτσωμένα δεν φεύγουν από τη λίστα
  const pinned = list.filter((r) => r.pinned); const rest = list.filter((r) => !r.pinned).slice(0, recentMax());
  store.set('recent', [...list.filter((r) => pinned.includes(r) || rest.includes(r))]);
}
function togglePin(path) { store.set('recent', getRecent().map((r) => (r.path === path ? { ...r, pinned: !r.pinned } : r))); }
function removeRecent(path) { store.set('recent', getRecent().filter((r) => r.path !== path)); }

async function openPath(path, mode = '') {
  if (!(await confirmDiscard())) return;
  try { await openWithMode(await P.readPath(path), mode); }
  catch { toast('Το αρχείο δεν βρέθηκε. Ίσως μετακινήθηκε ή διαγράφηκε.', null, true); removeRecent(path); renderLists(); }
}

/** Λίστα αρχείων (Αρχική / Άνοιγμα). */
function fileList(ul, list, { empty = 'Δεν υπάρχουν πρόσφατα αρχεία.' } = {}) {
  ul.innerHTML = list.length ? '' : `<li class="empty">${P.isDesktop ? empty : 'Τα πρόσφατα αρχεία εμφανίζονται στην εφαρμογή Windows.'}</li>`;
  const pinned = list.filter((r) => r.pinned);
  const groups = pinned.length ? [['Καρφιτσωμένα', pinned], ['Πρόσφατα', list.filter((r) => !r.pinned)]] : [['', list]];
  for (const [title, items] of groups) {
    if (title && items.length) ul.insertAdjacentHTML('beforeend', `<li class="group-h">${title}</li>`);
    for (const r of items) {
      const li = document.createElement('li');
      li.innerHTML = `<i data-lucide="file-text"></i><span></span><small></small><button class="pin ${r.pinned ? 'on' : ''}" title="${r.pinned ? 'Ξεκαρφίτσωμα από τη λίστα' : 'Καρφίτσωμα στη λίστα'}"><i data-lucide="${r.pinned ? 'pin-off' : 'pin'}"></i></button>`;
      li.querySelector('span').textContent = r.name;
      li.querySelector('small').textContent = dirName(r.path);
      li.onclick = (e) => { if (e.target.closest('.pin')) { togglePin(r.path); renderLists(); return; } openPath(r.path); };
      li.oncontextmenu = (e) => { e.preventDefault(); recentMenu(e, r); };
      ul.appendChild(li);
    }
  }
  icons();
}
function recentMenu(e, r) {
  const m = $('#ctxMenu'); if (!m) return;
  const it = (k, label, icon) => `<button class="cx-item" data-rc="${k}"><i data-lucide="${icon}"></i><span>${label}</span></button>`;
  m.innerHTML = it('open', 'Άνοιγμα', 'folder-open') + it('ro', 'Άνοιγμα μόνο για ανάγνωση', 'lock') + it('copy', 'Άνοιγμα ως αντίγραφο', 'copy') + '<div class="cx-sep"></div>'
    + it('pin', r.pinned ? 'Ξεκαρφίτσωμα από τη λίστα' : 'Καρφίτσωμα στη λίστα', r.pinned ? 'pin-off' : 'pin') + it('path', 'Αντιγραφή διαδρομής', 'clipboard-copy')
    + (P.isDesktop ? it('reveal', 'Άνοιγμα θέσης αρχείου', 'folder') : '') + it('remove', 'Κατάργηση από τη λίστα', 'x');
  m.hidden = false; icons();
  m.style.left = Math.min(e.clientX, innerWidth - m.offsetWidth - 6) + 'px'; m.style.top = Math.min(e.clientY, innerHeight - m.offsetHeight - 6) + 'px';
  m.onclick = async (ev) => {
    const b = ev.target.closest('[data-rc]'); if (!b) return; m.hidden = true; m.onclick = null;
    const k = b.dataset.rc;
    if (k === 'open') openPath(r.path); else if (k === 'ro') openPath(r.path, 'readonly'); else if (k === 'copy') openPath(r.path, 'copy');
    else if (k === 'pin') { togglePin(r.path); renderLists(); }
    else if (k === 'path') { await navigator.clipboard?.writeText(r.path); toast('Η διαδρομή αντιγράφηκε.'); }
    else if (k === 'reveal') { const { revealItemInDir } = await import('@tauri-apps/plugin-opener'); revealItemInDir(r.path); }
    else if (k === 'remove') { removeRecent(r.path); renderLists(); }
  };
}

/* ---------------- Αρχική: αναζήτηση ---------------- */
export function renderRecent() {
  const q = ($('#bsSearch')?.value || '').trim().toLowerCase();
  let list = getRecent();
  if (q) list = list.filter((r) => (r.name + ' ' + r.path).toLowerCase().includes(q));
  fileList($('#recentList'), list, { empty: q ? 'Δεν βρέθηκαν αρχεία.' : 'Δεν υπάρχουν πρόσφατα αρχεία.' });
  $$('[data-bs-page="home"] .bs-card[data-tpl]').forEach((c) => { c.hidden = q && !c.textContent.toLowerCase().includes(q); });
}

/* ---------------- Νέο: πρότυπα με κατηγορίες ---------------- */
let tplCat = 'all';
const thumb = (html) => `<div class="thumb tpl-mini"><div class="tpl-page ProseMirror">${html}</div></div>`;
function renderTemplates() {
  const q = ($('#tplSearch').value || '').trim().toLowerCase();
  $('#tplCats').innerHTML = [['all', 'Όλα'], ...Object.entries(CATEGORIES), ['mine', 'Προσωπικά πρότυπα']].map(([k, n]) => `<button data-tcat="${k}" class="${k === tplCat ? 'on' : ''}">${n}</button>`).join('');
  let cards = [];
  if (tplCat !== 'mine') {
    if (!q && tplCat === 'all') cards.push(`<button class="bs-card" data-cmd="new"><div class="thumb blank"></div><b>Κενό έγγραφο</b></button>`);
    for (const [k, t] of Object.entries(TEMPLATES)) {
      if (tplCat !== 'all' && t.cat !== tplCat) continue;
      if (q && !(t.name + ' ' + CATEGORIES[t.cat]).toLowerCase().includes(q)) continue;
      cards.push(`<button class="bs-card" data-tpl="${k}">${thumb(t.html())}<b>${t.name}</b><small>${CATEGORIES[t.cat]}</small></button>`);
    }
  }
  if (tplCat === 'mine' || tplCat === 'all') {
    for (const t of personalTemplates()) {
      if (q && !t.name.toLowerCase().includes(q)) continue;
      cards.push(`<div class="bs-card personal"><button class="bs-card-in" data-tpl="p:${escHtml(t.name)}">${thumb(t.html)}<b>${escHtml(t.name)}</b><small>Προσωπικό πρότυπο</small></button><button class="tpl-del" data-tpl-del="${escHtml(t.name)}" title="Διαγραφή προτύπου"><i data-lucide="trash-2"></i></button></div>`);
    }
    if (tplCat === 'mine') cards.push(`<button class="bs-card" data-cmd="importTemplate"><div class="thumb open"><i data-lucide="file-up"></i></div><b>Εισαγωγή προτύπου…</b><small>Από αρχείο .dotx / .docx</small></button>`);
  }
  $('#tplGrid').innerHTML = cards.join('') || '<p class="muted">Δεν βρέθηκαν πρότυπα. Τα προσωπικά πρότυπα τα φτιάχνεις από Αρχείο → Αποθήκευση ως → «Ως προσωπικό πρότυπο».</p>';
  icons();
}

/* ---------------- Άνοιγμα: θέσεις, έγγραφα, φάκελοι ---------------- */
let openTab = 'docs';
let cloud = [];
const places = () => store.get('places', []);
function renderOpen() {
  const q = ($('#openSearch').value || '').trim().toLowerCase();
  const pl = [
    { icon: 'clock', name: 'Πρόσφατα', act: 'recent' },
    ...cloud.map(([name, path]) => ({ icon: /OneDrive|Dropbox|Google|iCloud/.test(name) ? 'cloud' : 'folder', name, path })),
    ...places().map((p) => ({ icon: 'cloud', name: p.name, path: p.path, custom: true })),
    { icon: 'monitor', name: 'Αυτός ο υπολογιστής', act: 'browse' },
    { icon: 'circle-plus', name: 'Προσθήκη θέσης', act: 'addPlace' },
    { icon: 'folder-search', name: 'Αναζήτηση', act: 'browse' },
  ];
  $('#openPlaces').innerHTML = pl.map((p, i) => `<button class="place ${p.act === 'recent' ? 'on' : ''}" data-place="${i}" title="${escHtml(p.path || '')}"><i data-lucide="${p.icon}"></i><span>${escHtml(p.name)}</span>${p.custom ? `<i class="place-x" data-place-rm="${escHtml(p.path)}" data-lucide="x"></i>` : ''}</button>`).join('')
    + `<div class="open-modes"><b>Άνοιγμα με…</b><button class="pill sm" data-cmd="openReadOnly"><i data-lucide="lock"></i> Μόνο για ανάγνωση</button><button class="pill sm" data-cmd="openAsCopy"><i data-lucide="copy"></i> Ως αντίγραφο</button><button class="pill sm" data-cmd="openRepair"><i data-lucide="wrench"></i> Άνοιγμα και επιδιόρθωση</button></div>`;
  $('#openPlaces').onclick = async (e) => {
    const rm = e.target.closest('[data-place-rm]'); if (rm) { e.stopPropagation(); store.set('places', places().filter((p) => p.path !== rm.dataset.placeRm)); renderOpen(); return; }
    const b = e.target.closest('[data-place]'); if (!b) return; const p = pl[+b.dataset.place];
    if (p.act === 'addPlace') return addPlace();
    if (p.act === 'recent') { openTab = 'docs'; return renderOpen(); }
    browse(p.path);
  };
  $$('[data-open-tab]').forEach((b) => b.classList.toggle('on', b.dataset.openTab === openTab));
  const recent = getRecent().filter((r) => !q || (r.name + r.path).toLowerCase().includes(q));
  if (openTab === 'docs') fileList($('#openList'), recent);
  else {
    const folders = [...new Set(recent.map((r) => dirName(r.path)))];
    const ul = $('#openList');
    ul.innerHTML = folders.length ? folders.map((f) => `<li data-folder="${escHtml(f)}"><i data-lucide="folder"></i><span>${escHtml(f.split(/[\\/]/).pop() || f)}</span><small>${escHtml(f)}</small></li>`).join('') : '<li class="empty">Δεν υπάρχουν πρόσφατοι φάκελοι.</li>';
    ul.querySelectorAll('[data-folder]').forEach((li) => { li.onclick = () => browse(li.dataset.folder); });
    icons();
  }
}
async function browse(folder, mode = '') {
  if (!(await confirmDiscard())) return;
  const f = await P.openFile(folder);
  if (f) openWithMode(f, mode);
}
async function addPlace() {
  if (!P.isDesktop) return toast('Οι θέσεις προστίθενται στην εφαρμογή Windows.');
  const r = await dialog('Προσθήκη θέσης', `<p class="muted small">Πρόσθεσε τον φάκελο συγχρονισμού μιας υπηρεσίας cloud (OneDrive, Google Drive, Dropbox, SharePoint, iCloud) ή οποιονδήποτε φάκελο δικτύου, για γρήγορο άνοιγμα και αποθήκευση.</p>
    <label>Όνομα θέσης</label><input type="text" id="plName" placeholder="π.χ. Google Drive εργασίας"><label>Φάκελος</label><div class="row"><input type="text" id="plPath" style="flex:1"><button type="button" class="pill sm" id="plPick">Αναζήτηση…</button></div>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Προσθήκη', value: 'ok', primary: true }], (d) => {
    d.querySelector('#plPick').addEventListener('click', async () => { const dir = await (await import('@tauri-apps/plugin-dialog')).open({ directory: true }); if (dir) { d.querySelector('#plPath').value = dir; if (!d.querySelector('#plName').value) d.querySelector('#plName').value = dir.split(/[\\/]/).pop(); } });
  });
  const path = $('#plPath')?.value.trim(); const name = $('#plName')?.value.trim() || path?.split(/[\\/]/).pop();
  if (r !== 'ok' || !path) return;
  store.set('places', [...places().filter((p) => p.path !== path), { name, path }]);
  renderOpen();
}

/* ---------------- Τρόποι ανοίγματος ---------------- */
async function openWithMode(f, mode) {
  if (mode === 'repair') return openRepair(f);
  await loadFile(f);
  state.readOnly = mode === 'readonly';
  if (mode === 'copy') { setDocName('Αντίγραφο του ' + f.name, null); setDirty(true); }
  if (state.readOnly) { setDocName(f.name, f.path); toast('Το έγγραφο άνοιξε <b>μόνο για ανάγνωση</b>. Μπορείς να το αλλάξεις, αλλά για να κρατήσεις τις αλλαγές αποθήκευσέ το με νέο όνομα.'); }
  updateTitleFlags();
}
export function updateTitleFlags() { const el = $('#docFlags'); if (el) el.textContent = state.readOnly ? ' [Μόνο για ανάγνωση]' : ''; }

/** «Άνοιγμα και επιδιόρθωση»: αν το αρχείο είναι κατεστραμμένο, ανακτά όσο κείμενο γίνεται. */
async function openRepair(f) {
  try { await loadFile({ ...f, strict: true }); toast('Το αρχείο άνοιξε κανονικά· δεν χρειάστηκε επιδιόρθωση.'); return; } catch { /* συνέχεια */ }
  const bytes = new Uint8Array(f.data);
  let xml = null;
  try {
    const JSZip = (await import('jszip')).default;
    const zip = await JSZip.loadAsync(bytes); xml = await zip.file('word/document.xml')?.async('string');
  } catch { /* το zip είναι κατεστραμμένο: αναζήτηση του word/document.xml στα bytes */ }
  if (!xml) xml = await rawExtract(bytes, 'word/document.xml');
  let html = '';
  if (xml) {
    const paras = xml.split(/<w:p[\s>]/).slice(1).map((p) => [...p.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)].map((m) => m[1]).join(''));
    html = paras.map((t) => `<p>${t.replace(/&(?!amp;|lt;|gt;|quot;|apos;|#)/g, '&amp;')}</p>`).join('');
  } else {
    // τελευταία λύση: αναγνώσιμο κείμενο από τα bytes
    const text = new TextDecoder('utf-8', { fatal: false }).decode(bytes).replace(/[^\p{L}\p{N}\p{P}\p{Zs}\n]+/gu, '\n');
    html = text.split(/\n+/).filter((l) => l.trim().length > 3).map((l) => `<p>${escHtml(l.trim())}</p>`).join('');
  }
  if (!html) return toast('Δεν ήταν δυνατή η ανάκτηση κειμένου από το αρχείο.', null, true);
  setDocContent(html); applyPage(); setDocName(f.name.replace(/\.[^.]+$/, '') + ' (επιδιορθωμένο).docx', null); setDirty(true); closeBackstage();
  dialog('Άνοιγμα και επιδιόρθωση', '<p>Το αρχείο ήταν κατεστραμμένο. Ανακτήθηκε το κείμενο που ήταν δυνατό· η μορφοποίηση μπορεί να έχει χαθεί.</p><p class="muted small">Αποθήκευσέ το με νέο όνομα για να μη χαθεί.</p>', [{ label: 'OK', value: 'ok', primary: true }]);
}
/** Βρίσκει ένα αρχείο μέσα σε κατεστραμμένο zip (local file header) και το αποσυμπιέζει. */
async function rawExtract(bytes, name) {
  const target = new TextEncoder().encode(name);
  for (let i = 0; i < bytes.length - 30; i++) {
    if (bytes[i] !== 0x50 || bytes[i + 1] !== 0x4b || bytes[i + 2] !== 3 || bytes[i + 3] !== 4) continue;
    const method = bytes[i + 8] | (bytes[i + 9] << 8); const csize = bytes[i + 18] | (bytes[i + 19] << 8) | (bytes[i + 20] << 16) | (bytes[i + 21] << 24);
    const nlen = bytes[i + 26] | (bytes[i + 27] << 8); const xlen = bytes[i + 28] | (bytes[i + 29] << 8);
    const nm = bytes.subarray(i + 30, i + 30 + nlen);
    if (nm.length !== target.length || !nm.every((b, k) => b === target[k])) continue;
    const start = i + 30 + nlen + xlen; let end = csize > 0 ? start + csize : bytes.length;
    const data = bytes.subarray(start, Math.min(end, bytes.length));
    if (method === 0) return new TextDecoder().decode(data);
    try {
      const ds = new DecompressionStream('deflate-raw'); const w = ds.writable.getWriter(); w.write(data).catch(() => {}); w.close().catch(() => {});
      const chunks = []; const rd = ds.readable.getReader();
      for (;;) { let r; try { r = await rd.read(); } catch { break; } if (r.done) break; chunks.push(r.value); }
      return new TextDecoder().decode(await new Blob(chunks).arrayBuffer());
    } catch { return null; }
  }
  return null;
}

/* ---------------- Μετονομασία / μετακίνηση από τη γραμμή τίτλου ---------------- */
async function renameFromTitle() {
  const r = await dialog('Όνομα και θέση αρχείου', `<label>Όνομα αρχείου</label><input type="text" id="rnName" value="${escHtml(state.name.replace(/\.[^.]+$/, ''))}">
    <label>Θέση</label><div class="row"><input type="text" id="rnDir" style="flex:1" value="${escHtml(state.path ? dirName(state.path) : '')}" ${P.isDesktop ? '' : 'disabled'} placeholder="${state.path ? '' : 'Δεν έχει αποθηκευτεί ακόμα'}"><button type="button" class="pill sm" id="rnPick" ${P.isDesktop ? '' : 'disabled'}>Μετακίνηση…</button></div>
    <p class="muted small">${state.path ? 'Η αλλαγή μετονομάζει ή μετακινεί το αρχείο στον δίσκο.' : 'Το έγγραφο θα αποθηκευτεί με αυτό το όνομα.'}</p>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => {
    d.querySelector('#rnPick')?.addEventListener('click', async () => { const dir = await (await import('@tauri-apps/plugin-dialog')).open({ directory: true, defaultPath: d.querySelector('#rnDir').value || undefined }); if (dir) d.querySelector('#rnDir').value = dir; });
  });
  if (r !== 'ok') return;
  const ext = (state.name.match(/\.[^.]+$/) || ['.docx'])[0];
  const name = ($('#rnName').value.trim() || 'Έγγραφο').replace(/[\\/:*?"<>|]/g, '_') + ext;
  if (!state.path || !P.isDesktop) { setDocName(name, state.path); setDirty(true); return; }
  const dir = $('#rnDir').value.trim() || dirName(state.path); const sep = state.path.includes('\\') ? '\\' : '/';
  const to = dir.replace(/[\\/]$/, '') + sep + name;
  if (to === state.path) return;
  try {
    const { invoke } = await import('@tauri-apps/api/core'); await invoke('rename_file', { from: state.path, to });
    const old = state.path; store.set('recent', getRecent().map((x) => (x.path === old ? { ...x, path: to, name } : x)));
    setDocName(name, to); toast('Το αρχείο μετονομάστηκε.');
  } catch (e) { toast(escHtml(String(e)), null, true); }
}

/* ---------------- Σχόλια (Feedback) ---------------- */
let fbKind = 'like';
async function sendFeedback() {
  const text = $('#fbText').value.trim(); if (!text) return toast('Γράψε πρώτα το σχόλιό σου.');
  const label = { like: 'Μου αρέσει', dislike: 'Δεν μου αρέσει', idea: 'Πρόταση' }[fbKind];
  const ver = await P.appVersion().catch(() => '');
  const body = text + ($('#fbSys').checked ? `\n\n---\nDOC ${ver} · ${navigator.userAgent}` : '');
  const url = `https://github.com/vasileiostripolidis/suite-releases/issues/new?title=${encodeURIComponent(`[DOC · ${label}] ${text.slice(0, 60)}`)}&body=${encodeURIComponent(body)}`;
  await P.openUrl(url);
  $('#fbText').value = ''; toast('Άνοιξε η σελίδα αποστολής στον browser. Ευχαριστούμε!');
}

/* ---------------- Τι νέο υπάρχει ---------------- */
export async function whatsNew(force = false) {
  const ver = await P.appVersion().catch(() => null);
  if (!ver || ver === 'web') { if (!force) return; }
  const seen = store.get('seenVersion', null);
  if (!force) { store.set('seenVersion', ver); if (!seen || seen === ver) return; }
  const items = CHANGELOG.filter((c) => force || !seen || cmpVer(c.v, seen) > 0).slice(0, force ? 4 : 10);
  if (!items.length) return;
  dialog('Τι νέο υπάρχει στο DOC', items.map((c) => `<h4 class="wn-v">Έκδοση ${c.v}</h4><ul class="wn">${c.items.map((x) => `<li>${x}</li>`).join('')}</ul>`).join(''), [{ label: 'Τέλεια!', value: 'ok', primary: true }]);
}
const cmpVer = (a, b) => { const x = a.split('.').map(Number); const y = String(b).split('.').map(Number); for (let i = 0; i < 3; i++) { if ((x[i] || 0) !== (y[i] || 0)) return (x[i] || 0) - (y[i] || 0); } return 0; };

export function renderLists() {
  if (!$('[data-bs-page="home"]').hidden) renderRecent();
  if (!$('[data-bs-page="open"]').hidden) renderOpen();
}
export function onBackstagePage(page) {
  if (page === 'new') renderTemplates();
  if (page === 'open') { renderOpen(); if (P.isDesktop && !cloud.length) import('@tauri-apps/api/core').then(({ invoke }) => invoke('cloud_folders')).then((c) => { cloud = c || []; renderOpen(); }).catch(() => {}); }
}

export function init() {
  $('#bsSearch').addEventListener('input', renderRecent);
  $('#tplSearch').addEventListener('input', renderTemplates);
  $('#tplCats').addEventListener('click', (e) => { const b = e.target.closest('[data-tcat]'); if (b) { tplCat = b.dataset.tcat; renderTemplates(); } });
  $('#tplGrid').addEventListener('click', (e) => { const d = e.target.closest('[data-tpl-del]'); if (d) { e.stopPropagation(); removePersonalTemplate(d.dataset.tplDel); renderTemplates(); } }, true);
  $('#openSearch').addEventListener('input', renderOpen);
  $$('[data-open-tab]').forEach((b) => b.addEventListener('click', () => { openTab = b.dataset.openTab; renderOpen(); }));
  $$('[data-fb]').forEach((b) => b.addEventListener('click', () => { fbKind = b.dataset.fb; $$('[data-fb]').forEach((x) => x.classList.toggle('on', x === b)); }));
  $('#docName').addEventListener('click', renameFromTitle);
  $('#docName').title = 'Μετονομασία ή μετακίνηση του αρχείου';
  Object.assign(commands, {
    openReadOnly: () => browse(undefined, 'readonly'),
    openAsCopy: () => browse(undefined, 'copy'),
    openRepair: () => browse(undefined, 'repair'),
    renameFile: renameFromTitle,
    sendFeedback,
    whatsNew: () => whatsNew(true),
    saveAsTemplate: async () => {
      const name = ($('#saName')?.value.trim() || state.name.replace(/\.[^.]+$/, '') || 'Πρότυπο');
      savePersonalTemplate(name, editor.getHTML(), { size: state.page.size, orientation: state.page.orientation, margins: state.page.margins, custom: state.page.custom, header: state.page.header, footer: state.page.footer, design: state.page.design });
      toast(`Το «${escHtml(name)}» αποθηκεύτηκε στα Προσωπικά πρότυπα (Αρχείο → Νέο).`);
    },
    importTemplate: async () => {
      const f = await P.openFile(); if (!f) return;
      try {
        const { docxToHtml } = await import('../io/docx-import.js'); const { html } = await docxToHtml(f.data);
        savePersonalTemplate(f.name.replace(/\.[^.]+$/, ''), html, null); renderTemplates(); toast('Το πρότυπο προστέθηκε.');
      } catch (e) { toast('Δεν ήταν δυνατή η εισαγωγή: ' + escHtml(e.message || e), null, true); }
    },
  });
}
