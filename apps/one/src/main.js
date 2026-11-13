// ONE — σημειώσεις χωρίς σύνδεση: εκκίνηση, αποθήκευση, συντομεύσεις και σύνδεση των τμημάτων της διεπαφής.
import './style.css';
import { S, $, $$, on, emit, commands, toast } from './ui/state.js';
import { icons } from './ui/icons.js';
import { newBlock, newPage, newSection, SECTION_COLORS, TAGS, pageTitle } from './core/model.js';
import * as store from './core/store.js';
import { initPage, renderPage, touch, pageUndo, pageRedo, undoInfo, activeBody, setTool, sizeCanvas, clearUndo, structIsNewer } from './ui/page.js';
import { initNav, renderNav, renderPages, openBook, openPage, addPage, addSection, lastLocation, searchAll, closeSearch, showTrash, selectedPages, setLevel, deletePages } from './ui/nav.js';
import { initRibbonInputs, toggleTag } from './ui/actions.js';
import { initExtras } from './ui/extras.js';
import { showRibbonMenu, closeMenus } from './ui/menus.js';
import { dialog, confirmBox } from './ui/dialogs.js';
import { openBackstage, closeBackstage, backstageOpen } from './ui/backstage.js';
import { scheduleUpdates } from './ui/updates.js';
import { initRibbonFit } from '../../../shared/js/ribbonfit.js';

/* ---------- αυτόματη αποθήκευση ---------- */
const timers = new Map(); const pending = new Set();
function setSaveState(t) { $('#saveState').textContent = t; }
function touchBook(entry = S.book) {
  if (!entry) return; pending.add(entry); setSaveState('• Αποθήκευση…');
  clearTimeout(timers.get(entry)); timers.set(entry, setTimeout(() => saveEntry(entry), 700));
}
async function saveEntry(entry) {
  timers.delete(entry);
  try { await store.save(entry); pending.delete(entry); if (!pending.size) setSaveState('• Αποθηκεύτηκε'); }
  catch (e) { console.warn(e); setSaveState('• Σφάλμα αποθήκευσης'); toast(`Δεν ήταν δυνατή η αποθήκευση του «${entry.nb.name}»: ${e}`, 6000); }
}
async function flush() { for (const [entry, t] of [...timers]) { clearTimeout(t); await saveEntry(entry); } }

/* ---------- τίτλος, αναίρεση ---------- */
function refreshTitle() {
  const t = S.book ? `${S.page ? pageTitle(S.page) + ' — ' : ''}${S.book.nb.name}` : 'ONE';
  $('#docName').textContent = t; document.title = `${t} — ONE`;
  if (window.__TAURI_INTERNALS__) import('@tauri-apps/api/window').then((m) => m.getCurrentWindow().setTitle(`${t} — ONE`)).catch(() => {});
}
on('title', refreshTitle); on('pageTitle', refreshTitle);
function refreshUndo() {
  const u = undoInfo();
  $$('[data-cmd="undo"]').forEach((b) => { b.title = u.undo ? `Αναίρεση: ${u.undo} (Ctrl+Z)` : 'Αναίρεση (Ctrl+Z)'; });
  $$('[data-cmd="redo"]').forEach((b) => { b.title = u.redo ? `Επανάληψη: ${u.redo} (Ctrl+Y)` : 'Επανάληψη (Ctrl+Y)'; });
}
on('undo', refreshUndo);
commands.undo = () => { if (activeBody() && !structIsNewer() && document.queryCommandEnabled('undo')) { document.execCommand('undo'); return; } pageUndo(); };
commands.redo = () => { if (activeBody() && document.queryCommandEnabled('redo')) { document.execCommand('redo'); return; } pageRedo(); };
on('page', () => { renderPage(); refreshTitle(); refreshUndo(); if (!S.page) $('#page').hidden = true; });
on('pagesSel', renderPages);

/* ---------- σημειωματάρια ---------- */
function welcome(nb) {
  const sec = nb.sections[0]; const p = sec.pages[0]; p.title = 'Καλώς ήρθατε στο ONE';
  p.blocks = [newBlock(40, 12, `<p>Το ONE κρατά τις σημειώσεις σας σε <b>σημειωματάρια</b>, <b>ενότητες</b> και <b>σελίδες</b>, όπως ένα πραγματικό τετράδιο. Όλα αποθηκεύονται αυτόματα.</p>
<h3>Δοκιμάστε</h3><p class="tag-todo">Κάντε κλικ οπουδήποτε στη σελίδα και γράψτε· δημιουργείται νέο πλαίσιο σημειώσεων</p><p class="tag-todo">Σύρετε ένα πλαίσιο από τη γραμμή στο επάνω μέρος του για να το μετακινήσετε</p><p class="tag-todo">Πατήστε Ctrl+1 για εκκρεμότητα, Ctrl+2 για «Σημαντικό», Ctrl+3 για ερώτηση</p><p class="tag-todo">Από την καρτέλα «Σχεδίαση» γράψτε ή σχεδιάστε με πένα και μαρκαδόρο</p><p class="tag-todo">Πατήστε Ctrl+E για αναζήτηση σε όλα τα σημειωματάρια</p>
<p class="tag-important">Οι διαγραμμένες σελίδες μένουν 60 ημέρες στον Κάδο σημειωματαρίου (καρτέλα «Ιστορικό»).</p>`, 620)];
  sec.pages.push({ ...newPage('Ιδέες'), blocks: [newBlock(40, 12, '<p class="tag-idea">Γράψτε εδώ τις ιδέες σας…</p>', 480)] });
  nb.sections.push(newSection('Εργασίες', SECTION_COLORS[2]));
}
Object.assign(commands, {
  newNotebook: async (name, color) => {
    if (!name) { openBackstage('new'); return; }
    const e = await store.create(name, color); S.books.push(e); openBook(e); renderNav(); toast(`Δημιουργήθηκε το σημειωματάριο «${name}».`);
  },
  openNotebook: async () => {
    try { const e = await store.openFile(); if (!e) return; const have = S.books.find((x) => x.nb.id === e.nb.id || (e.path && x.path === e.path)); if (have) { openBook(have); return; } S.books.push(e); openBook(e); }
    catch (err) { toast(`Το αρχείο δεν άνοιξε: ${err.message || err}`, 5000); }
  },
  closeNotebook: async () => {
    const e = S.book; if (!e) return;
    if (!(await confirmBox(`Να κλείσει το σημειωματάριο «${e.nb.name}»;${store.isDesktop ? ' Το αρχείο μένει στον υπολογιστή και μπορείτε να το ανοίξετε ξανά.' : ' Στον browser αυτό το διαγράφει.'}`, 'Κλείσιμο', 'Κλείσιμο σημειωματαρίου'))) return;
    await flush(); await store.close(e); S.books = S.books.filter((x) => x !== e); openBook(S.books[0] || null);
  },
  switchBook: (e) => { if (e && e !== S.book) openBook(e); },
  newSection: () => addSection(), newPage: () => addPage(), newSubpage: () => addPage({ sub: true }),
  showTrash: () => showTrash(),
  searchAll: () => { closeBackstage(); $('#nav').classList.remove('hidden'); document.body.classList.remove('full-page'); $('#navSearch').hidden = false; const i = $('#searchInput'); i.focus(); i.select(); if (i.value) searchAll(i.value); },
  closeSearch: () => { $('#navSearch').hidden = true; closeSearch(); },
  toggleNav: () => { $('#nav').classList.toggle('hidden'); setTimeout(sizeCanvas, 0); },
  fullPage: () => { document.body.classList.toggle('full-page'); setTimeout(sizeCanvas, 0); },
  applySpell: () => { const on = localStorage.getItem('one.spell') !== '0'; $$('.note-body, #pageTitle').forEach((el) => { el.spellcheck = on; }); },
});
let searchT = 0;
$('#searchInput').addEventListener('input', (e) => { clearTimeout(searchT); searchT = setTimeout(() => searchAll(e.target.value), 150); });
$('#searchInput').addEventListener('keydown', (e) => { if (e.key === 'Escape') { e.preventDefault(); commands.closeSearch(); } if (e.key === 'Enter') { e.preventDefault(); $('#pages .item')?.dispatchEvent(new MouseEvent('mousedown', { bubbles: true })); } });

/* ---------- καρτέλες, κορδέλα ---------- */
commands.selectTab = (name) => {
  if (name === 'file') { openBackstage('info'); return; }
  $$('.tab').forEach((t) => t.classList.toggle('active', t.dataset.tab === name));
  $$('.panel').forEach((p) => { p.hidden = p.dataset.panel !== name; });
  document.body.classList.remove('ribbon-collapsed');
  if (name !== 'draw' && S.tool !== 'type') setTool('type');
};
$('#tabs').addEventListener('click', (e) => { const t = e.target.closest('.tab'); if (t) commands.selectTab(t.dataset.tab); });
document.addEventListener('mousedown', (e) => { const b = e.target.closest('.ribbon button, .quick button, .ribbon .gal-item, .findbar button'); if (b) e.preventDefault(); });
document.addEventListener('click', (e) => {
  const m = e.target.closest('[data-menu]'); if (m) { e.preventDefault(); showRibbonMenu(m.dataset.menu, m); return; }
  const c = e.target.closest('[data-cmd]'); if (c && !c.disabled) { e.preventDefault(); commands[c.dataset.cmd]?.(); }
});
commands.toggleRibbon = () => { document.body.classList.toggle('ribbon-collapsed'); };
function applyDark(dark) { document.documentElement.classList.toggle('dark', dark); localStorage.setItem('one.theme', dark ? 'dark' : 'light'); const b = $('.top-right [data-cmd="toggleTheme"]'); b.innerHTML = `<i data-lucide="${dark ? 'sun' : 'moon'}"></i>`; icons(b); }
commands.toggleTheme = () => applyDark(!document.documentElement.classList.contains('dark'));

/* ---------- πληκτρολόγιο ---------- */
document.addEventListener('keydown', (e) => {
  if (backstageOpen() || document.querySelector('dialog[open]')) return;
  const k = e.key; const K = k.toLowerCase(); const ctrl = e.ctrlKey || e.metaKey; const inBody = !!activeBody();
  const inField = e.target.closest?.('input, textarea, select');
  if (ctrl && e.altKey && e.shiftKey && K === 'n') { e.preventDefault(); addPage({ sub: true }); return; }
  if (ctrl && e.altKey && (k === ']' || k === '[')) { e.preventDefault(); setLevel(selectedPages(), k === ']' ? 1 : 0); return; }
  if (ctrl && e.altKey && K === 'l') { e.preventDefault(); commands.lockAll(); return; }
  if (ctrl && e.altKey && ['1', '2', '3'].includes(k)) { e.preventDefault(); commands.setStyle('h' + k); return; }
  if (ctrl && !e.altKey) {
    if (K === 'n' && e.shiftKey) { e.preventDefault(); if (inBody) commands.clearFormat(), commands.setStyle('p'); return; }
    if (K === 'n') { e.preventDefault(); addPage(); return; }
    if (K === 't') { e.preventDefault(); addSection(); return; }
    if (K === 'e' && !inBody) { e.preventDefault(); commands.searchAll(); return; }
    if (K === 'e' && inBody && !e.shiftKey) { e.preventDefault(); commands.alignCenter(); return; }
    if (K === 'f') { e.preventDefault(); commands.findInPage(); return; }
    if (K === 'k' && inBody) { e.preventDefault(); commands.insertLink(); return; }
    if (k === 'F1') { e.preventDefault(); commands.toggleRibbon(); return; }
    if (K === 'g' && e.shiftKey) { e.preventDefault(); commands.toggleNav(); return; }
    if (inBody) {
      const tag = TAGS.find((t) => t.key === k); if (tag) { e.preventDefault(); toggleTag(tag.id); return; }
      if (k === '0') { e.preventDefault(); toggleTag(null); return; }
      if (k === '.') { e.preventDefault(); commands.bullets(); return; } if (k === '/') { e.preventDefault(); commands.numbering(); return; }
      if (k === '-' ) { e.preventDefault(); commands.strike(); return; }
      if (k === '=' || k === '+') { e.preventDefault(); if (e.shiftKey) commands.superscript(); else commands.subscript(); return; }
      if (K === 'l') { e.preventDefault(); commands.alignLeft(); return; } if (K === 'r') { e.preventDefault(); commands.alignRight(); return; }
      if (K === 'h' && e.altKey) { e.preventDefault(); commands.highlightLast(); return; }
    }
    if (!inBody && !inField && (K === 'z' || K === 'y')) { e.preventDefault(); if (K === 'z') pageUndo(); else pageRedo(); return; }
    if (!inBody && !inField && (k === '+' || k === '=')) { e.preventDefault(); commands.zoomIn(); return; }
    if (!inBody && !inField && k === '-') { e.preventDefault(); commands.zoomOut(); return; }
  }
  if (e.altKey && e.shiftKey && inBody) { if (K === 'd') { e.preventDefault(); commands.insertDate(); return; } if (K === 't') { e.preventDefault(); commands.insertTime(); return; } if (K === 'f') { e.preventDefault(); commands.insertDateTime(); return; } }
  if (k === 'F11') { e.preventDefault(); commands.fullPage(); return; }
  if (k === 'Escape' && S.tool !== 'type') { setTool('type'); return; }
  if (k === 'Escape' && S.painter) { S.painter = null; document.body.classList.remove('painting'); $$('[data-cmd="formatPainter"]').forEach((x) => x.classList.remove('on')); }
});

/* ---------- παράθυρο ---------- */
async function initWindow() {
  if (!window.__TAURI_INTERNALS__) { window.addEventListener('beforeunload', () => { flush(); }); return; }
  const [{ getCurrentWindow }, ev, core] = await Promise.all([import('@tauri-apps/api/window'), import('@tauri-apps/api/event'), import('@tauri-apps/api/core')]); const w = getCurrentWindow();
  $('#winCtl').hidden = false;
  $('#winCtl').addEventListener('click', (e) => { const a = e.target.closest('[data-win]')?.dataset.win; if (a === 'min') w.minimize(); else if (a === 'max') w.toggleMaximize(); else if (a === 'close') w.close(); });
  $('.titlebar').addEventListener('dblclick', (e) => { if (e.target.closest('button, input, label')) return; w.toggleMaximize(); });
  w.onCloseRequested(async (e) => { e.preventDefault(); await flush(); await w.destroy(); });
  const openPath = async (p) => { try { const en = await store.openFile(p); if (!en) return; const have = S.books.find((x) => x.path === en.path || x.nb.id === en.nb.id); if (have) openBook(have); else { S.books.push(en); openBook(en); } } catch (err) { toast(`Το αρχείο δεν άνοιξε: ${err.message || err}`, 5000); } };
  ev.listen('open-file', (e) => openPath(e.payload));
  try { const p = await core.invoke('startup_file'); if (p) openPath(p); } catch (err) { console.warn(err); }
}

/* ---------- εκκίνηση ---------- */
async function boot() {
  applyDark(localStorage.getItem('one.theme') === 'dark');
  initPage({ onTouch: () => touchBook() });
  initNav({ onBookChange: (e) => touchBook(e) });
  initExtras({ onBookChange: (e) => touchBook(e) });
  initRibbonInputs(); icons(document.body);
  initRibbonFit({ ribbon: '#ribbon', activePanel: () => [...document.querySelectorAll('#ribbon .panel')].find((p) => !p.hidden) });
  try { S.books = await store.loadAll(); } catch (e) { console.warn(e); S.books = []; toast('Δεν ήταν δυνατή η ανάγνωση των σημειωματαρίων.', 5000); }
  if (!S.books.length) { const e = await store.create('Το σημειωματάριό μου'); welcome(e.nb); await store.save(e); S.books.push(e); }
  const last = lastLocation(); openBook(S.books.find((e) => e.nb.id === last?.book) || S.books[0], last);
  setSaveState(''); commands.applySpell(); setTool('type');
  initWindow(); scheduleUpdates();
  if (import.meta.env.DEV || import.meta.env.VITE_SELFTEST) window.__one = { S, commands, store, openPage, openBook, flush, deletePages, touch, clearUndo, dialog };
}
boot();
export { closeMenus, emit };
