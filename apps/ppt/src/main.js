// PPT — εκκίνηση και σύνδεση όλων των τμημάτων της διεπαφής.
import './style.css';
import { S, $, $$, on, emit, commands, toast, slide, selected } from './ui/state.js';
import { icons } from './ui/icons.js';
import { newPresentation } from './core/model.js';
import { History } from './core/history.js';
import { initStage, renderStage, renderNow, fitZoom, setZoom, select } from './ui/stage.js';
import { startEdit, endEdit, isEditing, refreshEditor } from './ui/textedit.js';
import { initThumbs, renderThumbs, goTo } from './ui/thumbs.js';
import { showRibbonMenu, closeMenus } from './ui/menus.js';
import { initRibbonInputs, refreshRibbon, renderDesignGalleries, renderTransitions, dropImage } from './ui/actions.js';
import { startShow, isShowing } from './ui/show.js';
import { initAnims, renderAnimRibbon } from './ui/anims.js';
import { initComments } from './ui/comments.js';
import { dialog } from './ui/dialogs.js';
import { clearImages } from './ui/images.js';
import * as F from './ui/files.js';
import { openBackstage, closeBackstage, backstageOpen } from './ui/backstage.js';
import { scheduleUpdates } from './ui/updates.js';
import { isLine } from '../../../shared/draw/shapes.js';
import { initRibbonFit } from '../../../shared/js/ribbonfit.js';

/* ---------- παρουσίαση ---------- */
function load(pres, title = 'Παρουσίαση1') {
  if (S.editing) endEdit(false);
  S.pres = pres; S.hist = new History(pres, onChange); S.cur = 0; S.sel = []; S.dirty = false; clearImages();
  $('#docName').textContent = title; $('#fileNotes')?.remove();
  initRibbonInputs(); renderDesignGalleries();
  emit('pres'); emit('slide'); refreshTitle(); refreshUndo(); refreshStatus(); refreshNotes();
  if (S.view === 'normal') setTimeout(fitZoom, 0);
}
function onChange() {
  if (S.cur >= S.pres.slides.length) S.cur = S.pres.slides.length - 1;
  S.sel = S.sel.filter((id) => slide()?.shapes.some((s) => s.id === id));
  F.markDirty(); scheduleSave(); refreshUndo(); refreshStatus();
  emit('changed');
}
commands.newPresentation = (theme = 'office') => { S.file = null; S.lossy = null; load(newPresentation({ theme }), nextName()); };
let untitled = 1; const nextName = () => `Παρουσίαση${++untitled}`;
commands.endEdit = () => endEdit(true);
commands.refreshStage = () => renderStage();
commands.undo = () => { if (isEditing()) endEdit(true); const e = S.hist.undo(); if (!e) return; afterHistory(); };
commands.redo = () => { if (isEditing()) endEdit(true); const e = S.hist.redo(); if (!e) return; afterHistory(); };
function afterHistory() { clearImagesIfNeeded(); emit('pres'); renderNow(); refreshNotes(); renderDesignGalleries(); }
function clearImagesIfNeeded() { /* τα πολυμέσα δεν αλλάζουν με την αναίρεση */ }

/* ---------- τίτλος, αναίρεση, κατάσταση ---------- */
function refreshTitle() {
  const name = $('#docName').textContent; const t = `${name}${S.dirty && S.file ? ' •' : ''} — PPT`; document.title = t;
  if (window.__TAURI_INTERNALS__) import('@tauri-apps/api/window').then((m) => m.getCurrentWindow().setTitle(t)).catch(() => {});
  const st = $('#saveState'); st.textContent = !S.file ? '• Δεν έχει αποθηκευτεί σε αρχείο' : S.dirty ? '• Τροποποιήθηκε' : S.file.path ? '• Αποθηκεύτηκε' : '';
}
function refreshUndo() {
  const u = S.hist.undoStack.at(-1); const r = S.hist.redoStack.at(-1);
  $$('[data-cmd="undo"]').forEach((b) => { b.disabled = !u; b.title = u ? `Αναίρεση: ${u.label} (Ctrl+Z)` : 'Αναίρεση (Ctrl+Z)'; });
  $$('[data-cmd="redo"]').forEach((b) => { b.disabled = !r; b.title = r ? `Επανάληψη: ${r.label} (Ctrl+Y)` : 'Επανάληψη (Ctrl+Y)'; });
}
function refreshStatus() { $('#stSlide').textContent = `Διαφάνεια ${S.cur + 1} από ${S.pres.slides.length}`; $('#vbNormal').classList.toggle('on', S.view === 'normal'); $('#vbSorter').classList.toggle('on', S.view === 'sorter'); }
on('slide', () => { refreshStatus(); refreshNotes(); });
on('editing', () => {});

/* ---------- σημειώσεις ---------- */
function refreshNotes() { const n = $('#notes'); if (document.activeElement !== n) n.value = slide()?.notes || ''; }
$('#notes').addEventListener('input', (e) => { const sl = slide(); const v = e.target.value; S.hist.change('Σημειώσεις', () => { sl.notes = v; }, { key: 'notes:' + sl.id }); });
$('#notes').addEventListener('focus', () => { if (isEditing()) endEdit(true); select([]); });
{ // αλλαγή ύψους των σημειώσεων
  const sp = $('#notesSplit'); let y0 = 0; let h0 = 0;
  sp.addEventListener('pointerdown', (e) => { y0 = e.clientY; h0 = $('#notesPane').offsetHeight; sp.setPointerCapture(e.pointerId); });
  sp.addEventListener('pointermove', (e) => { if (!sp.hasPointerCapture(e.pointerId)) return; $('#notesPane').style.height = Math.max(40, Math.min(innerHeight * 0.5, h0 - (e.clientY - y0))) + 'px'; if (S.fit) fitZoom(); });
}

/* ---------- αυτόματη αποθήκευση για ανάκτηση (IndexedDB) ---------- */
const DB = 'ppt-recovery';
const idb = () => new Promise((res, rej) => { const r = indexedDB.open(DB, 1); r.onupgradeneeded = () => r.result.createObjectStore('pres'); r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); });
async function saveNow() { try { const db = await idb(); const val = JSON.stringify({ pres: S.pres, title: $('#docName').textContent, file: S.file || null, dirty: !!S.dirty, savedAt: Date.now() }); await new Promise((res) => { const tx = db.transaction('pres', 'readwrite'); tx.objectStore('pres').put(val, 'current'); tx.oncomplete = res; tx.onerror = res; }); } catch (e) { console.warn(e); } }
async function loadSaved() { try { const db = await idb(); return await new Promise((res) => { const q = db.transaction('pres').objectStore('pres').get('current'); q.onsuccess = () => res(q.result ? JSON.parse(q.result) : null); q.onerror = () => res(null); }); } catch { return null; } }
let saveT = 0; function scheduleSave() { clearTimeout(saveT); saveT = setTimeout(saveNow, 1500); }

/* ---------- καρτέλες, κορδέλα ---------- */
commands.selectTab = (name) => {
  if (name === 'file') { openBackstage('home'); return; }
  $$('.tab').forEach((t) => t.classList.toggle('active', t.dataset.tab === name));
  $$('.panel').forEach((p) => { p.hidden = p.dataset.panel !== name; });
  if (document.body.classList.contains('ribbon-collapsed')) document.body.classList.remove('ribbon-collapsed');
  if (name === 'design') renderDesignGalleries(); if (name === 'transitions') renderTransitions(); if (name === 'animations') renderAnimRibbon();
  renderNow();
};
$('#tabs').addEventListener('click', (e) => { const t = e.target.closest('.tab'); if (t) commands.selectTab(t.dataset.tab); });
document.addEventListener('mousedown', (e) => {
  // κουμπιά της κορδέλας: χωρίς απώλεια της επιλογής κειμένου
  const b = e.target.closest('.ribbon button, .quick button, .ribbon .gal-item, .statusbar button'); if (b) e.preventDefault();
});
document.addEventListener('click', (e) => {
  const m = e.target.closest('[data-menu]'); if (m) { e.preventDefault(); showRibbonMenu(m.dataset.menu, m); return; }
  const c = e.target.closest('[data-cmd]'); if (c && !c.disabled) { e.preventDefault(); commands[c.dataset.cmd]?.(); }
});
commands.toggleRibbon = () => { document.body.classList.toggle('ribbon-collapsed'); if (S.fit) setTimeout(fitZoom, 0); };
function applyDark(dark) { document.documentElement.classList.toggle('dark', dark); localStorage.setItem('ppt.theme', dark ? 'dark' : 'light'); const b = $('[data-cmd="toggleTheme"]'); b.innerHTML = `<i data-lucide="${dark ? 'sun' : 'moon'}"></i>`; icons(b); }
commands.toggleTheme = () => applyDark(!document.documentElement.classList.contains('dark'));
commands.save = () => F.save(); commands.saveAs = () => F.saveAs(); commands.open = () => F.openDialog(); commands.print = () => F.printSlides('all');

/* ---------- προβολές ---------- */
function setView(v) {
  if (isEditing()) endEdit(true);
  S.view = v; document.body.classList.toggle('view-sorter', v === 'sorter'); $('#sorter').hidden = v !== 'sorter';
  renderThumbs(true); refreshStatus(); if (v === 'normal') setTimeout(fitZoom, 0);
}
commands.viewNormal = () => setView('normal'); commands.viewSorter = () => setView('sorter');
commands.viewReading = () => startShow(S.cur, { windowed: true });
document.addEventListener('ppt-show-ended', async (e) => {
  goTo(S.cur); if (S.fit) setTimeout(fitZoom, 50);
  const times = e.detail?.times; if (!times || !Object.keys(times).length) return;
  // πρόβα χρονισμών: ερώτηση για διατήρηση των νέων χρονισμών (όπως στο PowerPoint)
  const total = Math.round(Object.values(times).reduce((a, b) => a + b, 0) / 1000); const f = (n) => String(n).padStart(2, '0');
  const ok = await dialog({ title: 'Πρόβα χρονισμών', body: `<p>Ο συνολικός χρόνος της προβολής ήταν <b>${Math.floor(total / 3600)}:${f(Math.floor(total / 60) % 60)}:${f(total % 60)}</b>.</p><p>Θέλετε να κρατηθούν οι νέοι χρονισμοί ώστε οι διαφάνειες να προχωρούν μόνες τους;</p>`, ok: 'Ναι', cancel: 'Όχι' });
  if (!ok) return;
  S.hist.change('Πρόβα χρονισμών', () => { for (const [i, ms] of Object.entries(times)) { const sl = S.pres.slides[+i]; if (!sl) continue; sl.transition = { ...(sl.transition || { type: 'none' }), advAfter: Math.max(1, Math.round(ms / 1000)) }; } });
  const u = document.getElementById('useTimings'); if (u) u.checked = true; renderThumbs?.(true);
});
commands.rehearse = () => startShow(0, { rehearse: true });

/* ---------- πληκτρολόγιο ---------- */
function nudge(dx, dy) { const sel = selected(); if (!sel.length) return; S.hist.change('Μετακίνηση', () => { for (const s of sel) { s.x += dx; s.y += dy; } }, { key: 'nudge' }); }
document.addEventListener('keydown', (e) => {
  if (isShowing() || backstageOpen() || document.querySelector('dialog[open]')) return;
  const tgt = e.target; const inField = tgt.closest?.('input, textarea, select, [contenteditable="true"]');
  const k = e.key; const ctrl = e.ctrlKey || e.metaKey;
  // καθολικές
  if (k === 'F5') { e.preventDefault(); if (e.altKey) commands.presenterView(); else if (e.shiftKey) commands.showFromCurrent(); else commands.showFromStart(); return; }
  if (ctrl && e.altKey && (k === 'm' || k === 'M')) { e.preventDefault(); commands.newComment(); return; }
  if (ctrl && !e.altKey) {
    const K = k.toLowerCase();
    if (K === 's') { e.preventDefault(); F.save(); return; } if (K === 'o') { e.preventDefault(); F.openDialog(); return; }
    if (K === 'n') { e.preventDefault(); F.confirmDiscard().then((ok) => ok && commands.newPresentation()); return; }
    if (K === 'p') { e.preventDefault(); openBackstage('print'); return; } if (K === 'm') { e.preventDefault(); commands.newSlide(); return; }
    if (K === 'f' && !inField) { e.preventDefault(); commands.find(); return; } if (K === 'h' && !inField) { e.preventDefault(); commands.replace(); return; }
    if (k === 'F1') { e.preventDefault(); commands.toggleRibbon(); return; }
  }
  if (k === 'F12') { e.preventDefault(); F.saveAs(); return; }
  if (inField) return;
  if (tgt.closest?.('#thumbs, #sorter')) return; // χειρίζεται η λίστα διαφανειών
  if (ctrl && !e.altKey) {
    const K = k.toLowerCase();
    const map = { z: 'undo', y: 'redo', c: 'copy', x: 'cut', d: 'duplicate', a: 'selectAll', b: 'bold', i: 'italic', u: 'underline', e: 'alignCenter', l: 'alignLeft', r: 'alignRight', j: 'alignJustify', k: 'insertLink', ']': 'fontGrow', '[': 'fontShrink' };
    if (K === 'v') return; // το γεγονός paste το χειρίζεται το actions.js
    if (map[K]) { e.preventDefault(); if (K === 'd' && !S.sel.length) commands.duplicateSlide(); else commands[map[K]](); return; }
    if (k === ' ') { e.preventDefault(); commands.clearFormat(); return; }
  }
  if (k === 'Delete' || k === 'Backspace') { e.preventDefault(); if (S.sel.length) commands.deleteSelection(); return; }
  if (k === 'Escape') { if (S.insert) { S.insert = null; $('#stage').classList.remove('inserting'); return; } if (S.painter) { S.painter = null; $$('[data-cmd="formatPainter"]').forEach((b) => b.classList.remove('on')); return; } select([]); return; }
  if (k.startsWith('Arrow')) {
    if (S.sel.length) { e.preventDefault(); const d = ctrl ? 1 : 6; nudge(k === 'ArrowLeft' ? -d : k === 'ArrowRight' ? d : 0, k === 'ArrowUp' ? -d : k === 'ArrowDown' ? d : 0); }
    else if (k === 'ArrowDown' || k === 'ArrowRight') goTo(S.cur + 1); else goTo(S.cur - 1);
    return;
  }
  if (k === 'PageDown') { e.preventDefault(); goTo(S.cur + 1); return; } if (k === 'PageUp') { e.preventDefault(); goTo(S.cur - 1); return; }
  if (k === 'Home' && !S.sel.length) { goTo(0); return; } if (k === 'End' && !S.sel.length) { goTo(S.pres.slides.length - 1); return; }
  if (k === 'Tab') { e.preventDefault(); const sh = slide().shapes; if (!sh.length) return; const i = sh.findIndex((s) => s.id === S.sel[0]); const n = (i + (e.shiftKey ? -1 : 1) + sh.length) % sh.length; select([sh[n].id]); return; }
  if ((k === 'Enter' || k === 'F2') && S.sel.length === 1) { const s = selected()[0]; e.preventDefault(); if (s.kind === 'table') startEdit(s, { cell: '0,0' }); else if (s.kind === 'sp' && !isLine(s.geom)) startEdit(s, { placeCaret: 'end', selectAll: k === 'Enter' }); return; }
  // πληκτρολόγηση σε επιλεγμένο σχήμα: ξεκινά η επεξεργασία κειμένου (όπως στο PowerPoint)
  if (k.length === 1 && !ctrl && !e.altKey && S.sel.length === 1) { const s = selected()[0]; if (s.kind === 'sp' && !isLine(s.geom) && s.ph?.type !== 'pic') { startEdit(s, { selectAll: true }); } }
});

/* ---------- παράθυρο ---------- */
async function initWindow() {
  if (!window.__TAURI_INTERNALS__) return;
  const { getCurrentWindow } = await import('@tauri-apps/api/window'); const w = getCurrentWindow();
  $('#winCtl').hidden = false;
  $('#winCtl').addEventListener('click', (e) => { const a = e.target.closest('[data-win]')?.dataset.win; if (a === 'min') w.minimize(); else if (a === 'max') w.toggleMaximize(); else if (a === 'close') w.close(); });
  $('.titlebar').addEventListener('dblclick', (e) => { if (e.target.closest('button, input, label')) return; w.toggleMaximize(); });
}

/* ---------- εκκίνηση ---------- */
async function boot() {
  applyDark(localStorage.getItem('ppt.theme') === 'dark');
  icons(document.body);
  initStage(); initThumbs();
  initAnims(); initComments();
  initRibbonFit({ ribbon: '#ribbon', activePanel: () => [...document.querySelectorAll('#ribbon .panel')].find((p) => !p.hidden) });
  on('slide', refreshStatus);
  F.initFiles({ load, title: refreshTitle, rename: (n) => { $('#docName').textContent = n; refreshTitle(); }, insertImage: (f) => dropImage(f), show: () => commands.showFromStart(), beforeSave: () => { if (isEditing()) endEdit(true); } });
  const saved = await loadSaved();
  if (saved?.pres?.slides?.length && saved.dirty) { S.file = saved.file; load(saved.pres, saved.title); S.dirty = true; refreshTitle(); toast('Ανακτήθηκε η εργασία σας από την προηγούμενη φορά.', 3500); }
  else load(newPresentation(), 'Παρουσίαση1');
  $('#zoomRange').addEventListener('input', (e) => setZoom(+e.target.value / 100));
  const as = $('#autoSaveTop'); as.checked = localStorage.getItem('ppt.autosave') === '1';
  as.addEventListener('change', () => { localStorage.setItem('ppt.autosave', as.checked ? '1' : '0'); if (as.checked && !S.file?.path) toast('Η αυτόματη αποθήκευση λειτουργεί όταν η παρουσίαση έχει αποθηκευτεί σε αρχείο .pptx.', 3500); });
  setInterval(() => { if (as.checked) F.autoSave(); }, 30000);
  initWindow(); scheduleUpdates();
  refreshRibbon();
  window.addEventListener('beforeunload', () => saveNow());
  if (import.meta.env.DEV || import.meta.env.VITE_SELFTEST) window.__ppt = { S, commands, load, goTo, select, startEdit, endEdit, F, renderNow, pptx: async () => ({ ...(await import('./io/pptx-write.js')), ...(await import('./io/pptx-read.js')) }) };
}
boot();
export { closeMenus, closeBackstage, refreshEditor };
