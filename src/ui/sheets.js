// Καρτέλες φύλλων: εναλλαγή, προσθήκη, μετονομασία (διπλό κλικ), διαγραφή, μετακίνηση με σύρσιμο, απόκρυψη.

import { structureDenied } from './guard.js';
import { S, $, commands, toast, emit } from './state.js';
import { showMenu } from './menus.js';
import { selectCell, setSelection } from './sel.js';
import { scrollPos, setScroll, render } from './grid.js';
import { commitEdit } from './editor.js';

const esc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
export function renderTabs() {
  const box = $('#sheetTabs');
  box.innerHTML = S.wb.sheets.map((s, i) => (s.hidden ? '' : `<button class="sheet-tab${i === S.si ? ' active' : ''}" data-si="${i}" draggable="true" style="${s.props.tabColor ? `box-shadow: inset 0 -3px 0 ${s.props.tabColor}` : ''}">${esc(s.name)}</button>`)).join('');
  box.querySelector('.active')?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
}
/** Μετάβαση σε φύλλο: κρατά επιλογή/κύλιση του κάθε φύλλου. */
export function activateSheet(si) {
  if (si === S.si || !S.wb.sheets[si]) return;
  // ενώ γράφεις τύπο, η αλλαγή φύλλου επιτρέπει αναφορές σε άλλο φύλλο
  if (S.editing && !String((S.editing.origin === 'fx' ? $('#fx') : $('#cellInput')).value).startsWith('=')) commitEdit(null);
  S.perSheet.set(S.wb.sheets[S.si], { sel: JSON.parse(JSON.stringify(S.sel)), scroll: scrollPos() });
  S.si = si; S.wb.active = si;
  const st = S.perSheet.get(S.wb.sheets[si]);
  if (st) { Object.assign(S.sel, st.sel); setSelection(S.sel.ranges, S.sel.r, S.sel.c, { keepAnchor: true, scroll: false }); setScroll(st.scroll.x, st.scroll.y); }
  else { setScroll(0, 0); selectCell(0, 0); }
  renderTabs(); emit('sheetChanged'); render();
}
export function addSheet() {
  if (structureDenied()) return;
  const name = S.wb.nextSheetName();
  S.doc.structural('Νέο φύλλο', () => S.wb.addSheet(name, S.si + 1));
  S.si = -1; activateSheet(S.wb.sheetIndex(name)); renderTabs();
}
export async function deleteSheet(si = S.si) {
  if (structureDenied()) return;
  if (S.wb.sheets.filter((s) => !s.hidden).length <= 1) return toast('Ένα βιβλίο εργασίας πρέπει να περιέχει τουλάχιστον ένα ορατό φύλλο.');
  const sh = S.wb.sheets[si];
  if (sh.cells.size) { const { dialog } = await import('./dialogs.js'); const ok = await dialog({ title: 'Διαγραφή φύλλου', body: `<div style="color:var(--text)">Το φύλλο «${esc(sh.name)}» θα διαγραφεί. Μπορείς να το επαναφέρεις με Αναίρεση (Ctrl+Z).</div>`, ok: 'Διαγραφή' }); if (!ok) return; }
  S.doc.structural('Διαγραφή φύλλου', () => S.wb.deleteSheet(si));
  S.si = -1; activateSheet(Math.min(si, S.wb.sheets.length - 1)); renderTabs();
}
export function renameSheet(si = S.si) {
  if (structureDenied()) return;
  const btn = $(`#sheetTabs [data-si="${si}"]`); if (!btn) return;
  const old = S.wb.sheets[si].name; btn.innerHTML = `<input value="${esc(old)}" maxlength="31">`; const inp = btn.querySelector('input'); inp.focus(); inp.select();
  let done = false;
  const finish = (ok) => {
    if (done) return; done = true; const v = inp.value.trim();
    if (ok && v && v !== old) { try { S.doc.structural('Μετονομασία φύλλου', () => S.wb.renameSheet(si, v)); } catch (e) { toast(e.message); } }
    renderTabs(); $('#cellInput').focus(); render();
  };
  inp.addEventListener('keydown', (e) => { e.stopPropagation(); if (e.key === 'Enter') finish(true); if (e.key === 'Escape') finish(false); });
  inp.addEventListener('blur', () => finish(true)); inp.addEventListener('mousedown', (e) => e.stopPropagation());
}
function moveSheet(from, to) {
  if (structureDenied()) return;
  if (from === to) return; const name = S.wb.sheets[S.si].name;
  S.doc.structural('Μετακίνηση φύλλου', () => S.wb.moveSheet(from, to > from ? to - 1 : to));
  S.si = S.wb.sheetIndex(name); renderTabs();
}
export function initSheets() {
  const box = $('#sheetTabs');
  box.addEventListener('mousedown', (e) => { const b = e.target.closest('[data-si]'); if (!b || e.target.tagName === 'INPUT') return; e.preventDefault(); activateSheet(+b.dataset.si); if (!S.editing) $('#cellInput').focus(); });
  box.addEventListener('dblclick', (e) => { const b = e.target.closest('[data-si]'); if (b) renameSheet(+b.dataset.si); });
  box.addEventListener('contextmenu', (e) => {
    const b = e.target.closest('[data-si]'); if (!b) return; e.preventDefault(); const si = +b.dataset.si; activateSheet(si);
    const hidden = S.wb.sheets.map((s, i) => [s, i]).filter(([s]) => s.hidden);
    showMenu(e.clientX, e.clientY - 10, [
      { label: 'Εισαγωγή φύλλου', icon: 'file-plus', fn: addSheet }, { label: 'Διαγραφή', icon: 'trash-2', fn: () => deleteSheet(si) }, { label: 'Μετονομασία', icon: 'pencil', fn: () => renameSheet(si) },
      { label: 'Δημιουργία αντιγράφου', icon: 'copy', fn: () => copySheet(si) }, '-',
      { header: 'Χρώμα καρτέλας' }, { palette: true, none: 'Χωρίς χρώμα', onPick: (c) => { if (structureDenied()) return; S.doc.structural('Χρώμα καρτέλας', () => { S.wb.sheets[si].props.tabColor = c || undefined; }); renderTabs(); } }, '-',
      { label: 'Απόκρυψη', icon: 'eye-off', fn: () => hideSheet(si) }, ...hidden.map(([s, i]) => ({ label: `Επανεμφάνιση: ${esc(s.name)}`, icon: 'eye', fn: () => { if (structureDenied()) return; S.doc.structural('Επανεμφάνιση φύλλου', () => { S.wb.sheets[i].hidden = false; }); renderTabs(); } })),
    ]);
  });
  // σύρσιμο για αλλαγή σειράς
  let dragFrom = null;
  box.addEventListener('dragstart', (e) => { const b = e.target.closest('[data-si]'); dragFrom = b ? +b.dataset.si : null; e.dataTransfer.effectAllowed = 'move'; });
  box.addEventListener('dragover', (e) => { if (dragFrom == null) return; e.preventDefault(); for (const x of box.children) x.classList.remove('drop-before'); const b = e.target.closest('[data-si]'); b?.classList.add('drop-before'); });
  box.addEventListener('drop', (e) => { e.preventDefault(); const b = e.target.closest('[data-si]'); if (dragFrom != null) moveSheet(dragFrom, b ? +b.dataset.si : S.wb.sheets.length); dragFrom = null; });
  box.addEventListener('dragend', () => { for (const x of box.children) x.classList.remove('drop-before'); dragFrom = null; });
  Object.assign(commands, { addSheet, deleteSheet: () => deleteSheet(), renameSheet: () => renameSheet(), activateSheet, nextSheet: () => step(1), prevSheet: () => step(-1) });
  renderTabs();
}
function step(d) { let i = S.si; do { i += d; } while (i >= 0 && i < S.wb.sheets.length && S.wb.sheets[i].hidden); if (i >= 0 && i < S.wb.sheets.length) activateSheet(i); }
function hideSheet(si) { if (structureDenied()) return; if (S.wb.sheets.filter((s) => !s.hidden).length <= 1) return toast('Πρέπει να μείνει τουλάχιστον ένα ορατό φύλλο.'); S.doc.structural('Απόκρυψη φύλλου', () => { S.wb.sheets[si].hidden = true; }); step(1); if (S.wb.sheets[S.si].hidden) step(-1); renderTabs(); }
async function copySheet(si) {
  const { sheetToJSON, loadSheet } = await import('../core/serialize.js');
  const src = S.wb.sheets[si]; let n = 2; let name; do { name = `${src.name} (${n++})`; } while (S.wb.sheetIndex(name) >= 0);
  S.doc.structural('Αντίγραφο φύλλου', () => { const j = sheetToJSON(src); j.name = name; const sh = S.wb.addSheet(name, si + 1); loadSheet(sh, j); S.wb.reindexAll(); S.wb.recalcAll(); });
  S.si = -1; activateSheet(si + 1); renderTabs();
}
