// XLS — εκκίνηση και σύνδεση όλων των τμημάτων της διεπαφής.
import './style.css';
import { S, $, $$, on, emit, commands, lazyCommands, toast, sheet, lastRange } from './ui/state.js';
import { icons } from './ui/icons.js';
import { Workbook } from './engine/workbook.js';
import { Doc } from './core/doc.js';
import { workbookToJSON, workbookFromJSON } from './core/serialize.js';
import { setFormatLocale } from './engine/numfmt.js';
import { initGrid, render, renderNow, invalidateGeom, geom, cellRect, view } from './ui/grid.js';
import { initEditor, startEdit, cancelEdit, isEditing } from './ui/editor.js';
import { initMouse } from './ui/mouse.js';
import { initKeys } from './ui/keys.js';
import { initSheets, renderTabs, activateSheet } from './ui/sheets.js';
import { selectCell, selectRange, nameBoxText, dataChanged, setSelection } from './ui/sel.js';
import { showRibbonMenu, closeMenus } from './ui/menus.js';
import * as A from './ui/actions.js';
import * as D from './ui/dialogs.js';
import { styleAt } from './core/styles.js';
import { MAX_ROWS, MAX_COLS, colName } from './engine/address.js';
import * as F from './ui/files.js';
import { mergeCommand, selectionMerged } from './ui/merge.js';
import { formatCellsDialog } from './ui/formatcells.js';
import './ui/cellstyles.js';
import { newRule as cfNewRule, manager as cfManager } from './ui/condfmt.js';
import { openFind } from './ui/find.js';
import './ui/validation.js';
import * as DATA from './ui/data.js';
import { initTableTab, refreshTab as refreshTableTab } from './ui/tables.js';
import './ui/whatif.js';
import './ui/outline.js';
import './ui/analysis.js';
import { initChartTab } from './ui/charts.js';
import { initPivotTab } from './ui/pivots.js';
import { initPageLayoutTab, printPage } from './ui/pagelayout.js';
import './ui/comments.js';
import './ui/review.js';
import './ui/proofing.js';
import './ui/track.js';
import './ui/macros.js';
import { scheduleUpdates, checkForUpdates, getUpdateSettings, setUpdateSettings } from './ui/updates.js';
import { version as APP_VERSION } from '../package.json';
import './ui/slicers.js';
import './ui/sparklines.js';
import { CFEngine } from './engine/cf.js';
import { initSuite, applyMode, refreshUser, openUrl } from './ui/suite.js';
import { TEMPLATES } from './ui/templates.js';
import { syncDefaultFont } from './core/themes.js';
import { DEFAULT_FONT } from './core/styles.js';
import './ui/themes.js';
// Power Query και μοντέλο δεδομένων: φορτώνονται με την πρώτη χρήση
lazyCommands(['pqFromCsv', 'pqFromTable', 'pqManage', 'refreshAllData'], () => import('./ui/powerquery.js'));
lazyCommands(['dataModel', 'modelPivot'], () => import('./ui/datamodel.js'));
import { listTemplates, getTemplate, removeTemplate } from './ui/personal.js';
import { initShapesTab, preloadMedia } from './ui/shapes.js';
import './ui/auditing.js';
import { initRibbonFit } from '../../../shared/js/ribbonfit.js';

/* ---------- βιβλίο ---------- */
function newWorkbook() { const wb = new Workbook(); wb.addSheet('Φύλλο1'); return wb; }
function attach(wb) {
  S.wb = wb; syncDefaultFont(wb); S.doc = new Doc(wb); S.shapeSel = null; preloadMedia(wb); S.perSheet = new Map(); S.chartSel = null; S.lossyOk = false; S.csvWarned = false; S.odsWarned = false;
  S.si = Math.min(wb.active || 0, wb.sheets.length - 1); if (wb.sheets[S.si]?.hidden) S.si = Math.max(0, wb.sheets.findIndex((x) => !x.hidden));
  S.cf = new CFEngine(wb);
  wb.on((e) => { S.cf.invalidate(); if (e.type === 'sheets') renderTabs(); dataChanged(); render(); });
  S.doc.on(() => { S.cf.invalidate(); F.markDirty(); scheduleSave(); refreshTitle(); refreshUndo(); });
  if ($('#modeBtn')) applyMode();
}
/** Αντικατάσταση του βιβλίου (νέο ή από αρχείο). */
function replaceBook(wb, title) { $('#fileNotes')?.remove(); attach(wb); $('#docName').textContent = title || 'Βιβλίο1'; boot2(); refreshTitle(); scheduleSave(); }

/* ---------- αυτόματη αποθήκευση (IndexedDB) ---------- */
const DB = 'xls-recovery';
const idb = () => new Promise((res, rej) => { const r = indexedDB.open(DB, 1); r.onupgradeneeded = () => r.result.createObjectStore('books'); r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); });
async function saveNow() { try { const db = await idb(); const json = JSON.stringify({ ...workbookToJSON(S.wb), title: $('#docName').textContent, file: S.file || null, dirty: !!S.dirty, savedAt: Date.now() }); await new Promise((res, rej) => { const tx = db.transaction('books', 'readwrite'); tx.objectStore('books').put(json, 'current'); tx.oncomplete = res; tx.onerror = () => rej(tx.error); }); refreshTitle(); } catch (e) { console.warn('autosave', e); $('#saveState').textContent = '• Η αυτόματη αποθήκευση απέτυχε'; } }
async function loadSaved() { try { const db = await idb(); return await new Promise((res) => { const tx = db.transaction('books'); const q = tx.objectStore('books').get('current'); q.onsuccess = () => res(q.result ? JSON.parse(q.result) : null); q.onerror = () => res(null); }); } catch { return null; } }
let saveT = 0; function scheduleSave() { clearTimeout(saveT); saveT = setTimeout(saveNow, 1200); }
function refreshTitle() {
  const name = $('#docName').textContent; const t = `${name}${S.dirty && S.file ? ' •' : ''} — XLS`; document.title = t;
  if (window.__TAURI_INTERNALS__) import('@tauri-apps/api/window').then((m) => m.getCurrentWindow().setTitle(t)).catch(() => {});
  const st = $('#saveState'); const fileName = S.file?.name;
  st.textContent = !S.file ? '• Δεν έχει αποθηκευτεί σε αρχείο' : S.dirty ? '• Τροποποιήθηκε' : S.file.path ? '• Αποθηκεύτηκε' : '';
  st.title = fileName ? (S.file.path || fileName) + (S.dirty ? '\nΟι αλλαγές κρατούνται και για ανάκτηση σε αυτόν τον υπολογιστή.' : '') : 'Η εργασία κρατείται αυτόματα για ανάκτηση σε αυτόν τον υπολογιστή.';
}
function refreshUndo() { $('[data-cmd="undo"]').disabled = !S.doc.undoStack.length; $('[data-cmd="redo"]').disabled = !S.doc.redoStack.length; const u = S.doc.undoStack.at(-1); $('[data-cmd="undo"]').title = u ? `Αναίρεση: ${u.label} (Ctrl+Z)` : 'Αναίρεση (Ctrl+Z)'; }

/* ---------- γραμμή τύπων, πλαίσιο ονόματος, κατάσταση ---------- */
function refreshFormulaBar() {
  if (!isEditing()) $('#fx').value = S.wb.getInput(S.si, S.sel.r, S.sel.c);
  const rg = lastRange(); const multi = rg.r1 !== rg.r2 || rg.c1 !== rg.c2;
  $('#nameBox').value = document.activeElement === $('#nameBox') ? $('#nameBox').value : multi && S.mode === 'drag' ? `${rg.r2 - rg.r1 + 1}R x ${rg.c2 - rg.c1 + 1}C` : nameBoxText();
}
let aggT = 0;
function refreshStatus() {
  clearTimeout(aggT);
  aggT = setTimeout(() => {
    const a = A.aggregates(); const f = (x) => Number.isInteger(x) ? x.toLocaleString('el-GR') : (+x.toPrecision(12)).toLocaleString('el-GR', { maximumFractionDigits: 10 });
    $('#stAgg').textContent = a.count > 1 ? `Μέσος όρος: ${a.avg == null ? '—' : f(a.avg)}    Πλήθος: ${a.count}    Άθροισμα: ${a.numCount ? f(a.sum) : 0}` : '';
  }, 60);
}
/** Κατάσταση κουμπιών της κορδέλας για το ενεργό κελί. */
function refreshRibbon() {
  const st = styleAt(S.wb, sheet(), S.sel.r, S.sel.c); const f = st.font || {}; const al = st.align || {};
  const tog = (cmd, on) => $$(`[data-cmd="${cmd}"]`).forEach((b) => b.classList.toggle('on', !!on));
  tog('bold', f.b); tog('italic', f.i); tog('underline', f.u); tog('strike', f.s); tog('wrap', al.wrap);
  tog('hLeft', al.h === 'left'); tog('hCenter', al.h === 'center'); tog('hRight', al.h === 'right');
  tog('mergeCenter', selectionMerged()); tog('vTop', al.v === 'top'); tog('vMiddle', al.v === 'center'); tog('vBottom', !al.v || al.v === 'bottom');
  const fn = $('#fontName'); const name = f.name || DEFAULT_FONT.name; if (![...fn.options].some((o) => o.value === name)) fn.add(new Option(name, name)); fn.value = name;
  const fs = $('#fontSize'); const size = String(f.size || 11); if (![...fs.options].some((o) => o.value === size)) fs.add(new Option(size, size)); fs.value = size;
  const nf = $('#numFmt'); const fmt = st.numFmt || 'General'; const opt = [...nf.options].find((o) => o.value === fmt); nf.value = opt ? fmt : '__custom'; if (!opt) nf.options[nf.options.length - 1].textContent = 'Προσαρμοσμένη';
}
on('selection', () => { refreshFormulaBar(); refreshStatus(); refreshRibbon(); });
on('changed', () => { refreshFormulaBar(); refreshStatus(); refreshRibbon(); });
on('sheetChanged', () => { refreshTableTab(); refreshFormulaBar(); refreshStatus(); refreshRibbon(); syncViewChecks(); });
on('applyStyle', ({ cells, patch }) => A.applyStyle(patch, cells));
on('geom', () => { invalidateGeom(); render(); });
on('zoomBy', (d) => setZoom(S.zoom + d));

/* ---------- ζουμ / θέμα / προβολή ---------- */
function setZoom(z) { S.zoom = Math.max(0.1, Math.min(4, Math.round(z * 100) / 100)); $('#zoomRange').value = Math.round(S.zoom * 100); $('#zoomPct').textContent = Math.round(S.zoom * 100) + '%'; sheet().props.zoom = S.zoom; renderNow(); emit('zoom'); }
function applyTheme(dark) { document.documentElement.classList.toggle('dark', dark); localStorage.setItem('xls.theme', dark ? 'dark' : 'light'); const b = $('[data-cmd="toggleTheme"]'); b.innerHTML = `<i data-lucide="${dark ? 'sun' : 'moon'}"></i>`; icons(b); }
function syncViewChecks() { $('#chkShowFormulas').checked = S.showFormulas; $('#chkGrid').checked = S.showGrid; $('#chkHeadings').checked = S.showHead; for (const r of $$('input[name="calcMode"]')) r.checked = r.value === (S.wb.props.calcMode || 'auto'); }

/* ---------- εντολές ---------- */
const sel = () => lastRange();
Object.assign(commands, {
  undo: () => { if (isEditing()) cancelEdit(); const e = S.doc.undo(); if (e) { afterHistory(e); } },
  redo: () => { if (isEditing()) return; const e = S.doc.redo(); if (e) afterHistory(e); },
  copy: () => A.onCopy(null), cut: () => A.onCopy(null, true), paste: (mode = 'all') => A.onPaste(null, mode),
  bold: () => A.toggleFont('b'), italic: () => A.toggleFont('i'), underline: () => A.toggleFont('u'), strike: () => A.toggleFont('s'),
  fontGrow: () => A.fontSize(1), fontShrink: () => A.fontSize(-1),
  hLeft: () => A.setAlignH('left'), hCenter: () => A.setAlignH('center'), hRight: () => A.setAlignH('right'),
  vTop: () => A.setAlignV('top'), vMiddle: () => A.setAlignV('center'), vBottom: () => A.setAlignV('bottom'), wrap: () => { A.toggleWrap(); A.autoFitRows(); },
  indentMore: () => A.indent(1), indentLess: () => A.indent(-1),
  fmtCurrency: () => A.setNumFmt('#,##0.00 €'), fmtPercent: () => A.setNumFmt('0%'), fmtComma: () => A.setNumFmt('#,##0.00'), decMore: () => A.decimals(1), decLess: () => A.decimals(-1), setNumFmt: A.setNumFmt,
  border: (k) => { S.lastBorder = k; A.borders(k); }, borderLast: () => A.borders(S.lastBorder || 'bottom'),
  fillColor: (c) => { S.lastFill = c; $('#fillBar').style.background = c || 'transparent'; A.applyStyle({ fill: { color: c } }); }, fillLast: () => A.applyStyle({ fill: { color: S.lastFill === undefined ? '#ffff00' : S.lastFill } }),
  fontColor: (c) => { S.lastColor = c; $('#colorBar').style.background = c || '#000'; A.applyStyle({ font: { color: c } }); }, colorLast: () => A.applyStyle({ font: { color: S.lastColor === undefined ? '#c00000' : S.lastColor } }),
  formatPainter: () => A.startFormatPainter(),
  insertRows: () => A.insertRowsCols('row'), insertCols: () => A.insertRowsCols('col'), deleteRows: () => A.deleteRowsCols('row'), deleteCols: () => A.deleteRowsCols('col'),
  shiftCells: A.shiftCells, insertDialog: D.insertDialog, deleteDialog: D.deleteDialog,
  rowHeight: () => D.sizeDialog('row'), colWidth: () => D.sizeDialog('col'), setSize: A.setSize, autoFitRows: () => A.autoFitRows(), autoFitCols: () => A.autoFitCols(),
  hideRows: () => A.hideLines('row', true), hideCols: () => A.hideLines('col', true), unhideRows: () => A.hideLines('row', false), unhideCols: () => A.hideLines('col', false),
  autoSum: (fn) => A.autoSum(typeof fn === 'string' ? fn : 'SUM'), fillDir: A.fillDir, clear: A.clear, clearContents: () => A.clear('contents'),
  insertFunction: D.insertFunctionDialog, defineName: D.defineNameDialog, nameManager: D.nameManager, goTo: D.goToDialog,
  calcNow: () => { S.wb.recalcAll(); render(); refreshFormulaBar(); toast('Ο υπολογισμός ολοκληρώθηκε.', 1500); },
  toggleShowFormulas: () => { S.showFormulas = !S.showFormulas; syncViewChecks(); render(); },
  zoomIn: () => setZoom(S.zoom + 0.1), zoomOut: () => setZoom(S.zoom - 0.1), zoom100: () => setZoom(1),
  zoomSel: () => { const g = sel(); const gm = geom(); const w = gm.cols.pos(Math.min(g.c2, g.c1 + 200) + 1) - gm.cols.pos(g.c1); const h = gm.rows.pos(Math.min(g.r2, g.r1 + 500) + 1) - gm.rows.pos(g.r1); const box = $('#gridWrap'); setZoom(Math.max(0.1, Math.min(4, Math.min((box.clientWidth - 70) / w, (box.clientHeight - 50) / h)))); selectRange(g.r1, g.c1, g.r2, g.c2); },
  freezePanes: () => { const p = sheet().props; const cur = p.freeze; S.doc.structural('Σταθεροποίηση', () => { p.freeze = cur && (cur.r || cur.c) ? undefined : { r: S.sel.r, c: S.sel.c }; }); invalidateGeom(); renderNow(); },
  freezeTop: () => { S.doc.structural('Σταθεροποίηση', () => { sheet().props.freeze = { r: 1, c: 0 }; }); renderNow(); },
  freezeFirst: () => { S.doc.structural('Σταθεροποίηση', () => { sheet().props.freeze = { r: 0, c: 1 }; }); renderNow(); },
  toggleTheme: () => applyTheme(!document.documentElement.classList.contains('dark')),
  newBook: async () => { if (!(await F.confirmDiscard())) return; S.file = null; replaceBook(newWorkbook(), 'Βιβλίο1'); F.markClean(); },
  mergeCenter: () => mergeCommand('center'), merge: (m) => mergeCommand(m),
  formatCells: (tab) => formatCellsDialog(typeof tab === 'string' ? tab : 'number'),
  sortAsc: () => DATA.quickSort(false), sortDesc: () => DATA.quickSort(true), sortDialog: DATA.sortDialog,
  toggleFilter: DATA.toggleFilter, clearFilters: DATA.clearFilters, reapplyFilter: DATA.reapplyFilter,
  removeDuplicates: DATA.removeDupesDialog, textToColumns: DATA.textToColumns,
  insertCombo: () => commands.insertChart('combo'),
  find: () => openFind('find'), replace: () => openFind('replace'), cfNewRule: () => cfNewRule(), cfManager: () => cfManager(),
  open: () => F.openDialog(), save: () => F.save(), saveAs: () => F.saveAs(),
  refreshAll: () => { dataChanged(); renderTabs(); render(); refreshFormulaBar(); },
  file: () => openBackstage(),
});
function afterHistory(e) {
  invalidateGeom(); dataChanged();
  if (S.si >= S.wb.sheets.length) S.si = S.wb.sheets.length - 1;
  if (e.sel) { Object.assign(S.sel, JSON.parse(JSON.stringify(e.sel))); setSelection(S.sel.ranges, S.sel.r, S.sel.c, { keepAnchor: true }); }
  renderTabs(); render(); emit('changed');
}

/* ---------- κορδέλα ---------- */
function initRibbon() {
  // η κορδέλα συμπτύσσεται όταν δεν χωράει, με βέλη κύλισης ως τελευταία λύση
  initRibbonFit({ ribbon: '#ribbon', activePanel: () => [...document.querySelectorAll('#ribbon .panel')].find((p) => !p.hidden) });
  $('#tabs').addEventListener('click', (e) => { const t = e.target.closest('[data-tab]'); if (!t) return; if (t.dataset.tab === 'file') return openBackstage(); $$('.tab').forEach((x) => x.classList.toggle('active', x === t)); $$('.panel').forEach((p) => { p.hidden = p.dataset.panel !== t.dataset.tab; }); });
  document.addEventListener('mousedown', (e) => {
    const b = e.target.closest('[data-cmd],[data-menu]'); if (!b || b.closest('.menu') || b.closest('.sheet-tabs')) return;
    if (b.tagName === 'BUTTON') e.preventDefault(); // η εστίαση μένει στο πλέγμα
    if (b.dataset.menu) { showRibbonMenu(b.dataset.menu, b.closest('.split') || b); return; }
    const cmd = b.dataset.cmd; if (!commands[cmd]) return console.warn('άγνωστη εντολή', cmd);
    if (isEditing() && !['undo', 'insertFunction'].includes(cmd)) { if (cmd === 'redo') return; import('./ui/editor.js').then((m) => { if (m.commitEdit(null)) commands[cmd](); }); return; }
    commands[cmd]();
  });
  // λίστες γραμματοσειράς/μεγέθους/μορφής
  const fonts = ['Calibri', 'Arial', 'Aptos', 'Cambria', 'Candara', 'Consolas', 'Courier New', 'Georgia', 'Segoe UI', 'Tahoma', 'Times New Roman', 'Trebuchet MS', 'Verdana'];
  $('#fontName').innerHTML = fonts.map((f) => `<option style="font-family:'${f}'">${f}</option>`).join('');
  $('#fontSize').innerHTML = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72].map((s) => `<option>${s}</option>`).join('');
  const NF = [['General', 'Γενική'], ['0.00', 'Αριθμός'], ['#,##0.00 €', 'Νόμισμα'], ['_-* #,##0.00 €_-;-* #,##0.00 €_-;_-* "-"?? €_-;_-@_-', 'Λογιστική'], ['d/m/yyyy', 'Σύντομη ημερομηνία'], ['dddd, d mmmm yyyy', 'Πλήρης ημερομηνία'], ['h:mm:ss', 'Ώρα'], ['0.00%', 'Ποσοστό'], ['# ?/?', 'Κλάσμα'], ['0.00E+00', 'Επιστημονική'], ['@', 'Κείμενο'], ['__custom', 'Προσαρμοσμένη']];
  $('#numFmt').innerHTML = NF.map(([v, l]) => `<option value='${v}'>${l}</option>`).join('');
  $('#fontName').addEventListener('change', (e) => { A.applyStyle({ font: { name: e.target.value === DEFAULT_FONT.name ? null : e.target.value } }); $('#cellInput').focus(); });
  $('#fontSize').addEventListener('change', (e) => { A.fontSize(0, +e.target.value); $('#cellInput').focus(); });
  $('#numFmt').addEventListener('change', (e) => { if (e.target.value !== '__custom') A.setNumFmt(e.target.value); $('#cellInput').focus(); });
  // προβολή
  $('#chkGrid').addEventListener('change', (e) => { S.showGrid = e.target.checked; sheet().props.showGrid = S.showGrid; render(); });
  $('#chkHeadings').addEventListener('change', (e) => { S.showHead = e.target.checked; sheet().props.showHead = S.showHead; render(); });
  $('#chkFormulaBar').addEventListener('change', (e) => { $('#fbar').hidden = !e.target.checked; renderNow(); });
  $('#chkShowFormulas').addEventListener('change', (e) => { S.showFormulas = e.target.checked; render(); });
  for (const r of $$('input[name="calcMode"]')) r.addEventListener('change', () => { S.wb.props.calcMode = r.value; if (r.value === 'auto') S.wb.recalcAll(); render(); scheduleSave(); });
  $('#zoomRange').addEventListener('input', (e) => setZoom(+e.target.value / 100));
  // πλαίσιο ονόματος: μετάβαση, ή ορισμός νέου ονόματος για την επιλογή
  const nb = $('#nameBox');
  nb.addEventListener('focus', () => nb.select());
  nb.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') { nb.value = nameBoxText(); $('#cellInput').focus(); return; }
    if (e.key !== 'Enter') return; e.preventDefault(); const t = nb.value.trim(); if (!t) return;
    const isRef = /^('[^']+'|[^!]+!)?\$?[A-Za-z]{1,3}\$?\d+(:\$?[A-Za-z]{1,3}\$?\d+)?$/.test(t) || /^[A-Za-z]{1,3}:[A-Za-z]{1,3}$/.test(t) || /^\d+:\d+$/.test(t);
    if (isRef || S.wb.getName(t, S.si)) { D.goTo(t); $('#cellInput').focus(); return; }
    const err = D.validName(t); if (err) { toast(err); return; }
    const g = lastRange(); const ref = `${sheetRefName()}!$${colName(g.c1)}$${g.r1 + 1}` + (g.r1 !== g.r2 || g.c1 !== g.c2 ? `:$${colName(g.c2)}$${g.r2 + 1}` : '');
    S.doc.structural('Ορισμός ονόματος', () => S.wb.defineName(t, ref)); toast(`Ορίστηκε το όνομα «${t}».`, 1800); refreshFormulaBar(); $('#cellInput').focus();
  });
}
const sheetRefName = () => { const n = sheet().name; return /^[A-Za-z_Ͱ-Ͽ][\w.Ͱ-Ͽ]*$/.test(n) && !/^[A-Za-z]{1,3}\d+$/.test(n) ? n : `'${n.replace(/'/g, "''")}'`; };

/* ---------- Αρχείο (backstage) ---------- */
async function personalSection(el) {
  if (!el) return; const list = await listTemplates();
  el.innerHTML = list.length ? `<h2>Προσωπικά πρότυπα</h2><div class="bs-cards">${list.map((t) => `<button class="tpl-card" data-ptpl="${escH(t.name)}" title="${escH(t.name)}"><div class="thumb open"><i data-lucide="${t.macro ? 'file-code' : 'file-spreadsheet'}"></i></div><b>${escH(t.name)}</b><small>${new Date(t.date).toLocaleDateString('el-GR')}</small><span class="ptpl-del" data-ptpl-del="${escH(t.name)}" title="Κατάργηση από τα προσωπικά πρότυπα">×</span></button>`).join('')}</div>` : '';
  icons(el);
}
const escH = (t) => String(t ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
function openBackstage(start = 'home') {
  const bs = $('#backstage'); bs.hidden = false;
  const page = (k) => {
    $$('.bs-nav button').forEach((b) => b.classList.toggle('on', b.dataset.k === k));
    const body = $('.bs-body'); body.scrollTop = 0;
    const tplCard = (t, desc) => `<button class="tpl-card" data-tpl="${t.id}" title="${escH(t.desc)}"><div class="thumb">${t.thumb}</div><b>${escH(t.name)}</b>${desc ? `<small>${escH(t.desc)}</small>` : ''}</button>`;
    const recentHtml = (q = '') => { const rec = (F.isDesktop ? F.recent() : []).filter((r) => !q || r.name.toLowerCase().includes(q)); return rec.length ? rec.map((r) => `<li data-path="${escH(r.path)}" title="${escH(r.path)}"><i data-lucide="file-spreadsheet"></i><span>${escH(r.name)}</span><small>${escH(r.path.replace(/[\\/][^\\/]*$/, ''))}</small></li>`).join('') : `<li class="empty">${F.isDesktop ? (q ? 'Δεν βρέθηκαν αρχεία.' : 'Δεν υπάρχουν πρόσφατα αρχεία.') : 'Τα πρόσφατα αρχεία εμφανίζονται στην εφαρμογή Windows.'}</li>`; };
    if (k === 'home') {
      const h = new Date().getHours(); const greet = h >= 5 && h < 12 ? 'Καλημέρα' : h >= 12 && h < 19 ? 'Καλό απόγευμα' : 'Καλησπέρα';
      body.innerHTML = `<div class="bs-home-head"><h1>${greet}</h1><label class="bs-search"><i data-lucide="search"></i><input id="bsSearch" type="search" placeholder="Αναζήτηση σε πρόσφατα βιβλία και πρότυπα" /></label></div>
        <div class="bs-cards" id="bsCards"><button class="tpl-card" data-act="blank"><div class="thumb"><div class="tg-grid">${'<i></i>'.repeat(52)}</div></div><b>Κενό βιβλίο εργασίας</b></button>${TEMPLATES.map((t) => tplCard(t)).join('')}<button class="tpl-card" data-act="browse"><div class="thumb open"><i data-lucide="folder-open"></i></div><b>Άνοιγμα αρχείου</b></button></div>
        <div id="bsPersonal"></div><h2>Πρόσφατα</h2><ul class="recent" id="bsRecent">${recentHtml()}</ul>`;
      personalSection(body.querySelector('#bsPersonal'));
      body.querySelector('#bsSearch').addEventListener('input', (e) => { const q = e.target.value.trim().toLowerCase(); body.querySelectorAll('#bsCards [data-tpl]').forEach((c) => { c.hidden = !!q && !c.textContent.toLowerCase().includes(q) && !c.title.toLowerCase().includes(q); }); $('#bsRecent').innerHTML = recentHtml(q); icons($('#bsRecent')); });
    } else if (k === 'new') {
      body.innerHTML = `<h1>Νέο</h1><div class="bs-cards"><button class="tpl-card" data-act="blank"><div class="thumb"><div class="tg-grid">${'<i></i>'.repeat(52)}</div></div><b>Κενό βιβλίο εργασίας</b><small>Ctrl+N</small></button>${TEMPLATES.map((t) => tplCard(t, true)).join('')}</div>`;
      body.insertAdjacentHTML('beforeend', '<div id="bsPersonal"></div>'); personalSection(body.querySelector('#bsPersonal'));
    } else if (k === 'feedback') {
      body.innerHTML = `<h1>Σχόλια</h1><div class="bs-box"><h3>Πες μας τη γνώμη σου</h3>Βρήκες πρόβλημα ή θέλεις κάποια δυνατότητα; Γράψ' το στη σελίδα του XLS στο GitHub. Βοηθά να αναφέρεις την έκδοση (${APP_VERSION}) και, αν γίνεται, τα βήματα που οδηγούν στο πρόβλημα.<br><br><button class="pbtn primary" data-act="issue">Αναφορά προβλήματος ή πρόταση…</button></div>`;
    } else if (k === 'open') {
      const rec = F.isDesktop ? F.recent() : [];
      void rec; body.innerHTML = `<h1>Άνοιγμα</h1><button class="bs-big" data-act="browse"><i data-lucide="folder-open"></i> Αναζήτηση…</button>
        <h2>Πρόσφατα</h2><ul class="recent">${recentHtml()}</ul><br>
        <div class="bs-box">Ανοίγουν αρχεία <b>.xlsx, .xlsm, .xltx, .xltm, .xls, .ods, .csv, .tsv, .txt</b>. Μπορείς επίσης να σύρεις ένα αρχείο πάνω στο παράθυρο.</div>`;
    } else if (k === 'saveas') {
      const cur = S.file?.format || 'xlsx';
      body.innerHTML = `<h1>Αποθήκευση ως</h1><div class="bs-box"><div class="bs-fmts">${F.SAVE_FORMATS.map((f) => `<label><input type="radio" name="bsFmt" value="${f.id}"${f.id === cur ? ' checked' : ''}> ${f.label}</label>`).join('')}</div><br><button class="pbtn primary" data-act="saveas">${F.isDesktop ? 'Αποθήκευση ως…' : 'Λήψη…'}</button></div>
        <div class="bs-box">Οι μορφές CSV/TSV κρατούν μόνο το ενεργό φύλλο, χωρίς μορφοποίηση. Η μορφή .xls (Excel 97–2003) έχει όρια (65.536 γραμμές × 256 στήλες) και δεν κρατά γραφήματα, συγκεντρωτικούς πίνακες κ.ά.· πριν την αποθήκευση γίνεται έλεγχος συμβατότητας. Τα πρότυπα (.xltx/.xltm) εμφανίζονται και στο Αρχείο → Νέο → Προσωπικά.</div>`;
    } else if (k === 'info') {
      const lossy = S.wb.props.lossy || [];
      body.innerHTML = `<h1>Πληροφορίες</h1><div class="bs-box"><h3>${escH($('#docName').textContent)}</h3>${S.file?.path ? `Θέση: ${escH(S.file.path)}<br>` : S.file ? `Αρχείο: ${escH(S.file.name)}<br>` : 'Δεν έχει αποθηκευτεί ακόμα σε αρχείο.<br>'}Φύλλα: ${S.wb.sheets.length} · Κελιά με περιεχόμενο: ${S.wb.sheets.reduce((s, x) => s + x.cells.size, 0).toLocaleString('el-GR')}</div>
        ${lossy.length ? `<div class="bs-box"><h3>Στοιχεία που δεν υποστηρίζονται ακόμα</h3><ul style="margin:0;padding-left:18px">${lossy.map((x) => `<li>${escH(x)}</li>`).join('')}</ul>Αν αποθηκεύσεις πάνω στο αρχικό αρχείο, αυτά θα χαθούν· γι' αυτό σου ζητείται επιβεβαίωση.</div>` : ''}
        <div class="bs-box"><h3>Προστασία βιβλίου εργασίας</h3>${F.filePassword() ? '🔒 Απαιτείται κωδικός πρόσβασης για το άνοιγμα αυτού του βιβλίου.<br>' : ''}${S.wb.props.protection?.structure ? '🔒 Η δομή του βιβλίου είναι προστατευμένη.<br>' : ''}${S.wb.sheets.some((x) => x.props.protection?.on) ? `🔒 Προστατευμένα φύλλα: ${S.wb.sheets.filter((x) => x.props.protection?.on).map((x) => escH(x.name)).join(', ')}<br>` : ''}<br><button class="pbtn" data-act="encrypt">Κρυπτογράφηση με κωδικό πρόσβασης…</button> <button class="pbtn" data-act="protSheet">Προστασία τρέχοντος φύλλου…</button> <button class="pbtn" data-act="protBook">Προστασία δομής βιβλίου…</button></div>
        <div class="bs-box"><h3>Ανάκτηση</h3>Η εργασία σου κρατείται αυτόματα σε αυτόν τον υπολογιστή και επανέρχεται αν το XLS κλείσει απρόσμενα.</div>`;
    } else if (k === 'print' || k === 'pdf') { printPage(body, k); return;
    } else if (k === 'options') {
      const u = getUpdateSettings(); let user = ''; try { user = localStorage.getItem('xls.user') || ''; } catch { /* */ }
      body.innerHTML = `<h1>Επιλογές</h1><div class="bs-box"><h3>Γενικά</h3><label class="fld">Όνομα χρήστη (για σχόλια και σημειώσεις)<input id="optUser" value="${escH(user)}" placeholder="${escH(S.osUser || 'Χρήστης')}" style="width:280px"></label></div>
        <div class="bs-box"><h3>Κέντρο αξιοπιστίας</h3>Οι μακροεντολές είναι απενεργοποιημένες από προεπιλογή και εκτελούνται χωρίς πρόσβαση στο σύστημα.<br><br><button class="pbtn" data-act="macroSec">Ρυθμίσεις μακροεντολών…</button></div>
        <div class="bs-box"><h3>Ενημερώσεις</h3>Έκδοση Suite ${APP_VERSION}<br><br><label class="fld">Έλεγχος για ενημερώσεις<select id="optFreq">${[['launch', 'Σε κάθε εκκίνηση'], ['daily', 'Καθημερινά'], ['weekly', 'Κάθε εβδομάδα'], ['monthly', 'Κάθε μήνα'], ['manual', 'Ποτέ (μόνο χειροκίνητα)']].map(([v, l]) => `<option value="${v}"${u.freq === v ? ' selected' : ''}>${l}</option>`).join('')}</select></label><label class="rad"><input type="checkbox" id="optAuto"${u.auto ? ' checked' : ''}> Αυτόματη λήψη των ενημερώσεων</label><br><button class="pbtn" data-act="checkUpd">Έλεγχος τώρα</button></div>`;
      body.querySelector('#optUser').onchange = (e) => { try { localStorage.setItem('xls.user', e.target.value.trim()); } catch { /* */ } refreshUser(); };
      body.querySelector('#optFreq').onchange = (e) => setUpdateSettings({ freq: e.target.value }); body.querySelector('#optAuto').onchange = (e) => setUpdateSettings({ auto: e.target.checked });
    } else if (k === 'about') body.innerHTML = `<h1>Σχετικά</h1><div class="bs-box"><img src="/logo.png" width="64" style="float:right"><h3>XLS</h3>Suite ${APP_VERSION}<br>Υπολογιστικό φύλλο χωρίς σύνδεση στο διαδίκτυο.<br>Μηχανή υπολογισμού με ${new Set(S.wb.functions.values()).size} συναρτήσεις.</div>`;
    icons(body);
  };
  bs.innerHTML = `<aside class="bs-nav"><button class="bs-back" data-k="back" title="Επιστροφή (Esc)"><i data-lucide="arrow-left"></i></button><button data-k="home"><i data-lucide="house"></i> Αρχική</button><button data-k="new"><i data-lucide="file-plus"></i> Νέο</button><button data-k="open"><i data-lucide="folder-open"></i> Άνοιγμα</button><div class="bs-sep"></div><button data-k="info"><i data-lucide="info"></i> Πληροφορίες</button><button data-k="save"><i data-lucide="save"></i> Αποθήκευση</button><button data-k="saveas"><i data-lucide="file-down"></i> Αποθήκευση ως</button><button data-k="print"><i data-lucide="printer"></i> Εκτύπωση</button><button data-k="pdf"><i data-lucide="file-type-2"></i> Εξαγωγή σε PDF</button><button data-k="close"><i data-lucide="x"></i> Κλείσιμο</button><div class="grow"></div><button data-k="options"><i data-lucide="settings"></i> Επιλογές</button><button data-k="feedback"><i data-lucide="message-circle-heart"></i> Σχόλια</button><button data-k="about"><i data-lucide="circle-help"></i> Σχετικά</button></aside><div class="bs-body"></div>`;
  icons(bs); page(start);
  bs.querySelector('.bs-nav').addEventListener('click', (e) => {
    const b = e.target.closest('button'); if (!b) return; const k = b.dataset.k;
    if (k === 'back') return closeBackstage();
    if (k === 'new') { closeBackstage(); return commands.newBook(); }
    if (k === 'save') { closeBackstage(); return commands.save(); }
    if (k === 'close') { closeBackstage(); return commands.newBook(); }
    page(k);
  });
  bs.querySelector('.bs-body').addEventListener('click', async (e) => {
    const b = e.target.closest('[data-ptpl-del],[data-act],[data-path],[data-tpl],[data-ptpl]'); if (!b) return;
    if (b.dataset.tpl) { const t = TEMPLATES.find((x) => x.id === b.dataset.tpl); if (!t || !(await F.confirmDiscard())) return; closeBackstage(); S.file = null; replaceBook(t.build(), t.name); F.markClean(); return; }
    if (b.dataset.ptplDel) { e.stopPropagation(); await removeTemplate(b.dataset.ptplDel); return personalSection($('#bsPersonal')); }
    if (b.dataset.ptpl) { const t = await getTemplate(b.dataset.ptpl); if (!t || !(await F.confirmDiscard())) return; closeBackstage(); try { const { wb } = await F.parseFile(t.bytes, t.name + (t.macro ? '.xltm' : '.xltx')); S.file = null; replaceBook(wb, t.name + '1'); F.markClean(); } catch (err) { toast('Το πρότυπο δεν άνοιξε: ' + (err.message || err)); } return; }
    if (b.dataset.act === 'blank') { closeBackstage(); return commands.newBook(); }
    if (b.dataset.act === 'issue') return openUrl('https://github.com/vasileiostripolidis/suite-releases/issues/new?title=' + encodeURIComponent('[XLS] '));
    if (b.dataset.path) { if (!(await F.confirmDiscard())) return; closeBackstage(); return F.openPath(b.dataset.path); }
    if (b.dataset.act === 'browse') { closeBackstage(); return F.openDialog(); }
    if (b.dataset.act === 'macroSec') return commands.macroSecurity();
    if (b.dataset.act === 'checkUpd') return checkForUpdates(true);
    if (b.dataset.act === 'encrypt') return commands.encryptFile();
    if (b.dataset.act === 'protSheet') { closeBackstage(); return commands.protectSheet(); }
    if (b.dataset.act === 'protBook') { closeBackstage(); return commands.protectWorkbook(); }
    if (b.dataset.act === 'saveas') { const f = bs.querySelector('input[name="bsFmt"]:checked')?.value; closeBackstage(); return F.saveAs(f); }
  });
}
function closeBackstage() { $('#backstage').hidden = true; $('#cellInput').focus(); }
Object.assign(commands, { closeBackstage, openPrint: () => openBackstage('print') });
document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && !$('#backstage').hidden) closeBackstage(); });

/* ---------- παράθυρο Tauri ---------- */
async function initWindow() {
  if (!window.__TAURI_INTERNALS__) return;
  const { getCurrentWindow } = await import('@tauri-apps/api/window'); const w = getCurrentWindow();
  $('#winCtl').hidden = false;
  $('#winCtl').addEventListener('mousedown', (e) => e.stopPropagation());
  $('#winCtl').addEventListener('click', (e) => { const b = e.target.closest('[data-win]'); if (!b) return; ({ min: () => w.minimize(), max: () => w.toggleMaximize(), close: () => w.close() })[b.dataset.win](); });
}

/* ---------- συντομεύσεις αρχείων (λειτουργούν και κατά την επεξεργασία κελιού) ---------- */
function initFileKeys() {
  document.addEventListener('keydown', async (e) => {
    const ctrl = e.ctrlKey || e.metaKey; const k = e.key.toLowerCase();
    const cmd = e.key === 'F12' ? 'saveAs' : ctrl && !e.altKey && !e.shiftKey && k === 'p' ? 'openPrint' : ctrl && !e.altKey && k === 's' ? (e.shiftKey ? 'saveAs' : 'save') : ctrl && !e.altKey && !e.shiftKey && k === 'o' ? 'open' : ctrl && !e.altKey && !e.shiftKey && k === 'n' ? 'newBook' : ctrl && !e.altKey && !e.shiftKey && k === 'k' ? 'insertLink' : null;
    if (!cmd || document.querySelector('dialog[open]')) return;
    e.preventDefault(); e.stopImmediatePropagation();
    if (isEditing()) { const m = await import('./ui/editor.js'); if (!m.commitEdit(null)) return; }
    if (!$('#backstage').hidden) closeBackstage();
    commands[cmd]();
  }, true);
}

/* ---------- εκκίνηση ---------- */
function boot2() {
  const p = sheet().props; S.zoom = p.zoom || 1; S.showGrid = p.showGrid !== false; S.showHead = p.showHead !== false;
  invalidateGeom(); renderTabs(); setZoom(S.zoom); syncViewChecks(); selectCell(0, 0); refreshUndo(); emit('bookReady'); $('#cellInput').focus();
}
async function boot() {
  setFormatLocale({ locale: 'el' });
  applyTheme(localStorage.getItem('xls.theme') === 'dark');
  const saved = await loadSaved();
  let wb; if (saved?.sheets?.length) { try { wb = workbookFromJSON(saved); if (saved.title) $('#docName').textContent = saved.title; S.file = saved.file || null; S.dirty = !!saved.dirty; } catch (e) { console.warn('ανάκτηση', e); wb = null; } }
  attach(wb || newWorkbook());
  icons(); initGrid(); initEditor(); initMouse(); initKeys(); initSheets(); initRibbon(); initWindow(); initFileKeys(); initTableTab(); initChartTab(); initPivotTab(); initPageLayoutTab(); initShapesTab(); initSuite(); scheduleUpdates(); if (window.__TAURI_INTERNALS__) import('@tauri-apps/api/core').then(({ invoke }) => invoke('user_name')).then((n) => { S.osUser = n || ''; refreshUser(); }).catch(() => {});
  F.initFiles({ attach: (w, title) => replaceBook(w, title), after: () => emit('fileOpened'), title: refreshTitle, rename: (t) => { $('#docName').textContent = t; refreshTitle(); scheduleSave(); } });
  boot2(); refreshTitle();
  if (saved?.sheets?.length && S.dirty) toast('Η εργασία σου επανήλθε από την αυτόματη ανάκτηση.', 3500);
  window.__xls = { S, commands, activateSheet, selectCell, startEdit, closeMenus, MAX_ROWS, MAX_COLS, cellRect, view, files: F };
}
boot();
