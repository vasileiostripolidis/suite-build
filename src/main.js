// XLS — εκκίνηση και σύνδεση όλων των τμημάτων της διεπαφής.
import './style.css';
import { S, $, $$, on, emit, commands, toast, sheet, lastRange } from './ui/state.js';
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

/* ---------- βιβλίο ---------- */
function newWorkbook() { const wb = new Workbook(); wb.addSheet('Φύλλο1'); return wb; }
function attach(wb) {
  S.wb = wb; S.doc = new Doc(wb); S.si = Math.min(wb.active || 0, wb.sheets.length - 1); S.perSheet = new Map();
  wb.on((e) => { if (e.type === 'sheets') renderTabs(); dataChanged(); render(); });
  S.doc.on(() => { scheduleSave(); refreshTitle(); refreshUndo(); });
}

/* ---------- αυτόματη αποθήκευση (IndexedDB) ---------- */
const DB = 'xls-recovery';
const idb = () => new Promise((res, rej) => { const r = indexedDB.open(DB, 1); r.onupgradeneeded = () => r.result.createObjectStore('books'); r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); });
async function saveNow() { try { const db = await idb(); const json = JSON.stringify({ ...workbookToJSON(S.wb), title: $('#docName').textContent, savedAt: Date.now() }); await new Promise((res, rej) => { const tx = db.transaction('books', 'readwrite'); tx.objectStore('books').put(json, 'current'); tx.oncomplete = res; tx.onerror = () => rej(tx.error); }); $('#saveState').textContent = '• Αποθηκεύτηκε σε αυτόν τον υπολογιστή'; } catch (e) { console.warn('autosave', e); $('#saveState').textContent = '• Η αυτόματη αποθήκευση απέτυχε'; } }
async function loadSaved() { try { const db = await idb(); return await new Promise((res) => { const tx = db.transaction('books'); const q = tx.objectStore('books').get('current'); q.onsuccess = () => res(q.result ? JSON.parse(q.result) : null); q.onerror = () => res(null); }); } catch { return null; } }
let saveT = 0; function scheduleSave() { $('#saveState').textContent = '• Αποθήκευση…'; clearTimeout(saveT); saveT = setTimeout(saveNow, 1200); }
function refreshTitle() { document.title = `${$('#docName').textContent} — XLS`; }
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
  tog('vTop', al.v === 'top'); tog('vMiddle', al.v === 'center'); tog('vBottom', !al.v || al.v === 'bottom');
  const fn = $('#fontName'); const name = f.name || 'Calibri'; if (![...fn.options].some((o) => o.value === name)) fn.add(new Option(name, name)); fn.value = name;
  const fs = $('#fontSize'); const size = String(f.size || 11); if (![...fs.options].some((o) => o.value === size)) fs.add(new Option(size, size)); fs.value = size;
  const nf = $('#numFmt'); const fmt = st.numFmt || 'General'; const opt = [...nf.options].find((o) => o.value === fmt); nf.value = opt ? fmt : '__custom'; if (!opt) nf.options[nf.options.length - 1].textContent = 'Προσαρμοσμένη';
}
on('selection', () => { refreshFormulaBar(); refreshStatus(); refreshRibbon(); });
on('changed', () => { refreshFormulaBar(); refreshStatus(); refreshRibbon(); });
on('sheetChanged', () => { refreshFormulaBar(); refreshStatus(); refreshRibbon(); syncViewChecks(); });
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
  newBook: async () => { const r = await D.dialog({ title: 'Νέο βιβλίο εργασίας', body: '<div style="color:var(--text)">Το τρέχον βιβλίο θα αντικατασταθεί από ένα κενό. Μέχρι να υπάρχει αποθήκευση σε αρχείο (επόμενη φάση), το περιεχόμενο δεν θα μπορεί να ανακτηθεί.</div>', ok: 'Νέο βιβλίο' }); if (!r) return; attach(newWorkbook()); $('#docName').textContent = 'Βιβλίο1'; boot2(); scheduleSave(); },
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
  $('#fontName').addEventListener('change', (e) => { A.applyStyle({ font: { name: e.target.value === 'Calibri' ? null : e.target.value } }); $('#cellInput').focus(); });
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
function openBackstage() {
  const bs = $('#backstage'); bs.hidden = false;
  const page = (k) => {
    $$('.bs-nav button').forEach((b) => b.classList.toggle('on', b.dataset.k === k));
    const body = $('.bs-body');
    if (k === 'info') body.innerHTML = `<h2>Πληροφορίες</h2><div class="bs-card"><h3>${$('#docName').textContent}</h3>Φύλλα: ${S.wb.sheets.length} · Κελιά με περιεχόμενο: ${S.wb.sheets.reduce((s, x) => s + x.cells.size, 0).toLocaleString('el-GR')}<br>Η εργασία σου αποθηκεύεται αυτόματα σε αυτόν τον υπολογιστή και επανέρχεται όταν ανοίγεις το XLS.</div><div class="bs-card"><h3>Αρχεία Excel</h3>Το άνοιγμα και η αποθήκευση αρχείων <b>.xlsx, .xls, .csv, .ods</b> και η εξαγωγή σε PDF προστίθενται στην επόμενη φάση. Μέχρι τότε <b>δεν</b> υπάρχει κουμπί «Άνοιγμα/Αποθήκευση», για να μη φαίνεται ότι δουλεύει κάτι που δεν δουλεύει ακόμα.</div>`;
    else if (k === 'about') body.innerHTML = `<h2>Σχετικά</h2><div class="bs-card"><img src="/logo.png" width="64" style="float:right"><h3>XLS</h3>Υπολογιστικό φύλλο χωρίς σύνδεση στο διαδίκτυο.<br>Μηχανή υπολογισμού με ${new Set(S.wb.functions.values()).size} συναρτήσεις.</div>`;
  };
  bs.innerHTML = `<div class="bs-nav"><button data-k="back"><i data-lucide="arrow-left"></i> Επιστροφή</button><button data-k="new"><i data-lucide="file-plus"></i> Νέο</button><button data-k="info"><i data-lucide="info"></i> Πληροφορίες</button><button data-k="about"><i data-lucide="badge-info"></i> Σχετικά</button></div><div class="bs-body"></div>`;
  icons(bs); page('info');
  bs.querySelector('.bs-nav').addEventListener('click', (e) => { const b = e.target.closest('button'); if (!b) return; if (b.dataset.k === 'back') return closeBackstage(); if (b.dataset.k === 'new') { closeBackstage(); return commands.newBook(); } page(b.dataset.k); });
}
function closeBackstage() { $('#backstage').hidden = true; $('#cellInput').focus(); }
document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && !$('#backstage').hidden) closeBackstage(); });

/* ---------- παράθυρο Tauri ---------- */
async function initWindow() {
  if (!window.__TAURI_INTERNALS__) return;
  const { getCurrentWindow } = await import('@tauri-apps/api/window'); const w = getCurrentWindow();
  $('#winCtl').hidden = false;
  $('#winCtl').addEventListener('click', (e) => { const b = e.target.closest('[data-win]'); if (!b) return; ({ min: () => w.minimize(), max: () => w.toggleMaximize(), close: () => w.close() })[b.dataset.win](); });
}

/* ---------- εκκίνηση ---------- */
function boot2() {
  const p = sheet().props; S.zoom = p.zoom || 1; S.showGrid = p.showGrid !== false; S.showHead = p.showHead !== false;
  invalidateGeom(); renderTabs(); setZoom(S.zoom); syncViewChecks(); selectCell(0, 0); refreshUndo(); $('#cellInput').focus();
}
async function boot() {
  setFormatLocale({ locale: 'el' });
  applyTheme(localStorage.getItem('xls.theme') === 'dark');
  const saved = await loadSaved();
  let wb; if (saved?.sheets?.length) { try { wb = workbookFromJSON(saved); if (saved.title) $('#docName').textContent = saved.title; } catch (e) { console.warn('ανάκτηση', e); wb = null; } }
  attach(wb || newWorkbook());
  icons(); initGrid(); initEditor(); initMouse(); initKeys(); initSheets(); initRibbon(); initWindow();
  boot2(); refreshTitle();
  if (saved?.sheets?.length) $('#saveState').textContent = '• Η εργασία σου επανήλθε';
  window.__xls = { S, commands, activateSheet, selectCell, startEdit, closeMenus, MAX_ROWS, MAX_COLS, cellRect, view };
}
boot();
