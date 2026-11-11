// Μενού περιβάλλοντος και αναπτυσσόμενα μενού της κορδέλας.
import { S, $, commands } from './state.js';
import { icons } from './icons.js';

const PALETTE = [
  '#ffffff', '#000000', '#e7e6e6', '#44546a', '#4472c4', '#ed7d31', '#a5a5a5', '#ffc000', '#5b9bd5', '#70ad47',
  '#f2f2f2', '#7f7f7f', '#d0cece', '#d6dce4', '#d9e2f3', '#fbe5d5', '#ededed', '#fff2cc', '#deebf6', '#e2efd9',
  '#d8d8d8', '#595959', '#aeabab', '#adb9ca', '#b4c6e7', '#f7cbac', '#dbdbdb', '#fee599', '#bdd7ee', '#c5e0b3',
  '#bfbfbf', '#3f3f3f', '#757070', '#8496b0', '#8eaadb', '#f4b183', '#c9c9c9', '#ffd965', '#9cc3e5', '#a8d08d',
  '#a5a5a5', '#262626', '#3a3838', '#323f4f', '#2f5496', '#c55a11', '#7b7b7b', '#bf9000', '#2e75b5', '#538135',
  '#c00000', '#ff0000', '#ffc000', '#ffff00', '#92d050', '#00b050', '#00b0f0', '#0070c0', '#002060', '#7030a0',
];
let open = null; let sub = null;
export function closeMenus() { closeSub(); if (open) { open.remove(); open = null; } }
function closeSub() { if (sub) { sub.remove(); sub = null; } }
document.addEventListener('mousedown', (e) => { if (open && !open.contains(e.target) && !sub?.contains(e.target)) closeMenus(); }, true);
document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && open) { closeMenus(); $('#cellInput').focus(); } }, true);

/** Δημιουργία μενού από λίστα: [{label, cmd|fn, icon, kbd, disabled, sub, html, swatch}] | '-' | {header} | {palette, onPick} | {grid, cols}. */
export function showMenu(x, y, items, { anchor, child } = {}) {
  if (!child) closeMenus(); else closeSub();
  const m = document.createElement('div'); m.className = 'menu';
  for (const it of items) {
    if (it === '-') { m.insertAdjacentHTML('beforeend', '<div class="menu-sep"></div>'); continue; }
    if (it.header) { m.insertAdjacentHTML('beforeend', `<div class="menu-h">${it.header}</div>`); continue; }
    if (it.palette) {
      const p = document.createElement('div'); p.className = 'palette';
      for (const c of PALETTE) { const s = document.createElement('span'); s.style.background = c; s.title = c; s.addEventListener('mousedown', (e) => { e.preventDefault(); closeMenus(); it.onPick(c); $('#cellInput').focus(); }); p.appendChild(s); }
      m.appendChild(p);
      if (it.none) { const b = document.createElement('button'); b.textContent = it.none; b.addEventListener('mousedown', (e) => { e.preventDefault(); closeMenus(); it.onPick(null); }); m.appendChild(b); }
      const more = document.createElement('button'); more.textContent = 'Περισσότερα χρώματα…'; more.addEventListener('mousedown', (e) => { e.preventDefault(); const inp = document.createElement('input'); inp.type = 'color'; inp.addEventListener('change', () => it.onPick(inp.value)); closeMenus(); inp.click(); }); m.appendChild(more);
      continue;
    }
    if (it.grid) { // πλέγμα επιλογών (π.χ. στυλ κελιών, κλίμακες χρωμάτων)
      const g = document.createElement('div'); g.className = 'menu-grid'; g.style.gridTemplateColumns = `repeat(${it.cols || 4}, auto)`;
      for (const x of it.grid) { const b = document.createElement('button'); b.className = 'menu-tile'; b.title = x.title || ''; b.innerHTML = x.html; b.addEventListener('mousedown', (e) => { e.preventDefault(); closeMenus(); x.fn(); if (!S.editing) $('#cellInput').focus(); }); g.appendChild(b); }
      m.appendChild(g); continue;
    }
    const b = document.createElement('button'); b.disabled = !!it.disabled;
    b.innerHTML = `${it.icon ? `<i data-lucide="${it.icon}"></i>` : it.swatch ? `<span class="menu-sw">${it.swatch}</span>` : '<span style="width:15px"></span>'}<span>${it.html || it.label}</span>${it.kbd ? `<kbd>${it.kbd}</kbd>` : ''}${it.sub ? '<span class="menu-arrow">›</span>' : ''}`;
    if (it.sub) {
      const openSub = () => { const r = b.getBoundingClientRect(); const sm = showMenu(r.right - 2, r.top - 4, it.sub(), { child: true }); sub = sm; const sr = sm.getBoundingClientRect(); if (r.right + sr.width > innerWidth) sm.style.left = Math.max(0, r.left - sr.width + 2) + 'px'; };
      b.addEventListener('mouseenter', openSub); b.addEventListener('mousedown', (e) => { e.preventDefault(); openSub(); });
    } else {
      b.addEventListener('mouseenter', () => { if (sub && !sub.contains(b)) closeSub(); });
      b.addEventListener('mousedown', (e) => { e.preventDefault(); if (b.disabled) return; closeMenus(); (it.fn || commands[it.cmd])?.(); if (!S.editing) $('#cellInput').focus(); });
    }
    m.appendChild(b);
  }
  document.body.appendChild(m); icons(m); if (!child) open = m;
  const r = m.getBoundingClientRect();
  if (anchor) { const a = anchor.getBoundingClientRect(); x = a.left; y = a.bottom + 2; }
  m.style.left = Math.min(x, innerWidth - r.width - 6) + 'px'; m.style.top = Math.min(y, innerHeight - r.height - 6) + 'px';
  return m;
}

const MENUS = {
  borderMenu: () => [{ header: 'Περιγράμματα' }, { label: 'Κάτω περίγραμμα', icon: 'square-split-vertical', fn: () => commands.border('bottom') }, { label: 'Επάνω περίγραμμα', fn: () => commands.border('top') }, { label: 'Αριστερό περίγραμμα', fn: () => commands.border('left') }, { label: 'Δεξί περίγραμμα', fn: () => commands.border('right') }, '-', { label: 'Χωρίς περίγραμμα', icon: 'square-dashed', fn: () => commands.border('none') }, { label: 'Όλα τα περιγράμματα', icon: 'grid-3x3', fn: () => commands.border('all') }, { label: 'Εξωτερικά περιγράμματα', icon: 'square', fn: () => commands.border('outside') }, { label: 'Παχύ εξωτερικό περίγραμμα', fn: () => commands.border('thickBox') }, '-', { label: 'Διπλό κάτω περίγραμμα', fn: () => commands.border('doubleBottom') }, { label: 'Παχύ κάτω περίγραμμα', fn: () => commands.border('thickBottom') }],
  fillMenu: () => [{ header: 'Χρώμα γεμίσματος' }, { palette: true, none: 'Χωρίς γέμισμα', onPick: (c) => commands.fillColor(c) }],
  colorMenu: () => [{ header: 'Χρώμα γραμματοσειράς' }, { palette: true, none: 'Αυτόματο', onPick: (c) => commands.fontColor(c) }],
  insertMenu: () => [{ label: 'Εισαγωγή κελιών…', icon: 'table-cells-merge', cmd: 'insertDialog', kbd: 'Ctrl++' }, { label: 'Εισαγωγή γραμμών φύλλου', icon: 'between-horizontal-start', cmd: 'insertRows' }, { label: 'Εισαγωγή στηλών φύλλου', icon: 'between-vertical-start', cmd: 'insertCols' }, '-', { label: 'Εισαγωγή φύλλου', icon: 'file-plus', cmd: 'addSheet' }],
  deleteMenu: () => [{ label: 'Διαγραφή κελιών…', icon: 'table-cells-split', cmd: 'deleteDialog', kbd: 'Ctrl+-' }, { label: 'Διαγραφή γραμμών φύλλου', icon: 'rows-3', cmd: 'deleteRows' }, { label: 'Διαγραφή στηλών φύλλου', icon: 'columns-3', cmd: 'deleteCols' }, '-', { label: 'Διαγραφή φύλλου', icon: 'file-x', cmd: 'deleteSheet' }],
  mergeMenu: () => [{ label: 'Συγχώνευση και στοίχιση στο κέντρο', icon: 'table-cells-merge', cmd: 'mergeCenter' }, { label: 'Συγχώνευση κατά μήκος', fn: () => commands.merge('across') }, { label: 'Συγχώνευση κελιών', fn: () => commands.merge('cells') }, { label: 'Κατάργηση συγχώνευσης κελιών', icon: 'table-cells-split', fn: () => commands.merge('unmerge') }],
  formatMenu: () => [{ header: 'Μέγεθος κελιού' }, { label: 'Ύψος γραμμής…', icon: 'move-vertical', cmd: 'rowHeight' }, { label: 'Αυτόματη προσαρμογή ύψους', cmd: 'autoFitRows' }, { label: 'Πλάτος στήλης…', icon: 'move-horizontal', cmd: 'colWidth' }, { label: 'Αυτόματη προσαρμογή πλάτους', cmd: 'autoFitCols' }, '-', { header: 'Ορατότητα' }, { label: 'Απόκρυψη γραμμών', cmd: 'hideRows', kbd: 'Ctrl+9' }, { label: 'Απόκρυψη στηλών', cmd: 'hideCols', kbd: 'Ctrl+0' }, { label: 'Επανεμφάνιση γραμμών', cmd: 'unhideRows' }, { label: 'Επανεμφάνιση στηλών', cmd: 'unhideCols' }, '-', { header: 'Οργάνωση φύλλων' }, { label: 'Μετονομασία φύλλου', icon: 'pencil', cmd: 'renameSheet' }, '-', { label: 'Μορφή κελιών…', icon: 'settings-2', cmd: 'formatCells', kbd: 'Ctrl+1' }],
  sumMenu: () => [['SUM', 'Άθροισμα'], ['AVERAGE', 'Μέσος όρος'], ['COUNT', 'Πλήθος αριθμών'], ['MAX', 'Μέγιστο'], ['MIN', 'Ελάχιστο']].map(([f, l]) => ({ label: l, fn: () => commands.autoSum(f) })).concat(['-', { label: 'Περισσότερες συναρτήσεις…', cmd: 'insertFunction' }]),
  fillDirMenu: () => [{ label: 'Κάτω', icon: 'arrow-down', fn: () => commands.fillDir('down'), kbd: 'Ctrl+D' }, { label: 'Δεξιά', icon: 'arrow-right', fn: () => commands.fillDir('right'), kbd: 'Ctrl+R' }, { label: 'Επάνω', icon: 'arrow-up', fn: () => commands.fillDir('up') }, { label: 'Αριστερά', icon: 'arrow-left', fn: () => commands.fillDir('left') }],
  clearMenu: () => [{ label: 'Απαλοιφή όλων', icon: 'eraser', fn: () => commands.clear('all') }, { label: 'Απαλοιφή μορφών', fn: () => commands.clear('formats') }, { label: 'Απαλοιφή περιεχομένων', fn: () => commands.clear('contents'), kbd: 'Delete' }],
  pasteMenu: () => [{ label: 'Επικόλληση', icon: 'clipboard-paste', fn: () => commands.paste('all') }, { label: 'Τιμές', icon: 'clipboard-type', fn: () => commands.paste('values') }, { label: 'Τύποι', icon: 'square-function', fn: () => commands.paste('formulas') }, { label: 'Μορφοποίηση', icon: 'paintbrush', fn: () => commands.paste('formats') }, { label: 'Αντιμετάθεση', icon: 'repeat', fn: () => commands.paste('transpose') }],
};
export function showRibbonMenu(name, anchor) { const f = MENUS[name]; if (f) showMenu(0, 0, f(), { anchor }); }
/** Καταχώριση μενού της κορδέλας από άλλες μονάδες. */
export function registerMenu(name, fn) { MENUS[name] = fn; }

export function showContextMenu(x, y, zone) {
  const items = [
    { label: 'Αποκοπή', icon: 'scissors', cmd: 'cut', kbd: 'Ctrl+X' }, { label: 'Αντιγραφή', icon: 'copy', cmd: 'copy', kbd: 'Ctrl+C' },
    { label: 'Επικόλληση', icon: 'clipboard-paste', fn: () => commands.paste('all'), kbd: 'Ctrl+V' },
    { label: 'Ειδική επικόλληση: Τιμές', icon: 'clipboard-type', fn: () => commands.paste('values') }, { label: 'Ειδική επικόλληση: Μορφοποίηση', fn: () => commands.paste('formats') }, { label: 'Ειδική επικόλληση: Αντιμετάθεση', fn: () => commands.paste('transpose') }, '-',
  ];
  if (zone === 'colhead') items.push({ label: 'Εισαγωγή', icon: 'between-vertical-start', cmd: 'insertCols' }, { label: 'Διαγραφή', icon: 'trash-2', cmd: 'deleteCols' }, { label: 'Απαλοιφή περιεχομένων', cmd: 'clearContents' }, '-', { label: 'Πλάτος στήλης…', cmd: 'colWidth' }, { label: 'Απόκρυψη', cmd: 'hideCols' }, { label: 'Επανεμφάνιση', cmd: 'unhideCols' });
  else if (zone === 'rowhead') items.push({ label: 'Εισαγωγή', icon: 'between-horizontal-start', cmd: 'insertRows' }, { label: 'Διαγραφή', icon: 'trash-2', cmd: 'deleteRows' }, { label: 'Απαλοιφή περιεχομένων', cmd: 'clearContents' }, '-', { label: 'Ύψος γραμμής…', cmd: 'rowHeight' }, { label: 'Απόκρυψη', cmd: 'hideRows' }, { label: 'Επανεμφάνιση', cmd: 'unhideRows' });
  else items.push({ label: 'Εισαγωγή…', icon: 'plus', cmd: 'insertDialog' }, { label: 'Διαγραφή…', icon: 'minus', cmd: 'deleteDialog' }, { label: 'Απαλοιφή περιεχομένων', icon: 'eraser', cmd: 'clearContents' }, '-', { label: 'Μορφή κελιών…', icon: 'settings-2', cmd: 'formatCells', kbd: 'Ctrl+1' }, { label: 'Ορισμός ονόματος…', icon: 'tag', cmd: 'defineName' }, '-', { label: 'Νέο σχόλιο', icon: 'message-square-plus', cmd: 'newComment' }, { label: 'Νέα σημείωση', icon: 'sticky-note', cmd: 'editNote', kbd: 'Shift+F2' }, { label: 'Διαγραφή σχολίου', icon: 'message-square-x', cmd: 'deleteComment' });
  showMenu(x, y, items);
}
