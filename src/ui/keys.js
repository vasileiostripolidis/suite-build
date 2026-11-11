// Πληκτρολόγιο όταν δεν γίνεται επεξεργασία: πλοήγηση, συντομεύσεις όπως στο Excel, έναρξη πληκτρολόγησης.
// Η εστίαση μένει σε ένα αόρατο πλαίσιο κειμένου, ώστε τα ελληνικά με τόνους (dead keys) και τα IME να δουλεύουν σωστά.
import { S, $, sheet, lastRange, commands, emit } from './state.js';
import { move, selectCell, selectAll, lastCell, currentRegion, setSelection, extendTo } from './sel.js';
import { startEdit, isEditing } from './editor.js';
import { view, geom, scrollPos, setScroll } from './grid.js';
import { MAX_ROWS, MAX_COLS } from '../engine/address.js';
import { clear, clearCopy, onCopy, onPaste, fillDir, autoSum, toggleFont } from './actions.js';
import { nowSerial } from '../engine/values.js';

const ARROWS = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
function page(dir, extend) {
  const V = view(); const g = geom(); const rows = Math.max(1, Math.floor((V.H - V.hh - V.fh) / (g.rows.def * S.zoom)) - 1);
  const p = scrollPos(); setScroll(p.x, Math.max(0, p.y + dir * rows * g.rows.def * S.zoom));
  move(dir * rows, 0, { extend });
}
export function onKeyDown(e) {
  if (isEditing()) return;
  const k = e.key; const ctrl = e.ctrlKey || e.metaKey; const sh = e.shiftKey;
  // μενού ανοιχτά: Esc
  if (k === 'Escape') { clearCopy(); if (S.painter) { S.painter = null; document.body.classList.remove('painting'); } return; }
  if (ARROWS[k]) { e.preventDefault(); const [dr, dc] = ARROWS[k]; move(dr, dc, { extend: sh, ctrl }); return; }
  if (k === 'Enter' || k === 'Tab') {
    e.preventDefault(); const d = k === 'Enter' ? (sh ? [-1, 0] : [1, 0]) : sh ? [0, -1] : [0, 1];
    import('./editor.js').then(({ moveAfterCommit }) => moveAfterCommit(d)); return;
  }
  if (k === 'PageDown' || k === 'PageUp') { e.preventDefault(); if (ctrl) commands[k === 'PageDown' ? 'nextSheet' : 'prevSheet'](); else page(k === 'PageDown' ? 1 : -1, sh); return; }
  if (k === 'Home') { e.preventDefault(); if (ctrl) { if (sh) extendTo(0, 0); else selectCell(0, 0); } else if (sh) extendTo(S.sel.er, 0); else selectCell(S.sel.r, 0); return; }
  if (k === 'End' && ctrl) { e.preventDefault(); const l = lastCell(); if (sh) extendTo(l.r, l.c); else selectCell(l.r, l.c); return; }
  if (k === 'F2' && e.shiftKey) { e.preventDefault(); if (ctrl) commands.newComment(); else commands.editNote(); return; }
  if (k === 'F2') { e.preventDefault(); startEdit(); return; }
  if (k === 'Delete') { e.preventDefault(); clear('contents'); return; }
  if (k === 'Backspace') { e.preventDefault(); startEdit({ replace: true }); return; }
  if (k === 'F9') { e.preventDefault(); commands.calcNow(); return; }
  if (k === 'F11' && sh) { e.preventDefault(); commands.addSheet(); return; }
  if (k === 'F3' && sh) { e.preventDefault(); commands.insertFunction(); return; }
  if (k === 'F5' && e.altKey) { e.preventDefault(); if (ctrl) (commands.refreshAllData || commands.pivotRefreshAll)(); else commands.pivotRefresh(); return; }
  if (k === 'F5' || (ctrl && k.toLowerCase() === 'g')) { e.preventDefault(); commands.goTo(); return; }
  if (k === ' ' && ctrl && !sh) { e.preventDefault(); const g = lastRange(); setSelection([{ r1: 0, c1: g.c1, r2: MAX_ROWS - 1, c2: g.c2 }], S.sel.r, S.sel.c, { keepAnchor: true, scroll: false }); return; }
  if (k === ' ' && sh && !ctrl) { e.preventDefault(); const g = lastRange(); setSelection([{ r1: g.r1, c1: 0, r2: g.r2, c2: MAX_COLS - 1 }], S.sel.r, S.sel.c, { keepAnchor: true, scroll: false }); return; }
  if (e.altKey && (k === '=' )) { e.preventDefault(); autoSum(); return; }
  if (ctrl) {
    const lk = k.toLowerCase();
    const map = {
      a: () => { const g = lastRange(); const reg = currentRegion(S.sel.r, S.sel.c); const same = g.r1 === reg.r1 && g.r2 === reg.r2 && g.c1 === reg.c1 && g.c2 === reg.c2; if (same || (reg.r1 === reg.r2 && reg.c1 === reg.c2 && S.wb.getValue(S.si, S.sel.r, S.sel.c) == null)) selectAll(); else setSelection([reg], S.sel.r, S.sel.c, { keepAnchor: true, scroll: false }); },
      z: () => commands.undo(), y: () => commands.redo(),
      b: () => toggleFont('b'), i: () => toggleFont('i'), u: () => toggleFont('u'), 5: () => toggleFont('s'), 2: () => toggleFont('b'), 3: () => toggleFont('i'), 4: () => toggleFont('u'),
      d: () => fillDir('down'), r: () => fillDir('right'),
      1: () => commands.formatCells?.(),
      '`': () => commands.toggleShowFormulas(),
      ';': () => insertNow(sh ? 'time' : 'date'), ':': () => insertNow('time'),
      '+': () => commands.insertDialog(), '=': () => commands.insertDialog(), '-': () => commands.deleteDialog(),
      f: () => commands.find?.(), h: () => commands.replace?.(),
      '0': () => (sh ? commands.unhideCols() : commands.hideCols()), 9: () => (sh ? commands.unhideRows() : commands.hideRows()),
    };
    // Ctrl+Shift+συμβολα μορφοποίησης αριθμών
    const shiftFmt = { '~': 'General', '!': '#,##0.00', '$': '$#,##0.00', '%': '0%', '^': '0.00E+00', '#': 'd-mmm-yy', '@': 'h:mm AM/PM' };
    if (sh && shiftFmt[k]) { e.preventDefault(); commands.setNumFmt(shiftFmt[k]); return; }
    if (sh && (lk === 'f' || lk === 'p')) { e.preventDefault(); commands.formatCells('font'); return; }
    if (sh && lk === 'l') { e.preventDefault(); commands.toggleFilter(); return; }
    if (!sh && (lk === 't' || lk === 'l')) { e.preventDefault(); commands.createTable(); return; }
    if (map[lk] && !(lk === 'c' || lk === 'x' || lk === 'v')) { e.preventDefault(); map[lk](); return; }
    if (sh && (k === '+' || k === '=')) { e.preventDefault(); commands.insertDialog(); return; }
    return; // Ctrl+C/X/V: χειρίζονται από τα συμβάντα copy/cut/paste
  }
}
function insertNow(kind) {
  const n = nowSerial(); const v = kind === 'date' ? Math.floor(n) : n - Math.floor(n);
  const t = kind === 'date' ? new Date().toISOString().slice(0, 10) : new Date().toTimeString().slice(0, 5);
  void v; startEdit({ replace: true, text: t });
}
export function initKeys() {
  const inp = $('#cellInput');
  inp.addEventListener('keydown', onKeyDown);
  // πληκτρολόγηση: ξεκινά επεξεργασία με ό,τι γράφτηκε (και με σύνθετους χαρακτήρες)
  inp.addEventListener('input', () => { if (!isEditing() && inp.value) { const t = inp.value; startEdit({ replace: true, text: t }); if (!isEditing()) inp.value = ''; } });
  inp.addEventListener('compositionstart', () => { if (!isEditing()) { /* το IME γράφει στο πλαίσιο· η επεξεργασία ξεκινά στο input */ } });
  inp.addEventListener('copy', (e) => { if (!isEditing()) onCopy(e); });
  inp.addEventListener('cut', (e) => { if (!isEditing()) onCopy(e, true); });
  inp.addEventListener('paste', (e) => { if (!isEditing()) onPaste(e); });
  // η εστίαση επιστρέφει στο πλέγμα όταν κλείνουν μενού/πεδία
  document.addEventListener('mouseup', () => { const a = document.activeElement; if (!isEditing() && (!a || a === document.body)) inp.focus(); });
  void sheet; void emit;
}
