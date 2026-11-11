// Ποντίκι στο πλέγμα: επιλογή κελιών/γραμμών/στηλών, Ctrl για πολλαπλές περιοχές, Shift για επέκταση,
// αλλαγή μεγέθους από τις επικεφαλίδες (διπλό κλικ = αυτόματη προσαρμογή), λαβή συμπλήρωσης, μενού περιβάλλοντος.
import { S, $, sheet, lastRange, emit, commands } from './state.js';
import { hit, geom, view, cellRect, render, scrollPos, setScroll, invalidateGeom, buttonAt } from './grid.js';
import { selectCell, selectRange, extendTo, setSelection } from './sel.js';
import { startEdit, commitEdit, gridPointer, isEditing } from './editor.js';
import { fillRange, autoFitCols, autoFitRows, setSize, finishFormatPainter } from './actions.js';
import { MAX_ROWS, MAX_COLS } from '../engine/address.js';
import { showContextMenu } from './menus.js';

let drag = null; let auto = null;
const pt = (e) => { const r = $('#gridScroll').getBoundingClientRect(); return { x: e.clientX - r.left, y: e.clientY - r.top }; };

/** Ζώνη κάτω από τον δείκτη (για τον κέρσορα): αλλαγή μεγέθους, λαβή συμπλήρωσης. */
function zoneAt(x, y) {
  const V = view(); const g = geom(); const z = S.zoom; const h = hit(x, y);
  if (h.zone === 'colhead') { const p = h.p; const right = p.x + g.cols.pos(h.c + 1) * z - p.baseX; const left = p.x + g.cols.pos(h.c) * z - p.baseX; if (Math.abs(x - right) <= 4) return { kind: 'resize-col', c: h.c }; if (Math.abs(x - left) <= 4 && h.c > 0) { let c = h.c - 1; while (c > 0 && g.cols.hidden(c)) c--; return { kind: 'resize-col', c }; } return { kind: 'colhead', c: h.c }; }
  if (h.zone === 'rowhead') { const p = h.p; const bot = p.y + g.rows.pos(h.r + 1) * z - p.baseY; const top = p.y + g.rows.pos(h.r) * z - p.baseY; if (Math.abs(y - bot) <= 3) return { kind: 'resize-row', r: h.r }; if (Math.abs(y - top) <= 3 && h.r > 0) { let r = h.r - 1; while (r > 0 && g.rows.hidden(r)) r--; return { kind: 'resize-row', r }; } return { kind: 'rowhead', r: h.r }; }
  if (h.zone === 'corner') return { kind: 'corner' };
  if (h.zone === 'outline') return { kind: 'outline', act: h.act };
  if (h.zone === 'gutter') return { kind: 'gutter' };
  // λαβή συμπλήρωσης
  const lr = lastRange(); if (!isEditing() && S.sel.ranges.length === 1 && lr.r2 < MAX_ROWS - 1 && lr.c2 < MAX_COLS - 1) { const rc = cellRect(lr.r2, lr.c2); const fx = rc.x + rc.w; const fy = rc.y + rc.h; if (Math.abs(x - fx) <= 5 && Math.abs(y - fy) <= 5) return { kind: 'fill' }; }
  void V; return { kind: 'cell', r: h.r, c: h.c };
}
function setCursor(k) { const s = $('#gridScroll'); s.className = 'grid-scroll' + (k === 'resize-col' ? ' resize-col' : k === 'resize-row' ? ' resize-row' : k === 'fill' ? ' over-fill' : k === 'colhead' ? ' over-head-col' : k === 'rowhead' ? ' over-head-row' : k === 'corner' ? ' over-corner' : ''); }

// Τα pointer events του Chromium έχουν detail = 0· το πλήθος κλικ μετριέται εδώ (διπλό κλικ = επεξεργασία/αυτόματο πλάτος).
let lastDown = { t: -1e9, x: 0, y: 0, n: 0 };
function clickCount(e, x, y) { const n = e.timeStamp - lastDown.t < 500 && Math.abs(x - lastDown.x) < 5 && Math.abs(y - lastDown.y) < 5 ? lastDown.n + 1 : 1; lastDown = { t: e.timeStamp, x, y, n }; return Math.max(e.detail || 0, n); }
function onDown(e) {
  if (e.button === 2) return; // δεξί κλικ: μενού
  const { x, y } = pt(e); const z = zoneAt(x, y); const clicks = clickCount(e, x, y);
  if (x > $('#gridScroll').clientWidth || y > $('#gridScroll').clientHeight) return; // γραμμές κύλισης
  e.preventDefault();
  if (z.kind === 'outline') { if (S.editing && !commitEdit(null)) return; commands.outlineAct?.(z.act); $('#cellInput').focus(); return; }
  if (z.kind === 'gutter') return;
  const keepFocus = () => (S.editing ? null : $('#cellInput').focus());
  // ενώ γράφεις τύπο: κλικ σε κελί = αναφορά
  if (S.editing && z.kind === 'cell' && gridPointer(z.r, z.c, 'down')) { drag = { kind: 'point' }; capture(e); return; }
  if (S.editing && !commitEdit(null)) return;
  keepFocus();
  // κουμπιά μέσα στο πλέγμα (φίλτρα, λίστες επικύρωσης)
  { const b = buttonAt(x, y); if (b) { if (b.select) selectCell(b.select.r, b.select.c, { scroll: false }); b.onClick(b); return; } }
  switch (z.kind) {
    case 'corner': setSelection([{ r1: 0, c1: 0, r2: MAX_ROWS - 1, c2: MAX_COLS - 1 }], S.sel.r, S.sel.c, { keepAnchor: true, scroll: false }); return;
    case 'resize-col': case 'resize-row': {
      const axis = z.kind === 'resize-col' ? 'col' : 'row'; const i = axis === 'col' ? z.c : z.r; const g = geom();
      if (clicks >= 2) { const sel = lastRange(); const all = axis === 'col' ? sel.r1 === 0 && sel.r2 === MAX_ROWS - 1 && i >= sel.c1 && i <= sel.c2 : sel.c1 === 0 && sel.c2 === MAX_COLS - 1 && i >= sel.r1 && i <= sel.r2; const list = all ? Array.from({ length: (axis === 'col' ? sel.c2 - sel.c1 : sel.r2 - sel.r1) + 1 }, (_, k) => (axis === 'col' ? sel.c1 : sel.r1) + k) : [i]; if (axis === 'col') autoFitCols(list); else autoFitRows(list); return; }
      drag = { kind: axis, i, start: axis === 'col' ? x : y, size: (axis === 'col' ? g.cols.size(i) : g.rows.size(i)) }; capture(e); return;
    }
    case 'colhead': {
      if (e.shiftKey) { extendTo(MAX_ROWS - 1, z.c); S.sel.ranges[S.sel.ranges.length - 1].r1 = 0; render(); return; }
      selectRange(0, z.c, MAX_ROWS - 1, z.c, { add: e.ctrlKey, ar: topVisibleRow(), ac: z.c, scroll: false }); drag = { kind: 'cols', c: z.c }; capture(e); return;
    }
    case 'rowhead': {
      if (e.shiftKey) { extendTo(z.r, MAX_COLS - 1); S.sel.ranges[S.sel.ranges.length - 1].c1 = 0; render(); return; }
      selectRange(z.r, 0, z.r, MAX_COLS - 1, { add: e.ctrlKey, ar: z.r, ac: leftVisibleCol(), scroll: false }); drag = { kind: 'rows', r: z.r }; capture(e); return;
    }
    case 'fill': { const lr = lastRange(); drag = { kind: 'fill', src: { ...lr }, dst: { ...lr } }; capture(e); return; }
    default: {
      if (e.shiftKey) { extendTo(z.r, z.c, { scroll: false }); drag = { kind: 'cells' }; capture(e); return; }
      if (e.ctrlKey) { selectRange(z.r, z.c, z.r, z.c, { add: true, scroll: false }); drag = { kind: 'cells' }; capture(e); return; }
      if (clicks >= 2) { selectCell(z.r, z.c, { scroll: false }); if (commands.pivotDrill?.(z.r, z.c)) return; startEdit(); return; }
      selectCell(z.r, z.c, { scroll: false }); drag = { kind: 'cells' }; capture(e);
    }
  }
}
const topVisibleRow = () => hit(view().hw + 1, view().hh + view().fh + 1).r ?? 0;
const leftVisibleCol = () => hit(view().hw + view().fw + 1, view().hh + 1).c ?? 0;
function capture(e) { $('#gridScroll').setPointerCapture?.(e.pointerId); }

function onMove(e) {
  const { x, y } = pt(e);
  if (!drag) { setCursor(zoneAt(x, y).kind); return; }
  autoScroll(x, y);
  dragTo(x, y, e);
}
function dragTo(x, y, e) {
  const V = view(); const cx = Math.max(V.hw + 1, Math.min(V.W - 1, x)); const cy = Math.max(V.hh + 1, Math.min(V.H - 1, y));
  const h = hit(cx, cy);
  switch (drag.kind) {
    case 'point': gridPointer(h.r, h.c, 'move'); break;
    case 'cells': extendTo(h.r, h.c, { scroll: false }); break;
    case 'cols': { const c = hit(cx, V.hh + 1).c; S.sel.ranges[S.sel.ranges.length - 1] = { r1: 0, r2: MAX_ROWS - 1, c1: Math.min(drag.c, c), c2: Math.max(drag.c, c) }; emit('selection'); render(); break; }
    case 'rows': { const r = hit(V.hw + 1, cy).r; S.sel.ranges[S.sel.ranges.length - 1] = { c1: 0, c2: MAX_COLS - 1, r1: Math.min(drag.r, r), r2: Math.max(drag.r, r) }; emit('selection'); render(); break; }
    case 'col': case 'row': {
      const d = (drag.kind === 'col' ? x : y) - drag.start; const px = Math.max(0, Math.round(drag.size + d / S.zoom));
      const m = drag.kind === 'col' ? sheet().cols : sheet().rows; const cur = { ...(m.get(drag.i) || {}) }; if (drag.kind === 'col') cur.w = px; else cur.h = px; m.set(drag.i, cur); drag.live = px;
      invalidateGeom(); render(); showSizeTip(e, drag.kind, px); break;
    }
    case 'fill': {
      const s = drag.src; const dr = h.r > s.r2 ? h.r - s.r2 : h.r < s.r1 ? h.r - s.r1 : 0; const dc = h.c > s.c2 ? h.c - s.c2 : h.c < s.c1 ? h.c - s.c1 : 0;
      let dst = { ...s }; if (Math.abs(dr) >= Math.abs(dc) && dr) { if (dr > 0) dst.r2 = h.r; else dst.r1 = h.r; } else if (dc) { if (dc > 0) dst.c2 = h.c; else dst.c1 = h.c; }
      drag.dst = dst; S.highlights = dst.r1 !== s.r1 || dst.r2 !== s.r2 || dst.c1 !== s.c1 || dst.c2 !== s.c2 ? [{ si: S.si, ...dst, color: '#7a7a7a', active: true }] : []; render(); break;
    }
  }
}
let tipEl = null;
function showSizeTip(e, kind, px) { tipEl ||= Object.assign(document.createElement('div'), { className: 'fn-tip' }); document.body.appendChild(tipEl); tipEl.style.position = 'fixed'; tipEl.style.left = e.clientX + 12 + 'px'; tipEl.style.top = e.clientY - 28 + 'px'; tipEl.hidden = false; tipEl.textContent = kind === 'col' ? `Πλάτος: ${(px / 7).toFixed(2)} (${px} pixel)` : `Ύψος: ${(px * 0.75).toFixed(2)} (${px} pixel)`; }
function onUp(e) {
  stopAuto(); if (!drag) return; const d = drag; drag = null; if (tipEl) tipEl.hidden = true;
  if (d.kind === 'point') { gridPointer(0, 0, 'up'); return; }
  if (d.kind === 'col' || d.kind === 'row') {
    const axis = d.kind; const px = d.live; if (px == null) return;
    // επαναφορά της ζωντανής αλλαγής και καταγραφή μέσω του εγγράφου (για αναίρεση) — σε όλες τις επιλεγμένες στήλες/γραμμές
    const m = axis === 'col' ? sheet().cols : sheet().rows; const cur = { ...(m.get(d.i) || {}) }; if (axis === 'col') cur.w = d.size; else cur.h = d.size; if (d.size === (axis === 'col' ? 64 : 20)) { delete cur.w; delete cur.h; } if (Object.keys(cur).length) m.set(d.i, cur); else m.delete(d.i);
    const sel = lastRange(); const whole = axis === 'col' ? sel.r1 === 0 && sel.r2 === MAX_ROWS - 1 && d.i >= sel.c1 && d.i <= sel.c2 : sel.c1 === 0 && sel.c2 === MAX_COLS - 1 && d.i >= sel.r1 && d.i <= sel.r2;
    if (!whole) { const save = S.sel.ranges; S.sel.ranges = [axis === 'col' ? { r1: 0, r2: 0, c1: d.i, c2: d.i } : { r1: d.i, r2: d.i, c1: 0, c2: 0 }]; setSize(axis, px); S.sel.ranges = save; }
    else setSize(axis, px);
    if (px === 0) { /* μηδενικό μέγεθος = απόκρυψη */ }
    invalidateGeom(); render(); return;
  }
  if (d.kind === 'fill') { S.highlights = []; const s = d.src; const t = d.dst; if (t.r1 !== s.r1 || t.r2 !== s.r2 || t.c1 !== s.c1 || t.c2 !== s.c2) fillRange(s, t, { copy: e.ctrlKey }); render(); return; }
  if (S.painter) finishFormatPainter();
}
/* ---------- αυτόματη κύλιση όταν σέρνεις έξω από το πλέγμα ---------- */
function autoScroll(x, y) {
  const V = view(); const dx = x < V.hw + V.fw ? -1 : x > V.W - 4 ? 1 : 0; const dy = y < V.hh + V.fh ? -1 : y > V.H - 4 ? 1 : 0;
  if (!dx && !dy) return stopAuto();
  if (drag && (drag.kind === 'col' || drag.kind === 'row')) return;
  if (auto) { auto.dx = dx; auto.dy = dy; auto.x = x; auto.y = y; return; }
  auto = { dx, dy, x, y, t: setInterval(() => { const p = scrollPos(); setScroll(p.x + auto.dx * 30, p.y + auto.dy * 24); if (drag) dragTo(auto.x, auto.y, {}); }, 40) };
}
function stopAuto() { if (auto) { clearInterval(auto.t); auto = null; } }

export function initMouse() {
  const s = $('#gridScroll');
  s.addEventListener('pointerdown', onDown); s.addEventListener('pointermove', onMove); s.addEventListener('pointerup', onUp); s.addEventListener('pointercancel', onUp);
  s.addEventListener('contextmenu', (e) => {
    e.preventDefault(); const { x, y } = pt(e); const h = hit(x, y);
    if (S.editing) return;
    // δεξί κλικ έξω από την επιλογή: επιλέγει το κελί/τη στήλη/τη γραμμή
    const inSel = (r, c) => S.sel.ranges.some((g) => r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2);
    if (h.zone === 'cell' && !inSel(h.r, h.c)) selectCell(h.r, h.c, { scroll: false });
    if (h.zone === 'colhead' && !S.sel.ranges.some((g) => g.r1 === 0 && g.r2 === MAX_ROWS - 1 && h.c >= g.c1 && h.c <= g.c2)) selectRange(0, h.c, MAX_ROWS - 1, h.c, { scroll: false, ar: S.sel.r });
    if (h.zone === 'rowhead' && !S.sel.ranges.some((g) => g.c1 === 0 && g.c2 === MAX_COLS - 1 && h.r >= g.r1 && h.r <= g.r2)) selectRange(h.r, 0, h.r, MAX_COLS - 1, { scroll: false, ac: S.sel.c });
    $('#cellInput').focus();
    showContextMenu(e.clientX, e.clientY, h.zone);
  });
  s.addEventListener('wheel', (e) => { if (e.ctrlKey) { e.preventDefault(); emit('zoomBy', e.deltaY < 0 ? 0.1 : -0.1); } }, { passive: false });
  s.addEventListener('dblclick', (e) => e.preventDefault());
}
