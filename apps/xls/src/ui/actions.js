// Ενέργειες πάνω στην επιλογή: μορφοποίηση, πρόχειρο, εισαγωγή/διαγραφή, συμπλήρωση, απαλοιφή, αυτόματη άθροιση, μεγέθη.
import { denied, lockedIn, isProtected } from './guard.js';
import { S, sheet, lastRange, emit, toast, commands } from './state.js';
import { selectRange, selectCell, currentRegion, dataChanged } from './sel.js';
import { invalidateGeom, render, geom, displayText } from './grid.js';
import { startEdit } from './editor.js';
import { intern, merge, styleAt, styleIndexAt, cssFont } from '../core/styles.js';
import { fillSeries, setDateTest } from '../core/fill.js';
import { MAX_ROWS, MAX_COLS, colName, key, keyRow, keyCol } from '../engine/address.js';
import { offsetRefs, moveRefs } from '../engine/refedit.js';
import { isDateFormat } from '../engine/numfmt.js';
import { pivotsHit } from '../core/pivot.js';
const PIVOT_MSG = 'Δεν μπορείτε να αλλάξετε αυτό το τμήμα ενός συγκεντρωτικού πίνακα.';

const snapSel = () => ({ ...S.sel, ranges: S.sel.ranges.map((x) => ({ ...x })) });
const isFullCols = (g) => g.r1 === 0 && g.r2 === MAX_ROWS - 1;
const isFullRows = (g) => g.c1 === 0 && g.c2 === MAX_COLS - 1;
const cellData = (si, r, c) => { const x = S.wb.sheets[si].cells.get(key(r, c)); return x ? { v: x.v, f: x.f, s: x.s, q: x.q } : null; };
setDateTest((d) => { const st = S.wb.styles[d.s || 0] || {}; return !!(st.numFmt && isDateFormat(st.numFmt)); });
function done() { dataChanged(); emit('changed'); emit('selection'); render(); }

/* ======================= Στυλ ======================= */
/** Εφαρμογή «μπαλώματος» στυλ σε όλη την επιλογή (ή σε συγκεκριμένα κελιά). */
export function applyStyle(patch, cells = null) {
  if (denied('formatCells')) return;
  const sh = sheet(); const si = S.si; const map = new Map(); const getIdx = (old) => { if (!map.has(old)) map.set(old, intern(S.wb, merge(S.wb.styles[old] || {}, patch))); return map.get(old); };
  S.doc.change('Μορφοποίηση', () => {
    if (cells) { for (const [r, c] of cells) S.doc.styleCell(si, r, c, getIdx(styleIndexAt(sh, r, c))); return; }
    for (const g of S.sel.ranges) {
      if (isFullCols(g) || isFullRows(g)) {
        // ολόκληρες στήλες/γραμμές: στυλ στη στήλη/γραμμή + στα υπάρχοντα κελιά της
        if (isFullCols(g)) for (let c = g.c1; c <= g.c2; c++) S.doc.setLine(si, 'col', c, { s: getIdx(sh.cols.get(c)?.s || 0) });
        else for (let r = g.r1; r <= g.r2; r++) S.doc.setLine(si, 'row', r, { s: getIdx(sh.rows.get(r)?.s || 0) });
        for (const k of [...sh.cells.keys()]) { const r = keyRow(k); const c = keyCol(k); if (r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2) S.doc.styleCell(si, r, c, getIdx(sh.cells.get(k).s || 0)); }
        if (isFullCols(g)) for (const [r, row] of sh.rows) if (row.s != null) for (let c = g.c1; c <= g.c2; c++) if (!sh.cells.has(key(r, c))) S.doc.styleCell(si, r, c, getIdx(row.s));
        continue;
      }
      for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) S.doc.styleCell(si, r, c, getIdx(styleIndexAt(sh, r, c)));
    }
  }, snapSel());
  done();
}
const activeStyle = () => styleAt(S.wb, sheet(), S.sel.r, S.sel.c);
export const toggleFont = (k) => { const cur = !!activeStyle().font?.[k]; applyStyle({ font: { [k]: cur ? null : true } }); };
export const setAlignH = (h) => applyStyle({ align: { h: activeStyle().align?.h === h ? null : h } });
export const setAlignV = (v) => applyStyle({ align: { v } });
export const toggleWrap = () => applyStyle({ align: { wrap: activeStyle().align?.wrap ? null : true } });
export function indent(d) { const cur = activeStyle().align?.indent || 0; const n = Math.max(0, Math.min(15, cur + d)); applyStyle({ align: { indent: n || null, h: n ? (activeStyle().align?.h === 'right' ? 'right' : 'left') : activeStyle().align?.h } }); }
export function fontSize(delta, abs) {
  const SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72]; const cur = activeStyle().font?.size || 11;
  let n = abs ?? (delta > 0 ? SIZES.find((x) => x > cur) ?? cur + 4 : [...SIZES].reverse().find((x) => x < cur) ?? Math.max(1, cur - 1));
  applyStyle({ font: { size: n === 11 ? null : n } }); autoRowsForSelection();
}
export function setNumFmt(fmt) { applyStyle({ numFmt: fmt === 'General' ? null : fmt }); }
/** Αύξηση/μείωση δεκαδικών στη μορφή του ενεργού κελιού. */
export function decimals(d) {
  let f = activeStyle().numFmt;
  if (!f || f === 'General') { const v = S.wb.getValue(S.si, S.sel.r, S.sel.c); const dec = typeof v === 'number' ? Math.min(10, (String(v).split('.')[1] || '').length) : 0; f = dec ? '0.' + '0'.repeat(dec) : '0'; }
  const sections = f.split(';').map((sec) => {
    if (d > 0) { if (/0\.0*/.test(sec)) return sec.replace(/0(\.0*)?(?![\d.])/, (m) => (m.includes('.') ? m + '0' : m + '.0')); return sec.replace(/0(?!.*0)/, '0.0'); }
    return sec.replace(/\.0(0*)(?![\d])/, (m, rest) => (rest ? '.' + rest : ''));
  });
  setNumFmt(sections.join(';'));
}
const BORDER_THIN = { style: 'thin', color: '#000000' };
/** Περιγράμματα: all, outside, none, top, bottom, left, right, thickBox, doubleBottom, thickBottom. */
export function borders(kind, line = BORDER_THIN) {
  if (denied('formatCells')) return;
  const sh = sheet(); const si = S.si;
  S.doc.change('Περιγράμματα', () => {
    for (const g of S.sel.ranges) {
      if (isFullCols(g) || isFullRows(g)) continue;
      for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) {
        const st = S.wb.styles[styleIndexAt(sh, r, c)] || {}; const b = { ...(st.border || {}) };
        const top = r === g.r1; const bot = r === g.r2; const lef = c === g.c1; const rig = c === g.c2;
        switch (kind) {
          case 'none': delete b.t; delete b.b; delete b.l; delete b.r; break;
          case 'all': b.t = b.b = b.l = b.r = line; break;
          case 'outside': if (top) b.t = line; if (bot) b.b = line; if (lef) b.l = line; if (rig) b.r = line; break;
          case 'thickBox': { const t = { style: 'medium', color: line.color }; if (top) b.t = t; if (bot) b.b = t; if (lef) b.l = t; if (rig) b.r = t; break; }
          case 'top': if (top) b.t = line; break; case 'bottom': if (bot) b.b = line; break; case 'left': if (lef) b.l = line; break; case 'right': if (rig) b.r = line; break;
          case 'doubleBottom': if (bot) b.b = { style: 'double', color: line.color }; break;
          case 'thickBottom': if (bot) b.b = { style: 'medium', color: line.color }; break;
        }
        const ns = { ...st, border: Object.keys(b).length ? b : undefined }; if (!ns.border) delete ns.border;
        S.doc.styleCell(si, r, c, intern(S.wb, ns));
      }
    }
  }, snapSel());
  done();
}

/* ======================= Πρόχειρο ======================= */
let clipSeq = 0; let internal = null;
/** Δεδομένα της επιλογής για αντιγραφή (μόνο μία περιοχή, όπως στο Excel). */
function grab() {
  if (S.sel.ranges.length > 1) return grabMulti();
  let g = { ...lastRange() }; const u = sheet().usedRange();
  if (isFullCols(g) || isFullRows(g)) { if (!u) return null; g = { r1: g.r1, c1: g.c1, r2: Math.min(g.r2, u.r2), c2: Math.min(g.c2, u.c2) }; }
  if ((g.r2 - g.r1 + 1) * (g.c2 - g.c1 + 1) > 2_000_000) { toast('Η περιοχή είναι πολύ μεγάλη για αντιγραφή.'); return null; }
  const cells = []; for (let r = g.r1; r <= g.r2; r++) { const row = []; for (let c = g.c1; c <= g.c2; c++) row.push(cellData(S.si, r, c)); cells.push(row); }
  const sh = sheet(); const inside = (m) => m.r1 >= g.r1 && m.r2 <= g.r2 && m.c1 >= g.c1 && m.c2 <= g.c2;
  const merges = sh.merges.filter(inside).map((m) => ({ ...m }));
  // κανόνες μορφοποίησης υπό όρους που αγγίζουν την περιοχή (αντιγράφονται μαζί με τη μορφή, όπως στο Excel)
  const cf = []; for (const rule of sh.cf) { const parts = rule.ranges.map((x) => ({ r1: Math.max(x.r1, g.r1), c1: Math.max(x.c1, g.c1), r2: Math.min(x.r2, g.r2), c2: Math.min(x.c2, g.c2) })).filter((x) => x.r1 <= x.r2 && x.c1 <= x.c2); if (parts.length) cf.push({ rule: JSON.parse(JSON.stringify(rule)), parts }); }
  return { g, cells, merges, cf, coords: Array.from({ length: g.r2 - g.r1 + 1 }, (_, i) => Array.from({ length: g.c2 - g.c1 + 1 }, (_, j) => [g.r1 + i, g.c1 + j])) };
}
/**
 * Πολλαπλή επιλογή (Ctrl): όπως στο Excel, αντιγράφεται όταν οι περιοχές έχουν τις ίδιες γραμμές (ενώνονται οι στήλες)
 * ή τις ίδιες στήλες (ενώνονται οι γραμμές). Στην επικόλληση μπαίνουν συνεχόμενα.
 */
function grabMulti() {
  const rs = S.sel.ranges.map((x) => ({ ...x })); const u = sheet().usedRange() || { r2: 0, c2: 0 };
  for (const g of rs) { if (isFullCols(g)) g.r2 = Math.min(g.r2, u.r2); if (isFullRows(g)) g.c2 = Math.min(g.c2, u.c2); }
  const sameRows = rs.every((g) => g.r1 === rs[0].r1 && g.r2 === rs[0].r2); const sameCols = rs.every((g) => g.c1 === rs[0].c1 && g.c2 === rs[0].c2);
  if (!sameRows && !sameCols) { toast('Αυτή η ενέργεια δεν λειτουργεί σε πολλαπλές επιλογές με διαφορετικές γραμμές και στήλες.'); return null; }
  let rows; let cols;
  if (sameRows) { rows = []; for (let r = rs[0].r1; r <= rs[0].r2; r++) rows.push(r); cols = [...new Set(rs.sort((a, b) => a.c1 - b.c1).flatMap((g) => Array.from({ length: g.c2 - g.c1 + 1 }, (_, i) => g.c1 + i)))]; }
  else { cols = []; for (let c = rs[0].c1; c <= rs[0].c2; c++) cols.push(c); rows = [...new Set(rs.sort((a, b) => a.r1 - b.r1).flatMap((g) => Array.from({ length: g.r2 - g.r1 + 1 }, (_, i) => g.r1 + i)))]; }
  if (rows.length * cols.length > 2_000_000) { toast('Η περιοχή είναι πολύ μεγάλη για αντιγραφή.'); return null; }
  const coords = rows.map((r) => cols.map((c) => [r, c]));
  const cells = coords.map((row) => row.map(([r, c]) => cellData(S.si, r, c)));
  const last = lastRange(); return { g: { ...last }, cells, merges: [], cf: [], coords, multi: true };
}
function textOf(coords) {
  const sh = sheet(); const lines = [];
  for (const cr of coords) { const row = []; for (const [r, c] of cr) { const v = S.wb.getValue(S.si, r, c); const st = styleAt(S.wb, sh, r, c); let t = v == null ? '' : displayText(v, st, 1e6, cssFont(st)).text; if (/[\t\n"]/.test(t)) t = '"' + t.replace(/"/g, '""') + '"'; row.push(t); } lines.push(row.join('\t')); }
  return lines.join('\r\n') + '\r\n';
}
function htmlOf(coords, id) {
  const sh = sheet(); const esc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
  let h = `<table data-xls-clip="${id}" style="border-collapse:collapse">`;
  for (const cr of coords) { h += '<tr>'; for (const [r, c] of cr) { const v = S.wb.getValue(S.si, r, c); const st = styleAt(S.wb, sh, r, c); const t = v == null ? '' : displayText(v, st, 1e6, cssFont(st)).text; const css = [st.font?.b ? 'font-weight:bold' : '', st.font?.i ? 'font-style:italic' : '', st.font?.color ? `color:${st.font.color}` : '', st.fill?.color ? `background:${st.fill.color}` : '', typeof v === 'number' ? 'text-align:right' : ''].filter(Boolean).join(';'); h += `<td${css ? ` style="${css}"` : ''}>${esc(t)}</td>`; } h += '</tr>'; }
  return h + '</table>';
}
/** Χειριστής του συμβάντος copy/cut (από το πληκτρολόγιο ή το μενού). */
export function onCopy(e, cut = false) {
  if (cut && S.sel.ranges.length > 1) { e?.preventDefault?.(); toast('Η αποκοπή δεν λειτουργεί σε πολλαπλές επιλογές (όπως και στο Excel). Χρησιμοποιήστε αντιγραφή.'); return; }
  const d = grab(); if (!d) return;
  const id = `${Date.now()}-${++clipSeq}`; internal = { id, si: S.si, ...d, cut };
  const text = textOf(d.coords); const html = htmlOf(d.coords, id);
  if (e?.clipboardData) { e.preventDefault(); e.clipboardData.setData('text/plain', text); e.clipboardData.setData('text/html', html); }
  else if (navigator.clipboard?.write) navigator.clipboard.write([new ClipboardItem({ 'text/plain': new Blob([text], { type: 'text/plain' }), 'text/html': new Blob([html], { type: 'text/html' }) })]).catch(() => navigator.clipboard.writeText(text));
  S.copy = { si: S.si, ...d.g, cut }; render();
}
/** Επικόλληση. mode: 'all' | 'values' | 'formulas' | 'formats' | 'transpose' */
export async function onPaste(e, mode = 'all') {
  if (lockedIn(S.sel.ranges)) { e?.preventDefault?.(); return; }
  if (pivotsHit(S.wb, S.si, [{ r1: S.sel.r, c1: S.sel.c, r2: S.sel.r, c2: S.sel.c }, ...S.sel.ranges]).partial.length + pivotsHit(S.wb, S.si, [{ r1: S.sel.r, c1: S.sel.c, r2: S.sel.r, c2: S.sel.c }]).full.length) { e?.preventDefault?.(); toast(PIVOT_MSG); return; }
  let html = ''; let text = '';
  if (e?.clipboardData) { e.preventDefault(); html = e.clipboardData.getData('text/html'); text = e.clipboardData.getData('text/plain'); }
  else { try { const items = await navigator.clipboard.read(); for (const it of items) { if (it.types.includes('text/html')) html = await (await it.getType('text/html')).text(); if (it.types.includes('text/plain')) text = await (await it.getType('text/plain')).text(); } } catch { try { text = await navigator.clipboard.readText(); } catch { toast('Χρησιμοποίησε Ctrl+V για επικόλληση.'); return; } } }
  const m = /data-xls-clip="([^"]+)"/.exec(html);
  if (m && internal && internal.id === m[1]) return pasteInternal(internal, mode);
  let rows = html ? parseHtmlTable(html) : null; if (!rows) rows = parseTSV(text);
  if (!rows.length) return;
  if (mode === 'transpose') rows = rows[0].map((_, c) => rows.map((r) => r[c] ?? ''));
  const g = lastRange(); const si = S.si;
  S.doc.change('Επικόλληση', () => { rows.forEach((row, i) => row.forEach((t, j) => S.doc.input(si, g.r1 + i, g.c1 + j, t))); }, snapSel());
  selectRange(g.r1, g.c1, g.r1 + rows.length - 1, g.c1 + Math.max(...rows.map((r) => r.length)) - 1, { scroll: false });
  done();
}
function parseTSV(text) {
  if (!text) return []; text = text.replace(/\r\n?/g, '\n'); if (text.endsWith('\n')) text = text.slice(0, -1);
  const rows = []; let row = []; let cur = ''; let q = false;
  for (let i = 0; i < text.length; i++) { const ch = text[i]; if (q) { if (ch === '"') { if (text[i + 1] === '"') { cur += '"'; i++; } else q = false; } else cur += ch; continue; } if (ch === '"' && cur === '') { q = true; continue; } if (ch === '\t') { row.push(cur); cur = ''; continue; } if (ch === '\n') { row.push(cur); rows.push(row); row = []; cur = ''; continue; } cur += ch; }
  row.push(cur); rows.push(row); return rows;
}
function parseHtmlTable(html) {
  try {
    const doc = new DOMParser().parseFromString(html, 'text/html'); const t = doc.querySelector('table'); if (!t) return null;
    const rows = []; const span = []; let r = 0;
    for (const tr of t.querySelectorAll('tr')) { const row = rows[r] ||= []; let c = 0; for (const td of tr.querySelectorAll('td,th')) { while (row[c] !== undefined) c++; const txt = (td.innerText ?? td.textContent).replace(/ /g, ' ').trim(); const cs = +td.colSpan || 1; const rs = +td.rowSpan || 1; for (let i = 0; i < rs; i++) for (let j = 0; j < cs; j++) { const rr = rows[r + i] ||= []; rr[c + j] = i || j ? '' : txt; } c += cs; } r++; }
    void span; return rows.map((x) => Array.from(x, (v) => v ?? ''));
  } catch { return null; }
}
function pasteInternal(clip, mode) {
  const dst = lastRange(); const si = S.si; const H = clip.cells.length; const W = clip.cells[0].length;
  const tr = mode === 'transpose'; const h = tr ? W : H; const w = tr ? H : W;
  // επανάληψη όταν ο προορισμός είναι πολλαπλάσιο της πηγής
  const reps = (dst.r2 - dst.r1 + 1) % h === 0 && (dst.c2 - dst.c1 + 1) % w === 0 && (dst.r2 - dst.r1 + 1 > h || dst.c2 - dst.c1 + 1 > w) ? [(dst.r2 - dst.r1 + 1) / h, (dst.c2 - dst.c1 + 1) / w] : [1, 1];
  if (clip.cut) return pasteCut(clip, dst);
  S.doc.change('Επικόλληση', () => {
    for (let a = 0; a < reps[0]; a++) for (let b = 0; b < reps[1]; b++) for (let i = 0; i < H; i++) for (let j = 0; j < W; j++) {
      const d = clip.cells[i][j]; const r = dst.r1 + a * h + (tr ? j : i); const c = dst.c1 + b * w + (tr ? i : j); if (r >= MAX_ROWS || c >= MAX_COLS) continue;
      const [sr, sc] = clip.coords ? clip.coords[i][j] : [clip.g.r1 + i, clip.g.c1 + j]; // θέση της πηγής (και στην πολλαπλή επιλογή)
      const dr = r - sr; const dc = c - sc;
      if (mode === 'formats') { S.doc.styleCell(si, r, c, d?.s || 0); continue; }
      if (mode === 'values') { const v = S.wb.getValue(clip.si, sr, sc); const cur = cellData(si, r, c); S.doc.put(si, r, c, v == null && !cur?.s ? null : { v: v && typeof v === 'object' && !v.code ? null : v, s: cur?.s }); continue; }
      if (!d) { S.doc.put(si, r, c, null); continue; }
      const nd = { ...d }; if (nd.f != null) nd.f = offsetRefs(nd.f, dr, dc);
      if (mode === 'formulas') nd.s = cellData(si, r, c)?.s;
      S.doc.put(si, r, c, nd);
    }
    // συγχωνεύσεις και μορφοποίηση υπό όρους της πηγής (όχι στην αντιμετάθεση)
    if ((mode === 'all' || mode === 'formats') && !tr) {
      const sh = sheet(); const dR = dst.r1 - clip.g.r1; const dC = dst.c1 - clip.g.c1; const area = { r1: dst.r1, c1: dst.c1, r2: dst.r1 + h * reps[0] - 1, c2: dst.c1 + w * reps[1] - 1 };
      if (clip.merges?.length || sh.merges.some((m) => !(m.r2 < area.r1 || m.r1 > area.r2 || m.c2 < area.c1 || m.c1 > area.c2))) {
        S.doc.capturePart(si, 'merges');
        sh.merges = sh.merges.filter((m) => m.r2 < area.r1 || m.r1 > area.r2 || m.c2 < area.c1 || m.c1 > area.c2);
        for (let a = 0; a < reps[0]; a++) for (let b = 0; b < reps[1]; b++) for (const m of clip.merges || []) sh.merges.push({ r1: m.r1 + dR + a * h, c1: m.c1 + dC + b * w, r2: m.r2 + dR + a * h, c2: m.c2 + dC + b * w });
      }
      if (clip.cf?.length && !(clip.si === si && dR === 0 && dC === 0)) {
        S.doc.capturePart(si, 'cf');
        for (const { rule, parts } of clip.cf) {
          const ranges = []; for (let a = 0; a < reps[0]; a++) for (let b = 0; b < reps[1]; b++) for (const x of parts) ranges.push({ r1: x.r1 + dR + a * h, c1: x.c1 + dC + b * w, r2: x.r2 + dR + a * h, c2: x.c2 + dC + b * w });
          const nr = { ...rule, ranges }; const ob = rule.ranges[0]; const nb = ranges[0];
          if (rule.formulas) nr.formulas = rule.formulas.map((f) => (f == null ? f : offsetRefs(String(f), nb.r1 - ob.r1, nb.c1 - ob.c1)));
          sh.cf = [nr, ...sh.cf];
        }
      }
    }
  }, snapSel());
  selectRange(dst.r1, dst.c1, dst.r1 + h * reps[0] - 1, dst.c1 + w * reps[1] - 1, { scroll: false }); done();
}
/** Αποκοπή + επικόλληση: μετακίνηση κελιών· οι τύποι που δείχνουν στην πηγή ακολουθούν. */
function pasteCut(clip, dst) {
  const H = clip.cells.length; const W = clip.cells[0].length; const dr = dst.r1 - clip.g.r1; const dc = dst.c1 - clip.g.c1; const si = S.si;
  const srcName = S.wb.sheets[clip.si].name; const dstName = sheet().name;
  S.doc.change('Μετακίνηση', () => {
    for (let i = 0; i < H; i++) for (let j = 0; j < W; j++) if (clip.cells[i][j]) S.doc.put(clip.si, clip.g.r1 + i, clip.g.c1 + j, null);
    for (let i = 0; i < H; i++) for (let j = 0; j < W; j++) S.doc.put(si, dst.r1 + i, dst.c1 + j, clip.cells[i][j]);
    // ενημέρωση αναφορών σε όλο το βιβλίο
    S.wb.sheets.forEach((sh, s) => { for (const [k, cell] of [...sh.cells]) { if (cell.f == null) continue; const inMoved = s === si && keyRow(k) >= dst.r1 && keyRow(k) < dst.r1 + H && keyCol(k) >= dst.c1 && keyCol(k) < dst.c1 + W; const nf = moveRefs(cell.f, { ownSheet: inMoved ? srcName : sh.name, sheet: srcName, r1: clip.g.r1, c1: clip.g.c1, r2: clip.g.r2, c2: clip.g.c2, dr, dc, toSheet: clip.si !== si ? dstName : null }); if (nf !== cell.f) S.doc.put(s, keyRow(k), keyCol(k), { ...cellData(s, keyRow(k), keyCol(k)), f: nf }); } });
  }, snapSel());
  internal = null; S.copy = null; selectRange(dst.r1, dst.c1, dst.r1 + H - 1, dst.c1 + W - 1, { scroll: false }); done();
}
export function clearCopy() { if (S.copy) { S.copy = null; render(); } }

/* ======================= Απαλοιφή / διαγραφή ======================= */
/** what: 'contents' | 'formats' | 'all' */
export function clear(what = 'contents') {
  if (what === 'formats' ? denied('formatCells') : lockedIn(S.sel.ranges)) return;
  const sh = sheet(); const si = S.si;
  if (what !== 'formats') { const hit = pivotsHit(S.wb, si, S.sel.ranges); if (hit.partial.length) { toast(PIVOT_MSG); return; } if (hit.full.length) commands.deletePivots?.(hit.full); }
  S.doc.change(what === 'contents' ? 'Διαγραφή' : 'Απαλοιφή', () => {
    for (const g of S.sel.ranges) {
      const keys = []; for (const k of sh.cells.keys()) { const r = keyRow(k); const c = keyCol(k); if (r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2) keys.push(k); }
      for (const k of keys) { const r = keyRow(k); const c = keyCol(k); const d = cellData(si, r, c); if (what === 'contents') S.doc.put(si, r, c, d?.s ? { v: null, s: d.s } : null); else if (what === 'formats') S.doc.styleCell(si, r, c, 0); else S.doc.put(si, r, c, null); }
      if (what !== 'contents' && (isFullCols(g) || isFullRows(g))) { if (isFullCols(g)) for (let c = g.c1; c <= g.c2; c++) S.doc.setLine(si, 'col', c, { s: null }); else for (let r = g.r1; r <= g.r2; r++) S.doc.setLine(si, 'row', r, { s: null }); }
    }
    // «Απαλοιφή μορφών/όλων»: και συγχωνεύσεις και μορφοποίηση υπό όρους της περιοχής
    if (what !== 'contents') {
      const hit = (m) => S.sel.ranges.some((g) => !(m.r2 < g.r1 || m.r1 > g.r2 || m.c2 < g.c1 || m.c1 > g.c2));
      if (sh.merges.some(hit)) { S.doc.capturePart(si, 'merges'); sh.merges = sh.merges.filter((m) => !hit(m)); }
      if (sh.cf.some((r) => r.ranges.some(hit))) { S.doc.capturePart(si, 'cf'); sh.cf = sh.cf.map((r) => ({ ...r, ranges: r.ranges.flatMap((x) => (hit(x) ? subtractRanges(x, S.sel.ranges) : [x])) })).filter((r) => r.ranges.length); }
    }
  }, snapSel());
  done();
}

/* ======================= Γραμμές / στήλες ======================= */
/**
 * Διαστήματα γραμμών ή στηλών που καλύπτει η επιλογή (όλες οι περιοχές, και οι μη συνεχόμενες με Ctrl),
 * ενωμένα και ταξινομημένα: [[a, b], …].
 */
export function selSpans(axis) {
  const iv = S.sel.ranges.map((g) => (axis === 'row' ? [g.r1, g.r2] : [g.c1, g.c2])).sort((x, y) => x[0] - y[0]);
  const out = []; for (const [a, b] of iv) { const L = out.at(-1); if (L && a <= L[1] + 1) L[1] = Math.max(L[1], b); else out.push([a, b]); }
  return out;
}
export function insertRowsCols(axis, where = 'sel') {
  if (denied(axis === 'row' ? 'insertRows' : 'insertColumns')) return;
  const si = S.si; const spans = selSpans(axis); const cap = axis === 'row' ? 10000 : 1000;
  // όπως στο Excel: εισαγωγή πριν από κάθε περιοχή της επιλογής (από το τέλος προς την αρχή, ώστε να μη μετακινούνται οι θέσεις)
  S.doc.structural(axis === 'row' ? 'Εισαγωγή γραμμών' : 'Εισαγωγή στηλών', () => {
    for (const [a, b] of [...spans].reverse()) { const n = Math.min(b - a + 1, cap); if (axis === 'row') S.wb.insertRows(si, a, n); else S.wb.insertCols(si, a, n); }
  }, snapSel());
  invalidateGeom(); void where; done();
}
export function deleteRowsCols(axis) {
  if (denied(axis === 'row' ? 'deleteRows' : 'deleteColumns')) return;
  const si = S.si; const spans = selSpans(axis);
  S.doc.structural(axis === 'row' ? 'Διαγραφή γραμμών' : 'Διαγραφή στηλών', () => {
    for (const [a, b] of [...spans].reverse()) { if (axis === 'row') S.wb.deleteRows(si, a, b - a + 1); else S.wb.deleteCols(si, a, b - a + 1); }
  }, snapSel());
  invalidateGeom();
  const first = spans[0][0]; if (axis === 'row') selectCell(Math.min(first, MAX_ROWS - 1), S.sel.c); else selectCell(S.sel.r, Math.min(first, MAX_COLS - 1));
  done();
}
/** Εισαγωγή/διαγραφή κελιών με μετακίνηση (shift: 'down' | 'right' | 'up' | 'left'), για κάθε περιοχή της επιλογής. */
export function shiftCells(shift) {
  if (isProtected() && (toast('Δεν επιτρέπεται η εισαγωγή ή διαγραφή κελιών σε προστατευμένο φύλλο.'), true)) return;
  const vertical = shift === 'down' || shift === 'up'; const ins = shift === 'down' || shift === 'right';
  const list = S.sel.ranges.map((g) => ({ ...g }));
  // περιοχές που επικαλύπτονται δεν γίνεται να μετακινηθούν μαζί (όπως και στο Excel)
  for (let i = 0; i < list.length; i++) for (let j = i + 1; j < list.length; j++) { const a = list[i]; const b = list[j]; if (!(a.r2 < b.r1 || b.r2 < a.r1 || a.c2 < b.c1 || b.c2 < a.c1)) { toast('Η εντολή δεν μπορεί να χρησιμοποιηθεί σε επικαλυπτόμενες επιλογές.'); return; } }
  // από το τέλος προς την αρχή: οι μετακινήσεις μιας περιοχής δεν επηρεάζουν όσες απομένουν
  list.sort((a, b) => (vertical ? b.r1 - a.r1 || b.c1 - a.c1 : b.c1 - a.c1 || b.r1 - a.r1));
  S.doc.structural(ins ? 'Εισαγωγή κελιών' : 'Διαγραφή κελιών', () => { S.wb.transact(() => { for (const g of list) shiftOne(g, shift); }); }, snapSel());
  done();
}
function shiftOne(g, shift) {
  const si = S.si; const sh = sheet(); const name = sh.name;
  const H = g.r2 - g.r1 + 1; const Wd = g.c2 - g.c1 + 1;
  const vertical = shift === 'down' || shift === 'up'; const ins = shift === 'down' || shift === 'right';
  // το μπλοκ που μετακινείται: από την επιλογή (ή μετά από αυτήν) έως το τέλος των δεδομένων
  const u = sh.usedRange() || { r2: g.r2, c2: g.c2 };
  const blk = vertical ? { r1: ins ? g.r1 : g.r2 + 1, c1: g.c1, r2: Math.max(u.r2, g.r2), c2: g.c2 } : { r1: g.r1, c1: ins ? g.c1 : g.c2 + 1, r2: g.r2, c2: Math.max(u.c2, g.c2) };
  const dr = vertical ? (ins ? H : -H) : 0; const dc = vertical ? 0 : (ins ? Wd : -Wd);
  const moved = []; for (const [k, cell] of sh.cells) { const r = keyRow(k); const c = keyCol(k); if (r >= blk.r1 && r <= blk.r2 && c >= blk.c1 && c <= blk.c2) moved.push([r, c, { v: cell.v, f: cell.f, s: cell.s, q: cell.q }]); }
  if (!ins) for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) S.wb.setCell(si, r, c, { v: null, f: null, s: 0 });
  for (const [r, c] of moved) S.wb.setCell(si, r, c, { v: null, f: null, s: 0 });
  for (const [r, c, d] of moved) { const nr = r + dr; const nc = c + dc; if (nr < 0 || nc < 0 || nr >= MAX_ROWS || nc >= MAX_COLS) continue; S.wb.setCell(si, nr, nc, { v: d.f != null ? null : d.v, f: d.f, s: d.s || 0, textPrefix: d.q }); }
  // αναφορές προς το μπλοκ ακολουθούν· αναφορές στα διαγραμμένα κελιά γίνονται #REF!
  S.wb.rewriteFormulas((f, own) => moveRefs(f, { ownSheet: own, sheet: name, ...blk, dr, dc }));
}
/** Ύψος γραμμών / πλάτος στηλών της επιλογής (px). */
export function setSize(axis, px) {
  if (denied(axis === 'row' ? 'formatRows' : 'formatColumns')) return;
  const si = S.si; const spans = selSpans(axis);
  S.doc.change(axis === 'row' ? 'Ύψος γραμμής' : 'Πλάτος στήλης', () => { for (const [a, b] of spans) for (let i = a; i <= Math.min(b, a + 20000); i++) S.doc.setLine(si, axis, i, axis === 'row' ? { h: Math.round(px), hidden: null } : { w: Math.round(px), hidden: null }); });
  invalidateGeom(); done();
}
export function hideLines(axis, hide = true) {
  if (denied(axis === 'row' ? 'formatRows' : 'formatColumns')) return;
  const si = S.si; const spans = selSpans(axis);
  S.doc.change(hide ? 'Απόκρυψη' : 'Επανεμφάνιση', () => { for (const [a, b] of spans) for (let i = Math.max(0, hide ? a : a - 1); i <= Math.min(b + (hide ? 0 : 1), a + 20000); i++) { if (!hide && !(axis === 'row' ? sheet().rows : sheet().cols).get(i)?.hidden) continue; S.doc.setLine(si, axis, i, { hidden: hide || null }); } });
  invalidateGeom(); done();
}
/** Αυτόματη προσαρμογή πλάτους στηλών στο περιεχόμενο. */
export function autoFitCols(cols = null) {
  if (denied('formatColumns')) return;
  const sh = sheet(); const si = S.si; const list = cols || selSpans('col').flatMap(([a, b]) => Array.from({ length: b - a + 1 }, (_, i) => a + i)).slice(0, 500);
  const ctx = document.createElement('canvas').getContext('2d'); const widths = new Map();
  for (const [k] of sh.cells) { const c = keyCol(k); if (!list.includes(c)) continue; const r = keyRow(k); const v = S.wb.getValue(si, r, c); if (v == null) continue; const st = styleAt(S.wb, sh, r, c); const font = cssFont(st); ctx.font = font; const t = displayText(v, st, 1e6, font).text; const w = Math.max(...String(t).split('\n').map((x) => ctx.measureText(x).width)) + 10 + (st.align?.indent || 0) * 9; widths.set(c, Math.max(widths.get(c) || 0, w)); }
  S.doc.change('Αυτόματη προσαρμογή', () => { for (const c of list) { const w = widths.get(c); if (w) S.doc.setLine(si, 'col', c, { w: Math.min(1500, Math.ceil(w)) }); } });
  invalidateGeom(); done();
}
export function autoFitRows(rows = null) {
  if (denied('formatRows')) return;
  const sh = sheet(); const si = S.si; const list = rows || selSpans('row').flatMap(([a, b]) => Array.from({ length: Math.min(5000, b - a + 1) }, (_, i) => a + i)).slice(0, 5000);
  const set = new Set(list); const hs = new Map();
  for (const [k] of sh.cells) { const r = keyRow(k); if (!set.has(r)) continue; const st = styleAt(S.wb, sh, r, keyCol(k)); const size = (st.font?.size || 11) * 1.333; const v = S.wb.getValue(si, r, keyCol(k)); const lines = typeof v === 'string' && st.align?.wrap ? Math.max(v.split('\n').length, Math.ceil(measureText(v, st) / Math.max(20, geom().cols.size(keyCol(k)) - 8))) : 1; hs.set(r, Math.max(hs.get(r) || 0, Math.ceil(lines * size * 1.2 + 5))); }
  S.doc.change('Αυτόματη προσαρμογή', () => { for (const r of list) S.doc.setLine(si, 'row', r, { h: hs.has(r) && hs.get(r) !== 20 ? Math.max(hs.get(r), 15) : null }); });
  invalidateGeom(); done();
}
function measureText(t, st) { const ctx = measureText.ctx ||= document.createElement('canvas').getContext('2d'); ctx.font = cssFont(st); return ctx.measureText(t).width; }
function autoRowsForSelection() { const g = lastRange(); if (g.r2 - g.r1 < 2000 && !isFullCols(g)) autoFitRows(Array.from({ length: g.r2 - g.r1 + 1 }, (_, i) => g.r1 + i).filter((r) => !sheet().rows.get(r)?.h || sheet().rows.get(r)?.auto !== false)); }

/* ======================= Συμπλήρωση ======================= */
/** Λαβή συμπλήρωσης: από την πηγή src στην περιοχή dst (που την περιέχει και την επεκτείνει προς μία κατεύθυνση). */
export function fillRange(src, dst, { copy = false } = {}) {
  if (lockedIn([dst])) return;
  const si = S.si; const sh = sheet();
  const down = dst.r2 > src.r2; const up = dst.r1 < src.r1; const right = dst.c2 > src.c2; const left = dst.c1 < src.c1;
  S.doc.change('Αυτόματη συμπλήρωση', () => {
    if (down || up) for (let c = src.c1; c <= src.c2; c++) {
      const data = []; for (let r = src.r1; r <= src.r2; r++) data.push(cellData(si, r, c));
      const n = down ? dst.r2 - src.r2 : src.r1 - dst.r1; const out = fillSeries(data, n, { dr: 1, dc: 0, copy, reverse: up });
      out.forEach((d, i) => { const r = down ? src.r2 + 1 + i : src.r1 - 1 - i; S.doc.put(si, r, c, d); });
    }
    if (right || left) for (let r = src.r1; r <= src.r2; r++) {
      const data = []; for (let c = src.c1; c <= src.c2; c++) data.push(cellData(si, r, c));
      const n = right ? dst.c2 - src.c2 : src.c1 - dst.c1; const out = fillSeries(data, n, { dr: 0, dc: 1, copy, reverse: left });
      out.forEach((d, i) => { const c = right ? src.c2 + 1 + i : src.c1 - 1 - i; S.doc.put(si, r, c, d); });
    }
  }, snapSel());
  void sh; selectRange(dst.r1, dst.c1, dst.r2, dst.c2, { scroll: false, ar: S.sel.r, ac: S.sel.c }); done();
}
/** Ctrl+D / Ctrl+R: αντιγραφή της πρώτης γραμμής/στήλης της επιλογής. */
export function fillDir(dir) {
  const g = lastRange(); const si = S.si;
  if ((dir === 'down' && g.r1 === g.r2) || (dir === 'right' && g.c1 === g.c2)) { if (dir === 'down' && g.r1 > 0) return fillCopy({ r1: g.r1 - 1, c1: g.c1, r2: g.r1 - 1, c2: g.c2 }, g); if (dir === 'right' && g.c1 > 0) return fillCopy({ r1: g.r1, c1: g.c1 - 1, r2: g.r2, c2: g.c1 - 1 }, g); return; }
  const src = dir === 'down' ? { ...g, r2: g.r1 } : dir === 'right' ? { ...g, c2: g.c1 } : dir === 'up' ? { ...g, r1: g.r2 } : { ...g, c1: g.c2 };
  fillCopy(src, g); void si;
}
function fillCopy(src, dst) {
  const si = S.si; const H = src.r2 - src.r1 + 1; const Wd = src.c2 - src.c1 + 1;
  S.doc.change('Συμπλήρωση', () => { for (let r = dst.r1; r <= dst.r2; r++) for (let c = dst.c1; c <= dst.c2; c++) { if (r >= src.r1 && r <= src.r2 && c >= src.c1 && c <= src.c2) continue; const sr = src.r1 + ((r - src.r1) % H + H) % H; const sc = src.c1 + ((c - src.c1) % Wd + Wd) % Wd; const d = cellData(si, sr, sc); S.doc.put(si, r, c, d && d.f != null ? { ...d, f: offsetRefs(d.f, r - sr, c - sc) } : d); } }, snapSel());
  done();
}

/* ======================= Αυτόματη άθροιση ======================= */
export function autoSum(fn = 'SUM') {
  const g = lastRange(); const si = S.si; const num = (r, c) => typeof S.wb.getValue(si, r, c) === 'number';
  if (g.r1 === g.r2 && g.c1 === g.c2) {
    const r = g.r1; const c = g.c1; let ref = null;
    if (r > 0 && num(r - 1, c)) { let a = r - 1; while (a > 0 && num(a - 1, c)) a--; ref = `${colName(c)}${a + 1}:${colName(c)}${r}`; }
    else if (c > 0 && num(r, c - 1)) { let a = c - 1; while (a > 0 && num(r, a - 1)) a--; ref = `${colName(a)}${r + 1}:${colName(c - 1)}${r + 1}`; }
    const text = `=${fn}(${ref || ''})`;
    startEdit({ replace: true, text, caret: ref ? text.length : text.length - 1 });
    return;
  }
  // περιοχή: σύνολα κάτω από κάθε στήλη (ή δεξιά αν η περιοχή είναι μία γραμμή)
  S.doc.change('Αυτόματη άθροιση', () => {
    if (g.r1 === g.r2) { const c = g.c2 + 1; S.doc.input(si, g.r1, c, `=${fn}(${colName(g.c1)}${g.r1 + 1}:${colName(g.c2)}${g.r1 + 1})`); }
    else for (let c = g.c1; c <= g.c2; c++) { const lastFilled = S.wb.getValue(si, g.r2, c) == null; const tr = lastFilled ? g.r2 : g.r2 + 1; const end = lastFilled ? g.r2 - 1 : g.r2; if (end < g.r1) continue; S.doc.input(si, tr, c, `=${fn}(${colName(c)}${g.r1 + 1}:${colName(c)}${end + 1})`); }
  }, snapSel());
  done();
}

/* ======================= Πινέλο μορφοποίησης ======================= */
export function startFormatPainter() {
  const src = lastRange(); const sh = sheet(); const H = src.r2 - src.r1 + 1; const Wd = src.c2 - src.c1 + 1;
  const styles = []; for (let r = 0; r < Math.min(H, 500); r++) { const row = []; for (let c = 0; c < Math.min(Wd, 200); c++) row.push(styleIndexAt(sh, src.r1 + r, src.c1 + c)); styles.push(row); }
  S.painter = { styles, H: styles.length, W: styles[0].length }; document.body.classList.add('painting'); toast('Επίλεξε τα κελιά στα οποία θα εφαρμοστεί η μορφοποίηση.');
}
export function finishFormatPainter() {
  const p = S.painter; if (!p) return; S.painter = null; document.body.classList.remove('painting');
  const g = lastRange(); const si = S.si;
  S.doc.change('Πινέλο μορφοποίησης', () => { for (let r = g.r1; r <= Math.max(g.r2, g.r1 + p.H - 1); r++) for (let c = g.c1; c <= Math.max(g.c2, g.c1 + p.W - 1); c++) S.doc.styleCell(si, r, c, p.styles[(r - g.r1) % p.H][(c - g.c1) % p.W]); }, snapSel());
  done();
}
/** Σύνολα της γραμμής κατάστασης. */
export function aggregates() {
  let n = 0; let cnt = 0; let sum = 0; let min = Infinity; let max = -Infinity; const sh = sheet(); const si = S.si;
  const seen = new Set();
  for (const g of S.sel.ranges) {
    const area = (g.r2 - g.r1 + 1) * (g.c2 - g.c1 + 1);
    const visit = (r, c) => { const k = key(r, c); if (seen.has(k)) return; seen.add(k); const v = S.wb.getValue(si, r, c); if (v == null || v === '') return; cnt++; if (typeof v === 'number') { n++; sum += v; if (v < min) min = v; if (v > max) max = v; } };
    if (area <= 20000) { for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) visit(r, c); }
    else { for (const k of sh.cells.keys()) { const r = keyRow(k); const c = keyCol(k); if (r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2) visit(r, c); } for (const k of sh.spill.keys()) { const r = keyRow(k); const c = keyCol(k); if (r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2) visit(r, c); } }
  }
  return { count: cnt, numCount: n, sum, avg: n ? sum / n : null, min: n ? min : null, max: n ? max : null };
}
export { currentRegion, selectCell, commands };

/** Αφαίρεση ορθογωνίων από ορθογώνιο (για απαλοιφή κανόνων σε μέρος της περιοχής τους). */
export function subtractRanges(g, cuts) {
  let parts = [g];
  for (const c of cuts) {
    const next = [];
    for (const p of parts) {
      if (c.r2 < p.r1 || c.r1 > p.r2 || c.c2 < p.c1 || c.c1 > p.c2) { next.push(p); continue; }
      if (c.r1 > p.r1) next.push({ r1: p.r1, c1: p.c1, r2: c.r1 - 1, c2: p.c2 });
      if (c.r2 < p.r2) next.push({ r1: c.r2 + 1, c1: p.c1, r2: p.r2, c2: p.c2 });
      const r1 = Math.max(p.r1, c.r1); const r2 = Math.min(p.r2, c.r2);
      if (c.c1 > p.c1) next.push({ r1, c1: p.c1, r2, c2: c.c1 - 1 });
      if (c.c2 < p.c2) next.push({ r1, c1: c.c2 + 1, r2, c2: p.c2 });
    }
    parts = next;
  }
  return parts;
}
