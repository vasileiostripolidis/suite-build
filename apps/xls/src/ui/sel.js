// Επιλογή: ενεργό κελί, άγκυρα, πολλαπλές περιοχές, μετακίνηση (με Ctrl: στα όρια δεδομένων).
import { S, sheet, lastRange, emit } from './state.js';
import { geom, scrollTo, ensureExtent, mergeAt } from './grid.js';
import { MAX_ROWS, MAX_COLS, colName, keyRow, keyCol } from '../engine/address.js';

const clampR = (r) => Math.max(0, Math.min(MAX_ROWS - 1, r)); const clampC = (c) => Math.max(0, Math.min(MAX_COLS - 1, c));
/** Το άκρο της επιλογής που μετακινείται με Shift (το άλλο από την άγκυρα). */
S.sel.er = 0; S.sel.ec = 0;

/** Επέκταση περιοχής ώστε να περιέχει ολόκληρα όσα συγχωνευμένα κελιά τέμνει (όπως στο Excel). */
export function expandToMerges(g, sh = sheet()) {
  if (!sh.merges.length) return g; g = { ...g }; let grew = true; let guard = 0;
  while (grew && guard++ < 50) { grew = false; for (const m of sh.merges) { if (m.r2 < g.r1 || m.r1 > g.r2 || m.c2 < g.c1 || m.c1 > g.c2) continue; if (m.r1 < g.r1) { g.r1 = m.r1; grew = true; } if (m.r2 > g.r2) { g.r2 = m.r2; grew = true; } if (m.c1 < g.c1) { g.c1 = m.c1; grew = true; } if (m.c2 > g.c2) { g.c2 = m.c2; grew = true; } } }
  return g;
}
export function setSelection(ranges, r, c, opts = {}) {
  S.sel.ranges = ranges.map((g) => expandToMerges({ r1: Math.min(g.r1, g.r2), c1: Math.min(g.c1, g.c2), r2: Math.max(g.r1, g.r2), c2: Math.max(g.c1, g.c2) }));
  { const m = mergeAt(r, c); if (m) { r = m.r1; c = m.c1; } }
  S.sel.r = r; S.sel.c = c;
  if (!opts.keepAnchor) { S.sel.ar = r; S.sel.ac = c; }
  if (opts.scroll !== false) { ensureExtent(opts.sr ?? r, opts.sc ?? c); scrollTo(opts.sr ?? r, opts.sc ?? c); }
  emit('selection'); emit('render');
}
/** Επιλογή ενός κελιού. */
export function selectCell(r, c, opts = {}) { r = clampR(r); c = clampC(c); S.sel.er = r; S.sel.ec = c; setSelection([{ r1: r, c1: c, r2: r, c2: c }], r, c, opts); }
/** Επιλογή περιοχής (το ενεργό κελί είναι η άγκυρα). */
export function selectRange(r1, c1, r2, c2, opts = {}) {
  const ar = opts.ar ?? r1; const ac = opts.ac ?? c1; S.sel.er = r2; S.sel.ec = c2;
  const rg = { r1, c1, r2, c2 };
  const ranges = opts.add ? [...S.sel.ranges.slice(0, opts.replaceLast ? -1 : undefined), rg] : [rg];
  setSelection(ranges, ar, ac, { ...opts, sr: r2, sc: c2 });
}
/** Επέκταση της τελευταίας περιοχής από την άγκυρα ως (r, c). */
export function extendTo(r, c, opts = {}) {
  r = clampR(r); c = clampC(c); S.sel.er = r; S.sel.ec = c;
  const rg = { r1: S.sel.ar, c1: S.sel.ac, r2: r, c2: c };
  setSelection([...S.sel.ranges.slice(0, -1), rg], S.sel.r, S.sel.c, { keepAnchor: true, sr: r, sc: c, ...opts });
}
/** Όλο το φύλλο. */
export function selectAll() { setSelection([{ r1: 0, c1: 0, r2: MAX_ROWS - 1, c2: MAX_COLS - 1 }], S.sel.r, S.sel.c, { keepAnchor: true, scroll: false }); }

/* ---------- Ctrl+βέλη: όρια δεδομένων ---------- */
let colIdx = null; let rowIdx = null; let idxSheet = null; let idxVer = -1; let ver = 0;
export function dataChanged() { ver++; }
function index() {
  const sh = sheet();
  if (idxSheet !== sh || idxVer !== ver) {
    colIdx = new Map(); rowIdx = new Map();
    const add = (k) => { const r = keyRow(k); const c = keyCol(k); if (!colIdx.has(c)) colIdx.set(c, []); colIdx.get(c).push(r); if (!rowIdx.has(r)) rowIdx.set(r, []); rowIdx.get(r).push(c); };
    for (const [k, cell] of sh.cells) if (cell.v != null && cell.v !== '' || cell.f != null) add(k);
    for (const k of sh.spill.keys()) add(k);
    for (const l of colIdx.values()) l.sort((a, b) => a - b); for (const l of rowIdx.values()) l.sort((a, b) => a - b);
    idxSheet = sh; idxVer = ver;
  }
}
/** Επόμενη θέση με Ctrl+βέλος σε μια λίστα γεμάτων θέσεων. */
function jump(list, pos, dir, max) {
  const has = (p) => { let lo = 0; let hi = list.length; while (lo < hi) { const m = (lo + hi) >> 1; if (list[m] < p) lo = m + 1; else hi = m; } return list[lo] === p; };
  if (!list.length) return dir > 0 ? max : 0;
  const filled = has(pos); const nextFilled = has(pos + dir);
  if (filled && nextFilled) { let p = pos; while (has(p + dir)) p += dir; return p; }
  // επόμενο γεμάτο κελί προς την κατεύθυνση
  if (dir > 0) { const n = list.find((p) => p > pos); return n ?? max; }
  for (let i = list.length - 1; i >= 0; i--) if (list[i] < pos) return list[i];
  return 0;
}
export function move(dr, dc, { extend = false, ctrl = false } = {}) {
  const from = extend ? { r: S.sel.er, c: S.sel.ec } : { r: S.sel.r, c: S.sel.c };
  let r = from.r; let c = from.c;
  const g = geom();
  if (ctrl) { index(); if (dr) r = jump(colIdx.get(c) || [], r, dr, MAX_ROWS - 1); if (dc) c = jump(rowIdx.get(r) || [], c, dc, MAX_COLS - 1); }
  else {
    const m = mergeAt(r, c); if (m) { if (dr > 0) r = m.r2; if (dr < 0) r = m.r1; if (dc > 0) c = m.c2; if (dc < 0) c = m.c1; }
    r += dr; c += dc; while (dr && r > 0 && r < MAX_ROWS - 1 && g.rows.hidden(r)) r += dr; while (dc && c > 0 && c < MAX_COLS - 1 && g.cols.hidden(c)) c += dc; }
  if (extend) extendTo(r, c); else selectCell(r, c);
}
/** Ctrl+End: το τελευταίο κελί της χρησιμοποιούμενης περιοχής. */
export function lastCell() { const u = sheet().usedRange(); return u ? { r: u.r2, c: u.c2 } : { r: 0, c: 0 }; }
/** Περιοχή δεδομένων γύρω από το κελί (Ctrl+A, αυτόματη άθροιση, γρήγορη ανάλυση). */
export function currentRegion(r, c) {
  const filled = (rr, cc) => rr >= 0 && cc >= 0 && S.wb.getValue(S.si, rr, cc) != null;
  let r1 = r; let r2 = r; let c1 = c; let c2 = c; let grew = true;
  while (grew) {
    grew = false;
    const rowHas = (rr) => { for (let cc = c1 - 1; cc <= c2 + 1; cc++) if (filled(rr, cc)) return true; return false; };
    const colHas = (cc) => { for (let rr = r1 - 1; rr <= r2 + 1; rr++) if (filled(rr, cc)) return true; return false; };
    if (r1 > 0 && rowHas(r1 - 1)) { r1--; grew = true; } if (r2 < MAX_ROWS - 1 && rowHas(r2 + 1)) { r2++; grew = true; }
    if (c1 > 0 && colHas(c1 - 1)) { c1--; grew = true; } if (c2 < MAX_COLS - 1 && colHas(c2 + 1)) { c2++; grew = true; }
    if (r2 - r1 > 100000) break;
  }
  return { r1, c1, r2, c2 };
}
/** Κείμενο του πλαισίου ονόματος. */
export function nameBoxText() {
  const g = lastRange();
  for (const n of S.wb.names.values()) { const m = /^(?:'?([^'!]+)'?!)?\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/.exec(n.formula); if (!m) continue; if (S.sel.ranges.length !== 1) break; const a = `${colName(g.c1)}${g.r1 + 1}`; const b = `${colName(g.c2)}${g.r2 + 1}`; if (m[2] + m[3] === a && (m[4] ? m[4] + m[5] : m[2] + m[3]) === b && (!m[1] || m[1] === sheet().name)) return n.name; }
  return colName(S.sel.c) + (S.sel.r + 1);
}
export function forEachSelected(fn) { for (const g of S.sel.ranges) for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) fn(r, c); }
export function selectionSize() { return S.sel.ranges.reduce((s, g) => s + (g.r2 - g.r1 + 1) * (g.c2 - g.c1 + 1), 0); }
export { lastRange };
