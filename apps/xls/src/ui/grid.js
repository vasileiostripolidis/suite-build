// Το πλέγμα: σχεδίαση σε canvas μόνο του ορατού τμήματος (virtualization), σταθεροποιημένα τμήματα,
// επιλογή με ποντίκι, αλλαγή μεγέθους γραμμών/στηλών, λαβή συμπλήρωσης.
import { S, $, sheet, lastRange, emit, on } from './state.js';
import { Axis } from './axis.js';
import { MAX_ROWS, MAX_COLS, colName, key } from '../engine/address.js';
import { isErr, isArr } from '../engine/values.js';
import { format, generalNum } from '../engine/numfmt.js';
import { styleAt, cssFont, merge as mergeStyle } from '../core/styles.js';
import { drawIcon } from './cficons.js';

const DEF_W = 64; const DEF_H = 20;
const axes = new WeakMap(); // sheet → { rows, cols }
export function geom(sh = sheet()) {
  let g = axes.get(sh);
  if (!g || g.dirty) { g = { rows: new Axis(sh.props.defRowH || DEF_H, MAX_ROWS).build(sh.rows, 'h'), cols: new Axis(sh.props.defColW || DEF_W, MAX_COLS).build(sh.cols, 'w') }; axes.set(sh, g); }
  return g;
}
export function invalidateGeom(sh = sheet()) { const g = axes.get(sh); if (g) g.dirty = true; }

let cv; let ctx; let scroller; let spacer; let W = 0; let H = 0; let dpr = 1;
const V = { hw: 0, hh: 0, ow: 0, oh: 0, fr: 0, fc: 0, fw: 0, fh: 0, extR: 200, extC: 40 };
let outlineBtns = []; // κουμπιά διάρθρωσης (επίπεδα, +/−) της τελευταίας σχεδίασης
const cssVar = (n) => getComputedStyle(document.documentElement).getPropertyValue(n).trim();
let C = {};
function readColors() { C = { bg: cssVar('--g-bg') || '#fff', line: cssVar('--g-line'), head: cssVar('--g-head'), headText: cssVar('--g-head-text'), headLine: cssVar('--g-head-line'), headSel: cssVar('--g-head-sel'), headSelText: cssVar('--g-head-sel-text'), sel: cssVar('--g-sel'), selLine: cssVar('--g-sel-line') }; }

export function freeze() { const f = sheet().props.freeze; return { r: f?.r || 0, c: f?.c || 0 }; }
/** Μέγιστο επίπεδο διάρθρωσης γραμμών/στηλών του φύλλου. */
export function outlineLevels(sh = sheet()) {
  let r = 0; let c = 0; for (const o of sh.rows.values()) if (o.level > r) r = o.level; for (const o of sh.cols.values()) if (o.level > c) c = o.level;
  return { r: Math.min(7, r), c: Math.min(7, c) };
}
function layout() {
  const z = S.zoom; const g = geom(); const f = freeze();
  const ol = outlineLevels(); const step = Math.round(14 * Math.min(1.3, Math.max(0.8, z)));
  V.ow = ol.r && S.showOutline !== false ? (ol.r + 1) * step + 4 : 0; V.oh = ol.c && S.showOutline !== false ? (ol.c + 1) * step + 4 : 0;
  V.hh = V.oh + (S.showHead ? Math.max(14, Math.round(20 * z)) : 0);
  const lastRow = Math.min(MAX_ROWS, g.rows.index(g.rows.pos(f.r) + (scroller.scrollTop + H) / z) + 1);
  V.hw = V.ow + (S.showHead ? Math.max(24, Math.round((String(lastRow).length * 7.5 + 14) * Math.min(1.4, Math.max(0.7, z)))) : 0);
  V.fr = f.r; V.fc = f.c; V.fh = g.rows.pos(f.r) * z; V.fw = g.cols.pos(f.c) * z;
}
/** Πλήθος γραμμών/στηλών που μπορεί να κυλήσει κανείς (μεγαλώνει όσο φτάνεις στο τέλος, όπως στο Excel). */
function updateExtent() {
  const u = sheet().usedRange(); const g = geom(); const z = S.zoom;
  const needR = Math.max(V.extR, (u?.r2 || 0) + 60, S.sel.r + 30); const needC = Math.max(V.extC, (u?.c2 || 0) + 15, S.sel.c + 10);
  V.extR = Math.min(MAX_ROWS, needR); V.extC = Math.min(MAX_COLS, needC);
  const w = V.hw + V.fw + (g.cols.pos(V.extC) - g.cols.pos(V.fc)) * z; const h = V.hh + V.fh + (g.rows.pos(V.extR) - g.rows.pos(V.fr)) * z;
  spacer.style.width = Math.ceil(w) + 'px'; spacer.style.height = Math.ceil(h) + 'px';
}

/* ---------- τμήματα (panes) ---------- */
function panes() {
  const g = geom(); const z = S.zoom; const sx = scroller.scrollLeft; const sy = scroller.scrollTop;
  const bx = g.cols.pos(V.fc) * z + sx; const by = g.rows.pos(V.fr) * z + sy;
  const x0 = V.hw + V.fw; const y0 = V.hh + V.fh;
  const colsFrom = (base, x, w) => { const a = g.cols.index(base / z); const b = Math.min(MAX_COLS - 1, g.cols.index((base + w) / z)); return [a, b]; };
  const rowsFrom = (base, y, h) => { const a = g.rows.index(base / z); const b = Math.min(MAX_ROWS - 1, g.rows.index((base + h) / z)); return [a, b]; };
  const list = [];
  const mk = (cx, cy, cw, ch, baseX, baseY, cr, rr) => ({ x: cx, y: cy, w: cw, h: ch, baseX, baseY, c0: cr[0], c1: cr[1], r0: rr[0], r1: rr[1] });
  const brC = colsFrom(bx, x0, W - x0); const brR = rowsFrom(by, y0, H - y0);
  list.push(mk(x0, y0, W - x0, H - y0, bx, by, brC, brR));
  if (V.fr) list.push(mk(x0, V.hh, W - x0, V.fh, bx, 0, brC, [0, V.fr - 1]));
  if (V.fc) list.push(mk(V.hw, y0, V.fw, H - y0, 0, by, [0, V.fc - 1], brR));
  if (V.fr && V.fc) list.push(mk(V.hw, V.hh, V.fw, V.fh, 0, 0, [0, V.fc - 1], [0, V.fr - 1]));
  return list;
}
const colX = (p, c) => p.x + geom().cols.pos(c) * S.zoom - p.baseX;
const rowY = (p, r) => p.y + geom().rows.pos(r) * S.zoom - p.baseY;

/* ---------- σχεδίαση ---------- */
let raf = 0;
export function render() { if (!raf) raf = requestAnimationFrame(() => { raf = 0; draw(); }); }
export function renderNow() { if (raf) { cancelAnimationFrame(raf); raf = 0; } draw(); }

/* ---------- επεκτάσεις σχεδίασης: κουμπιά μέσα στο πλέγμα, στρώσεις στυλ, επικαλύψεις ---------- */
let buttons = []; let underFn = null; const paneHooks = []; const afterHooks = [];
/** Κλήση μετά από κάθε σχεδίαση (π.χ. για τη θέση των γραφημάτων). */
export function onAfterDraw(fn) { afterHooks.push(fn); }
/** Στρώση στυλ «κάτω» από τη μορφή του κελιού (π.χ. στυλ πίνακα): fn(si, r, c) → στυλ ή null. */
export function setUnderLayer(fn) { underFn = fn; }
/** Σχεδίαση επιπλέον στοιχείων σε κάθε τμήμα: fn(api) με { ctx, p, z, rectIn, addButton, sheet, print }. opts.print: σχεδιάζεται και στην εκτύπωση. */
export function onPaneDraw(fn, opts = {}) { fn.print = !!opts.print; paneHooks.push(fn); }
/** Κουμπί που σχεδιάστηκε στο τελευταίο καρέ, κάτω από το σημείο (συντεταγμένες του πλέγματος). */
export function buttonAt(x, y) { for (let i = buttons.length - 1; i >= 0; i--) { const b = buttons[i]; if (x >= b.x && x <= b.x + b.w && y >= b.y && y <= b.y + b.h) return b; } return null; }
function draw() {
  if (!cv) return;
  buttons = [];
  const wrap = cv.parentElement; const w = wrap.clientWidth; const h = wrap.clientHeight; dpr = window.devicePixelRatio || 1;
  // ο χώρος των γραμμών κύλισης δεν καλύπτεται από το πλέγμα
  W = scroller.clientWidth; H = scroller.clientHeight;
  if (cv.width !== Math.round(w * dpr) || cv.height !== Math.round(h * dpr)) { cv.width = Math.round(w * dpr); cv.height = Math.round(h * dpr); cv.style.width = w + 'px'; cv.style.height = h + 'px'; }
  readColors(); layout(); updateExtent();
  ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
  ctx.fillStyle = C.bg; ctx.fillRect(0, 0, w, h);
  const ps = panes();
  for (const p of ps) drawPane(p);
  drawHeaders(ps); drawOutline(ps);
  // διαχωριστικά σταθεροποίησης
  ctx.fillStyle = '#9aa3ad';
  if (V.fr) ctx.fillRect(V.hw, V.hh + V.fh - 0.5, W - V.hw, 1);
  if (V.fc) ctx.fillRect(V.hw + V.fw - 0.5, V.hh, 1, H - V.hh);
  for (const fn of afterHooks) fn();
}

function drawPane(p) {
  const sh = sheet(); const g = geom(); const z = S.zoom; const wb = S.wb;
  ctx.save(); ctx.beginPath(); ctx.rect(p.x, p.y, p.w, p.h); ctx.clip();
  const cols = []; for (let c = p.c0; c <= p.c1; c++) { const cw = g.cols.size(c) * z; if (cw > 0) cols.push([c, colX(p, c), cw]); }
  const rows = []; for (let r = p.r0; r <= p.r1; r++) { const rh = g.rows.size(r) * z; if (rh > 0) rows.push([r, rowY(p, r), rh]); }
  const hasCF = !!(sh.cf.length && S.cf); const cfAt = (r, c) => (hasCF ? S.cf.at(S.si, r, c) : null);
  const under = underFn ? (r, c) => underFn(S.si, r, c) : () => null;
  // 1. γεμίσματα (και της μορφοποίησης υπό όρους)
  for (const [r, y, rh] of rows) for (const [c, x, cw] of cols) { const st = styleAt(wb, sh, r, c); const cf = cfAt(r, c); const fc = cf?.style?.fill?.color || cf?.scale || st.fill?.color || under(r, c)?.fill?.color; if (fc) { ctx.fillStyle = fc; ctx.fillRect(x, y, cw, rh); } }
  // 2. γραμμές πλέγματος
  if (S.showGrid) {
    ctx.fillStyle = C.line;
    for (const [, x, cw] of cols) ctx.fillRect(Math.round(x + cw) - 1, p.y, 1, p.h);
    for (const [, y, rh] of rows) ctx.fillRect(p.x, Math.round(y + rh) - 1, p.w, 1);
  }
  // 2β. συγχωνεύσεις: ένα ενιαίο κελί με το γέμισμα του πάνω-αριστερού (χωρίς εσωτερικές γραμμές)
  const merges = visibleMerges(p);
  for (const g of merges) { const rc = rectIn(p, g.r1, g.c1, g.r2, g.c2); if (!rc) continue; const st = styleAt(wb, sh, g.r1, g.c1); const cf = cfAt(g.r1, g.c1); ctx.fillStyle = cf?.style?.fill?.color || cf?.scale || st.fill?.color || under(g.r1, g.c1)?.fill?.color || C.bg; ctx.fillRect(rc.x, rc.y, rc.w - (S.showGrid ? 1 : 0), rc.h - (S.showGrid ? 1 : 0)); }
  // 2γ. γραμμές δεδομένων
  if (hasCF) for (const [r, y, rh] of rows) for (const [c, x, cw] of cols) { const b = cfAt(r, c)?.bar; if (b) drawBar(b, x, y, cw, rh); }
  // 2δ. σκίαση επιλογής (κάτω από το κείμενο· το ενεργό κελί μένει ασκίαστο)
  if (!PRINT) shadeSelection(p);
  // 3. κείμενο (με επέκταση σε κενά γειτονικά κελιά)
  const firstC = cols.length ? cols[0][0] : 0; const lastC = cols.length ? cols[cols.length - 1][0] : 0;
  for (const [r, y, rh] of rows) {
    // κελιά λίγο αριστερά της ορατής περιοχής μπορεί να «χύνουν» κείμενο προς τα δεξιά
    for (let c = Math.max(0, firstC - 8); c <= Math.min(MAX_COLS - 1, lastC + 8); c++) {
      if (PRINT || (c >= firstC && c <= lastC)) continue;
      const v = S.wb.getValue(S.si, r, c); if (typeof v !== 'string' || !v) continue;
      drawCell(p, r, c, colX(p, c), y, g.cols.size(c) * z, rh, v, false, cfAt(r, c));
    }
    for (const [c, x, cw] of cols) { if (merges.length && mergeAt(r, c)) continue; const v = cellShown(r, c); if (v == null || v === '') continue; drawCell(p, r, c, x, y, cw, rh, v, false, cfAt(r, c)); }
  }
  for (const g of merges) { const v = cellShown(g.r1, g.c1); if (v == null || v === '') continue; const rc = rectIn(p, g.r1, g.c1, g.r2, g.c2); if (rc) drawCell(p, g.r1, g.c1, rc.x, rc.y, rc.w, rc.h, v, true, cfAt(g.r1, g.c1)); }
  // 4. περιγράμματα
  for (const [r, y, rh] of rows) for (const [c, x, cw] of cols) {
    let st = styleAt(wb, sh, r, c); const ub = under(r, c)?.border; if (ub) st = { ...st, border: { ...ub, ...(st.border || {}) } }; const cfb = hasCF ? cfAt(r, c)?.style?.border : null; if (cfb) st = { ...st, border: { ...(st.border || {}), ...cfb } }; if (!st.border) continue;
    const g = merges.length ? mergeAt(r, c) : null;
    if (g) { const b = st.border; drawBorders({ t: r === g.r1 ? b.t : null, b: r === g.r2 ? b.b : null, l: c === g.c1 ? b.l : null, r: c === g.c2 ? b.r : null }, x, y, cw, rh); }
    else drawBorders(st.border, x, y, cw, rh);
  }
  // 4β. επεκτάσεις (κουμπιά φίλτρων, λίστες επικύρωσης κ.λπ.)
  for (const fn of paneHooks) if (!PRINT || fn.print) fn({ ctx, p, z, sheet: sh, print: !!PRINT, rectIn: (r1, c1, r2, c2) => rectIn(p, r1, c1, r2, c2), addButton: (b) => { if (b.x + b.w > p.x && b.x < p.x + p.w && b.y + b.h > p.y && b.y < p.y + p.h) buttons.push(b); } });
  // 5. επιλογή, αντιγραφή, αναφορές τύπου
  if (!PRINT) drawOverlays(p);
  ctx.restore();
}
/* ---------- σχεδίαση για εκτύπωση/PDF ---------- */
let PRINT = null;
/**
 * Σχεδιάζει την περιοχή g ενός φύλλου σε οποιαδήποτε επιφάνεια (canvas ή PDF) στη θέση (x, y) με κλίμακα z.
 * opts: { grid: γραμμές πλέγματος, gridColor }. Χωρίς επιλογή, κουμπιά και επικαλύψεις.
 */
export function drawRegion(target, si, g, x, y, z, opts = {}) {
  const keep = { ctx, zoom: S.zoom, si: S.si, grid: S.showGrid, C, digitW, buttons };
  ctx = target; S.zoom = z; S.si = si; S.showGrid = !!opts.grid; C = { ...C, bg: '#ffffff', line: opts.gridColor || '#bfbfbf' }; digitW = new Map(); PRINT = opts;
  try {
    const G = geom(S.wb.sheets[si]);
    const w = (G.cols.pos(g.c2 + 1) - G.cols.pos(g.c1)) * z; const h = (G.rows.pos(g.r2 + 1) - G.rows.pos(g.r1)) * z;
    const p = { x, y, w, h, baseX: G.cols.pos(g.c1) * z, baseY: G.rows.pos(g.r1) * z, c0: g.c1, c1: g.c2, r0: g.r1, r1: g.r2 };
    drawPane(p);
    if (opts.grid) { ctx.fillStyle = C.line; ctx.fillRect(x, y, w, 1); ctx.fillRect(x, y, 1, h); }
    return { w, h };
  } finally { ctx = keep.ctx; S.zoom = keep.zoom; S.si = keep.si; S.showGrid = keep.grid; C = keep.C; digitW = keep.digitW; buttons = keep.buttons; PRINT = null; }
}

/* ---------- συγχωνευμένα κελιά ---------- */
const mergeIdx = new WeakMap();
function mergeIndex(sh = sheet()) {
  let m = mergeIdx.get(sh.merges);
  if (!m || m.n !== sh.merges.length) {
    m = { n: sh.merges.length, rows: new Map(), big: [] };
    for (const g of sh.merges) { if (g.r2 - g.r1 > 2000) { m.big.push(g); continue; } for (let r = g.r1; r <= g.r2; r++) { let a = m.rows.get(r); if (!a) m.rows.set(r, (a = [])); a.push(g); } }
    mergeIdx.set(sh.merges, m);
  }
  return m;
}
/** Η συγχωνευμένη περιοχή που περιέχει το κελί (ή undefined). */
export function mergeAt(r, c, sh = sheet()) {
  if (!sh.merges.length) return undefined; const m = mergeIndex(sh);
  for (const g of m.rows.get(r) || []) if (c >= g.c1 && c <= g.c2) return g;
  for (const g of m.big) if (r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2) return g;
  return undefined;
}
/** Συγχωνεύσεις που φαίνονται σε ένα τμήμα. */
function visibleMerges(p) { const sh = sheet(); if (!sh.merges.length) return []; return sh.merges.filter((g) => g.r2 >= p.r0 && g.r1 <= p.r1 && g.c2 >= p.c0 && g.c1 <= p.c1 && (g.r2 > g.r1 || g.c2 > g.c1)); }

/** Τι εμφανίζεται σε ένα κελί (τιμή ή τύπος, αν είναι ενεργή η «Εμφάνιση τύπων»). */
function cellShown(r, c) {
  if (S.showFormulas) { const cell = sheet().cell(r, c); if (cell?.f != null) return { formula: '=' + cell.f }; }
  return S.wb.getValue(S.si, r, c);
}
const isEmptyAt = (r, c) => { const sh = sheet(); const cell = sh.cells.get(key(r, c)); return !(cell && (cell.v != null && cell.v !== '' || cell.f != null)) && !sh.spill.has(key(r, c)) && !mergeAt(r, c); };
let digitW = new Map();
function measure0(font) { let w = digitW.get(font); if (w == null) { ctx.font = font; w = ctx.measureText('0').width; digitW.set(font, w); } return w; }

/** Κείμενο προς εμφάνιση + χρώμα για μια τιμή. */
export function displayText(v, st, cellWidthPx, font) {
  if (v && v.formula) return { text: v.formula, align: 'left' };
  if (isErr(v)) return { text: v.code, align: 'center' };
  if (typeof v === 'boolean') return { text: v ? 'TRUE' : 'FALSE', align: 'center' };
  if (typeof v === 'string') { const f = st.numFmt; if (f && f.includes('@')) return { ...format(v, f), align: 'left' }; return { text: v, align: 'left' }; }
  if (typeof v === 'number') {
    const fmt = st.numFmt || 'General';
    if (fmt === 'General') { const dw = measure0(font); const chars = Math.max(1, Math.floor((cellWidthPx - 4) / dw)); return { text: generalNum(v, Math.min(11, chars)), align: 'right', general: true }; }
    return { ...format(v, fmt), align: 'right' };
  }
  return { text: String(v), align: 'left' };
}

/** Γραμμή δεδομένων (μορφοποίηση υπό όρους). */
function drawBar(b, x, y, cw, rh) {
  const z = S.zoom; const padY = 2 * z; const w = cw - 4 * z; const x0 = x + 2 * z + w * b.axis; const len = (b.frac - b.axis) * w;
  const bx = len >= 0 ? x0 : x0 + len; const bw = Math.abs(len); if (bw < 0.5) return;
  const col = b.neg ? '#ff0000' : b.color;
  if (b.gradient) { const gr = ctx.createLinearGradient(bx, 0, bx + bw, 0); if (b.neg) { gr.addColorStop(0, '#ffffff'); gr.addColorStop(1, col); } else { gr.addColorStop(0, col); gr.addColorStop(1, '#ffffff'); } ctx.fillStyle = gr; } else ctx.fillStyle = col;
  ctx.fillRect(bx, y + padY, bw, rh - 2 * padY - 1);
  if (b.gradient) { ctx.strokeStyle = col; ctx.lineWidth = 1; ctx.strokeRect(Math.round(bx) + 0.5, Math.round(y + padY) + 0.5, Math.max(0, bw - 1), rh - 2 * padY - 2); }
  if (b.axis > 0 && b.axis < 1) { ctx.fillStyle = '#000'; for (let yy = y + padY; yy < y + rh - padY; yy += 2 * z) ctx.fillRect(Math.round(x0), yy, 1, z); }
}
function drawCell(p, r, c, x, y, cw, rh, v, merged = false, cfr = null) {
  const sh = sheet(); let st = styleAt(S.wb, sh, r, c); const z = S.zoom;
  if (underFn) { const u = underFn(S.si, r, c); if (u) st = mergeStyle(u, st); }
  if (cfr) {
    if (cfr.style) st = mergeStyle(st, cfr.style);
    if (cfr.icon) { const sz = Math.min(16 * z, rh - 2 * z); drawIcon(ctx, cfr.icon.set, cfr.icon.idx, cfr.icon.n, x + 2 * z, y + rh - sz - Math.max(1, (rh - sz) / 2), sz); x += sz + 3 * z; cw -= sz + 3 * z; merged = true; }
    if (cfr.hide) return;
  }
  const font = cssFont(st, z); const cellInfo = sh.cells.get(key(r, c));
  const d = displayText(v, cellInfo?.guess && !st.numFmt ? { ...st, numFmt: cellInfo.guess } : st, cw, font);
  let text = d.text; if (text == null || text === '') return;
  const al = st.align || {}; let h = al.h && al.h !== 'general' ? al.h : d.align; const vAl = al.v === 'justify' || al.v === 'distributed' ? 'center' : al.v || 'bottom';
  if (h === 'distributed') h = 'center'; else if (h === 'justify') h = 'left'; else if (h === 'centerContinuous') h = 'center';
  const pad = 3 * z; const indent = (al.indent || 0) * 9 * z;
  let fnt = font; let fsize = (st.font?.size || 11) * (96 / 72) * z;
  if (st.font?.va) { fsize *= 0.7; fnt = font.replace(/[\d.]+px/, fsize.toFixed(2) + 'px'); }
  ctx.font = fnt; ctx.fillStyle = d.color || st.font?.color || '#000000'; ctx.textBaseline = 'alphabetic';
  // περιστρεφόμενο / κατακόρυφο κείμενο
  if (al.rotate) {
    ctx.save(); ctx.beginPath(); ctx.rect(x, y, cw, rh); ctx.clip();
    if (al.rotate === 255) { const lh = fsize * 1.1; const chars = [...String(text)]; let ty = vAl === 'top' ? y + pad : vAl === 'center' ? y + (rh - chars.length * lh) / 2 : y + rh - chars.length * lh - pad; ctx.textAlign = 'center'; for (const ch of chars) { ty += lh; ctx.fillText(ch, x + cw / 2, ty - lh * 0.2); } ctx.restore(); ctx.textAlign = 'left'; return; }
    const ang = (-al.rotate * Math.PI) / 180; const tw0 = ctx.measureText(text).width; const cos = Math.abs(Math.cos(ang)); const sin = Math.abs(Math.sin(ang));
    const bw = tw0 * cos + fsize * sin; const bh = tw0 * sin + fsize * cos;
    const cx = h === 'left' ? x + pad + bw / 2 : h === 'right' ? x + cw - pad - bw / 2 : x + cw / 2; const cy = vAl === 'top' ? y + pad + bh / 2 : vAl === 'center' ? y + rh / 2 : y + rh - pad - bh / 2;
    ctx.translate(cx, cy); ctx.rotate(ang); ctx.textAlign = 'center'; ctx.fillText(text, 0, fsize * 0.35); ctx.restore(); ctx.textAlign = 'left'; return;
  }
  // γέμισμα: επανάληψη του κειμένου σε όλο το πλάτος
  if (al.h === 'fill' && typeof text === 'string') { const tw0 = ctx.measureText(text).width; if (tw0 > 0) { const n = Math.max(1, Math.floor((cw - 2 * pad) / tw0)); text = text.repeat(n); h = 'left'; merged = true; } }
  // σμίκρυνση για προσαρμογή
  if (al.shrink && !al.wrap) { const tw0 = ctx.measureText(String(text).split('\n')[0]).width; const avail = cw - 2 * pad - indent; if (tw0 > avail && tw0 > 0) { const k = Math.max(0.2, avail / tw0); fsize *= k; fnt = fnt.replace(/[\d.]+px/, fsize.toFixed(2) + 'px'); ctx.font = fnt; merged = true; } }
  if (al.wrap && typeof v === 'string') {
    const lines = wrapLines(text, cw - 2 * pad - indent); const lh = fsize * 1.2; const total = lines.length * lh;
    let ty = vAl === 'top' ? y + pad : vAl === 'center' ? y + (rh - total) / 2 : y + rh - total - pad / 2; ty = Math.max(y, ty);
    ctx.save(); ctx.beginPath(); ctx.rect(x, y, cw, rh); ctx.clip();
    for (const ln of lines) { const tw = ctx.measureText(ln).width; const tx = h === 'right' ? x + cw - pad - tw : h === 'center' ? x + (cw - tw) / 2 : x + pad + indent; ctx.fillText(ln, tx, ty + fsize); deco(st, tx, ty + fsize, tw, z); ty += lh; }
    ctx.restore(); return;
  }
  text = text.split('\n')[0];
  let tw = ctx.measureText(text).width;
  // αριθμοί που δεν χωρούν: «####» (όπως στο Excel)
  if (typeof v === 'number' && tw > cw - 2 * pad && !S.showFormulas) { const hw2 = ctx.measureText('#').width; text = '#'.repeat(Math.max(1, Math.floor((cw - 2 * pad) / hw2))); tw = ctx.measureText(text).width; }
  let by = vAl === 'top' ? y + pad + fsize * 0.85 : vAl === 'center' ? y + rh / 2 + fsize * 0.35 : y + rh - Math.max(3 * z, (rh - fsize) * 0.25 + 2 * z);
  if (st.font?.va === 'superscript') by -= fsize * 0.45; else if (st.font?.va === 'subscript') by += fsize * 0.2;
  // περιοχή σχεδίασης: επέκταση στα κενά γειτονικά κελιά (μόνο για κείμενο)
  let left = x; let right = x + cw; const g = geom();
  if (!merged && (typeof v === 'string' || (v && v.formula))) {
    if (tw > cw - 2 * pad - indent) {
      if (h === 'left' || h === 'center') { let cc = c + 1; while (right - x < tw + 2 * pad + indent && cc < MAX_COLS && isEmptyAt(r, cc) && cc - c < 60) { right += g.cols.size(cc) * z; cc++; } }
      if (h === 'right' || h === 'center') { let cc = c - 1; while (right - left < tw + 2 * pad && cc >= 0 && isEmptyAt(r, cc) && c - cc < 60) { left -= g.cols.size(cc) * z; cc--; } }
      // καθαρισμός των γραμμών πλέγματος κάτω από την επέκταση
      if (right > x + cw) { ctx.fillStyle = C.bg; ctx.fillRect(x + cw - 1, y, right - (x + cw) + 0.5, rh - 1); }
      if (left < x) { ctx.fillStyle = C.bg; ctx.fillRect(left, y, x - left, rh - 1); }
      ctx.fillStyle = d.color || st.font?.color || '#000000';
    }
  }
  const tx = h === 'right' ? right - pad - tw : h === 'center' ? left + (right - left - tw) / 2 : left + pad + indent;
  ctx.save(); ctx.beginPath(); ctx.rect(left, y, right - left, rh); ctx.clip();
  ctx.fillText(text, tx, by); deco(st, tx, by, tw, z);
  ctx.restore();
}
function deco(st, x, y, w, z) {
  const f = st.font || {}; if (!f.u && !f.s) return;
  const t = Math.max(1, Math.round(z));
  if (f.u) { ctx.fillRect(x, y + 2 * z, w, t); if (f.u === 'double') ctx.fillRect(x, y + 4 * z, w, t); }
  if (f.s) ctx.fillRect(x, y - (st.font?.size || 11) * 0.35 * z, w, t);
}
function wrapLines(text, maxW) {
  const out = [];
  for (const para of text.split('\n')) {
    const words = para.split(/(\s+)/); let line = '';
    for (const w of words) { const t = line + w; if (ctx.measureText(t).width > maxW && line.trim()) { out.push(line.trimEnd()); line = w.trimStart(); } else line = t; }
    out.push(line);
  }
  return out;
}
const BW = { thin: 1, hair: 1, dotted: 1, dashed: 1, dashDot: 1, dashDotDot: 1, medium: 2, mediumDashed: 2, mediumDashDot: 2, mediumDashDotDot: 2, slantDashDot: 2, thick: 3, double: 3 };
function drawBorders(b, x, y, w, h) {
  const side = (s, x1, y1, x2, y2) => {
    if (!s || !s.style) return; const lw = BW[s.style] || 1; ctx.strokeStyle = s.color || '#000'; ctx.lineWidth = s.style === 'double' ? 1 : lw;
    ctx.setLineDash(/dot/i.test(s.style) && !/dash/i.test(s.style) ? [1, 2] : /dash/i.test(s.style) ? [4, 2] : []);
    const off = lw % 2 ? 0.5 : 0;
    ctx.beginPath();
    if (y1 === y2) { ctx.moveTo(x1 - 0.5, Math.round(y1) - off); ctx.lineTo(x2, Math.round(y2) - off); if (s.style === 'double') { ctx.moveTo(x1, Math.round(y1) - off + 2); ctx.lineTo(x2, Math.round(y2) - off + 2); } }
    else { ctx.moveTo(Math.round(x1) - off, y1 - 0.5); ctx.lineTo(Math.round(x2) - off, y2); if (s.style === 'double') { ctx.moveTo(Math.round(x1) - off + 2, y1); ctx.lineTo(Math.round(x2) - off + 2, y2); } }
    ctx.stroke(); ctx.setLineDash([]);
  };
  side(b.t, x, y, x + w, y); side(b.b, x, y + h, x + w, y + h); side(b.l, x, y, x, y + h); side(b.r, x + w, y, x + w, y + h);
}

/** Ορθογώνιο οθόνης μιας περιοχής μέσα σε ένα τμήμα (ή null αν δεν φαίνεται). */
function rectIn(p, r1, c1, r2, c2) {
  const g = geom(); const z = S.zoom;
  const x1 = colX(p, c1); const x2 = colX(p, c2) + g.cols.size(c2) * z; const y1 = rowY(p, r1); const y2 = rowY(p, r2) + g.rows.size(r2) * z;
  if (x2 < p.x || x1 > p.x + p.w || y2 < p.y || y1 > p.y + p.h) return null;
  return { x: x1, y: y1, w: x2 - x1, h: y2 - y1 };
}
function shadeSelection(p) {
  const sel = S.sel; if (sel.ranges.length === 1 && sel.ranges[0].r1 === sel.ranges[0].r2 && sel.ranges[0].c1 === sel.ranges[0].c2) return;
  ctx.beginPath(); let any = false;
  for (const rg of sel.ranges) { const rc = rectIn(p, rg.r1, rg.c1, rg.r2, rg.c2); if (rc) { ctx.rect(rc.x, rc.y, rc.w, rc.h); any = true; } }
  if (!any) return;
  const am = mergeAt(sel.r, sel.c); const act = am ? rectIn(p, am.r1, am.c1, am.r2, am.c2) : rectIn(p, sel.r, sel.c, sel.r, sel.c); if (act) ctx.rect(act.x, act.y, act.w, act.h);
  ctx.fillStyle = C.sel; ctx.fill('evenodd');
}
let antOffset = 0;
function drawOverlays(p) {
  // αναφορές του τύπου που επεξεργάζεσαι (χρωματιστά πλαίσια)
  for (const hl of S.highlights) { if (hl.si !== S.si) continue; const rc = rectIn(p, hl.r1, hl.c1, hl.r2, hl.c2); if (!rc) continue; ctx.fillStyle = hl.color + '22'; ctx.fillRect(rc.x, rc.y, rc.w, rc.h); ctx.strokeStyle = hl.color; ctx.lineWidth = hl.active ? 2 : 1.5; ctx.setLineDash(hl.active ? [4, 2] : []); ctx.strokeRect(rc.x + 0.5, rc.y + 0.5, rc.w - 1, rc.h - 1); ctx.setLineDash([]); }
  const sel = S.sel; const one = sel.ranges.length === 1 && sel.ranges[0].r1 === sel.ranges[0].r2 && sel.ranges[0].c1 === sel.ranges[0].c2;
  const am = mergeAt(sel.r, sel.c); const act = am ? rectIn(p, am.r1, am.c1, am.r2, am.c2) : rectIn(p, sel.r, sel.c, sel.r, sel.c);
  let lr = lastRange(); if (lr.r1 === lr.r2 && lr.c1 === lr.c2) { const m = mergeAt(lr.r1, lr.c1); if (m) lr = m; } const rc = rectIn(p, lr.r1, lr.c1, lr.r2, lr.c2);
  if (rc && !S.editing?.hideSel) {
    ctx.strokeStyle = C.selLine; ctx.lineWidth = 2; ctx.strokeRect(rc.x - 0.5, rc.y - 0.5, rc.w, rc.h);
    // λαβή συμπλήρωσης
    if (!S.editing) { ctx.fillStyle = C.selLine; ctx.fillRect(rc.x + rc.w - 4, rc.y + rc.h - 4, 7, 7); ctx.fillStyle = C.bg; ctx.fillRect(rc.x + rc.w - 4, rc.y + rc.h - 5, 7, 1); ctx.fillRect(rc.x + rc.w - 5, rc.y + rc.h - 4, 1, 7); ctx.fillStyle = C.selLine; ctx.fillRect(rc.x + rc.w - 3, rc.y + rc.h - 3, 5, 5); }
  }
  if (act && !one) { ctx.strokeStyle = C.selLine; ctx.lineWidth = 1; ctx.strokeRect(act.x + 0.5, act.y + 0.5, act.w - 2, act.h - 2); }
  // περιοχή χυσίματος του ενεργού κελιού
  const sh = sheet(); const anchor = sh.spills.has(key(sel.r, sel.c)) ? key(sel.r, sel.c) : sh.spill.get(key(sel.r, sel.c));
  if (anchor != null) { const ext = sh.spills.get(anchor); if (ext && !ext.blocked) { const ar = Math.floor(anchor / MAX_COLS); const ac = anchor % MAX_COLS; const s = rectIn(p, ar, ac, ar + ext.rows - 1, ac + ext.cols - 1); if (s) { ctx.strokeStyle = '#4f86e8'; ctx.lineWidth = 1; ctx.setLineDash([3, 2]); ctx.strokeRect(s.x + 0.5, s.y + 0.5, s.w - 1, s.h - 1); ctx.setLineDash([]); } } }
  // πλαίσιο αντιγραφής («μυρμήγκια»)
  if (S.copy && S.copy.si === S.si) { const cr = rectIn(p, S.copy.r1, S.copy.c1, S.copy.r2, S.copy.c2); if (cr) { ctx.lineWidth = 2; ctx.strokeStyle = '#fff'; ctx.strokeRect(cr.x, cr.y, cr.w - 1, cr.h - 1); ctx.strokeStyle = C.selLine; ctx.setLineDash([4, 3]); ctx.lineDashOffset = -antOffset; ctx.strokeRect(cr.x, cr.y, cr.w - 1, cr.h - 1); ctx.setLineDash([]); ctx.lineDashOffset = 0; } }
}
setInterval(() => { if (S.copy) { antOffset = (antOffset + 1) % 14; render(); } }, 90);

function drawHeaders(ps) {
  if (!S.showHead) return;
  const g = geom(); const z = S.zoom; const sel = S.sel;
  const selCols = (c) => sel.ranges.some((r) => c >= r.c1 && c <= r.c2); const selRows = (r) => sel.ranges.some((x) => r >= x.r1 && r <= x.r2);
  const fullCol = (c) => sel.ranges.some((r) => r.r1 === 0 && r.r2 === MAX_ROWS - 1 && c >= r.c1 && c <= r.c2); const fullRow = (r) => sel.ranges.some((x) => x.c1 === 0 && x.c2 === MAX_COLS - 1 && r >= x.r1 && r <= x.r2);
  ctx.font = `${Math.max(9, 11 * Math.min(1.3, z)).toFixed(1)}px "Segoe UI", Arial, sans-serif`; ctx.textAlign = 'center'; ctx.textBaseline = 'middle';
  // στήλες
  const T = V.oh; const HH = V.hh - V.oh; const L = V.ow; const HW = V.hw - V.ow;
  ctx.fillStyle = C.head; ctx.fillRect(V.hw, T, W - V.hw, HH);
  for (const p of ps.filter((q) => q.y === V.hh)) {
    ctx.save(); ctx.beginPath(); ctx.rect(p.x, T, p.w, HH); ctx.clip();
    for (let c = p.c0; c <= p.c1; c++) {
      const cw = g.cols.size(c) * z; if (!cw) continue; const x = colX(p, c);
      if (selCols(c)) { ctx.fillStyle = fullCol(c) ? C.selLine : C.headSel; ctx.fillRect(x, T, cw, HH); ctx.fillStyle = C.selLine; ctx.fillRect(x, V.hh - 2, cw, 2); }
      ctx.fillStyle = C.headLine; ctx.fillRect(Math.round(x + cw) - 1, T, 1, HH);
      ctx.fillStyle = fullCol(c) ? '#fff' : selCols(c) ? C.headSelText : C.headText; ctx.fillText(colName(c), x + cw / 2, T + HH / 2 + 0.5);
    }
    ctx.restore();
  }
  // γραμμές
  ctx.fillStyle = C.head; ctx.fillRect(L, V.hh, HW, H - V.hh);
  for (const p of ps.filter((q) => q.x === V.hw)) {
    ctx.save(); ctx.beginPath(); ctx.rect(L, p.y, HW, p.h); ctx.clip();
    for (let r = p.r0; r <= p.r1; r++) {
      const rh = g.rows.size(r) * z; if (!rh) continue; const y = rowY(p, r);
      if (selRows(r)) { ctx.fillStyle = fullRow(r) ? C.selLine : C.headSel; ctx.fillRect(L, y, HW, rh); ctx.fillStyle = C.selLine; ctx.fillRect(V.hw - 2, y, 2, rh); }
      ctx.fillStyle = C.headLine; ctx.fillRect(L, Math.round(y + rh) - 1, HW, 1);
      ctx.fillStyle = fullRow(r) ? '#fff' : selRows(r) ? C.headSelText : C.headText; ctx.fillText(String(r + 1), L + HW / 2, y + rh / 2 + 0.5);
    }
    ctx.restore();
  }
  ctx.fillStyle = C.headLine; ctx.fillRect(L, V.hh - 1, W - L, 1); ctx.fillRect(V.hw - 1, T, 1, H - T);
  // γωνία
  ctx.fillStyle = C.head; ctx.fillRect(L, T, HW - 1, HH - 1);
  ctx.fillStyle = '#b5bcc4'; ctx.beginPath(); ctx.moveTo(V.hw - 5, V.hh - 5); ctx.lineTo(V.hw - 5, V.hh - 14 * Math.min(1, z)); ctx.lineTo(V.hw - 14 * Math.min(1, z), V.hh - 5); ctx.closePath(); ctx.fill();
  ctx.textAlign = 'left';
}

/* ---------- διάρθρωση (ομαδοποίηση γραμμών/στηλών) ---------- */
function drawOutline(ps) {
  outlineBtns = []; if (!V.ow && !V.oh) return;
  const sh = sheet(); const g = geom(); const z = S.zoom; const ol = outlineLevels(); const step = Math.round(14 * Math.min(1.3, Math.max(0.8, z))); const bs = Math.max(9, step - 4);
  const below = sh.props.summaryBelow !== false; const right = sh.props.summaryRight !== false;
  ctx.fillStyle = C.head; if (V.ow) ctx.fillRect(0, 0, V.ow, H); if (V.oh) ctx.fillRect(0, 0, W, V.oh);
  ctx.font = `${Math.max(8, 9.5 * Math.min(1.2, z)).toFixed(1)}px "Segoe UI", Arial, sans-serif`; ctx.textAlign = 'center'; ctx.textBaseline = 'middle';
  const button = (x, y, label, act) => { ctx.fillStyle = '#fff'; ctx.fillRect(x, y, bs, bs); ctx.strokeStyle = '#8a9099'; ctx.lineWidth = 1; ctx.strokeRect(x + 0.5, y + 0.5, bs - 1, bs - 1); ctx.fillStyle = '#333';
    if (label === '+' || label === '−') { const m = Math.round(bs / 2); ctx.fillRect(x + 2.5, y + m - 0.5, bs - 5, 1); if (label === '+') ctx.fillRect(x + m - 0.5, y + 2.5, 1, bs - 5); } else ctx.fillText(label, x + bs / 2, y + bs / 2 + 0.5);
    outlineBtns.push({ x, y, w: bs, h: bs, act }); };
  // κουμπιά επιπέδων
  if (V.ow) for (let k = 1; k <= ol.r + 1; k++) button(2 + (k - 1) * step, V.oh + Math.max(1, (V.hh - V.oh - bs) / 2), String(k), { type: 'level', axis: 'row', level: k });
  if (V.oh) for (let k = 1; k <= ol.c + 1; k++) button(V.ow + Math.max(1, (V.hw - V.ow - bs) / 2), 2 + (k - 1) * step, String(k), { type: 'level', axis: 'col', level: k });
  ctx.strokeStyle = '#6b7280'; ctx.lineWidth = 1;
  // γραμμές: για κάθε επίπεδο, συνεχόμενα τμήματα με level ≥ L
  const groups = (axis) => { const m = axis === 'row' ? sh.rows : sh.cols; const out = []; const keys = [...m.entries()].filter(([, o]) => o.level).map(([i]) => i).sort((a, b) => a - b); const lv = (i) => m.get(i)?.level || 0;
    for (let L = 1; L <= 7; L++) { let start = null; let prev = null; for (const i of keys) { if (lv(i) >= L) { if (start == null || i !== prev + 1) { if (start != null) out.push({ L, a: start, b: prev }); start = i; } prev = i; } } if (start != null) out.push({ L, a: start, b: prev }); }
    return out; };
  if (V.ow) for (const p of ps.filter((q) => q.x === V.hw)) {
    ctx.save(); ctx.beginPath(); ctx.rect(0, p.y, V.ow, p.h); ctx.clip();
    for (const gr of groups('row')) {
      if (gr.b < p.r0 - 1 || gr.a > p.r1 + 1) continue; const x = 2 + (gr.L - 1) * step + bs / 2;
      const sum = below ? gr.b + 1 : gr.a - 1; const collapsed = !!sh.rows.get(sum)?.collapsed || g.rows.hidden(gr.a) && g.rows.hidden(gr.b);
      const y1 = rowY(p, gr.a); const y2 = rowY(p, gr.b) + g.rows.size(gr.b) * z;
      if (!collapsed && y2 > y1) { ctx.beginPath(); ctx.moveTo(x + 0.5, below ? y1 + 2 : y2 - 2); ctx.lineTo(x + 0.5, below ? y2 : y1); ctx.lineTo(x + 4.5, below ? y2 : y1); ctx.stroke(); }
      if (sum >= 0 && sum < MAX_ROWS && !g.rows.hidden(sum)) { const ys = rowY(p, sum); const rh = g.rows.size(sum) * z; button(x - bs / 2, ys + (rh - bs) / 2, collapsed ? '+' : '−', { type: 'toggle', axis: 'row', a: gr.a, b: gr.b, level: gr.L, collapsed }); }
    }
    ctx.restore();
  }
  if (V.oh) for (const p of ps.filter((q) => q.y === V.hh)) {
    ctx.save(); ctx.beginPath(); ctx.rect(p.x, 0, p.w, V.oh); ctx.clip();
    for (const gr of groups('col')) {
      if (gr.b < p.c0 - 1 || gr.a > p.c1 + 1) continue; const y = 2 + (gr.L - 1) * step + bs / 2;
      const sum = right ? gr.b + 1 : gr.a - 1; const collapsed = !!sh.cols.get(sum)?.collapsed || g.cols.hidden(gr.a) && g.cols.hidden(gr.b);
      const x1 = colX(p, gr.a); const x2 = colX(p, gr.b) + g.cols.size(gr.b) * z;
      if (!collapsed && x2 > x1) { ctx.beginPath(); ctx.moveTo(right ? x1 + 2 : x2 - 2, y + 0.5); ctx.lineTo(right ? x2 : x1, y + 0.5); ctx.lineTo(right ? x2 : x1, y + 4.5); ctx.stroke(); }
      if (sum >= 0 && sum < MAX_COLS && !g.cols.hidden(sum)) { const xs = colX(p, sum); const cw = g.cols.size(sum) * z; button(xs + (cw - bs) / 2, y - bs / 2, collapsed ? '+' : '−', { type: 'toggle', axis: 'col', a: gr.a, b: gr.b, level: gr.L, collapsed }); }
    }
    ctx.restore();
  }
  ctx.fillStyle = C.headLine; if (V.ow) ctx.fillRect(V.ow - 1, V.oh, 1, H); if (V.oh) ctx.fillRect(V.ow, V.oh - 1, W, 1);
  ctx.textAlign = 'left';
}

/* ---------- συντεταγμένες ---------- */
/** Σημείο οθόνης (σχετικό με το πλέγμα) → { r, c, zone }. zone: 'cell' | 'colhead' | 'rowhead' | 'corner'. */
export function hit(x, y) {
  const g = geom(); const z = S.zoom; const ps = panes();
  const inX = (p) => x >= p.x && x < p.x + p.w; const inY = (p) => y >= p.y && y < p.y + p.h;
  const ob = outlineBtns.find((b) => x >= b.x && x < b.x + b.w && y >= b.y && y < b.y + b.h); if (ob) return { zone: 'outline', act: ob.act };
  if (x < V.ow || y < V.oh) return { zone: 'gutter' };
  if (x < V.hw && y < V.hh) return { zone: 'corner' };
  if (y < V.hh) { const p = ps.find(inX) || ps[0]; return { zone: 'colhead', c: g.cols.index((x - p.x + p.baseX) / z), r: 0, p }; }
  if (x < V.hw) { const p = ps.find(inY) || ps[0]; return { zone: 'rowhead', r: g.rows.index((y - p.y + p.baseY) / z), c: 0, p }; }
  const p = ps.find((q) => inX(q) && inY(q)) || ps[0];
  return { zone: 'cell', r: Math.min(MAX_ROWS - 1, g.rows.index((y - p.y + p.baseY) / z)), c: Math.min(MAX_COLS - 1, g.cols.index((x - p.x + p.baseX) / z)), p };
}
/** Ορθογώνιο κελιού στην οθόνη (σχετικό με το πλέγμα), στο κατάλληλο τμήμα. */
export function cellRect(r, c) {
  const g = geom(); const z = S.zoom; const ps = panes();
  const wy = r < V.fr ? V.hh : V.hh + V.fh; const wx = c < V.fc ? V.hw : V.hw + V.fw;
  const p = ps.find((q) => q.y === wy && q.x === wx) || ps[0];
  const m = mergeAt(r, c); if (m && m.r1 === r && m.c1 === c) return { x: colX(p, c), y: rowY(p, r), w: (g.cols.pos(m.c2 + 1) - g.cols.pos(c)) * z, h: (g.rows.pos(m.r2 + 1) - g.rows.pos(r)) * z, p };
  return { x: colX(p, c), y: rowY(p, r), w: g.cols.size(c) * z, h: g.rows.size(r) * z, p };
}
export const view = () => ({ ...V, W, H });

/** Κύλιση ώστε να φαίνεται το κελί. */
export function scrollTo(r, c) {
  const g = geom(); const z = S.zoom;
  if (r >= V.fr) {
    const top = (g.rows.pos(r) - g.rows.pos(V.fr)) * z; const bot = top + g.rows.size(r) * z; const vis = H - V.hh - V.fh;
    if (top < scroller.scrollTop) scroller.scrollTop = top; else if (bot > scroller.scrollTop + vis) scroller.scrollTop = bot - vis;
  }
  if (c >= V.fc) {
    const left = (g.cols.pos(c) - g.cols.pos(V.fc)) * z; const right = left + g.cols.size(c) * z; const vis = W - V.hw - V.fw;
    if (left < scroller.scrollLeft) scroller.scrollLeft = left; else if (right > scroller.scrollLeft + vis) scroller.scrollLeft = Math.min(left, right - vis);
  }
}
export function ensureExtent(r, c) { if (r + 30 > V.extR || c + 10 > V.extC) { V.extR = Math.max(V.extR, r + 60); V.extC = Math.max(V.extC, c + 15); updateExtent(); } }
export function scrollPos() { return { x: scroller.scrollLeft, y: scroller.scrollTop }; }
export function setScroll(x, y) { scroller.scrollLeft = x; scroller.scrollTop = y; }

export function initGrid() {
  cv = $('#gridCanvas'); ctx = cv.getContext('2d'); scroller = $('#gridScroll'); spacer = $('#gridSpacer');
  scroller.addEventListener('scroll', () => {
    // «άπειρη» κύλιση: στο τέλος προστίθενται γραμμές/στήλες
    if (scroller.scrollTop + scroller.clientHeight > scroller.scrollHeight - 300 && V.extR < MAX_ROWS) { V.extR = Math.min(MAX_ROWS, V.extR + 500); updateExtent(); }
    if (scroller.scrollLeft + scroller.clientWidth > scroller.scrollWidth - 300 && V.extC < MAX_COLS) { V.extC = Math.min(MAX_COLS, V.extC + 30); updateExtent(); }
    renderNow(); emit('scroll');
  }, { passive: true });
  new ResizeObserver(() => renderNow()).observe(cv.parentElement);
  new MutationObserver(() => render()).observe(document.documentElement, { attributes: true, attributeFilter: ['class'] });
  on('render', render);
  digitW = new Map();
  renderNow();
}
export { MAX_ROWS, MAX_COLS, isArr };
