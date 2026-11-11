// Πίνακες (Μορφοποίηση ως πίνακα / Εισαγωγή → Πίνακας): στυλ, επιλογές, γραμμή συνόλων, αυτόματη επέκταση,
// υπολογιζόμενες στήλες, καρτέλα «Σχεδίαση πίνακα».
import { denied } from './guard.js';
import { S, $, $$, sheet, lastRange, toast, on, emit, commands } from './state.js';
import { currentRegion, dataChanged, selectRange } from './sel.js';
import { render, invalidateGeom, setUnderLayer, onPaneDraw } from './grid.js';
import { colName, key, parseRange, MAX_ROWS, MAX_COLS } from '../engine/address.js';
import { offsetRefs } from '../engine/refedit.js';
import { isErr } from '../engine/values.js';
import { dialog } from './dialogs.js';
import { registerMenu, showMenu } from './menus.js';
import { unfilterRows } from '../core/sorting.js';
import { guessHeader } from './data.js';
import { intern } from '../core/styles.js';

const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
const snapSel = () => ({ ...S.sel, ranges: S.sel.ranges.map((x) => ({ ...x })) });
function done() { S.wb.reindexAll(); S.wb.recalcAll(); invalidateGeom(); dataChanged(); S.cf?.invalidate(); emit('changed'); render(); refreshTab(); }

/* ======================= Στυλ πινάκων ======================= */
const ACC = ['#000000', '#4472c4', '#ed7d31', '#a5a5a5', '#ffc000', '#5b9bd5', '#70ad47'];
const tint = (hex, t) => '#' + [1, 3, 5].map((i) => { const c = parseInt(hex.slice(i, i + 2), 16); return Math.round(c + (255 - c) * t).toString(16).padStart(2, '0'); }).join('');
const shade = (hex, t) => '#' + [1, 3, 5].map((i) => { const c = parseInt(hex.slice(i, i + 2), 16); return Math.round(c * (1 - t)).toString(16).padStart(2, '0'); }).join('');
const line = (c, style = 'thin') => ({ style, color: c });
/** Ορισμός στυλ πίνακα από το όνομα (TableStyleLight1…21, Medium1…28, Dark1…11), κατά προσέγγιση του Excel. */
export function tableStyleDef(name = 'TableStyleMedium2') {
  const m = /TableStyle(Light|Medium|Dark)(\d+)/.exec(name || ''); if (!m) return tableStyleDef('TableStyleMedium2');
  const fam = m[1]; const n = +m[2]; const ci = (n - 1) % 7; const col = ACC[ci]; const grp = Math.floor((n - 1) / 7);
  const gray = ci === 0; const light = gray ? '#d9d9d9' : tint(col, 0.8); const mid = gray ? '#a6a6a6' : tint(col, 0.6);
  if (fam === 'Light') {
    if (grp === 0) return { header: { font: { b: true }, border: { b: line(col) } }, band: { fill: { color: light } }, total: { font: { b: true }, border: { t: line(col, 'double') } }, outer: { t: line(col), b: line(col) } };
    if (grp === 1) return { header: { fill: { color: col }, font: { b: true, color: '#ffffff' } }, band: { border: { t: line(col), b: line(col) } }, total: { font: { b: true }, border: { t: line(col, 'double') } }, outer: { t: line(col), b: line(col), l: line(col), r: line(col) } };
    return { header: { font: { b: true }, border: { b: line(col) } }, band: { fill: { color: light } }, total: { font: { b: true }, border: { t: line(col, 'double') } }, grid: line(col), outer: { t: line(col), b: line(col), l: line(col), r: line(col) } };
  }
  if (fam === 'Medium') {
    const hcol = gray ? '#000000' : col;
    if (grp === 0) return { header: { fill: { color: hcol }, font: { b: true, color: '#ffffff' } }, band: { fill: { color: light } }, band2: { fill: { color: '#ffffff' } }, total: { font: { b: true }, border: { t: line(hcol, 'double') } }, rowLine: line(gray ? '#a6a6a6' : tint(col, 0.4)), outer: {} };
    if (grp === 1) return { header: { fill: { color: hcol }, font: { b: true, color: '#ffffff' } }, band: { fill: { color: mid } }, band2: { fill: { color: light } }, total: { font: { b: true }, border: { t: line('#ffffff', 'medium') }, fill: { color: mid } }, grid: line('#ffffff'), outer: {} };
    if (grp === 2) return { header: { font: { b: true }, border: { b: line('#000000', 'medium') } }, band: { fill: { color: gray ? '#d9d9d9' : light } }, total: { font: { b: true }, border: { t: line('#000000', 'double') } }, outer: { t: line('#000000', 'medium'), b: line('#000000', 'medium') } };
    return { header: { fill: { color: light }, font: { b: true } }, band: { fill: { color: mid } }, band2: { fill: { color: light } }, total: { font: { b: true }, border: { t: line(col, 'double') } }, grid: line(gray ? '#000000' : col), outer: { t: line(col), b: line(col), l: line(col), r: line(col) } };
  }
  const dark = gray ? '#404040' : shade(col, 0.5);
  if (grp === 0) return { header: { fill: { color: '#000000' }, font: { b: true, color: '#ffffff' }, border: { b: line('#ffffff', 'medium') } }, band: { fill: { color: gray ? '#404040' : shade(col, 0.25) }, font: { color: '#ffffff' } }, band2: { fill: { color: gray ? '#737373' : col }, font: { color: '#ffffff' } }, total: { fill: { color: dark }, font: { b: true, color: '#ffffff' }, border: { t: line('#ffffff', 'double') } }, outer: {} };
  return { header: { fill: { color: gray ? '#000000' : dark }, font: { b: true, color: '#ffffff' } }, band: { fill: { color: gray ? '#d9d9d9' : light } }, total: { font: { b: true }, border: { t: line('#000000', 'double') } }, outer: {} };
}
const STYLE_NAMES = [...Array.from({ length: 21 }, (_, i) => `TableStyleLight${i + 1}`), ...Array.from({ length: 28 }, (_, i) => `TableStyleMedium${i + 1}`), ...Array.from({ length: 11 }, (_, i) => `TableStyleDark${i + 1}`)];
const styleLabel = (n) => n.replace('TableStyleLight', 'Ανοιχτό ').replace('TableStyleMedium', 'Μεσαίο ').replace('TableStyleDark', 'Σκούρο ');
const mergeSt = (a, b) => { if (!b) return a; const o = { ...a }; for (const k of Object.keys(b)) o[k] = typeof b[k] === 'object' && b[k] && !b[k].style ? { ...(a[k] || {}), ...b[k] } : b[k]; return o; };
/** Στυλ που προσθέτει ο πίνακας σε ένα κελί (κάτω από τη μορφή του ίδιου του κελιού). */
export function tableCellStyle(t, r, c) {
  const d = tableStyleDef(t.style); const hdr = t.header !== false; const tot = !!t.totals;
  let st = {}; const isH = hdr && r === t.r1; const isT = tot && r === t.r2;
  if (isH) st = mergeSt(st, d.header);
  else if (isT) st = mergeSt(st, d.total);
  else {
    const i = r - t.r1 - (hdr ? 1 : 0); const j = c - t.c1;
    if (t.rowStripes !== false) st = mergeSt(st, i % 2 === 0 ? d.band : d.band2);
    if (t.colStripes && j % 2 === 0) st = mergeSt(st, { fill: { color: (d.band?.fill?.color && tint(d.band.fill.color, 0.3)) || '#f2f2f2' } });
    if (d.rowLine) st = mergeSt(st, { border: { t: r > t.r1 + (hdr ? 1 : 0) ? d.rowLine : undefined } });
    if ((t.firstCol && c === t.c1) || (t.lastCol && c === t.c2)) st = mergeSt(st, { font: { b: true } });
  }
  const b = { ...(st.border || {}) };
  if (d.grid) { if (c > t.c1) b.l = d.grid; if (r > t.r1) b.t = b.t || d.grid; }
  if (d.outer) { if (r === t.r1 && d.outer.t) b.t = d.outer.t; if (r === t.r2 && d.outer.b) b.b = d.outer.b; if (c === t.c1 && d.outer.l) b.l = d.outer.l; if (c === t.c2 && d.outer.r) b.r = d.outer.r; }
  for (const k of Object.keys(b)) if (!b[k]) delete b[k];
  if (Object.keys(b).length) st.border = b; else delete st.border;
  return st;
}
setUnderLayer((si, r, c) => { for (const t of S.wb.tables) if (t.sheet === si && r >= t.r1 && r <= t.r2 && c >= t.c1 && c <= t.c2) return tableCellStyle(t, r, c); return null; });

/* ======================= Δημιουργία ======================= */
const tableAt = (si, r, c) => S.wb.tables.find((t) => t.sheet === si && r >= t.r1 && r <= t.r2 && c >= t.c1 && c <= t.c2);
const overlaps = (a, b) => !(a.r2 < b.r1 || a.r1 > b.r2 || a.c2 < b.c1 || a.c1 > b.c2);
function nextName() { let i = 1; while (S.wb.tables.some((t) => t.name.toLowerCase() === 'πίνακας' + i)) i++; return 'Πίνακας' + i; }
export function validTableName(n, self) {
  if (!/^[A-Za-z_Ͱ-Ͽἀ-῿\\][\w.Ͱ-Ͽἀ-῿]*$/.test(n)) return 'Το όνομα πρέπει να αρχίζει με γράμμα ή κάτω παύλα και να μην έχει κενά.';
  if (/^[A-Za-z]{1,3}\d+$/.test(n) || /^[RC]\d*$/i.test(n)) return 'Το όνομα μοιάζει με αναφορά κελιού.';
  if (S.wb.tables.some((t) => t !== self && t.name.toLowerCase() === n.toLowerCase()) || S.wb.getName(n)) return 'Υπάρχει ήδη όνομα ή πίνακας με αυτό το όνομα.';
  return null;
}
export async function createTable(style = 'TableStyleMedium2') {
  if (denied('formatCells')) return;
  if (tableAt(S.si, S.sel.r, S.sel.c)) { const t = tableAt(S.si, S.sel.r, S.sel.c); S.doc.change('Στυλ πίνακα', () => { S.doc.capturePart(S.si, 'tables'); S.wb.tables.find((x) => x.name === t.name).style = style; }, snapSel()); return done(); }
  const g0 = lastRange(); const multi = g0.r2 > g0.r1 || g0.c2 > g0.c1;
  let g = multi ? { ...g0 } : currentRegion(S.sel.r, S.sel.c);
  if (g.r2 - g.r1 >= MAX_ROWS - 1 || g.c2 - g.c1 >= MAX_COLS - 1) { const u = sheet().usedRange(); if (!u) return; g = { r1: Math.max(g.r1, u.r1), c1: Math.max(g.c1, u.c1), r2: Math.min(g.r2, u.r2), c2: Math.min(g.c2, u.c2) }; }
  const ref = `=$${colName(g.c1)}$${g.r1 + 1}:$${colName(g.c2)}$${g.r2 + 1}`;
  const r = await dialog({ title: 'Δημιουργία πίνακα', body: `<label>Πού βρίσκονται τα δεδομένα του πίνακα;<input name="ref" value="${ref}"></label><label style="flex-direction:row;align-items:center;gap:6px;color:var(--text)"><input type="checkbox" name="h"${guessHeader(g) || g.r1 === g.r2 ? ' checked' : ''}> Ο πίνακάς μου έχει κεφαλίδες</label>` });
  if (!r) return;
  const gg = parseRange(String(r.ref).replace(/^=/, '').replace(/\$/g, '').replace(/^'?[^!]*'?!/, '').toUpperCase()); if (!gg) { toast('Μη έγκυρη περιοχή.'); return; }
  g = gg; const sh = sheet();
  if (S.wb.tables.some((t) => t.sheet === S.si && overlaps(t, g))) { toast('Ένας πίνακας δεν μπορεί να επικαλύπτει άλλον πίνακα.'); return; }
  if (sh.merges.some((m) => overlaps(m, g))) { toast('Ένας πίνακας δεν μπορεί να περιέχει συγχωνευμένα κελιά.'); return; }
  const header = !!r.h;
  S.doc.change('Δημιουργία πίνακα', () => {
    S.doc.capturePart(S.si, 'tables'); S.doc.capturePart(S.si, 'props');
    if (!header) { // νέα γραμμή κεφαλίδων πάνω από τα δεδομένα: τα κελιά μετακινούνται κάτω (μόνο οι στήλες του πίνακα)
      if (g.r2 + 1 >= MAX_ROWS) return;
      for (let rr = g.r2; rr >= g.r1; rr--) for (let c = g.c1; c <= g.c2; c++) { const x = sh.cells.get(key(rr, c)); S.doc.put(S.si, rr + 1, c, x ? { v: x.v, f: x.f != null ? offsetRefs(x.f, 1, 0) : null, s: x.s, q: x.q } : null); }
      for (let c = g.c1; c <= g.c2; c++) S.doc.put(S.si, g.r1, c, null);
      g = { ...g, r2: g.r2 + 1 };
    }
    // κεφαλίδες: μοναδικά κείμενα
    const names = []; for (let c = g.c1; c <= g.c2; c++) { let v = header ? S.wb.getValue(S.si, g.r1, c) : null; let n = v == null || v === '' || isErr(v) ? `Στήλη${c - g.c1 + 1}` : String(v); let base = n; let k = 2; while (names.some((x) => x.toLowerCase() === n.toLowerCase())) n = base + k++; names.push(n); const cur = sh.cells.get(key(g.r1, c)); if (cur?.f != null || String(S.wb.getValue(S.si, g.r1, c) ?? '') !== n) S.doc.put(S.si, g.r1, c, { v: n, s: cur?.s, q: /^[\d=+-]/.test(n) || undefined }); }
    if (sh.props.autoFilter && overlaps(sh.props.autoFilter, g)) { unfilterRows(S.doc, S.wb, S.si, sh.props.autoFilter.r1, sh.props.autoFilter.r2); delete sh.props.autoFilter; }
    S.wb.tables.push({ name: nextName(), sheet: S.si, r1: g.r1, c1: g.c1, r2: Math.max(g.r2, g.r1 + 1), c2: g.c2, header: true, totals: false, columns: names, style, rowStripes: true, filter: true, filterCols: {} });
  }, snapSel());
  selectRange(g.r1, g.c1, Math.max(g.r2, g.r1 + 1), g.c2, { scroll: false }); done();
}

/* ======================= Επιλογές ======================= */
function update(label, fn) { const t0 = tableAt(S.si, S.sel.r, S.sel.c); if (!t0) return; S.doc.change(label, () => { S.doc.capturePart(S.si, 'tables'); const t = S.wb.tables.find((x) => x.name === t0.name); fn(t); }, snapSel()); done(); }
const SUBTOTAL = [['', 'Κανένα'], [101, 'Μέσος όρος'], [103, 'Πλήθος'], [102, 'Πλήθος αριθμών'], [104, 'Μέγιστο'], [105, 'Ελάχιστο'], [109, 'Άθροισμα'], [107, 'Τυπική απόκλιση'], [110, 'Διακύμανση']];
export function toggleTotals(on) {
  const t0 = tableAt(S.si, S.sel.r, S.sel.c); if (!t0) return; const sh = sheet();
  if (on === !!t0.totals) return;
  if (on) { const r = t0.r2 + 1; if (r >= MAX_ROWS) return; for (let c = t0.c1; c <= t0.c2; c++) if (S.wb.getValue(S.si, r, c) != null) { toast('Η γραμμή κάτω από τον πίνακα δεν είναι κενή· άδειασέ την για να προστεθεί η γραμμή συνόλων.'); return; } }
  update(on ? 'Γραμμή συνόλων' : 'Κατάργηση γραμμής συνόλων', (t) => {
    if (on) {
      t.r2++; t.totals = true;
      S.doc.put(S.si, t.r2, t.c1, { v: 'Σύνολο' });
      const last = t.c2; let numeric = false; for (let r = t.r1 + 1; r < t.r2; r++) if (typeof S.wb.getValue(S.si, r, last) === 'number') { numeric = true; break; }
      if (last !== t.c1) S.doc.put(S.si, t.r2, last, { f: `SUBTOTAL(${numeric ? 109 : 103},[${t.columns[last - t.c1].replace(/([[\]#'])/g, "'$1")}])` });
    } else { for (let c = t.c1; c <= t.c2; c++) { const x = sh.cells.get(key(t.r2, c)); if (x) S.doc.put(S.si, t.r2, c, null); } t.r2--; t.totals = false; }
  });
}
/** Κουμπί επιλογής συνάρτησης στα κελιά της γραμμής συνόλων. */
onPaneDraw(({ ctx, z, rectIn, addButton }) => {
  for (const t of S.wb.tables) {
    if (t.sheet !== S.si || !t.totals || S.sel.r !== t.r2 || S.sel.c < t.c1 || S.sel.c > t.c2) continue;
    const rc = rectIn(t.r2, S.sel.c, t.r2, S.sel.c); if (!rc) continue; const s = Math.min(16 * z, rc.h - 2); const x = rc.x + rc.w + 1; const y = rc.y + rc.h - s - 1;
    ctx.fillStyle = '#f3f3f3'; ctx.fillRect(x, y, s, s); ctx.strokeStyle = '#a0a0a0'; ctx.strokeRect(Math.round(x) + 0.5, Math.round(y) + 0.5, Math.round(s) - 1, Math.round(s) - 1); ctx.fillStyle = '#444'; ctx.beginPath(); ctx.moveTo(x + s * 0.28, y + s * 0.4); ctx.lineTo(x + s * 0.72, y + s * 0.4); ctx.lineTo(x + s * 0.5, y + s * 0.65); ctx.fill();
    const c = S.sel.c; addButton({ x, y, w: s, h: s, onClick: () => { const gr = $('#gridScroll').getBoundingClientRect(); showMenu(gr.left + x, gr.top + y + s, SUBTOTAL.map(([code, l]) => ({ label: l, fn: () => setTotal(t, c, code) })).concat(['-', { label: 'Περισσότερες συναρτήσεις…', cmd: 'insertFunction' }])); } });
  }
});
function setTotal(t0, c, code) { update('Γραμμή συνόλων', (t) => { const name = t.columns[c - t.c1].replace(/([[\]#'])/g, "'$1"); S.doc.put(S.si, t.r2, c, code ? { f: `SUBTOTAL(${code},[${name}])` } : null); }); }

export async function renameTable(newName) {
  const t0 = tableAt(S.si, S.sel.r, S.sel.c); if (!t0 || !newName || newName === t0.name) return;
  const err = validTableName(newName, t0); if (err) { toast(err); refreshTab(); return; }
  const old = t0.name; const re = new RegExp(`(^|[^\\w.\\u0370-\\u03ff])${old.replace(/[.\\]/g, '\\$&')}\\[`, 'gi');
  S.doc.structural('Μετονομασία πίνακα', () => { S.wb.tables.find((x) => x.name === old).name = newName; S.wb.rewriteFormulas((f) => f.replace(re, `$1${newName}[`)); for (const sh of S.wb.sheets) for (const p of sh.pivots || []) if (String(p.source).toLowerCase() === '=' + old.toLowerCase()) p.source = '=' + newName; for (const sh of S.wb.sheets) for (const x of sh.slicers || []) if (x.table === old) x.table = newName; });
  done();
}
export async function resizeTable() {
  const t0 = tableAt(S.si, S.sel.r, S.sel.c); if (!t0) return;
  const r = await dialog({ title: 'Αλλαγή μεγέθους πίνακα', body: `<label>Επιλογή νέας περιοχής δεδομένων για τον πίνακα:<input name="ref" value="=$${colName(t0.c1)}$${t0.r1 + 1}:$${colName(t0.c2)}$${t0.r2 + 1}"></label><div class="fc-note">Οι κεφαλίδες πρέπει να παραμείνουν στην ίδια γραμμή.</div>` });
  if (!r) return; const g = parseRange(String(r.ref).replace(/^=/, '').replace(/\$/g, '').toUpperCase());
  if (!g || g.r1 !== t0.r1 || g.r2 <= g.r1) { toast('Οι κεφαλίδες πρέπει να παραμείνουν στην ίδια γραμμή και ο πίνακας να έχει τουλάχιστον μία γραμμή δεδομένων.'); return; }
  if (S.wb.tables.some((t) => t.name !== t0.name && t.sheet === S.si && overlaps(t, g))) { toast('Ένας πίνακας δεν μπορεί να επικαλύπτει άλλον πίνακα.'); return; }
  update('Αλλαγή μεγέθους πίνακα', (t) => { const cols = []; for (let c = g.c1; c <= g.c2; c++) { const i = c - t.c1; let n = i >= 0 && i < t.columns.length ? t.columns[i] : null; if (!n) { const v = S.wb.getValue(S.si, g.r1, c); n = v != null && v !== '' ? String(v) : `Στήλη${c - g.c1 + 1}`; if (v == null || v === '') S.doc.put(S.si, g.r1, c, { v: n }); } cols.push(n); } Object.assign(t, { c1: g.c1, c2: g.c2, r2: g.r2, columns: cols }); });
}
export function convertToRange() {
  const t0 = tableAt(S.si, S.sel.r, S.sel.c); if (!t0) return;
  dialog({ title: 'Μετατροπή σε περιοχή', body: '<div>Θέλετε να μετατρέψετε τον πίνακα σε κανονική περιοχή; Η μορφή του θα διατηρηθεί ως μορφή κελιών.</div>', ok: 'Ναι' }).then((ok) => {
    if (!ok) return;
    S.doc.structural('Μετατροπή σε περιοχή', () => {
      const t = S.wb.tables.find((x) => x.name === t0.name); const sh = sheet();
      // η εμφάνιση του πίνακα γίνεται μορφή κελιών (όπως στο Excel)
      for (let r = t.r1; r <= t.r2; r++) for (let c = t.c1; c <= t.c2; c++) { const ts = tableCellStyle(t, r, c); if (!Object.keys(ts).length) continue; const cell = sh.cells.get(key(r, c)); const base = S.wb.styles[cell?.s || 0] || {}; const merged = { ...ts, ...base, font: { ...(ts.font || {}), ...(base.font || {}) }, border: { ...(ts.border || {}), ...(base.border || {}) } }; if (!Object.keys(merged.font).length) delete merged.font; if (!Object.keys(merged.border).length) delete merged.border; const idx = intern(S.wb, merged); if (cell) cell.s = idx; else sh.cells.set(key(r, c), { v: null, f: null, s: idx }); }
      unfilterRows({ setLine: (si, a, i, p) => { const m = sh.rows; const cur = { ...(m.get(i) || {}), ...p }; for (const k of Object.keys(cur)) if (cur[k] == null) delete cur[k]; if (Object.keys(cur).length) m.set(i, cur); else m.delete(i); } }, S.wb, S.si, t.r1, t.r2);
      // οι δομημένες αναφορές γίνονται κανονικές αναφορές
      const re = new RegExp(`${t.name.replace(/[.\\]/g, '\\$&')}\\[([^\\[\\]]*|\\[[^\\]]*\\](?:,\\[[^\\]]*\\])*)\\]`, 'gi');
      S.wb.rewriteFormulas((f) => f.replace(re, (m, inner) => { const nm = inner.replace(/^\[|\]$/g, '').replace(/^@/, ''); const i = t.columns.findIndex((x) => x.toLowerCase() === nm.toLowerCase()); const hdr = t.header !== false ? 1 : 0; const r1 = t.r1 + hdr; const r2 = t.totals ? t.r2 - 1 : t.r2; if (i < 0) return `$${colName(t.c1)}$${r1 + 1}:$${colName(t.c2)}$${r2 + 1}`; const c = colName(t.c1 + i); return `$${c}$${r1 + 1}:$${c}$${r2 + 1}`; }));
      S.wb.tables = S.wb.tables.filter((x) => x !== t);
    });
    done();
  });
}

/* ======================= Αυτόματη επέκταση και υπολογιζόμενες στήλες ======================= */
on('committed', ({ si, r, c, text, all }) => {
  if (all || si !== S.si) return;
  const sh = sheet();
  // 1. επέκταση: γραμμή ακριβώς κάτω από τον πίνακα ή στήλη ακριβώς δεξιά
  for (const t of S.wb.tables) {
    if (t.sheet !== si || text === '') continue;
    const below = !t.totals && r === t.r2 + 1 && c >= t.c1 && c <= t.c2; const right = c === t.c2 + 1 && r >= t.r1 && r <= t.r2;
    if (!below && !right) continue;
    if (S.wb.tables.some((x) => x !== t && x.sheet === si && overlaps(x, { r1: below ? r : t.r1, c1: t.c1, r2: below ? r : t.r2, c2: right ? c : t.c2 }))) continue;
    S.doc.change('Αυτόματη επέκταση πίνακα', () => {
      S.doc.capturePart(si, 'tables'); const tt = S.wb.tables.find((x) => x.name === t.name);
      if (below) {
        tt.r2 = r;
        // υπολογιζόμενες στήλες συνεχίζονται στη νέα γραμμή
        for (let cc = tt.c1; cc <= tt.c2; cc++) { if (cc === c) continue; const above = sh.cells.get(key(r - 1, cc)); if (above?.f != null && sh.cells.get(key(r, cc)) == null && isCalculated(tt, cc)) S.doc.put(si, r, cc, { f: offsetRefs(above.f, 1, 0), s: above.s }); }
      } else { tt.c2 = c; let n = text && r === tt.r1 ? text : `Στήλη${tt.c2 - tt.c1 + 1}`; while (tt.columns.some((x) => x.toLowerCase() === n.toLowerCase())) n += '2'; tt.columns.push(n); if (r !== tt.r1) S.doc.put(si, tt.r1, c, { v: n }); }
    });
    toast('Ο πίνακας επεκτάθηκε αυτόματα.', 1500); done(); return;
  }
  // 2. αλλαγή κεφαλίδας → όνομα στήλης
  const t = tableAt(si, r, c); if (!t) return;
  if (t.header !== false && r === t.r1) {
    const i = c - t.c1; const old = t.columns[i]; let n = text === '' ? `Στήλη${i + 1}` : String(S.wb.getValue(si, r, c) ?? text); if (n === old) return;
    let base = n; let k = 2; while (t.columns.some((x, j) => j !== i && x.toLowerCase() === n.toLowerCase())) n = base + k++;
    const reOld = new RegExp(`\\[(@?)${old.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\]`, 'gi');
    S.doc.structural('Μετονομασία στήλης πίνακα', () => { const tt = S.wb.tables.find((x) => x.name === t.name); tt.columns[i] = n; if (text === '' || String(S.wb.getValue(si, r, c)) !== n) sh.cells.set(key(r, c), { v: n, f: null, s: sh.cells.get(key(r, c))?.s }); S.wb.rewriteFormulas((f) => (new RegExp(`${tt.name}\\[|\\[@|\\[\\[`, 'i').test(f) || f.includes('[') ? f.replace(reOld, `[$1${n}]`) : f)); });
    done(); return;
  }
  // 3. υπολογιζόμενη στήλη: τύπος σε κενή στήλη δεδομένων → συμπληρώνεται σε όλη τη στήλη
  if (!String(text).startsWith('=')) return;
  const hdr = t.header !== false ? 1 : 0; const r1 = t.r1 + hdr; const r2 = t.totals ? t.r2 - 1 : t.r2; if (r < r1 || r > r2 || r2 <= r1) return;
  for (let rr = r1; rr <= r2; rr++) { if (rr === r) continue; const x = sh.cells.get(key(rr, c)); if (x && (x.f != null || (x.v != null && x.v !== ''))) return; }
  const f = sh.cells.get(key(r, c))?.f; if (f == null) return;
  S.doc.change('Υπολογιζόμενη στήλη', () => { for (let rr = r1; rr <= r2; rr++) if (rr !== r) S.doc.put(si, rr, c, { f: offsetRefs(f, rr - r, 0), s: sh.cells.get(key(rr, c))?.s }); });
  toast('Ο τύπος συμπληρώθηκε σε όλη τη στήλη του πίνακα.', 1800); done();
});
function isCalculated(t, c) { const sh = sheet(); const hdr = t.header !== false ? 1 : 0; let n = 0; for (let r = t.r1 + hdr; r < t.r2; r++) { const x = sh.cells.get(key(r, c)); if (!x || x.f == null) return false; n++; } return n > 0; }

/* ======================= Καρτέλα «Σχεδίαση πίνακα» ======================= */
function styleTile(name) {
  const d = tableStyleDef(name); const cells = [];
  for (let r = 0; r < 5; r++) for (let c = 0; c < 4; c++) { const t = { r1: 0, c1: 0, r2: 4, c2: 3, header: true, rowStripes: true, style: name }; const st = tableCellStyle(t, r, c); const b = st.border || {}; cells.push(`<span style="background:${st.fill?.color || '#fff'};${b.t ? `border-top:1px solid ${b.t.color};` : ''}${b.b ? `border-bottom:1px solid ${b.b.color};` : ''}${b.l ? `border-left:1px solid ${b.l.color};` : ''}"></span>`); }
  void d; return `<span class="tbl-tile">${cells.join('')}</span>`;
}
registerMenu('tableStylesMenu', () => [{ header: 'Ανοιχτό' }, { grid: STYLE_NAMES.slice(0, 21).map((n) => ({ html: styleTile(n), title: styleLabel(n), fn: () => createTable(n) })), cols: 7 }, { header: 'Μεσαίο' }, { grid: STYLE_NAMES.slice(21, 49).map((n) => ({ html: styleTile(n), title: styleLabel(n), fn: () => createTable(n) })), cols: 7 }, { header: 'Σκούρο' }, { grid: STYLE_NAMES.slice(49).map((n) => ({ html: styleTile(n), title: styleLabel(n), fn: () => createTable(n) })), cols: 7 }]);

/** Εμφάνιση της καρτέλας «Σχεδίαση πίνακα» όταν το ενεργό κελί είναι μέσα σε πίνακα. */
export function refreshTab() {
  const t = tableAt(S.si, S.sel.r, S.sel.c); const tab = $('[data-tab="tableDesign"]'); if (!tab) return;
  tab.hidden = !t;
  if (!t) { if (tab.classList.contains('active')) { $$('.tab').forEach((x) => x.classList.toggle('active', x.dataset.tab === 'home')); $$('.panel').forEach((p) => { p.hidden = p.dataset.panel !== 'home'; }); } return; }
  const nm = $('#tblName'); if (document.activeElement !== nm) nm.value = t.name;
  const set = (id, v) => { const el = $(id); if (el) el.checked = !!v; };
  set('#tblHeader', t.header !== false); set('#tblTotals', t.totals); set('#tblBand', t.rowStripes !== false); set('#tblBandCols', t.colStripes); set('#tblFirst', t.firstCol); set('#tblLast', t.lastCol); set('#tblFilter', t.filter !== false && t.header !== false);
}
on('selection', refreshTab); on('sheetChanged', refreshTab);
export function initTableTab() {
  const nm = $('#tblName'); if (!nm) return;
  nm.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); renameTable(nm.value.trim()); $('#cellInput').focus(); } if (e.key === 'Escape') { refreshTab(); $('#cellInput').focus(); } });
  nm.addEventListener('change', () => renameTable(nm.value.trim()));
  const opt = (id, fn) => $(id)?.addEventListener('change', (e) => { fn(e.target.checked); $('#cellInput').focus(); });
  opt('#tblTotals', (v) => toggleTotals(v));
  opt('#tblBand', (v) => update('Επιλογές πίνακα', (t) => { t.rowStripes = v; }));
  opt('#tblBandCols', (v) => update('Επιλογές πίνακα', (t) => { t.colStripes = v || undefined; }));
  opt('#tblFirst', (v) => update('Επιλογές πίνακα', (t) => { t.firstCol = v || undefined; }));
  opt('#tblLast', (v) => update('Επιλογές πίνακα', (t) => { t.lastCol = v || undefined; }));
  opt('#tblFilter', (v) => update('Κουμπί φίλτρου', (t) => { t.filter = v; if (!v) { t.filterCols = {}; unfilterRows(S.doc, S.wb, S.si, t.r1, t.r2); } }));
  opt('#tblHeader', (v) => { if (!v) { toast('Η απόκρυψη της γραμμής κεφαλίδων δεν υποστηρίζεται ακόμα.'); refreshTab(); } });
}
Object.assign(commands, { createTable: () => createTable(), resizeTable, convertToRange, tableStyles: () => {} });
