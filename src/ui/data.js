// Καρτέλα «Δεδομένα»: ταξινόμηση, αυτόματο φίλτρο, κατάργηση διπλοτύπων, κείμενο σε στήλες.
import { denied, isProtected } from './guard.js';
import { S, $, sheet, lastRange, toast, emit } from './state.js';
import { currentRegion, selectRange, dataChanged } from './sel.js';
import { render, invalidateGeom, displayText, onPaneDraw, geom } from './grid.js';
import { styleAt, cssFont } from '../core/styles.js';
import { sortRange, applyFilter, unfilterRows, removeDuplicates, filterText, compareValues } from '../core/sorting.js';
import { colName, MAX_ROWS, MAX_COLS, key } from '../engine/address.js';
import { isErr } from '../engine/values.js';
import { dialog } from './dialogs.js';
import { registerMenu } from './menus.js';
import { parseCSV, convertField } from '../io/csv.js';

const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
const snapSel = () => ({ ...S.sel, ranges: S.sel.ranges.map((x) => ({ ...x })) });
const fmtText = (v, r, c) => { const st = styleAt(S.wb, sheet(), r, c); return displayText(v, st, 1e6, cssFont(st)).text; };
function done() { invalidateGeom(); dataChanged(); S.cf?.invalidate(); emit('changed'); render(); }

/* ---------- περιοχή δεδομένων ---------- */
/** Πίνακας (table) που περιέχει το κελί. */
export const tableAt = (si, r, c) => S.wb.tables.find((t) => t.sheet === si && r >= t.r1 && r <= t.r2 && c >= t.c1 && c <= t.c2);
/** Η περιοχή στην οποία δρουν ταξινόμηση/φίλτρο: πίνακας, αυτόματο φίλτρο, επιλογή ή τρέχουσα περιοχή. */
export function dataRegion() {
  const sh = sheet(); const g0 = lastRange(); const multi = g0.r2 > g0.r1 || g0.c2 > g0.c1; const fullSel = g0.r2 - g0.r1 >= MAX_ROWS - 1 || g0.c2 - g0.c1 >= MAX_COLS - 1;
  const t = tableAt(S.si, S.sel.r, S.sel.c); if (t) return { g: { r1: t.r1, c1: t.c1, r2: t.totals ? t.r2 - 1 : t.r2, c2: t.c2 }, header: t.header !== false, table: t };
  const af = sh.props.autoFilter; if (af && S.sel.r >= af.r1 && S.sel.r <= af.r2 && S.sel.c >= af.c1 && S.sel.c <= af.c2) return { g: { r1: af.r1, c1: af.c1, r2: af.r2, c2: af.c2 }, header: true, af };
  let g = multi && !fullSel ? { ...g0 } : currentRegion(S.sel.r, S.sel.c);
  if (fullSel) { const u = sh.usedRange(); if (!u) return null; g = { r1: Math.max(g0.r1, u.r1), c1: Math.max(g0.c1, u.c1), r2: Math.min(g0.r2, u.r2), c2: Math.min(g0.c2, u.c2) }; }
  if (g.r1 === g.r2 && g.c1 === g.c2 && S.wb.getValue(S.si, g.r1, g.c1) == null) return null;
  return { g, header: guessHeader(g) };
}
/** Μαντεύει αν η πρώτη γραμμή είναι κεφαλίδα (κείμενο πάνω από αριθμούς/διαφορετικούς τύπους, όπως το Excel). */
export function guessHeader(g) {
  if (g.r2 <= g.r1) return false; let score = 0;
  for (let c = g.c1; c <= Math.min(g.c2, g.c1 + 30); c++) {
    const a = S.wb.getValue(S.si, g.r1, c); const b = S.wb.getValue(S.si, g.r1 + 1, c);
    if (typeof a === 'string' && b != null && typeof b !== 'string') score += 2; else if (typeof a === 'string' && typeof b === 'string') score += 0; else if (a == null) score -= 0; else score -= 1;
    const st1 = styleAt(S.wb, sheet(), g.r1, c); const st2 = styleAt(S.wb, sheet(), g.r1 + 1, c); if (st1.font?.b && !st2.font?.b) score += 2;
  }
  return score > 0;
}
const colLabel = (g, header, c) => { const v = header ? S.wb.getValue(S.si, g.r1, c) : null; return v != null && v !== '' ? String(isErr(v) ? v.code : v) : `Στήλη ${colName(c)}`; };

/* ---------- ταξινόμηση ---------- */
function hasMerges(g) { return sheet().merges.some((m) => !(m.r2 < g.r1 || m.r1 > g.r2 || m.c2 < g.c1 || m.c1 > g.c2) && (m.r2 > m.r1)); }
export function sortBy(keys, region, opts = {}) {
  if (denied('sort')) return;
  if (!region) { toast('Επίλεξε ένα κελί μέσα στα δεδομένα που θέλεις να ταξινομήσεις.'); return; }
  if (hasMerges(region.g)) { toast('Για να γίνει αυτό, όλα τα συγχωνευμένα κελιά πρέπει να έχουν το ίδιο μέγεθος. Κατάργησε τις συγχωνεύσεις και δοκίμασε ξανά.', 5000); return; }
  const before = snapSel();
  S.doc.change('Ταξινόμηση', () => {
    sortRange(S.doc, S.wb, S.si, region.g, keys, { header: region.header, ...opts });
    const af = region.af || sheet().props.autoFilter; if (af && Object.keys(af.cols || {}).length) applyFilter(S.doc, S.wb, S.si, af, fmtText);
    if (region.table?.filterCols && Object.keys(region.table.filterCols).length) applyFilter(S.doc, S.wb, S.si, tableAf(region.table), fmtText);
  }, before);
  if (!region.af && !region.table && (lastRange().r1 === lastRange().r2 && lastRange().c1 === lastRange().c2)) { /* κρατά το ενεργό κελί */ }
  done();
}
export function quickSort(desc) { const reg = dataRegion(); if (!reg) return sortBy([], null); sortBy([{ index: S.sel.c, desc }], reg); }

export async function sortDialog() {
  if (denied('sort')) return;
  const reg = dataRegion(); if (!reg) { toast('Επίλεξε ένα κελί μέσα στα δεδομένα που θέλεις να ταξινομήσεις.'); return; }
  let header = reg.header; let byCols = false; let caseS = false;
  let levels = [{ index: byCols ? S.sel.r : S.sel.c, by: 'value', desc: false }];
  return new Promise((resolve) => {
    const d = document.createElement('dialog'); d.className = 'sort-dlg';
    d.innerHTML = `<form method="dialog"><div class="dlg-h">Ταξινόμηση</div><div class="dlg-b"><div class="cf-row"><button type="button" class="pbtn" data-a="add">+ Προσθήκη επιπέδου</button><button type="button" class="pbtn" data-a="del">Διαγραφή επιπέδου</button><button type="button" class="pbtn" data-a="copy">Αντιγραφή επιπέδου</button><button type="button" class="pbtn" data-a="up">▲</button><button type="button" class="pbtn" data-a="down">▼</button><label style="margin-left:auto"><input type="checkbox" data-h${header ? ' checked' : ''}> Τα δεδομένα μου έχουν κεφαλίδες</label></div>
      <table class="cf-table sort-table"><thead><tr><th></th><th>Στήλη</th><th>Ταξινόμηση με</th><th>Σειρά</th></tr></thead><tbody></tbody></table>
      <details style="margin-top:8px"><summary>Επιλογές</summary><div class="cf-row"><label><input type="checkbox" data-case> Διάκριση πεζών-κεφαλαίων</label><label><input type="radio" name="o" value="rows" checked> Από πάνω προς τα κάτω</label><label><input type="radio" name="o" value="cols"> Από αριστερά προς τα δεξιά</label></div></details></div>
      <div class="dlg-f"><button class="pbtn" type="button" data-x>Άκυρο</button><button class="pbtn primary" value="ok">OK</button></div></form>`;
    document.body.appendChild(d); let cur = 0; let ok = false;
    const tb = d.querySelector('tbody');
    const options = () => { const g = reg.g; if (byCols) return Array.from({ length: g.r2 - g.r1 + 1 }, (_, i) => [g.r1 + i, `Γραμμή ${g.r1 + i + 1}`]); return Array.from({ length: g.c2 - g.c1 + 1 }, (_, i) => [g.c1 + i, colLabel(g, header, g.c1 + i)]); };
    const draw = () => {
      const opts = options();
      tb.innerHTML = levels.map((l, i) => `<tr data-i="${i}" class="${i === cur ? 'on' : ''}"><td>${i ? 'Έπειτα κατά' : 'Ταξινόμηση κατά'}</td><td><select data-k="index">${opts.map(([v, t]) => `<option value="${v}"${v === l.index ? ' selected' : ''}>${esc(t)}</option>`).join('')}</select></td><td><select data-k="by"><option value="value"${l.by === 'value' ? ' selected' : ''}>Τιμές κελιών</option><option value="fill"${l.by === 'fill' ? ' selected' : ''}>Χρώμα κελιού</option><option value="font"${l.by === 'font' ? ' selected' : ''}>Χρώμα γραμματοσειράς</option></select></td><td>${l.by === 'value' ? `<select data-k="desc"><option value="0"${!l.desc ? ' selected' : ''}>Από το μικρότερο στο μεγαλύτερο (Α→Ω)</option><option value="1"${l.desc ? ' selected' : ''}>Από το μεγαλύτερο στο μικρότερο (Ω→Α)</option><option value="list"${l.list ? ' selected' : ''}>Προσαρμοσμένη λίστα…</option></select>` : `<input type="color" data-k="color" value="${l.color || '#ffff00'}"><select data-k="desc"><option value="0"${!l.desc ? ' selected' : ''}>Στην κορυφή</option><option value="1"${l.desc ? ' selected' : ''}>Στο τέλος</option></select>`}</td></tr>`).join('');
    };
    tb.addEventListener('mousedown', (e) => { const tr = e.target.closest('tr[data-i]'); if (tr) { cur = +tr.dataset.i; tb.querySelectorAll('tr').forEach((x) => x.classList.toggle('on', x === tr)); } });
    tb.addEventListener('change', async (e) => {
      const tr = e.target.closest('tr[data-i]'); const l = levels[+tr.dataset.i]; const k = e.target.dataset.k;
      if (k === 'index') l.index = +e.target.value; if (k === 'by') { l.by = e.target.value; l.color = l.color || '#ffff00'; draw(); }
      if (k === 'color') l.color = e.target.value;
      if (k === 'desc') { if (e.target.value === 'list') { const r = await dialog({ title: 'Προσαρμοσμένη λίστα', body: '<label>Στοιχεία με τη σειρά (ένα ανά γραμμή ή χωρισμένα με κόμμα):<textarea name="t" rows="6" style="width:320px">Δευτέρα, Τρίτη, Τετάρτη, Πέμπτη, Παρασκευή, Σάββατο, Κυριακή</textarea></label>' }); if (r?.t) { l.list = r.t.split(/[\n,]/).map((x) => x.trim()).filter(Boolean); l.desc = false; } else draw(); } else { l.desc = e.target.value === '1'; delete l.list; } }
    });
    d.querySelector('[data-h]').addEventListener('change', (e) => { header = e.target.checked; draw(); });
    d.querySelector('[data-case]').addEventListener('change', (e) => { caseS = e.target.checked; });
    d.querySelectorAll('input[name=o]').forEach((x) => x.addEventListener('change', () => { byCols = x.value === 'cols' && x.checked; levels = [{ index: byCols ? S.sel.r : S.sel.c, by: 'value', desc: false }]; cur = 0; draw(); }));
    d.querySelectorAll('[data-a]').forEach((b) => b.addEventListener('click', () => {
      const a = b.dataset.a;
      if (a === 'add') { levels.push({ index: options()[0][0], by: 'value', desc: false }); cur = levels.length - 1; }
      if (a === 'copy') { levels.splice(cur + 1, 0, { ...levels[cur] }); cur++; }
      if (a === 'del' && levels.length > 1) { levels.splice(cur, 1); cur = Math.max(0, cur - 1); }
      if (a === 'up' && cur > 0) { [levels[cur - 1], levels[cur]] = [levels[cur], levels[cur - 1]]; cur--; }
      if (a === 'down' && cur < levels.length - 1) { [levels[cur + 1], levels[cur]] = [levels[cur], levels[cur + 1]]; cur++; }
      draw();
    }));
    d.querySelector('[data-x]').addEventListener('click', () => d.close());
    d.querySelector('form').addEventListener('submit', (e) => { e.preventDefault(); ok = true; d.close(); });
    d.addEventListener('close', () => {
      d.remove(); $('#cellInput').focus();
      if (ok) {
        if (byCols && (reg.af || reg.table)) toast('Η ταξινόμηση από αριστερά προς τα δεξιά δεν εφαρμόζεται σε πίνακες/φίλτρα.');
        else sortBy(levels, { ...reg, header: byCols ? false : header }, { caseSensitive: caseS, byCols });
      }
      resolve(ok);
    });
    d.showModal(); draw();
  });
}

/* ---------- αυτόματο φίλτρο ---------- */
const tableAf = (t) => ({ r1: t.r1, c1: t.c1, r2: t.totals ? t.r2 - 1 : t.r2, c2: t.c2, cols: t.filterCols || {} });
/** Ενεργοποίηση/απενεργοποίηση φίλτρου (Ctrl+Shift+L). */
export function toggleFilter() {
  if (denied('autoFilter')) return;
  const sh = sheet(); const t = tableAt(S.si, S.sel.r, S.sel.c);
  if (t) { S.doc.change('Φίλτρο', () => { S.doc.capturePart(S.si, 'tables'); const tt = S.wb.tables.find((x) => x.name === t.name); tt.filter = tt.filter === false; if (!tt.filter) { tt.filterCols = {}; unfilterRows(S.doc, S.wb, S.si, tt.r1, tt.r2); } }, snapSel()); return done(); }
  if (sh.props.autoFilter) { S.doc.change('Κατάργηση φίλτρου', () => { S.doc.capturePart(S.si, 'props'); const af = sh.props.autoFilter; unfilterRows(S.doc, S.wb, S.si, af.r1, af.r2); delete sh.props.autoFilter; status(null); }, snapSel()); return done(); }
  const reg = dataRegion(); if (!reg) { toast('Επίλεξε ένα κελί μέσα στα δεδομένα για να εφαρμόσεις φίλτρο.'); return; }
  const g = reg.g;
  S.doc.change('Φίλτρο', () => { S.doc.capturePart(S.si, 'props'); sh.props.autoFilter = { r1: g.r1, c1: g.c1, r2: Math.max(g.r2, g.r1), c2: g.c2, cols: {} }; }, snapSel());
  done();
}
/** Επέκταση του εύρους του φίλτρου προς τα κάτω μέχρι την τελευταία συνεχόμενη γραμμή (όπως το Excel στην «Εκ νέου εφαρμογή»). */
function extendDown(af) { let r = af.r2; const filled = (rr) => { for (let c = af.c1; c <= af.c2; c++) if (S.wb.getValue(S.si, rr, c) != null) return true; return false; }; while (r + 1 < MAX_ROWS && filled(r + 1)) r++; return r; }
export function setColumnFilter(target, c, crit) {
  if (denied('autoFilter')) return;
  const sh = sheet();
  S.doc.change('Φίλτρο', () => {
    if (target.table) { S.doc.capturePart(S.si, 'tables'); const t = S.wb.tables.find((x) => x.name === target.table.name); t.filterCols = { ...(t.filterCols || {}) }; if (crit) t.filterCols[c] = crit; else delete t.filterCols[c]; applyFilter(S.doc, S.wb, S.si, tableAf(t), fmtText); return; }
    S.doc.capturePart(S.si, 'props'); const af = sh.props.autoFilter; af.r2 = extendDown(af); af.cols = { ...(af.cols || {}) }; if (crit) af.cols[c] = crit; else delete af.cols[c];
    const res = applyFilter(S.doc, S.wb, S.si, af, fmtText); status(res);
  }, snapSel());
  done();
}
function status(res) { setTimeout(() => { const el = document.getElementById('stMode'); if (el) el.textContent = res && res.shown < res.total ? `Βρέθηκαν ${res.shown} από ${res.total} εγγραφές` : 'Έτοιμο'; }, 80); }
export function clearFilters() {
  const sh = sheet(); const af = sh.props.autoFilter; const t = tableAt(S.si, S.sel.r, S.sel.c);
  if (!af && !t) return;
  S.doc.change('Απαλοιφή φίλτρου', () => {
    if (af) { S.doc.capturePart(S.si, 'props'); af.cols = {}; unfilterRows(S.doc, S.wb, S.si, af.r1, af.r2); status(null); }
    if (t) { S.doc.capturePart(S.si, 'tables'); const tt = S.wb.tables.find((x) => x.name === t.name); tt.filterCols = {}; unfilterRows(S.doc, S.wb, S.si, tt.r1, tt.r2); }
  }, snapSel());
  done();
}
export function reapplyFilter() {
  const sh = sheet(); const af = sh.props.autoFilter; const t = tableAt(S.si, S.sel.r, S.sel.c);
  S.doc.change('Εκ νέου εφαρμογή', () => {
    if (af) { S.doc.capturePart(S.si, 'props'); af.r2 = extendDown(af); status(applyFilter(S.doc, S.wb, S.si, af, fmtText)); }
    if (t?.filterCols) applyFilter(S.doc, S.wb, S.si, tableAf(t), fmtText);
  }, snapSel());
  done();
}

/** Μοναδικά κείμενα εμφάνισης μιας στήλης πίνακα (όπως στη λίστα του φίλτρου) — για αναλυτές. */
export function columnTexts(t, c) {
  const af = tableAf(t); const vals = new Map(); let blanks = false;
  for (let r = af.r1 + 1; r <= af.r2; r++) { const t2 = filterText(S.wb, t.sheet, r, c, fmtText); if (t2 === '') { blanks = true; continue; } if (!vals.has(t2)) vals.set(t2, S.wb.getValue(t.sheet, r, c)); }
  const list = [...vals.entries()].sort((a, b) => compareValues(a[1], b[1])).map(([x]) => x); if (blanks) list.push('');
  return list;
}

/* ---------- κουμπιά φίλτρου στις κεφαλίδες ---------- */
function filterTargets(sh) {
  const out = []; if (sh.props.autoFilter) out.push({ af: sh.props.autoFilter, cols: sh.props.autoFilter.cols || {} });
  for (const t of S.wb.tables) if (t.sheet === S.si && t.header !== false && t.filter !== false) out.push({ table: t, af: tableAf(t), cols: t.filterCols || {} });
  return out;
}
onPaneDraw(({ ctx, p, z, sheet: sh, rectIn, addButton }) => {
  for (const tg of filterTargets(sh)) {
    const af = tg.af;
    for (let c = af.c1; c <= af.c2; c++) {
      const rc = rectIn(af.r1, c, af.r1, c); if (!rc || rc.w < 8) continue;
      const s = Math.min(16 * z, rc.h - 2, rc.w - 2); const x = rc.x + rc.w - s - 2; const y = rc.y + rc.h - s - 2; const active = !!tg.cols[c] || !!tg.af.sort && tg.af.sort.c === c;
      ctx.fillStyle = '#f3f3f3'; ctx.fillRect(x, y, s, s); ctx.strokeStyle = '#a0a0a0'; ctx.lineWidth = 1; ctx.strokeRect(Math.round(x) + 0.5, Math.round(y) + 0.5, Math.round(s) - 1, Math.round(s) - 1);
      ctx.fillStyle = '#444'; ctx.beginPath();
      if (tg.cols[c]) { // χωνί
        ctx.moveTo(x + s * 0.2, y + s * 0.25); ctx.lineTo(x + s * 0.8, y + s * 0.25); ctx.lineTo(x + s * 0.56, y + s * 0.52); ctx.lineTo(x + s * 0.56, y + s * 0.8); ctx.lineTo(x + s * 0.44, y + s * 0.72); ctx.lineTo(x + s * 0.44, y + s * 0.52); ctx.closePath();
      } else { ctx.moveTo(x + s * 0.28, y + s * 0.4); ctx.lineTo(x + s * 0.72, y + s * 0.4); ctx.lineTo(x + s * 0.5, y + s * 0.65); ctx.closePath(); }
      ctx.fill(); void active;
      addButton({ x, y, w: s, h: s, select: { r: af.r1, c }, onClick: () => openFilterPanel(tg, c, { x: x + s, y: y + s }) });
    }
  }
});

let panel = null;
function closePanel() { if (panel) { panel.remove(); panel = null; document.removeEventListener('mousedown', outside, true); } }
function outside(e) { if (panel && !panel.contains(e.target) && !e.target.closest('dialog')) closePanel(); }
/** Πίνακας του φίλτρου μιας στήλης (όπως η λίστα του Excel). */
export function openFilterPanel(tg, c, at) {
  closePanel(); const af = tg.af; const cur = tg.cols[c];
  // μοναδικές τιμές της στήλης (με τη μορφή εμφάνισης)
  const vals = new Map(); let blanks = false; let nums = 0; let texts = 0; let dates = 0;
  for (let r = af.r1 + 1; r <= af.r2; r++) {
    const v = S.wb.getValue(S.si, r, c); const t = filterText(S.wb, S.si, r, c, fmtText);
    if (t === '') { blanks = true; continue; } if (!vals.has(t)) vals.set(t, v);
    if (typeof v === 'number') { nums++; const f = styleAt(S.wb, sheet(), r, c).numFmt; if (f && /[dmy]/i.test(f.replace(/"[^"]*"/g, ''))) dates++; } else texts++;
    if (vals.size > 10000) break;
  }
  const list = [...vals.entries()].sort((a, b) => compareValues(a[1], b[1])).map(([t]) => t);
  const checked = new Set(cur?.values ? cur.values : [...list, ...(blanks ? [''] : [])]);
  const kind = dates > nums / 2 && dates ? 'date' : nums >= texts ? 'number' : 'text';
  panel = document.createElement('div'); panel.className = 'flt-panel';
  const name = colLabel(af, true, c);
  panel.innerHTML = `<button type="button" data-a="asc"><span>↑</span> Ταξινόμηση ${kind === 'text' ? 'από το Α έως το Ω' : 'από το μικρότερο στο μεγαλύτερο'}</button><button type="button" data-a="desc"><span>↓</span> Ταξινόμηση ${kind === 'text' ? 'από το Ω έως το Α' : 'από το μεγαλύτερο στο μικρότερο'}</button><div class="menu-sep"></div>
    <button type="button" data-a="clear"${cur ? '' : ' disabled'}><span>✕</span> Απαλοιφή φίλτρου από «${esc(name)}»</button>
    <button type="button" data-a="custom"><span>≡</span> ${kind === 'text' ? 'Φίλτρα κειμένου' : kind === 'date' ? 'Φίλτρα ημερομηνίας' : 'Φίλτρα αριθμών'}…</button>${kind !== 'text' ? '<button type="button" data-a="top"><span>⤒</span> 10 πρώτα…</button><button type="button" data-a="above"><span>↥</span> Πάνω από τον μέσο όρο</button><button type="button" data-a="below"><span>↧</span> Κάτω από τον μέσο όρο</button>' : ''}
    <input type="search" placeholder="Αναζήτηση" data-q>
    <div class="flt-list"></div><div class="dlg-f" style="padding:8px 0 0"><button class="pbtn" type="button" data-a="cancel">Άκυρο</button><button class="pbtn primary" type="button" data-a="ok">OK</button></div>`;
  document.body.appendChild(panel);
  const box = panel.querySelector('.flt-list'); let q = '';
  const drawList = () => {
    const shown = list.filter((t) => !q || t.toLowerCase().includes(q)); const all = shown.every((t) => checked.has(t)) && (q || !blanks || checked.has(''));
    box.innerHTML = `<label><input type="checkbox" data-all${all ? ' checked' : ''}> (Επιλογή όλων${q ? ' των αποτελεσμάτων' : ''})</label>${shown.slice(0, 3000).map((t) => `<label><input type="checkbox" data-v="${esc(t)}"${checked.has(t) ? ' checked' : ''}> ${esc(t)}</label>`).join('')}${!q && blanks ? `<label><input type="checkbox" data-v=""${checked.has('') ? ' checked' : ''}> (Κενά)</label>` : ''}${shown.length > 3000 ? '<div class="fc-note">Εμφανίζονται οι πρώτες 3.000 τιμές.</div>' : ''}`;
  };
  box.addEventListener('change', (e) => { const t = e.target; if (t.dataset.all != null) { const shown = list.filter((x) => !q || x.toLowerCase().includes(q)); for (const x of shown) t.checked ? checked.add(x) : checked.delete(x); if (!q && blanks) t.checked ? checked.add('') : checked.delete(''); drawList(); } else if (t.dataset.v != null) { t.checked ? checked.add(t.dataset.v) : checked.delete(t.dataset.v); } });
  panel.querySelector('[data-q]').addEventListener('input', (e) => { q = e.target.value.toLowerCase(); drawList(); });
  panel.addEventListener('click', async (e) => {
    const b = e.target.closest('[data-a]'); if (!b || b.disabled) return; const a = b.dataset.a;
    const target = tg.table ? { table: tg.table } : {};
    if (a === 'cancel') return closePanel();
    if (a === 'asc' || a === 'desc') { closePanel(); return sortBy([{ index: c, desc: a === 'desc' }], { g: af, header: true, af: tg.table ? null : af, table: tg.table }); }
    if (a === 'clear') { closePanel(); return setColumnFilter(target, c, null); }
    if (a === 'above' || a === 'below') { closePanel(); return setColumnFilter(target, c, { dynamic: a === 'above' ? 'aboveAverage' : 'belowAverage' }); }
    if (a === 'top') { closePanel(); const r = await dialog({ title: 'Αυτόματο φίλτρο «10 πρώτα»', body: '<div class="cf-row"><select name="top"><option value="1">Πρώτα</option><option value="0">Τελευταία</option></select><input name="n" type="number" min="1" value="10" style="width:80px"><select name="p"><option value="0">Στοιχεία</option><option value="1">Τοις εκατό</option></select></div>' }); if (r) setColumnFilter(target, c, { top10: { top: r.top === '1', val: Math.max(1, +r.n || 10), percent: r.p === '1' } }); return; }
    if (a === 'custom') { closePanel(); const crit = await customFilterDialog(name, kind, list, cur?.custom); if (crit) setColumnFilter(target, c, { custom: crit }); return; }
    if (a === 'ok') { closePanel(); const all = list.every((t) => checked.has(t)) && (!blanks || checked.has('')); setColumnFilter(target, c, all ? null : { values: [...checked] }); }
  });
  const r = panel.getBoundingClientRect(); const gr = $('#gridScroll').getBoundingClientRect();
  panel.style.left = Math.max(4, Math.min(innerWidth - r.width - 6, gr.left + at.x - r.width + 2)) + 'px'; panel.style.top = Math.min(innerHeight - r.height - 6, gr.top + at.y + 2) + 'px';
  drawList(); setTimeout(() => document.addEventListener('mousedown', outside, true), 0);
  panel.addEventListener('keydown', (e) => { if (e.key === 'Escape') { closePanel(); $('#cellInput').focus(); } if (e.key === 'Enter') panel.querySelector('[data-a=ok]').click(); });
  panel.querySelector('[data-q]').focus();
}
const OPS = [['equal', 'ισούται με'], ['notEqual', 'δεν ισούται με'], ['greaterThan', 'είναι μεγαλύτερο από'], ['greaterThanOrEqual', 'είναι μεγαλύτερο ή ίσο με'], ['lessThan', 'είναι μικρότερο από'], ['lessThanOrEqual', 'είναι μικρότερο ή ίσο με'], ['beginsWith', 'αρχίζει με'], ['endsWith', 'τελειώνει με'], ['contains', 'περιέχει'], ['notContains', 'δεν περιέχει']];
async function customFilterDialog(name, kind, list, cur) {
  const c1 = cur?.conds?.[0] || { op: kind === 'text' ? 'contains' : 'greaterThan', val: '' }; const c2 = cur?.conds?.[1] || { op: '', val: '' };
  const sel = (n, v) => `<select name="${n}"><option value=""></option>${OPS.map(([o, l]) => `<option value="${o}"${o === v ? ' selected' : ''}>${l}</option>`).join('')}</select>`;
  const r = await dialog({ title: 'Προσαρμοσμένο αυτόματο φίλτρο', width: '560px', body: `<div>Εμφάνιση γραμμών όπου «${esc(name)}»:</div><div class="cf-row">${sel('o1', c1.op)}<input name="v1" list="cfl" value="${esc(c1.val)}" style="flex:1"></div><div class="cf-row"><label><input type="radio" name="and" value="1"${cur?.and ? ' checked' : ''}> Και</label><label><input type="radio" name="and" value="0"${cur?.and ? '' : ' checked'}> Ή</label></div><div class="cf-row">${sel('o2', c2.op)}<input name="v2" list="cfl" value="${esc(c2.val)}" style="flex:1"></div><datalist id="cfl">${list.slice(0, 500).map((t) => `<option value="${esc(t)}">`).join('')}</datalist><div class="fc-note">Χρησιμοποίησε ? για έναν χαρακτήρα και * για οποιαδήποτε σειρά χαρακτήρων.</div>` });
  if (!r || !r.o1) return null;
  return { and: r.and === '1', conds: [{ op: r.o1, val: r.v1 }, ...(r.o2 ? [{ op: r.o2, val: r.v2 }] : [])] };
}

/* ---------- κατάργηση διπλοτύπων ---------- */
export async function removeDupesDialog() {
  if (isProtected() && (toast('Δεν επιτρέπεται σε προστατευμένο φύλλο.'), true)) return;
  const reg = dataRegion(); if (!reg) { toast('Επίλεξε ένα κελί μέσα στα δεδομένα.'); return; }
  const g = reg.g; let header = reg.header;
  const cols = Array.from({ length: g.c2 - g.c1 + 1 }, (_, i) => g.c1 + i);
  const r = await dialog({ title: 'Κατάργηση διπλοτύπων', width: '460px', body: `<div class="fc-note">Για να διαγράψεις διπλότυπες τιμές, επίλεξε μία ή περισσότερες στήλες που περιέχουν διπλότυπα.</div><label style="flex-direction:row;align-items:center;gap:6px;color:var(--text)"><input type="checkbox" name="h"${header ? ' checked' : ''}> Τα δεδομένα μου έχουν κεφαλίδες</label><div class="dup-cols">${cols.map((c) => `<label style="flex-direction:row;align-items:center;gap:6px;color:var(--text)"><input type="checkbox" name="c${c}" checked> ${esc(colLabel(g, header, c))}</label>`).join('')}</div>` });
  if (!r) return; header = r.h; const chosen = cols.filter((c) => r['c' + c]); if (!chosen.length) { toast('Επίλεξε τουλάχιστον μία στήλη.'); return; }
  let res; S.doc.change('Κατάργηση διπλοτύπων', () => { res = removeDuplicates(S.doc, S.wb, S.si, g, chosen, header); }, snapSel()); done();
  await dialog({ title: 'Κατάργηση διπλοτύπων', cancel: null, body: res.removed ? `<div>Βρέθηκαν και καταργήθηκαν ${res.removed} διπλότυπες τιμές· παραμένουν ${res.kept} μοναδικές τιμές.</div>` : '<div>Δεν βρέθηκαν διπλότυπες τιμές.</div>' });
}

/* ---------- κείμενο σε στήλες ---------- */
export async function textToColumns() {
  if (isProtected() && (toast('Δεν επιτρέπεται σε προστατευμένο φύλλο.'), true)) return;
  const g0 = lastRange(); if (g0.c2 !== g0.c1) { toast('Η μετατροπή κειμένου σε στήλες λειτουργεί σε μία στήλη τη φορά.'); return; }
  const sh = sheet(); let r2 = g0.r2; if (r2 - g0.r1 >= MAX_ROWS - 1) { const u = sh.usedRange(); r2 = u ? u.r2 : g0.r1; }
  const rows = []; for (let r = g0.r1; r <= r2; r++) { const v = S.wb.getValue(S.si, r, g0.c1); rows.push(v == null ? '' : String(v)); }
  let opt = { mode: 'delim', tab: true, semi: false, comma: false, space: false, other: '', consec: false, qual: '"', widths: '', dest: `$${colName(g0.c1)}$${g0.r1 + 1}`, decimalComma: true };
  const split = (t) => {
    if (opt.mode === 'fixed') { const cuts = opt.widths.split(/[,; ]+/).map(Number).filter((n) => n > 0).sort((a, b) => a - b); const out = []; let p = 0; for (const c of cuts) { out.push(t.slice(p, c)); p = c; } out.push(t.slice(p)); return out.map((x) => x.trim()); }
    const seps = [opt.tab && '\t', opt.semi && ';', opt.comma && ',', opt.space && ' ', opt.other].filter(Boolean); if (!seps.length) return [t];
    // παράκαμψη χαρακτήρα κειμένου (εισαγωγικά)
    const out = []; let cur = ''; let q = false;
    for (let i = 0; i < t.length; i++) { const ch = t[i]; if (opt.qual && ch === opt.qual) { if (q && t[i + 1] === opt.qual) { cur += ch; i++; } else q = !q; continue; } if (!q && seps.includes(ch)) { out.push(cur); cur = ''; if (opt.consec) while (i + 1 < t.length && seps.includes(t[i + 1])) i++; continue; } cur += ch; }
    out.push(cur); return out;
  };
  return new Promise((resolve) => {
    const d = document.createElement('dialog'); d.style.width = '640px';
    d.innerHTML = `<form method="dialog"><div class="dlg-h">Μετατροπή κειμένου σε στήλες</div><div class="dlg-b">
      <div class="cf-row"><label><input type="radio" name="m" value="delim" checked> Οριοθετημένο (με διαχωριστικό)</label><label><input type="radio" name="m" value="fixed"> Σταθερό πλάτος</label></div>
      <div data-delim class="cf-row"><span>Διαχωριστικά:</span><label><input type="checkbox" data-o="tab" checked> Στηλοθέτης</label><label><input type="checkbox" data-o="semi"> Ερωτηματικό ;</label><label><input type="checkbox" data-o="comma"> Κόμμα</label><label><input type="checkbox" data-o="space"> Κενό</label><label>Άλλο: <input data-o="other" maxlength="1" style="width:34px"></label><label><input type="checkbox" data-o="consec"> Συνεχόμενα ως ένα</label><label>Χαρακτήρας κειμένου: <select data-o="qual"><option value='"'>"</option><option value="'">'</option><option value="">{κανένας}</option></select></label></div>
      <div data-fixed class="cf-row" hidden><label>Θέσεις αλλαγής στήλης (χαρακτήρες): <input data-o="widths" placeholder="π.χ. 5, 12, 20" style="width:200px"></label></div>
      <div class="cf-row"><label><input type="checkbox" data-o="decimalComma" checked> Αριθμοί με δεκαδικό κόμμα (1.234,56)</label><label>Προορισμός: <input data-o="dest" value="${opt.dest}" style="width:90px"></label></div>
      <div class="fc-lbl">Προεπισκόπηση:</div><div class="ttc-prev"></div></div>
      <div class="dlg-f"><button class="pbtn" type="button" data-x>Άκυρο</button><button class="pbtn primary" value="ok">Τέλος</button></div></form>`;
    document.body.appendChild(d); let ok = false;
    const prev = () => { const parts = rows.slice(0, 8).map(split); const n = Math.max(1, ...parts.map((p) => p.length)); d.querySelector('.ttc-prev').innerHTML = `<table>${parts.map((p) => `<tr>${Array.from({ length: n }, (_, i) => `<td>${esc(p[i] ?? '')}</td>`).join('')}</tr>`).join('')}</table>`; };
    d.querySelectorAll('input[name=m]').forEach((x) => x.addEventListener('change', () => { opt.mode = d.querySelector('input[name=m]:checked').value; d.querySelector('[data-delim]').hidden = opt.mode !== 'delim'; d.querySelector('[data-fixed]').hidden = opt.mode !== 'fixed'; prev(); }));
    d.querySelectorAll('[data-o]').forEach((x) => x.addEventListener(x.type === 'checkbox' || x.tagName === 'SELECT' ? 'change' : 'input', () => { opt[x.dataset.o] = x.type === 'checkbox' ? x.checked : x.value; prev(); }));
    d.querySelector('[data-x]').addEventListener('click', () => d.close());
    d.querySelector('form').addEventListener('submit', (e) => { e.preventDefault(); ok = true; d.close(); });
    d.addEventListener('close', async () => {
      d.remove(); $('#cellInput').focus(); if (!ok) return resolve(false);
      const m = /^\$?([A-Za-z]+)\$?(\d+)$/.exec(opt.dest.trim()); if (!m) { toast('Μη έγκυρος προορισμός.'); return resolve(false); }
      let dc = 0; for (const ch of m[1].toUpperCase()) dc = dc * 26 + ch.charCodeAt(0) - 64; dc--; const dr = +m[2] - 1;
      const parts = rows.map(split); const n = Math.max(1, ...parts.map((p) => p.length));
      // προειδοποίηση αν θα αντικατασταθούν δεδομένα
      let over = false; for (let i = 0; i < parts.length && !over; i++) for (let j = 1; j < n; j++) if (S.wb.getValue(S.si, dr + i, dc + j) != null) { over = true; break; }
      if (over && !(await dialog({ title: 'Κείμενο σε στήλες', body: '<div>Υπάρχουν ήδη δεδομένα εδώ. Θέλετε να τα αντικαταστήσετε;</div>', ok: 'OK' }))) return resolve(false);
      S.doc.change('Κείμενο σε στήλες', () => { parts.forEach((p, i) => { for (let j = 0; j < n; j++) { const t = p[j] ?? ''; const conv = t === '' ? null : convertField(t, { decimalComma: opt.decimalComma }); const cell = sh.cells.get(key(dr + i, dc + j)); if (conv == null) { S.doc.put(S.si, dr + i, dc + j, cell?.s ? { v: null, s: cell.s } : null); continue; } S.doc.put(S.si, dr + i, dc + j, { v: conv.v, s: cell?.s }); } }); }, snapSel());
      selectRange(dr, dc, dr + parts.length - 1, dc + n - 1, { scroll: false }); done(); resolve(true);
    });
    d.showModal(); prev();
  });
}
void parseCSV; void geom;

registerMenu('sortFilterMenu', () => [
  { label: 'Ταξινόμηση από το Α έως το Ω', icon: 'arrow-down-a-z', fn: () => quickSort(false) },
  { label: 'Ταξινόμηση από το Ω έως το Α', icon: 'arrow-down-z-a', fn: () => quickSort(true) },
  { label: 'Προσαρμοσμένη ταξινόμηση…', icon: 'list-filter', fn: sortDialog },
  '-',
  { label: 'Φίλτρο', icon: 'filter', kbd: 'Ctrl+Shift+L', fn: toggleFilter },
  { label: 'Απαλοιφή', icon: 'filter-x', fn: clearFilters },
  { label: 'Εκ νέου εφαρμογή', icon: 'refresh-cw', fn: reapplyFilter },
]);
