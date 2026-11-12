// Συγκεντρωτικοί πίνακες στη διεπαφή: εισαγωγή, παράθυρο «Πεδία», φίλτρα στοιχείων, καρτέλες «Ανάλυση» και «Σχεδίαση»,
// ρυθμίσεις πεδίων τιμών, ομαδοποίηση, ανανέωση, λεπτομέρειες (διπλό κλικ).
import { isModelSource } from '../core/model.js';
import { denied } from './guard.js';
import { S, $, $$, sheet, lastRange, toast, on, emit, commands } from './state.js';
import { render, invalidateGeom, onPaneDraw, displayText } from './grid.js';
import { styleAt, cssFont } from '../core/styles.js';
import { currentRegion, selectRange, selectCell, dataChanged } from './sel.js';
import { dialog } from './dialogs.js';
import { registerMenu, showMenu } from './menus.js';
import { icons } from './icons.js';
import { computePivot, writePivot, outRange, overlapCells, readSource, fieldItems, pivotAt, nextPivotName, valueLabel, itemKey, itemLabel, FNS, SHOW, GROUPS, PIVOT_STYLES } from '../core/pivot.js';
import { parseRange, parseA1, colName, quoteSheet, MAX_ROWS, MAX_COLS } from '../engine/address.js';
import { isErr } from '../engine/values.js';

const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
const snapSel = () => ({ ...S.sel, ranges: S.sel.ranges.map((x) => ({ ...x })) });
const clone = (x) => JSON.parse(JSON.stringify(x));
let idSeq = Date.now() % 100000; const newId = () => 'pv' + (++idSeq).toString(36);
function done() { invalidateGeom(); dataChanged(); S.cf?.invalidate(); emit('changed'); render(); refresh(); }

/* ---------- αποτελέσματα (για κουμπιά/μεταδεδομένα), ακυρώνονται σε κάθε αλλαγή ---------- */
let ver = 0; const meta = new Map(); // id → { ver, res }
on('changed', () => { ver++; });
// το αποτέλεσμα εξαρτάται μόνο από τον ορισμό: χωρίς ανανέωση τα κελιά μένουν ως έχουν (όπως στο Excel), άρα και η διάταξη
export function resultOf(pv) { const m = meta.get(pv.id); if (m && m.json === JSON.stringify(pv)) return m.res; const res = computePivot(S.wb, pv); meta.set(pv.id, { ver, res, json: JSON.stringify(pv) }); return res; }
/** Ο συγκεντρωτικός πίνακας της ενεργής επιλογής. */
export const current = () => (S.wb ? pivotAt(S.wb, S.si, S.sel.r, S.sel.c) : null);
/** Μεταδεδομένα του κελιού (είδος, πεδίο, στοιχεία) μέσα σε συγκεντρωτικό πίνακα. */
function cellInfo(pv, r, c) { const res = resultOf(pv); if (res.error) return null; return res.cells[r - pv.at.r]?.[c - pv.at.c] || null; }

/* ---------- αυτόματο πλάτος στηλών (μόνο μεγάλωμα, όπως «Αυτόματη προσαρμογή κατά την ενημέρωση») ---------- */
let measure = null;
function fitColumns(si, pv, res) {
  if (!pv.out || res.empty || pv.opts?.autofit === false) return; const sh = S.wb.sheets[si];
  measure ||= document.createElement('canvas').getContext('2d'); const widths = new Map();
  res.cells.forEach((row, r) => row?.forEach((x, c) => {
    if (!x || x.v == null || x.v === '') return; const R = pv.at.r + r; const C = pv.at.c + c;
    // οι κεφαλίδες που καλύπτουν πολλές στήλες (π.χ. «Ετικέτες στηλών») δεν μετρούν
    if (x.k === 'colHdr' || x.k === 'corner' && res.cols?.length) return;
    const st = styleAt(S.wb, sh, R, C); const font = cssFont(st); measure.font = font;
    const w = measure.measureText(displayText(x.v, st, 1e6, font).text).width + 12 + (st.align?.indent || 0) * 9 + (x.field && /Hdr$|^filter$/.test(x.k) ? 18 : 0);
    widths.set(C, Math.max(widths.get(C) || 0, w));
  }));
  for (const [c, w] of widths) { const cur = sh.cols.get(c)?.w ?? sh.props.defColW ?? 64; if (w > cur) S.doc.setLine(si, 'col', c, { w: Math.min(400, Math.ceil(w)) }); }
}

/* ---------- αλλαγή με αναίρεση ---------- */
async function confirmOverwrite(n) {
  const r = await dialog({ title: 'Συγκεντρωτικός πίνακας', body: `<p style="max-width:420px">Υπάρχουν ήδη δεδομένα σε ${n} κελιά εκεί όπου θα επεκταθεί ο συγκεντρωτικός πίνακας. Θέλετε να αντικατασταθούν;</p>`, ok: 'Αντικατάσταση' });
  return !!r;
}
/**
 * Εφαρμόζει μια αλλαγή στον ορισμό και ξαναγράφει την έξοδο (μία εγγραφή αναίρεσης).
 * mutate(pvClone) αλλάζει τον ορισμό. Επιστρέφει true αν εφαρμόστηκε.
 */
export async function commit(label, id, mutate, { si = S.si, silent = false } = {}) {
  if (denied('pivotTables', si)) return false;
  const sh = S.wb.sheets[si]; const cur = (sh.pivots || []).find((p) => p.id === id); if (!cur) return false;
  const next = clone(cur); mutate?.(next);
  const res = computePivot(S.wb, next); if (res.error) { if (!silent) toast(res.error); return false; }
  const n = overlapCells(S.wb, si, next, outRange(next, res));
  if (n && !(await confirmOverwrite(n))) return false;
  S.doc.part(label, si, 'pivots', () => { writePivot(S.doc, S.wb, si, next, res); fitColumns(si, next, res); sh.pivots = sh.pivots.map((p) => (p.id === id ? next : p)); }, snapSel());
  meta.set(next.id, { ver: ver + 1, res, json: JSON.stringify(next) });
  done(); return true;
}
export async function refreshPivot(pv = current(), si = S.si) { if (!pv) return; await commit('Ανανέωση', pv.id, null, { si }); }
export async function refreshAll() {
  let n = 0; let bad = 0;
  for (let si = 0; si < S.wb.sheets.length; si++) for (const pv of [...(S.wb.sheets[si].pivots || [])]) { const ok = await commit('Ανανέωση όλων', pv.id, null, { si, silent: true }); ok ? n++ : bad++; }
  toast(n || bad ? `Ανανεώθηκαν ${n} συγκεντρωτικοί πίνακες${bad ? ` (${bad} με σφάλμα προέλευσης)` : ''}.` : 'Δεν υπάρχουν συγκεντρωτικοί πίνακες στο βιβλίο.');
}

/* ---------- εισαγωγή ---------- */
function defaultSource() {
  const t = S.wb.tables.find((x) => x.sheet === S.si && S.sel.r >= x.r1 && S.sel.r <= x.r2 && S.sel.c >= x.c1 && S.sel.c <= x.c2);
  if (t) return '=' + t.name;
  const g0 = lastRange(); const multi = g0.r2 > g0.r1 || g0.c2 > g0.c1;
  let g = multi ? { ...g0 } : currentRegion(S.sel.r, S.sel.c);
  if (g.r2 - g.r1 >= MAX_ROWS - 1 || g.c2 - g.c1 >= MAX_COLS - 1) { const u = sheet().usedRange(); if (!u) return ''; g = { r1: Math.max(g.r1, u.r1), c1: Math.max(g.c1, u.c1), r2: Math.min(g.r2, u.r2), c2: Math.min(g.c2, u.c2) }; }
  if (g.r1 === g.r2 && g.c1 === g.c2 && S.wb.getValue(S.si, g.r1, g.c1) == null) return '';
  return `=${quoteSheet(sheet().name)}!$${colName(g.c1)}$${g.r1 + 1}:$${colName(g.c2)}$${g.r2 + 1}`;
}
/** «Φύλλο!$H$3» ή «H3» → { si, r, c } */
function parseLoc(text) {
  const t = String(text || '').trim().replace(/^=/, ''); const m = /^(?:'((?:[^']|'')+)'|([^!]+))!(.+)$/.exec(t);
  const si = m ? S.wb.sheetIndex((m[1] || m[2]).replace(/''/g, "'")) : S.si; const a = parseA1((m ? m[3] : t).replace(/\$/g, '').toUpperCase());
  return si >= 0 && a ? { si, r: a.r, c: a.c } : null;
}
export async function insertPivotDialog() {
  if (denied('pivotTables')) return;
  const src0 = defaultSource();
  const r = await dialog({
    title: 'Συγκεντρωτικός πίνακας από πίνακα ή περιοχή', width: '470px',
    body: `<div class="fc-lbl">Επιλέξτε πίνακα ή περιοχή</div><label>Πίνακας/Περιοχή:<input name="src" value="${esc(src0)}" spellcheck="false"></label>
      <div class="fc-lbl" style="margin-top:12px">Επιλέξτε πού θέλετε να τοποθετηθεί ο συγκεντρωτικός πίνακας</div>
      <label class="rad"><input type="radio" name="dest" value="new" checked> Νέο φύλλο εργασίας</label><label class="rad"><input type="radio" name="dest" value="here"> Υπάρχον φύλλο εργασίας</label>
      <label>Θέση:<input name="loc" value="" spellcheck="false" placeholder="π.χ. ${esc(quoteSheet(sheet().name))}!$H$3"></label>`,
    onOpen: (d) => { const loc = d.querySelector('[name=loc]'); loc.addEventListener('input', () => { if (loc.value) d.querySelector('[value=here]').checked = true; }); },
  });
  if (!r) return;
  const source = r.src.trim().startsWith('=') ? r.src.trim() : '=' + r.src.trim();
  const src = readSource(S.wb, source);
  if (!src || !src.fields.length) { toast('Η αναφορά προέλευσης δεδομένων δεν είναι έγκυρη.'); return; }
  if (!src.recs.length) { toast('Η περιοχή πρέπει να έχει γραμμή κεφαλίδων και τουλάχιστον μία γραμμή δεδομένων.'); return; }
  const pv = { id: newId(), name: nextPivotName(S.wb), source, at: { r: 2, c: 0 }, rows: [], cols: [], values: [], filters: [], opts: { style: 'light16' } };
  if (r.dest === 'here') {
    const loc = parseLoc(r.loc); if (!loc) { toast('Η αναφορά προορισμού δεν είναι έγκυρη.'); return; }
    const g = src.g; if (loc.si === g.si && loc.r >= g.r1 && loc.r <= g.r2 && loc.c >= g.c1 && loc.c <= g.c2) { toast('Ο συγκεντρωτικός πίνακας δεν μπορεί να επικαλύπτει τα δεδομένα προέλευσης.'); return; }
    pv.at = { r: loc.r, c: loc.c };
    const res = computePivot(S.wb, pv); const n = overlapCells(S.wb, loc.si, pv, outRange(pv, res)); if (n && !(await confirmOverwrite(n))) return;
    S.doc.part('Συγκεντρωτικός πίνακας', loc.si, 'pivots', () => { const sh = S.wb.sheets[loc.si]; writePivot(S.doc, S.wb, loc.si, pv, res); sh.pivots = [...(sh.pivots || []), pv]; }, snapSel());
    if (loc.si !== S.si) commands.activateSheet(loc.si);
    selectCell(pv.at.r, pv.at.c);
  } else {
    const name = S.wb.nextSheetName();
    S.doc.structural('Συγκεντρωτικός πίνακας', () => { S.wb.addSheet(name, S.si); const si = S.wb.sheetIndex(name); const sh = S.wb.sheets[si]; writePivot(S.doc, S.wb, si, pv, computePivot(S.wb, pv)); sh.pivots = [pv]; }, snapSel());
    S.si = -1; commands.activateSheet(S.wb.sheetIndex(name)); selectCell(pv.at.r, pv.at.c);
  }
  paneOpen = true; done();
}

/** Νέος συγκεντρωτικός σε νέο φύλλο από δοσμένη προέλευση (π.χ. «=ΜΟΝΤΕΛΟ:Πωλήσεις»). */
export function newPivotOnSheet(source) {
  const pv = { id: newId(), name: nextPivotName(S.wb), source, at: { r: 2, c: 0 }, rows: [], cols: [], values: [], filters: [], opts: { style: 'light16' } };
  const name = S.wb.nextSheetName();
  S.doc.structural('Συγκεντρωτικός πίνακας', () => { S.wb.addSheet(name, S.si); const si = S.wb.sheetIndex(name); const sh = S.wb.sheets[si]; writePivot(S.doc, S.wb, si, pv, computePivot(S.wb, pv)); sh.pivots = [pv]; }, snapSel());
  S.si = -1; commands.activateSheet(S.wb.sheetIndex(name)); selectCell(pv.at.r, pv.at.c); paneOpen = true; done(); return pv;
}
const measureOf = (pv, f) => (isModelSource(pv.source) ? (S.wb.model?.measures || []).find((m) => m.name === f) : null);
/* ---------- πεδία: λογική περιοχών ---------- */
const AREAS = [['filters', 'Φίλτρα', 'filter'], ['cols', 'Στήλες', 'columns-3'], ['rows', 'Γραμμές', 'rows-3'], ['values', 'Τιμές', 'sigma']];
const areaList = (pv, a) => (a === 'filters' ? (pv.filters || []).map((f) => f.field) : a === 'values' ? (pv.values || []).map((v) => v.field) : pv[a] || []);
/** Αφαιρεί πεδίο από γραμμές/στήλες/φίλτρα (μια θέση σε αυτές τις περιοχές). */
function detach(pv, field) { pv.rows = (pv.rows || []).filter((f) => f !== field); pv.cols = (pv.cols || []).filter((f) => f !== field); pv.filters = (pv.filters || []).filter((f) => f.field !== field); }
function isNumeric(src, field) { const i = src.fields.indexOf(field); let n = 0; for (const r of src.recs) { const x = r[i]; if (x == null || x === '') continue; if (typeof x !== 'number') return false; n++; } return n > 0 && !src.dates.has(field); }
/** Μετακίνηση/προσθήκη πεδίου. from: {area, i} ή null (από τη λίστα πεδίων). */
export function placeField(pv, field, to, idx, from) {
  let moving = null;
  if (from?.area === 'values') { moving = pv.values[from.i]; if (to !== 'values') pv.values.splice(from.i, 1); }
  if (to === 'values') {
    const src = readSource(S.wb, pv.source); const ms = measureOf(pv, field); const v = moving || (ms ? { field, name: field, ...(ms.numFmt ? { numFmt: ms.numFmt } : {}) } : { field, fn: src && isNumeric(src, field) ? 'sum' : 'count' });
    if (from?.area === 'values') pv.values.splice(from.i, 1);
    else if (from) detach(pv, field);
    pv.values = pv.values || []; pv.values.splice(idx ?? pv.values.length, 0, v); return;
  }
  const oldFilter = (pv.filters || []).find((f) => f.field === field);
  // θέση μέσα στην ίδια περιοχή: διορθώνεται ο δείκτης μετά την αφαίρεση
  const before = areaList(pv, to).indexOf(field); detach(pv, field); if (before >= 0 && idx != null && before < idx) idx--;
  if (to === 'filters') { pv.filters.splice(idx ?? pv.filters.length, 0, oldFilter || { field, values: null }); if (pv.hidden) delete pv.hidden[field]; }
  else pv[to].splice(idx ?? pv[to].length, 0, field);
}
export function removeField(pv, area, i) { if (area === 'values') pv.values.splice(i, 1); else if (area === 'filters') pv.filters.splice(i, 1); else pv[area].splice(i, 1); }
const inUse = (pv, f) => AREAS.some(([a]) => areaList(pv, a).includes(f));

/* ---------- παράθυρο «Πεδία συγκεντρωτικού πίνακα» ---------- */
let paneOpen = true; let pane = null; let paneFor = null; let query = '';
function ensurePane() {
  if (pane) return pane;
  pane = document.createElement('aside'); pane.className = 'pv-pane'; pane.id = 'pivotPane'; pane.hidden = true;
  pane.innerHTML = `<div class="pv-h"><b>Πεδία συγκεντρωτικού πίνακα</b><button class="btn ic" data-a="close" title="Κλείσιμο"><i data-lucide="x"></i></button></div>
    <div class="pv-sub">Επιλέξτε πεδία για προσθήκη στην αναφορά:</div><input type="search" class="pv-q" placeholder="Αναζήτηση">
    <div class="pv-fields"></div><div class="pv-sub">Σύρετε πεδία μεταξύ των παρακάτω περιοχών:</div>
    <div class="pv-areas">${AREAS.map(([a, l, ic]) => `<div class="pv-area" data-area="${a}"><div class="pv-al"><i data-lucide="${ic}"></i> ${l}</div><div class="pv-drop" data-area="${a}"></div></div>`).join('')}</div>`;
  $('#workArea').appendChild(pane); icons(pane);
  pane.querySelector('[data-a=close]').addEventListener('click', () => { paneOpen = false; refresh(); $('#cellInput').focus(); });
  pane.querySelector('.pv-q').addEventListener('input', (e) => { query = e.target.value.toLowerCase(); drawPane(true); });
  pane.addEventListener('change', (e) => {
    const cb = e.target.closest('input[data-f]'); if (!cb) return; const pv = current(); if (!pv) return; const f = cb.dataset.f;
    if (cb.checked) commit('Προσθήκη πεδίου', pv.id, (p) => { const src = readSource(S.wb, p.source); const calc = (p.calcFields || []).some((c) => c.name === f) || !!measureOf(p, f); placeField(p, f, calc || (src && isNumeric(src, f)) ? 'values' : 'rows', null, null); });
    else commit('Κατάργηση πεδίου', pv.id, (p) => { detach(p, f); p.values = (p.values || []).filter((v) => v.field !== f); });
  });
  pane.addEventListener('mousedown', startDrag);
  pane.addEventListener('click', (e) => { const chip = e.target.closest('.pv-chip'); if (chip && !dragMoved) chipMenu(chip); });
  return pane;
}
function drawPane(force) {
  const pv = current(); const P = ensurePane();
  const show = !!pv && paneOpen; if (P.hidden === show) { P.hidden = !show; requestAnimationFrame(() => render()); }
  if (!show) { paneFor = null; return; }
  const key = JSON.stringify(pv) + '|' + query + '|' + S.wb.sheets.length; if (!force && paneFor === key) return; paneFor = key;
  const src = readSource(S.wb, pv.source);
  const fields = src ? [...src.fields, ...(pv.calcFields || []).map((c) => c.name), ...(isModelSource(pv.source) ? (S.wb.model?.measures || []).map((m) => m.name) : [])] : [];
  P.querySelector('.pv-fields').innerHTML = fields.filter((f) => !query || f.toLowerCase().includes(query)).map((f) => `<div class="pv-field" data-field="${esc(f)}"><label><input type="checkbox" data-f="${esc(f)}"${inUse(pv, f) ? ' checked' : ''}> ${esc(f)}</label>${(pv.hidden?.[f]?.length || (pv.filters || []).some((x) => x.field === f && x.values)) ? '<i data-lucide="filter" class="pv-fi"></i>' : ''}</div>`).join('') || '<div class="fc-note">Η προέλευση δεδομένων δεν βρέθηκε.</div>';
  for (const [a] of AREAS) {
    const list = a === 'values' ? (pv.values || []).map((v) => valueLabel(v)) : areaList(pv, a);
    P.querySelector(`.pv-drop[data-area="${a}"]`).innerHTML = list.map((t, i) => `<div class="pv-chip" data-area="${a}" data-i="${i}" data-field="${esc(a === 'values' ? pv.values[i].field : t)}"><span>${esc(t)}</span><i data-lucide="chevron-down"></i></div>`).join('') + (a === 'cols' && (pv.values || []).length > 1 ? '<div class="pv-chip fixed"><span>Σ Τιμές</span></div>' : '');
  }
  icons(P);
}
/* μεταφορά με το ποντίκι (όχι HTML5 drag&drop, που στα Windows το «καταλαμβάνει» η εφαρμογή για αρχεία) */
let dragMoved = false;
function startDrag(e) {
  if (e.button !== 0) return; const item = e.target.closest('.pv-field, .pv-chip:not(.fixed)'); if (!item || e.target.matches('input')) return;
  const field = item.dataset.field; const from = item.classList.contains('pv-chip') ? { area: item.dataset.area, i: +item.dataset.i } : null;
  const x0 = e.clientX; const y0 = e.clientY; let ghost = null; dragMoved = false; let target = null;
  const mv = (m) => {
    if (!ghost) { if (Math.abs(m.clientX - x0) + Math.abs(m.clientY - y0) < 4) return; dragMoved = true; ghost = document.createElement('div'); ghost.className = 'pv-ghost'; ghost.textContent = from?.area === 'values' ? item.textContent.trim() : field; document.body.appendChild(ghost); }
    ghost.style.left = m.clientX + 8 + 'px'; ghost.style.top = m.clientY + 6 + 'px';
    $$('.pv-drop', pane).forEach((d) => d.classList.remove('over')); $$('.pv-ins', pane).forEach((x) => x.remove());
    const drop = document.elementFromPoint(m.clientX, m.clientY)?.closest('.pv-area')?.querySelector('.pv-drop'); target = null;
    if (drop) {
      drop.classList.add('over'); const chips = [...drop.querySelectorAll('.pv-chip:not(.fixed)')]; let idx = chips.length;
      for (let k = 0; k < chips.length; k++) { const r = chips[k].getBoundingClientRect(); if (m.clientY < r.top + r.height / 2) { idx = k; break; } }
      target = { area: drop.dataset.area, idx }; const mark = document.createElement('div'); mark.className = 'pv-ins'; drop.insertBefore(mark, chips[idx] || drop.querySelector('.fixed') || null);
    }
  };
  const up = () => {
    removeEventListener('mousemove', mv); removeEventListener('mouseup', up); ghost?.remove(); $$('.pv-drop', pane).forEach((d) => d.classList.remove('over')); $$('.pv-ins', pane).forEach((x) => x.remove());
    if (!dragMoved) return; setTimeout(() => { dragMoved = false; }, 0);
    const pv = current(); if (!pv) return;
    if (!target) { if (from) commit('Κατάργηση πεδίου', pv.id, (p) => removeField(p, from.area, from.i)); return; }
    if (from && from.area === target.area && (target.idx === from.i || target.idx === from.i + 1)) return;
    commit('Μετακίνηση πεδίου', pv.id, (p) => placeField(p, field, target.area, target.idx, from));
  };
  addEventListener('mousemove', mv); addEventListener('mouseup', up);
}
function chipMenu(chip) {
  const pv = current(); if (!pv) return; const a = chip.dataset.area; const i = +chip.dataset.i; const f = chip.dataset.field; const n = a === 'values' ? pv.values.length : areaList(pv, a).length;
  const mv = (to, idx) => () => commit('Μετακίνηση πεδίου', pv.id, (p) => placeField(p, f, to, idx, { area: a, i }));
  const r = chip.getBoundingClientRect();
  showMenu(r.left, r.bottom, [
    { label: 'Μετακίνηση επάνω', disabled: i === 0, fn: mv(a, i - 1) }, { label: 'Μετακίνηση κάτω', disabled: i >= n - 1, fn: mv(a, i + 2) },
    { label: 'Μετακίνηση στην αρχή', disabled: i === 0, fn: mv(a, 0) }, { label: 'Μετακίνηση στο τέλος', disabled: i >= n - 1, fn: mv(a, n) }, '-',
    ...AREAS.filter(([x]) => x !== a).map(([x, l, ic]) => ({ label: `Μετακίνηση σε ${l}`, icon: ic, fn: mv(x, null) })), '-',
    { label: 'Κατάργηση πεδίου', icon: 'x', fn: () => commit('Κατάργηση πεδίου', pv.id, (p) => removeField(p, a, i)) }, '-',
    a === 'values' ? { label: 'Ρυθμίσεις πεδίου τιμών…', icon: 'settings', fn: () => valueSettings(pv, i) } : { label: 'Ρυθμίσεις πεδίου…', icon: 'settings', fn: () => fieldSettings(pv, f) },
  ]);
}

/* ---------- ρυθμίσεις πεδίων ---------- */
const NUMFMTS = [['', 'Γενική'], ['0', 'Αριθμός (0)'], ['#,##0', 'Αριθμός με διαχωριστικό (#.##0)'], ['#,##0.00', 'Αριθμός, 2 δεκαδικά'], ['#,##0.00 €', 'Νομισματική (€)'], ['0.00%', 'Ποσοστό'], ['dd/mm/yyyy', 'Ημερομηνία']];
export async function valueSettings(pv, i) {
  const v = pv.values[i]; if (!v) return;
  const r = await dialog({
    title: 'Ρυθμίσεις πεδίου τιμών', width: '440px',
    body: `<div class="fc-note">Όνομα προέλευσης: <b>${esc(v.field)}</b></div><label>Προσαρμοσμένο όνομα:<input name="name" value="${esc(valueLabel(v))}"></label>
      <label>Σύνοψη πεδίου τιμών κατά:<select name="fn">${Object.entries(FNS).map(([k, l]) => `<option value="${k}"${(v.fn || 'sum') === k ? ' selected' : ''}>${l}</option>`).join('')}</select></label>
      <label>Εμφάνιση τιμών ως:<select name="show">${Object.entries(SHOW).map(([k, l]) => `<option value="${k}"${(v.show || 'normal') === k ? ' selected' : ''}>${l}</option>`).join('')}</select></label>
      <label>Μορφή αριθμών:<select name="fmt">${NUMFMTS.map(([k, l]) => `<option value="${esc(k)}"${(v.numFmt || '') === k ? ' selected' : ''}>${l}</option>`).join('')}${v.numFmt && !NUMFMTS.some(([k]) => k === v.numFmt) ? `<option value="${esc(v.numFmt)}" selected>${esc(v.numFmt)}</option>` : ''}</select></label>`,
    onOpen: (d) => { const nm = d.querySelector('[name=name]'); const fn = d.querySelector('[name=fn]'); let auto = !v.name; nm.addEventListener('input', () => { auto = false; }); fn.addEventListener('change', () => { if (auto) nm.value = valueLabel({ field: v.field, fn: fn.value }); }); },
  });
  if (!r) return;
  commit('Ρυθμίσεις πεδίου τιμών', pv.id, (p) => { const x = p.values[i]; x.fn = r.fn === 'sum' ? undefined : r.fn; x.show = r.show === 'normal' ? undefined : r.show; x.numFmt = r.fmt || undefined; const auto = valueLabel({ field: x.field, fn: r.fn }); x.name = r.name.trim() && r.name.trim() !== auto ? r.name.trim() : undefined; for (const k of Object.keys(x)) if (x[k] === undefined) delete x[k]; });
}
export async function fieldSettings(pv, f) {
  const src = readSource(S.wb, pv.source); const isDate = src?.dates.has(f); const num = src && (isDate || isNumeric(src, f)); const g = pv.groups?.[f];
  const r = await dialog({
    title: `Ρυθμίσεις πεδίου: ${esc(f)}`, width: '400px',
    body: `<label>Ταξινόμηση:<select name="sort"><option value="asc">Αύξουσα (Α→Ω)</option><option value="desc"${pv.sort?.[f] === 'desc' ? ' selected' : ''}>Φθίνουσα (Ω→Α)</option></select></label>
      ${num ? `<label>Ομαδοποίηση:<select name="grp"><option value="">Καμία</option>${isDate ? Object.entries(GROUPS).map(([k, l]) => `<option value="${k}"${g?.by === k ? ' selected' : ''}>${l}</option>`).join('') : `<option value="num"${g && !g.by ? ' selected' : ''}>Σε διαστήματα</option>`}</select></label>` : ''}
      ${num && !isDate ? `<div class="cf-row"><label>Από:<input name="start" type="number" step="any" value="${g?.start ?? ''}" style="width:90px"></label><label>Έως:<input name="end" type="number" step="any" value="${g?.end ?? ''}" style="width:90px"></label><label>Ανά:<input name="step" type="number" step="any" min="0" value="${g?.step ?? ''}" style="width:80px"></label></div>` : ''}`,
  });
  if (!r) return;
  commit('Ρυθμίσεις πεδίου', pv.id, (p) => {
    p.sort = { ...(p.sort || {}) }; if (r.sort === 'desc') p.sort[f] = 'desc'; else delete p.sort[f];
    if (num) { p.groups = { ...(p.groups || {}) }; if (!r.grp) delete p.groups[f]; else if (r.grp === 'num') p.groups[f] = autoRange(src, f, r); else p.groups[f] = { by: r.grp }; if (p.hidden) delete p.hidden[f]; }
  });
}
function autoRange(src, f, r) {
  const i = src.fields.indexOf(f); const nums = src.recs.map((x) => x[i]).filter((x) => typeof x === 'number'); const lo = Math.min(...nums); const hi = Math.max(...nums);
  const step = +r.step > 0 ? +r.step : Math.max(1, Math.round((hi - lo) / 10) || 1);
  return { start: r.start !== '' && r.start != null ? +r.start : Math.floor(lo), end: r.end !== '' && r.end != null ? +r.end : Math.ceil(hi), step };
}
/** Ομαδοποίηση από την καρτέλα: για το πεδίο του ενεργού κελιού. */
function activeField() { const pv = current(); if (!pv) return null; const x = cellInfo(pv, S.sel.r, S.sel.c); if (!x) return null; if (x.field) return x.field; if (x.rp?.length) return x.rp[x.rp.length - 1][0]; return null; }
function activeValue() { const pv = current(); if (!pv) return -1; const x = cellInfo(pv, S.sel.r, S.sel.c); return x?.q ?? (x?.k === 'valHdr' ? (pv.values || []).findIndex((v) => valueLabel(v) === x.v) : -1); }

/* ---------- φίλτρο στοιχείων (κουμπιά στις κεφαλίδες) ---------- */
let panel = null;
function closePanel() { if (panel) { panel.remove(); panel = null; document.removeEventListener('mousedown', outside, true); } }
function outside(e) { if (panel && !panel.contains(e.target) && !e.target.closest('dialog,.menu')) closePanel(); }
function itemPanel(pv, axis, field, at) {
  closePanel(); const src = readSource(S.wb, pv.source); if (!src) return;
  const fields = axis === 'row' ? pv.rows : axis === 'col' ? pv.cols : [field]; let f = field;
  panel = document.createElement('div'); panel.className = 'flt-panel'; document.body.appendChild(panel);
  const draw = () => {
    const items = fieldItems(src, f, pv); const flt = (pv.filters || []).find((x) => x.field === f);
    const checked = new Set(axis === 'filter' ? (flt?.values ? flt.values.map(itemKey) : items.map((x) => x.k)) : items.map((x) => x.k).filter((k) => !(pv.hidden?.[f] || []).map(itemKey).includes(k)));
    panel.innerHTML = `${fields.length > 1 ? `<label class="pv-sel">Επιλογή πεδίου: <select data-fsel>${fields.map((x) => `<option${x === f ? ' selected' : ''}>${esc(x)}</option>`).join('')}</select></label>` : ''}
      ${axis !== 'filter' ? `<button type="button" data-a="asc"><span>↑</span> Ταξινόμηση από το Α έως το Ω</button><button type="button" data-a="desc"><span>↓</span> Ταξινόμηση από το Ω έως το Α</button><div class="menu-sep"></div>` : ''}
      <button type="button" data-a="clear"${checked.size === items.length ? ' disabled' : ''}><span>✕</span> Απαλοιφή φίλτρου από «${esc(f)}»</button>
      <input type="search" placeholder="Αναζήτηση" data-q><div class="flt-list"></div><div class="dlg-f" style="padding:8px 0 0"><button class="pbtn" type="button" data-a="cancel">Άκυρο</button><button class="pbtn primary" type="button" data-a="ok">OK</button></div>`;
    const box = panel.querySelector('.flt-list'); let q = '';
    const list = () => { const shown = items.filter((x) => !q || String(itemLabel(x.v)).toLowerCase().includes(q)); const all = shown.every((x) => checked.has(x.k)); box.innerHTML = `<label><input type="checkbox" data-all${all ? ' checked' : ''}> (Επιλογή όλων)</label>` + shown.slice(0, 3000).map((x) => `<label><input type="checkbox" data-k="${esc(x.k)}"${checked.has(x.k) ? ' checked' : ''}> ${esc(itemLabel(x.v))}</label>`).join(''); };
    list();
    panel.querySelector('[data-q]').addEventListener('input', (e) => { q = e.target.value.toLowerCase(); list(); });
    box.addEventListener('change', (e) => { const t = e.target; if (t.dataset.all != null) { for (const x of items) if (!q || String(itemLabel(x.v)).toLowerCase().includes(q)) t.checked ? checked.add(x.k) : checked.delete(x.k); list(); } else if (t.dataset.k != null) t.checked ? checked.add(t.dataset.k) : checked.delete(t.dataset.k); });
    panel.querySelector('[data-fsel]')?.addEventListener('change', (e) => { f = e.target.value; draw(); });
    panel.querySelectorAll('[data-a]').forEach((b) => b.addEventListener('click', () => {
      const a = b.dataset.a; closePanel(); if (a === 'cancel') return;
      if (a === 'asc' || a === 'desc') return commit('Ταξινόμηση', pv.id, (p) => { p.sort = { ...(p.sort || {}) }; if (a === 'desc') p.sort[f] = 'desc'; else delete p.sort[f]; });
      const sel = a === 'clear' ? items : items.filter((x) => checked.has(x.k));
      if (!sel.length) { toast('Πρέπει να επιλεγεί τουλάχιστον ένα στοιχείο.'); return; }
      commit('Φίλτρο συγκεντρωτικού πίνακα', pv.id, (p) => setSelected(p, f, axis, sel.map((x) => x.v), items));
    }));
  };
  draw();
  const r = panel.getBoundingClientRect(); panel.style.left = Math.max(4, Math.min(innerWidth - r.width - 6, at.x - r.width)) + 'px'; panel.style.top = Math.min(innerHeight - r.height - 6, at.y + 2) + 'px';
  setTimeout(() => document.addEventListener('mousedown', outside, true));
}
/** Ορίζει ποια στοιχεία ενός πεδίου εμφανίζονται (για γραμμές/στήλες: hidden· για φίλτρα αναφοράς: values). */
export function setSelected(p, f, axis, values, items) {
  const keys = new Set(values.map(itemKey)); const all = items.every((x) => keys.has(x.k));
  if (axis === 'filter' || (p.filters || []).some((x) => x.field === f)) { p.filters = (p.filters || []).map((x) => (x.field === f ? { field: f, values: all ? null : values } : x)); return; }
  p.hidden = { ...(p.hidden || {}) }; const hid = items.filter((x) => !keys.has(x.k)).map((x) => x.v); if (hid.length) p.hidden[f] = hid; else delete p.hidden[f];
}
onPaneDraw(({ ctx, z, rectIn, addButton }) => {
  if (!S.wb) return;
  for (const pv of sheet().pivots || []) {
    if (!pv.out) continue; const res = resultOf(pv); if (res.error || res.empty) continue;
    res.cells.forEach((row, r) => row?.forEach((x, c) => {
      if (!x || !x.field || !(x.k === 'rowHdr' || x.k === 'colHdr' || x.k === 'filter')) return;
      const rc = rectIn(pv.at.r + r, pv.at.c + c, pv.at.r + r, pv.at.c + c); if (!rc || rc.w < 10) return;
      const s = Math.min(16 * z, rc.h - 2, rc.w - 2); const bx = rc.x + rc.w - s - 2; const by = rc.y + rc.h - s - 2;
      const fields = x.axis === 'row' ? pv.rows : x.axis === 'col' ? pv.cols : [x.field];
      const active = fields.some((f) => pv.hidden?.[f]?.length) || (x.axis === 'filter' && (pv.filters || []).some((ff) => ff.field === x.field && ff.values));
      ctx.fillStyle = '#f3f3f3'; ctx.fillRect(bx, by, s, s); ctx.strokeStyle = '#a0a0a0'; ctx.lineWidth = 1; ctx.strokeRect(Math.round(bx) + 0.5, Math.round(by) + 0.5, Math.round(s) - 1, Math.round(s) - 1);
      ctx.fillStyle = '#444'; ctx.beginPath();
      if (active) { ctx.moveTo(bx + s * 0.2, by + s * 0.25); ctx.lineTo(bx + s * 0.8, by + s * 0.25); ctx.lineTo(bx + s * 0.56, by + s * 0.52); ctx.lineTo(bx + s * 0.56, by + s * 0.8); ctx.lineTo(bx + s * 0.44, by + s * 0.72); ctx.lineTo(bx + s * 0.44, by + s * 0.52); ctx.closePath(); }
      else { ctx.moveTo(bx + s * 0.28, by + s * 0.4); ctx.lineTo(bx + s * 0.72, by + s * 0.4); ctx.lineTo(bx + s * 0.5, by + s * 0.65); ctx.closePath(); }
      ctx.fill();
      addButton({ x: bx, y: by, w: s, h: s, select: { r: pv.at.r + r, c: pv.at.c + c }, onClick: () => { const gr = $('#gridScroll').getBoundingClientRect(); itemPanel(pv, x.axis, x.field, { x: gr.left + bx + s, y: gr.top + by + s }); } });
    }));
  }
});

/* ---------- λεπτομέρειες (διπλό κλικ σε τιμή) ---------- */
export function drillDown(r, c) {
  const pv = pivotAt(S.wb, S.si, r, c); if (!pv) return false; const x = cellInfo(pv, r, c);
  if (!x || !/val$|Val$|^grandCol$/.test(x.k) || x.v == null) { if (x && (x.k === 'rowLbl' || x.k === 'groupLbl')) return true; toast('Δεν μπορείτε να αλλάξετε αυτό το τμήμα ενός συγκεντρωτικού πίνακα.'); return true; }
  const src = readSource(S.wb, pv.source); if (!src) return true;
  const want = [...(x.rp || []), ...(x.cp || [])];
  const probe = { ...pv, rows: want.map((w) => w[0]), cols: [], values: [{ field: src.fields[0], fn: 'count' }], opts: { layout: 'tabular', subtotals: false } };
  // ίδια λογική φίλτρων με τον υπολογισμό: κάθε εγγραφή ελέγχεται με ένα «μονό» συγκεντρωτικό
  const recs = src.recs.filter((rec) => { const one = { fields: src.fields, recs: [rec], dates: src.dates }; return want.every(([f, v]) => fieldItems(one, f, pv)[0]?.k === itemKey(v)) && passes(pv, src, rec); });
  void probe;
  const name = S.wb.nextSheetName();
  S.doc.structural('Εμφάνιση λεπτομερειών', () => {
    S.wb.addSheet(name, S.si); const si = S.wb.sheetIndex(name);
    src.fields.forEach((f, j) => S.wb.setCell(si, 0, j, { v: f, s: 0 }));
    recs.forEach((rec, i) => rec.forEach((v, j) => { if (v != null && v !== '') S.wb.setCell(si, i + 1, j, { v: isErr(v) ? v : v, s: src.g ? S.wb.sheets[src.g.si].cells.get((src.g.r1 + 1) * MAX_COLS + src.g.c1 + j)?.s || 0 : 0 }); }));
    S.wb.tables.push({ name: uniqueTableName(), sheet: si, r1: 0, c1: 0, r2: Math.max(1, recs.length), c2: src.fields.length - 1, header: true, columns: src.fields.map((n) => ({ name: n })), style: 'TableStyleMedium2', rowStripes: true, filter: true });
  });
  S.si = -1; commands.activateSheet(S.wb.sheetIndex(name)); done();
  return true;
}
function passes(pv, src, rec) {
  const one = { fields: src.fields, recs: [rec], dates: src.dates };
  for (const [f, list] of Object.entries(pv.hidden || {})) { const it = fieldItems(one, f, pv)[0]; if (it && list.map(itemKey).includes(it.k)) return false; }
  for (const flt of pv.filters || []) if (flt.values) { const it = fieldItems(one, flt.field, pv)[0]; if (it && !flt.values.map(itemKey).includes(it.k)) return false; }
  return true;
}
function uniqueTableName() { let i = 1; while (S.wb.tables.some((t) => t.name.toLowerCase() === `πίνακας${i}`)) i++; return `Πίνακας${i}`; }

/* ---------- καρτέλες ---------- */
function showCtx(on2) {
  const tabs = ['pivotAnalyze', 'pivotDesign'].map((t) => $(`[data-tab="${t}"]`)).filter(Boolean);
  for (const t of tabs) t.hidden = !on2;
  if (!on2 && tabs.some((t) => t.classList.contains('active'))) { $$('.tab').forEach((x) => x.classList.toggle('active', x.dataset.tab === 'home')); $$('.panel').forEach((p) => { p.hidden = p.dataset.panel !== 'home'; }); }
}
export function refresh() {
  if (!S.wb) return; const pv = current(); showCtx(!!pv); drawPane(false);
  if (!pv) return;
  const nm = $('#pvName'); if (nm && document.activeElement !== nm) nm.value = pv.name;
  const o = pv.opts || {}; const set = (id, v) => { const el = $(id); if (el) el.checked = !!v; };
  set('#pvRowHdr', o.rowHeaders !== false); set('#pvColHdr', o.colHeaders !== false); set('#pvBand', o.bandRows);
  $('#pvFieldList')?.classList.toggle('on', paneOpen);
}
on('selection', refresh); on('sheetChanged', () => { closePanel(); refresh(); }); on('changed', () => setTimeout(refresh));
const optCommit = (label, fn) => { const pv = current(); if (pv) commit(label, pv.id, (p) => { p.opts = { ...(p.opts || {}) }; fn(p.opts, p); }); };
export function initPivotTab() {
  const nm = $('#pvName'); if (!nm) return;
  const rename = () => { const pv = current(); const v = nm.value.trim(); if (!pv || !v || v === pv.name) return refresh(); if (S.wb.sheets.some((sh) => (sh.pivots || []).some((p) => p !== pv && p.name.toLowerCase() === v.toLowerCase()))) { toast('Υπάρχει ήδη συγκεντρωτικός πίνακας με αυτό το όνομα.'); return refresh(); } commit('Όνομα συγκεντρωτικού πίνακα', pv.id, (p) => { p.name = v; }); };
  nm.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); rename(); $('#cellInput').focus(); } if (e.key === 'Escape') { refresh(); $('#cellInput').focus(); } });
  nm.addEventListener('change', rename);
  const opt = (id, fn) => $(id)?.addEventListener('change', (e) => { fn(e.target.checked); $('#cellInput').focus(); });
  opt('#pvRowHdr', (v) => optCommit('Κεφαλίδες γραμμών', (o) => { o.rowHeaders = v; }));
  opt('#pvColHdr', (v) => optCommit('Κεφαλίδες στηλών', (o) => { o.colHeaders = v; }));
  opt('#pvBand', (v) => optCommit('Γραμμές με εναλλαγή', (o) => { o.bandRows = v || undefined; }));
}
registerMenu('pvSubtotals', () => { const o = current()?.opts || {}; return [{ label: 'Να μην εμφανίζονται μερικά σύνολα', icon: o.subtotals === false ? 'check' : undefined, fn: () => optCommit('Μερικά σύνολα', (x) => { x.subtotals = false; }) }, { label: 'Εμφάνιση όλων των μερικών συνόλων', icon: o.subtotals !== false ? 'check' : undefined, fn: () => optCommit('Μερικά σύνολα', (x) => { delete x.subtotals; }) }]; });
registerMenu('pvGrand', () => { const o = current()?.opts || {}; const R = o.grandRows !== false; const C = o.grandCols !== false; const it = (l, r, c) => ({ label: l, icon: R === r && C === c ? 'check' : undefined, fn: () => optCommit('Γενικά σύνολα', (x) => { x.grandRows = r; x.grandCols = c; }) }); return [it('Απενεργοποίηση για γραμμές και στήλες', false, false), it('Ενεργοποίηση για γραμμές και στήλες', true, true), it('Ενεργοποίηση μόνο για γραμμές', true, false), it('Ενεργοποίηση μόνο για στήλες', false, true)]; });
registerMenu('pvLayout', () => { const o = current()?.opts || {}; return [{ label: 'Εμφάνιση σε συμπαγή μορφή', icon: o.layout !== 'tabular' ? 'check' : undefined, fn: () => optCommit('Διάταξη αναφοράς', (x) => { delete x.layout; }) }, { label: 'Εμφάνιση σε μορφή πίνακα', icon: o.layout === 'tabular' ? 'check' : undefined, fn: () => optCommit('Διάταξη αναφοράς', (x) => { x.layout = 'tabular'; }) }]; });
registerMenu('pvStyles', () => [{ grid: Object.entries(PIVOT_STYLES).map(([k, st]) => ({ title: st.name, html: `<span class="pv-sw" style="--h:${st.hdr || 'transparent'};--l:${st.line}"><i></i><i></i><i></i><i></i></span>`, fn: () => optCommit('Στυλ συγκεντρωτικού πίνακα', (x) => { x.style = k; }) })), cols: 4 }]);
registerMenu('pvRefreshMenu', () => [{ label: 'Ανανέωση', icon: 'refresh-cw', kbd: 'Alt+F5', fn: () => refreshPivot() }, { label: 'Ανανέωση όλων', icon: 'refresh-ccw', kbd: 'Ctrl+Alt+F5', fn: refreshAll }]);

async function changeSource() {
  const pv = current(); if (!pv) return;
  const r = await dialog({ title: 'Αλλαγή προέλευσης δεδομένων', width: '440px', body: `<label>Πίνακας/Περιοχή:<input name="src" value="${esc(pv.source)}" spellcheck="false"></label>` }); if (!r) return;
  const source = r.src.trim().startsWith('=') ? r.src.trim() : '=' + r.src.trim(); const src = readSource(S.wb, source); if (!src) { toast('Η αναφορά προέλευσης δεδομένων δεν είναι έγκυρη.'); return; }
  commit('Αλλαγή προέλευσης δεδομένων', pv.id, (p) => { p.source = source; p.rows = p.rows.filter((f) => src.fields.includes(f)); p.cols = p.cols.filter((f) => src.fields.includes(f)); p.filters = (p.filters || []).filter((f) => src.fields.includes(f.field)); p.values = (p.values || []).filter((v) => src.fields.includes(v.field)); });
}
async function movePivot() {
  const pv = current(); if (!pv) return;
  const r = await dialog({ title: 'Μετακίνηση συγκεντρωτικού πίνακα', body: `<label>Θέση (στο ίδιο φύλλο):<input name="loc" value="$${colName(pv.at.c)}$${pv.at.r + 1}" spellcheck="false"></label>` }); if (!r) return;
  const loc = parseLoc(r.loc); if (!loc || loc.si !== S.si) { toast('Η αναφορά προορισμού δεν είναι έγκυρη (πρέπει να είναι στο ίδιο φύλλο).'); return; }
  const id = pv.id; const sh = sheet(); const old = pv.out;
  // καθαρίζεται η παλιά θέση και γράφεται η νέα
  const next = clone(pv); next.at = { r: loc.r, c: loc.c }; next.out = null; const res = computePivot(S.wb, next);
  const tmp = clone(next); const range = outRange(tmp, res); let n = 0; for (let rr = range.r1; rr <= range.r2; rr++) for (let cc = range.c1; cc <= range.c2; cc++) { if (old && rr >= old.r1 && rr <= old.r2 && cc >= old.c1 && cc <= old.c2) continue; const v = S.wb.getValue(S.si, rr, cc); if (v != null && v !== '') n++; }
  if (n && !(await confirmOverwrite(n))) return;
  S.doc.part('Μετακίνηση συγκεντρωτικού πίνακα', S.si, 'pivots', () => { if (old) for (let rr = old.r1; rr <= old.r2; rr++) for (let cc = old.c1; cc <= old.c2; cc++) S.doc.put(S.si, rr, cc, null); writePivot(S.doc, S.wb, S.si, next, res); sh.pivots = sh.pivots.map((p) => (p.id === id ? next : p)); }, snapSel());
  selectCell(next.at.r, next.at.c); done();
}
export function deletePivots(list, si = S.si) {
  const sh = S.wb.sheets[si]; const ids = new Set(list.map((p) => p.id));
  S.doc.part('Διαγραφή συγκεντρωτικού πίνακα', si, 'pivots', () => { for (const p of list) if (p.out) for (let r = p.out.r1; r <= p.out.r2; r++) for (let c = p.out.c1; c <= p.out.c2; c++) S.doc.put(si, r, c, null); sh.pivots = sh.pivots.filter((p) => !ids.has(p.id)); S.doc.capturePart(si, 'slicers'); sh.slicers = (sh.slicers || []).filter((x) => !(x.pivot && ids.has(x.pivot))); }, snapSel());
  done();
}
/* ---------- υπολογιζόμενα πεδία ---------- */
async function calcFieldDialog() {
  const pv = current(); if (!pv) return toast('Επιλέξτε ένα κελί μέσα σε συγκεντρωτικό πίνακα.');
  const src = readSource(S.wb, pv.source); if (!src) return toast('Η προέλευση δεν είναι έγκυρη.');
  const list = () => pv.calcFields || []; let action = null;
  const q = (f) => (/^[\p{L}_][\p{L}\p{N}_]*$/u.test(f) ? f : `'${f}'`);
  const r = await dialog({ title: 'Εισαγωγή υπολογιζόμενου πεδίου', width: '460px', ok: 'Προσθήκη / Ενημέρωση', cancel: 'Κλείσιμο',
    body: `<label class="fld">Όνομα:<select name="pick" class="cf-pick"><option value="">(νέο πεδίο)</option>${list().map((c) => `<option value="${esc(c.name)}">${esc(c.name)}</option>`).join('')}</select><input name="name" value="Πεδίο${list().length + 1}"></label><label class="fld">Τύπος:<input name="formula" value="= 0" spellcheck="false"></label>
      <div class="fc-lbl">Πεδία (διπλό κλικ για εισαγωγή στον τύπο):</div><select class="cf-fields" size="7" style="width:100%">${src.fields.map((f) => `<option value="${esc(f)}">${esc(f)}</option>`).join('')}</select>
      <div class="fc-note">Ο τύπος υπολογίζεται πάνω στα αθροίσματα των πεδίων (π.χ. <code>= 'Πωλήσεις' - 'Κόστος'</code> ή <code>= Ποσό * 0,24</code>).</div><button type="button" class="pbtn" data-a="del" style="align-self:flex-start">Διαγραφή</button>`,
    onOpen: (d) => {
      const nm = d.querySelector('[name=name]'); const fm = d.querySelector('[name=formula]'); const pick = d.querySelector('[name=pick]');
      pick.addEventListener('change', () => { const c = list().find((x) => x.name === pick.value); nm.value = c ? c.name : `Πεδίο${list().length + 1}`; fm.value = c ? c.formula : '= 0'; });
      d.querySelector('.cf-fields').addEventListener('dblclick', (e) => { const v = e.target.value; if (!v) return; const p0 = fm.selectionStart ?? fm.value.length; const ins = (fm.value.trim() === '= 0' || fm.value.trim() === '=0' ? '' : ' ') + q(v) + ' '; if (fm.value.trim() === '= 0' || fm.value.trim() === '=0') fm.value = '= ' + q(v) + ' '; else fm.value = fm.value.slice(0, p0) + ins + fm.value.slice(p0); fm.focus(); });
      d.querySelector('[data-a=del]').addEventListener('click', () => { action = 'del'; d.querySelector('form').requestSubmit(); });
    } });
  if (!r) return; const name = r.name.trim();
  if (action === 'del') { const nmx = r.pick || name; commit('Διαγραφή υπολογιζόμενου πεδίου', pv.id, (p) => { p.calcFields = (p.calcFields || []).filter((c) => c.name !== nmx); if (!p.calcFields.length) delete p.calcFields; p.values = (p.values || []).filter((v) => v.field !== nmx); }); return; }
  if (!name) return toast('Δώστε όνομα στο πεδίο.'); if (src.fields.some((f) => f.toLowerCase() === name.toLowerCase())) return toast('Υπάρχει ήδη πεδίο με αυτό το όνομα στην προέλευση.');
  const formula = r.formula.trim().startsWith('=') ? r.formula.trim() : '=' + r.formula.trim();
  commit('Υπολογιζόμενο πεδίο', pv.id, (p) => { const L = (p.calcFields || []).filter((c) => c.name !== (r.pick || name)); L.push({ name, formula }); p.calcFields = L; if (r.pick && r.pick !== name) p.values = (p.values || []).map((v) => (v.field === r.pick ? { ...v, field: name } : v)); if (!(p.values || []).some((v) => v.field === name)) p.values = [...(p.values || []), { field: name, fn: 'sum' }]; });
}

Object.assign(commands, {
  pivotCalcField: calcFieldDialog,
  insertPivot: insertPivotDialog, pivotRefresh: () => refreshPivot(), pivotRefreshAll: refreshAll, pivotSource: changeSource, pivotMove: movePivot,
  pivotFieldList: () => { paneOpen = !paneOpen; refresh(); },
  pivotFieldSettings: () => { const pv = current(); if (!pv) return; const q = activeValue(); if (q >= 0) return valueSettings(pv, q); const f = activeField(); if (f) return fieldSettings(pv, f); toast('Επιλέξτε ένα κελί του πεδίου στον συγκεντρωτικό πίνακα.'); },
  pivotGroup: () => { const pv = current(); const f = activeField(); if (!pv || !f) return toast('Επιλέξτε ένα στοιχείο του πεδίου που θέλετε να ομαδοποιήσετε.'); fieldSettings(pv, f); },
  pivotUngroup: () => { const pv = current(); const f = activeField(); if (!pv || !f || !pv.groups?.[f]) return toast('Το επιλεγμένο πεδίο δεν είναι ομαδοποιημένο.'); commit('Κατάργηση ομαδοποίησης', pv.id, (p) => { delete p.groups[f]; if (p.hidden) delete p.hidden[f]; }); },
  pivotClear: () => { const pv = current(); if (pv) commit('Απαλοιφή συγκεντρωτικού πίνακα', pv.id, (p) => { p.rows = []; p.cols = []; p.values = []; p.filters = []; p.hidden = {}; p.groups = {}; p.sort = {}; }); },
  pivotSelect: () => { const pv = current(); if (pv?.out) selectRange(pv.out.r1, pv.out.c1, pv.out.r2, pv.out.c2); },
  pivotDelete: () => { const pv = current(); if (pv) deletePivots([pv]); },
  pivotDrill: (r, c) => drillDown(r, c), deletePivots: (list) => deletePivots(list),
});
void parseRange;
