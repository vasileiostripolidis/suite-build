// Αναλυτές (slicers): πλαίσια με κουμπιά που φιλτράρουν συγκεντρωτικό πίνακα ή πίνακα (Excel table).
// Μοντέλο (sh.slicers): { id, caption, kind:'pivot'|'table', pivot: id συγκεντρωτικού | table: όνομα πίνακα, field, anchor:{r,c,dx,dy}, w, h, cols, multi }
import { denied } from './guard.js';
import { S, $, sheet, toast, on, commands } from './state.js';
import { render, onAfterDraw, cellRect, hit, view } from './grid.js';
import { dialog } from './dialogs.js';
import { showMenu } from './menus.js';
import { readSource, fieldItems, itemKey, itemLabel, pivotAt } from '../core/pivot.js';
import { commit, setSelected } from './pivots.js';
import { setColumnFilter, columnTexts } from './data.js';
import { MAX_ROWS, MAX_COLS } from '../engine/address.js';
import { fromSerial, dateSerial } from '../engine/values.js';
import { MONTH_NAMES } from '../core/pivot.js';

const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
const snapSel = () => ({ ...S.sel, ranges: S.sel.ranges.map((x) => ({ ...x })) });
let idSeq = Date.now() % 100000; const newId = () => 'sl' + (++idSeq).toString(36);
let layer = null; let selId = null; const els = new Map(); let ver = 0;
on('changed', () => { ver++; }); on('sheetChanged', () => { selId = null; });
const slicers = () => sheet()?.slicers || [];

/* ---------- σύνδεση με την προέλευση ---------- */
function findPivot(id) { for (let si = 0; si < S.wb.sheets.length; si++) { const p = (S.wb.sheets[si].pivots || []).find((x) => x.id === id); if (p) return { pv: p, si }; } return null; }
const findTable = (name) => S.wb.tables.find((t) => t.name === name);
/** Στοιχεία και επιλογή: { items:[{k, label}], sel:Set(k), ok } */
function state(x) {
  if (x.kind === 'timeline') return tlState(x);
  if (x.kind === 'table') {
    const t = findTable(x.table); if (!t) return { items: [], sel: new Set(), ok: false };
    const c = tableCol(t, x.field); if (c < 0) return { items: [], sel: new Set(), ok: false };
    const list = columnTexts(t, c); const cur = t.filterCols?.[c]?.values;
    return { items: list.map((s) => ({ k: s, label: s === '' ? '(κενό)' : s })), sel: new Set(cur || list), ok: true, filtered: !!t.filterCols?.[c] };
  }
  const f = findPivot(x.pivot); if (!f) return { items: [], sel: new Set(), ok: false };
  const src = readSource(S.wb, f.pv.source); if (!src) return { items: [], sel: new Set(), ok: false };
  const items = fieldItems(src, x.field, f.pv); const flt = (f.pv.filters || []).find((y) => y.field === x.field);
  const hidden = new Set((f.pv.hidden?.[x.field] || []).map(itemKey)); const allow = flt?.values ? new Set(flt.values.map(itemKey)) : null;
  const sel = new Set(items.filter((it) => !hidden.has(it.k) && (!allow || allow.has(it.k))).map((it) => it.k));
  return { items: items.map((it) => ({ k: it.k, label: String(itemLabel(it.v)), v: it.v })), sel, ok: true, filtered: sel.size < items.length };
}
function tableCol(t, field) { for (let c = t.c1; c <= t.c2; c++) { const v = S.wb.getValue(t.sheet, t.r1, c); if (String(v ?? '') === field) return c; } return -1; }
/** Εφαρμογή επιλογής (σύνολο κλειδιών). */
function applySel(x, keys) {
  const st = state(x); if (!st.ok) return;
  if (!keys.size) { toast('Πρέπει να μείνει επιλεγμένο τουλάχιστον ένα στοιχείο.'); return; }
  if (x.kind === 'table') {
    const t = findTable(x.table); if (t.sheet !== S.si) { toast('Ο πίνακας βρίσκεται σε άλλο φύλλο.'); return; } const c = tableCol(t, x.field);
    const all = st.items.every((it) => keys.has(it.k)); setColumnFilter({ table: t }, c, all ? null : { values: [...keys] }); return;
  }
  const f = findPivot(x.pivot); const src = readSource(S.wb, f.pv.source); const items = fieldItems(src, x.field, f.pv);
  const axis = (f.pv.filters || []).some((y) => y.field === x.field) ? 'filter' : 'row';
  commit('Αναλυτής', f.pv.id, (p) => setSelected(p, x.field, axis, items.filter((it) => keys.has(it.k)).map((it) => it.v), items), { si: f.si });
}

/* ---------- χρονολόγια (φίλτρο ημερομηνιών συγκεντρωτικού πίνακα) ---------- */
export const TL_LEVELS = { years: 'ΕΤΗ', quarters: 'ΤΡΙΜΗΝΑ', months: 'ΜΗΝΕΣ', days: 'ΗΜΕΡΕΣ' };
const MONTHS_FULL = ['Ιανουάριος', 'Φεβρουάριος', 'Μάρτιος', 'Απρίλιος', 'Μάιος', 'Ιούνιος', 'Ιούλιος', 'Αύγουστος', 'Σεπτέμβριος', 'Οκτώβριος', 'Νοέμβριος', 'Δεκέμβριος'];
/** Περίοδοι από την ελάχιστη ως τη μέγιστη ημερομηνία: [{ from, to, label, group }] */
export function tlPeriods(min, max, level) {
  const out = []; if (!Number.isFinite(min) || !Number.isFinite(max)) return out; const a = fromSerial(min); const b = fromSerial(max);
  if (level === 'years') for (let y = a.y; y <= b.y; y++) out.push({ from: dateSerial(y, 1, 1), to: dateSerial(y, 12, 31), label: String(y), group: '' });
  else if (level === 'quarters') for (let y = a.y; y <= b.y; y++) for (let q = 1; q <= 4; q++) { const f = dateSerial(y, q * 3 - 2, 1); const t = dateSerial(y, q * 3 + 1, 1) - 1; if (t < dateSerial(a.y, Math.floor((a.m - 1) / 3) * 3 + 1, 1) || f > max) continue; out.push({ from: f, to: t, label: `Τ${q}`, group: String(y) }); }
  else if (level === 'months') for (let y = a.y; y <= b.y; y++) for (let m = 1; m <= 12; m++) { const f = dateSerial(y, m, 1); const t = dateSerial(y, m + 1, 1) - 1; if (t < dateSerial(a.y, a.m, 1) || f > max) continue; out.push({ from: f, to: t, label: MONTH_NAMES[m - 1].toUpperCase(), group: String(y) }); }
  else { if (max - min > 3660) max = min + 3660; for (let d = Math.floor(min); d <= max; d++) { const x = fromSerial(d); out.push({ from: d, to: d, label: String(x.d), group: `${MONTHS_FULL[x.m - 1]} ${x.y}` }); } }
  return out;
}
function tlState(x) {
  const f = findPivot(x.pivot); if (!f) return { ok: false, periods: [] };
  const src = readSource(S.wb, f.pv.source); const i = src ? src.fields.indexOf(x.field) : -1; if (i < 0) return { ok: false, periods: [] };
  let lo = Infinity; let hi = -Infinity; for (const r of src.recs) { const v = r[i]; if (typeof v === 'number') { if (v < lo) lo = v; if (v > hi) hi = v; } }
  const periods = tlPeriods(Math.floor(lo), Math.floor(hi), x.level || 'months'); const d = f.pv.dateFilters?.[x.field];
  return { ok: true, periods, from: d?.from, to: d?.to, filtered: !!d, sel: new Set(), items: [] };
}
const fmtDate = (n) => { const d = fromSerial(n); return `${d.d}/${d.m}/${d.y}`; };
function tlRangeText(st) {
  if (!st.filtered) return 'Όλες οι περίοδοι';
  return st.from === st.to ? fmtDate(st.from) : `${fmtDate(st.from)} – ${fmtDate(st.to)}`;
}
function applyTimeline(x, from, to) {
  const f = findPivot(x.pivot); if (!f) return;
  commit('Χρονολόγιο', f.pv.id, (p) => { const df = { ...(p.dateFilters || {}) }; if (from == null) delete df[x.field]; else df[x.field] = { from: Math.min(from, to), to: Math.max(from, to) }; p.dateFilters = Object.keys(df).length ? df : undefined; }, { si: f.si });
}
function fillTimeline(el, x, st) {
  el.querySelector('.sl-cap').textContent = x.caption || x.field; el.querySelector('[data-a=clear]').disabled = !st.filtered;
  el.querySelector('.tl-range').textContent = tlRangeText(st); el.querySelector('.tl-level').value = x.level || 'months';
  const box = el.querySelector('.sl-items'); if (!st.ok) { box.innerHTML = '<div class="fc-note">Η σύνδεση με την προέλευση χάθηκε.</div>'; return; }
  const groups = []; for (const p of st.periods) { const g = groups[groups.length - 1]; if (g && g.name === p.group) g.items.push(p); else groups.push({ name: p.group, items: [p] }); }
  const on = (p) => st.filtered && p.to >= st.from && p.from <= st.to;
  box.innerHTML = `<div class="tl-strip">${groups.map((g) => `<div class="tl-grp"><div class="tl-gname">${esc(g.name)}</div><div class="tl-cells">${g.items.map((p) => `<div class="tl-cell${on(p) ? ' on' : ''}" data-from="${p.from}" data-to="${p.to}" title="${esc(fmtDate(p.from) + (p.to !== p.from ? ' – ' + fmtDate(p.to) : ''))}"><span>${esc(p.label)}</span><i></i></div>`).join('')}</div></div>`).join('')}</div>`;
  const cur = box.querySelector('.tl-cell.on'); if (cur && !el.dataset.scrolled) { el.dataset.scrolled = '1'; box.scrollLeft = Math.max(0, cur.offsetLeft - 20); }
}

/* ---------- στρώση ---------- */
function ensureLayer() { if (!layer) { layer = document.createElement('div'); layer.className = 'chart-layer slicer-layer'; $('#gridWrap').appendChild(layer); } return layer; }
onAfterDraw(() => { if (S.wb) layout(); });
function layout() {
  const L = ensureLayer(); const V = view(); const z = S.zoom;
  L.style.left = V.hw + 'px'; L.style.top = V.hh + 'px'; L.style.width = Math.max(0, V.W - V.hw) + 'px'; L.style.height = Math.max(0, V.H - V.hh) + 'px';
  const keep = new Set();
  for (const x of slicers()) {
    keep.add(x.id); let e = els.get(x.id); if (!e) { e = make(x.id); els.set(x.id, e); }
    if (e.el.parentElement !== L) L.appendChild(e.el);
    if (e.drag) continue;
    const rc = cellRect(Math.min(x.anchor.r, MAX_ROWS - 1), Math.min(x.anchor.c, MAX_COLS - 1));
    Object.assign(e.el.style, { left: rc.x + (x.anchor.dx || 0) * z - V.hw + 'px', top: rc.y + (x.anchor.dy || 0) * z - V.hh + 'px', width: Math.max(90, x.w * z) + 'px', height: Math.max(60, x.h * z) + 'px', fontSize: 12 * z + 'px' }); e.el.classList.toggle('timeline', x.kind === 'timeline');
    e.el.classList.toggle('sel', selId === x.id);
    const st = state(x); const key = `${ver}|${JSON.stringify(x)}|${[...(st.sel || [])].join('\u0001')}|${(st.items || []).length}|${st.from}|${st.to}|${(st.periods || []).length}`;
    if (e.key !== key) { e.key = key; if (x.kind === 'timeline') fillTimeline(e.el, x, st); else fill(e.el, x, st); }
  }
  for (const [id, e] of els) if (!keep.has(id)) { e.el.remove(); els.delete(id); }
}
function fill(el, x, st) {
  el.querySelector('.sl-cap').textContent = x.caption || x.field;
  el.querySelector('[data-a=multi]').classList.toggle('on', !!x.multi);
  el.querySelector('[data-a=clear]').disabled = !st.filtered;
  const box = el.querySelector('.sl-items'); box.style.gridTemplateColumns = `repeat(${Math.max(1, x.cols || 1)}, 1fr)`;
  box.innerHTML = st.ok ? st.items.map((it) => `<button type="button" class="sl-it${st.sel.has(it.k) ? ' on' : ''}" data-k="${esc(it.k)}" title="${esc(it.label)}">${esc(it.label)}</button>`).join('') : '<div class="fc-note">Η σύνδεση με την προέλευση χάθηκε.</div>';
}
function make(id) {
  const el = document.createElement('div'); el.className = 'chart-box slicer'; el.dataset.id = id;
  const isTl = slicers().find((s) => s.id === id)?.kind === 'timeline';
  el.innerHTML = isTl ? `<div class="sl-h"><span class="sl-cap"></span><button type="button" data-a="clear" title="Απαλοιφή φίλτρου (Alt+C)">✕</button></div><div class="tl-bar"><span class="tl-range"></span><select class="tl-level">${Object.entries(TL_LEVELS).map(([k, l]) => `<option value="${k}">${l}</option>`).join('')}</select></div><div class="sl-items tl-items"></div>` + ['nw', 'ne', 'se', 'sw', 'e', 'w'].map((k) => `<span class="ch-h ch-${k}" data-h="${k}"></span>`).join('') : `<div class="sl-h"><span class="sl-cap"></span><button type="button" data-a="multi" title="Πολλαπλή επιλογή (Alt+S)">☰</button><button type="button" data-a="clear" title="Απαλοιφή φίλτρου (Alt+C)">✕</button></div><div class="sl-items"></div>` + ['nw', 'ne', 'se', 'sw', 'e', 'w', 'n', 's'].map((k) => `<span class="ch-h ch-${k}" data-h="${k}"></span>`).join('');
  const e = { el, key: null };
  el.addEventListener('mousedown', (ev) => {
    const x = slicers().find((s) => s.id === id); if (!x) return;
    if (x.kind === 'timeline') {
      if (ev.target.closest('select')) { ev.stopPropagation(); return; }
      const cell = ev.target.closest('.tl-cell'); if (cell && ev.button === 0) { ev.preventDefault(); ev.stopPropagation(); select(id); tlDrag(ev, x, el, cell); return; }
      if (ev.target.closest('.tl-items')) { ev.stopPropagation(); return; } // κύλιση της λωρίδας
    }
    const b = ev.target.closest('button'); if (b) { ev.preventDefault(); ev.stopPropagation(); select(id); return; }
    startDrag(ev, id, ev.target.dataset.h || 'move');
  });
  el.addEventListener('click', (ev) => {
    const x = slicers().find((s) => s.id === id); if (!x) return; const b = ev.target.closest('button'); if (!b) return;
    const st = state(x);
    if (x.kind === 'timeline') { if (b.dataset.a === 'clear') applyTimeline(x, null); return; }
    if (b.dataset.a === 'multi') return update('Πολλαπλή επιλογή', (y) => { y.multi = !y.multi || undefined; });
    if (b.dataset.a === 'clear') return applySel(x, new Set(st.items.map((it) => it.k)));
    if (b.dataset.k != null) {
      const k = b.dataset.k; let keys;
      if (x.multi || ev.ctrlKey || ev.metaKey) { keys = new Set(st.sel); if (!st.filtered && x.multi) keys = new Set([k]); else if (keys.has(k)) keys.delete(k); else keys.add(k); }
      else keys = st.filtered && st.sel.size === 1 && st.sel.has(k) ? new Set(st.items.map((it) => it.k)) : new Set([k]);
      applySel(x, keys);
    }
  });
  el.addEventListener('change', (ev) => { if (!ev.target.classList.contains('tl-level')) return; const v = ev.target.value; const prev = selId; selId = id; update('Επίπεδο χρονολογίου', (y) => { y.level = v; }); selId = prev; delete el.dataset.scrolled; });
  el.addEventListener('contextmenu', (ev) => { ev.preventDefault(); select(id); showMenu(ev.clientX, ev.clientY, [{ label: 'Ρυθμίσεις αναλυτή…', icon: 'settings', fn: settings }, { label: 'Απαλοιφή φίλτρου', icon: 'filter-x', fn: () => { const x = slicers().find((s) => s.id === id); const st = state(x); applySel(x, new Set(st.items.map((it) => it.k))); } }, '-', { label: 'Διαγραφή', icon: 'trash-2', fn: remove }]); });
  return e;
}
function select(id) { if (selId === id) return; selId = id; layout(); }
function tlDrag(ev, x, el, cell0) {
  const st = tlState(x); let a = +cell0.dataset.from; let b = +cell0.dataset.to;
  if (ev.shiftKey && st.filtered) { a = Math.min(st.from, a); b = Math.max(st.to, b); }
  const a0 = a; const b0 = b; const mark = () => el.querySelectorAll('.tl-cell').forEach((c) => c.classList.toggle('on', +c.dataset.to >= a && +c.dataset.from <= b));
  mark();
  const mv = (m) => { const c = document.elementFromPoint(m.clientX, m.clientY)?.closest('.tl-cell'); if (!c || !el.contains(c)) return; const f = +c.dataset.from; const t = +c.dataset.to; a = Math.min(a0, f); b = Math.max(b0, t); mark(); el.querySelector('.tl-range').textContent = tlRangeText({ filtered: true, from: a, to: b }); };
  const up = () => { removeEventListener('mousemove', mv); removeEventListener('mouseup', up); applyTimeline(x, a, b); };
  addEventListener('mousemove', mv); addEventListener('mouseup', up);
}
export async function insertTimeline() {
  if (denied('objects')) return;
  const pv = pivotAt(S.wb, S.si, S.sel.r, S.sel.c); if (!pv) { toast('Επιλέξτε ένα κελί μέσα σε συγκεντρωτικό πίνακα για να εισαγάγετε χρονολόγιο.'); return; }
  const src = readSource(S.wb, pv.source); const dates = src ? src.fields.filter((f) => src.dates.has(f)) : [];
  if (!dates.length) { toast('Ο συγκεντρωτικός πίνακας δεν έχει πεδία με ημερομηνίες (μορφή ημερομηνίας στην προέλευση).', 4000); return; }
  const r = await dialog({ title: 'Εισαγωγή χρονολογίων', width: '320px', body: `<div class="fc-note">Πεδία ημερομηνίας:</div><div class="sl-pick">${dates.map((f, i) => `<label class="rad"><input type="checkbox" name="f${i}"${i === 0 ? ' checked' : ''}> ${esc(f)}</label>`).join('')}</div>` });
  if (!r) return; const pick = dates.filter((_, i) => r['f' + i]); if (!pick.length) return;
  const base = { r: pv.out ? pv.out.r2 + 2 : S.sel.r + 2, c: pv.out ? pv.out.c1 : S.sel.c };
  const list = pick.map((f, i) => ({ id: newId(), kind: 'timeline', pivot: pv.id, field: f, level: 'months', anchor: { r: base.r, c: base.c, dx: 4, dy: 4 + i * 140 }, w: 420, h: 128 }));
  S.doc.part('Εισαγωγή χρονολογίου', S.si, 'slicers', () => { sheet().slicers = [...(sheet().slicers || []), ...list]; }, snapSel());
  selId = list[list.length - 1].id; render();
}
function startDrag(ev, id, mode) {
  if (ev.button !== 0) return; ev.preventDefault(); ev.stopPropagation(); select(id); $('#cellInput').focus({ preventScroll: true });
  const e = els.get(id); const z = S.zoom; const r0 = e.el.getBoundingClientRect();
  const start = { x: ev.clientX, y: ev.clientY, l: parseFloat(e.el.style.left), t: parseFloat(e.el.style.top), w: r0.width, h: r0.height }; let moved = false;
  const mv = (m) => {
    const dx = m.clientX - start.x; const dy = m.clientY - start.y; if (!moved && Math.abs(dx) + Math.abs(dy) < 3) return; moved = true; e.drag = true;
    let { l, t, w, h } = start;
    if (mode === 'move') { l += dx; t += dy; } else { if (mode.includes('e')) w = Math.max(90, start.w + dx); if (mode.includes('s')) h = Math.max(60, start.h + dy); if (mode.includes('w')) { w = Math.max(90, start.w - dx); l = start.l + start.w - w; } if (mode.includes('n')) { h = Math.max(60, start.h - dy); t = start.t + start.h - h; } }
    Object.assign(e.el.style, { left: l + 'px', top: t + 'px', width: w + 'px', height: h + 'px' });
  };
  const up = () => {
    removeEventListener('mousemove', mv); removeEventListener('mouseup', up); e.drag = false; if (!moved) return;
    const V = view(); const l = parseFloat(e.el.style.left) + V.hw; const t = parseFloat(e.el.style.top) + V.hh;
    const hh = hit(Math.max(V.hw + 1, l), Math.max(V.hh + 1, t)); const r = hh.r ?? 0; const c = hh.c ?? 0; const rc = cellRect(r, c);
    update('Μετακίνηση αναλυτή', (x) => { x.anchor = { r, c, dx: Math.max(0, (l - rc.x) / z), dy: Math.max(0, (t - rc.y) / z) }; x.w = Math.round(parseFloat(e.el.style.width) / z); x.h = Math.round(parseFloat(e.el.style.height) / z); });
  };
  addEventListener('mousemove', mv); addEventListener('mouseup', up);
}
document.addEventListener('pointerdown', (e) => { if (selId && !e.target.closest('.slicer') && !e.target.closest('.menu,dialog')) select(null); }, true);
document.addEventListener('keydown', (e) => {
  if (!selId || document.querySelector('dialog[open]') || /INPUT|SELECT/.test(document.activeElement?.tagName) && document.activeElement.id !== 'cellInput') return;
  if (e.key === 'Delete') { e.preventDefault(); e.stopImmediatePropagation(); remove(); }
  else if (e.key === 'Escape') { e.preventDefault(); select(null); }
  else if (e.altKey && e.key.toLowerCase() === 'c') { e.preventDefault(); const x = slicers().find((s) => s.id === selId); if (x?.kind === 'timeline') { applyTimeline(x, null); return; } const st = state(x); applySel(x, new Set(st.items.map((it) => it.k))); }
  else if (e.altKey && e.key.toLowerCase() === 's') { e.preventDefault(); update('Πολλαπλή επιλογή', (y) => { y.multi = !y.multi || undefined; }); }
}, true);

/* ---------- αλλαγές ---------- */
function update(label, fn) { const id = selId; S.doc.part(label, S.si, 'slicers', () => { const x = (sheet().slicers || []).find((s) => s.id === id); if (x) fn(x); }, snapSel()); render(); }
function remove() { const id = selId; if (!id) return; S.doc.part('Διαγραφή αναλυτή', S.si, 'slicers', () => { sheet().slicers = sheet().slicers.filter((s) => s.id !== id); }, snapSel()); selId = null; render(); $('#cellInput').focus(); }
async function settings() {
  const x = slicers().find((s) => s.id === selId); if (!x) return;
  const r = await dialog({ title: 'Ρυθμίσεις αναλυτή', body: `<div class="fc-note">Πεδίο: <b>${esc(x.field)}</b> · ${x.kind === 'table' ? 'Πίνακας' : 'Συγκεντρωτικός πίνακας'}: <b>${esc(x.table || findPivot(x.pivot)?.pv.name || '?')}</b></div><label>Λεζάντα:<input name="cap" value="${esc(x.caption || x.field)}"></label><label>Στήλες κουμπιών:<input name="cols" type="number" min="1" max="20" value="${x.cols || 1}"></label><label class="rad"><input type="checkbox" name="multi"${x.multi ? ' checked' : ''}> Πολλαπλή επιλογή</label>` });
  if (r) update('Ρυθμίσεις αναλυτή', (y) => { y.caption = r.cap.trim() || undefined; y.cols = Math.max(1, Math.min(20, +r.cols || 1)); y.multi = r.multi || undefined; });
}
export async function insertSlicer() {
  if (denied('objects')) return;
  const pv = pivotAt(S.wb, S.si, S.sel.r, S.sel.c);
  const t = pv ? null : S.wb.tables.find((x) => x.sheet === S.si && S.sel.r >= x.r1 && S.sel.r <= x.r2 && S.sel.c >= x.c1 && S.sel.c <= x.c2);
  if (!pv && !t) { toast('Επιλέξτε ένα κελί μέσα σε συγκεντρωτικό πίνακα ή πίνακα για να εισαγάγετε αναλυτή.'); return; }
  let fields;
  if (pv) { const src = readSource(S.wb, pv.source); if (!src) { toast('Η προέλευση του συγκεντρωτικού πίνακα δεν είναι έγκυρη.'); return; } fields = src.fields; }
  else { fields = []; for (let c = t.c1; c <= t.c2; c++) fields.push(String(S.wb.getValue(S.si, t.r1, c) ?? '')); }
  const r = await dialog({ title: 'Εισαγωγή αναλυτών', width: '320px', body: `<div class="fc-note">Επιλέξτε τα πεδία για τα οποία θα δημιουργηθούν αναλυτές:</div><div class="sl-pick">${fields.map((f, i) => `<label class="rad"><input type="checkbox" name="f${i}"> ${esc(f)}</label>`).join('')}</div>` });
  if (!r) return; const pick = fields.filter((_, i) => r['f' + i]); if (!pick.length) return;
  const area = pv ? pv.out : t; const base = { r: area ? area.r1 : S.sel.r, c: Math.min(MAX_COLS - 4, (area ? area.c2 : S.sel.c) + 2) };
  const list = pick.map((f, i) => ({ id: newId(), kind: pv ? 'pivot' : 'table', ...(pv ? { pivot: pv.id } : { table: t.name }), field: f, anchor: { r: base.r, c: base.c, dx: 6 + i * 24, dy: 6 + i * 24 }, w: 180, h: 220, cols: 1 }));
  S.doc.part('Εισαγωγή αναλυτή', S.si, 'slicers', () => { sheet().slicers = [...(sheet().slicers || []), ...list]; }, snapSel());
  selId = list[list.length - 1].id; render();
}
Object.assign(commands, { insertSlicer, insertTimeline });
