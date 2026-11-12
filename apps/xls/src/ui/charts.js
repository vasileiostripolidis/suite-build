// Γραφήματα στο φύλλο: εισαγωγή, μετακίνηση/αλλαγή μεγέθους, επιλογή, καρτέλα «Γράφημα», επιλογή δεδομένων.
import { denied } from './guard.js';
import { S, $, $$, sheet, lastRange, toast, on, commands } from './state.js';
import { render, onAfterDraw, cellRect, hit, view, geom } from './grid.js';
import { currentRegion } from './sel.js';
import { dialog } from './dialogs.js';
import { registerMenu } from './menus.js';
import { icons } from './icons.js';
import { renderChart, CHART_TYPES, PALETTES, isPie, isXY, EXTRA } from '../charts/render.js';
import { resolve as resolveChart, fromRange } from '../charts/model.js';
import { parseRange, MAX_ROWS, MAX_COLS } from '../engine/address.js';
import { TREND_TYPES } from '../charts/extra.js';
import { pivotAt } from '../core/pivot.js';

const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
const snapSel = () => ({ ...S.sel, ranges: S.sel.ranges.map((x) => ({ ...x })) });
let layer = null; let ver = 0; const cache = new Map(); // id → { key, el, canvas }
on('changed', () => { ver++; }); on('sheetChanged', () => { select(null); });
const charts = () => sheet()?.charts || [];
export const selected = () => charts().find((c) => c.id === S.chartSel) || null;
let idSeq = Date.now() % 100000;
const newId = () => 'ch' + (++idSeq).toString(36);

/* ---------- στρώση πάνω από το πλέγμα ---------- */
function ensureLayer() {
  if (layer) return layer;
  layer = document.createElement('div'); layer.className = 'chart-layer'; $('#gridWrap').appendChild(layer);
  return layer;
}
onAfterDraw(() => { if (S.wb) layout(); });
export function layout() {
  const L = ensureLayer(); const V = view(); const z = S.zoom;
  L.style.left = V.hw + 'px'; L.style.top = V.hh + 'px'; L.style.width = Math.max(0, V.W - V.hw) + 'px'; L.style.height = Math.max(0, V.H - V.hh) + 'px';
  const list = charts(); const keep = new Set();
  for (const ch of list) {
    keep.add(ch.id); let e = cache.get(ch.id);
    if (!e) { e = makeEl(ch); cache.set(ch.id, e); }
    if (e.el.parentElement !== L) L.appendChild(e.el);
    const rc = cellRect(Math.min(ch.anchor.r, MAX_ROWS - 1), Math.min(ch.anchor.c, MAX_COLS - 1));
    const x = rc.x + (ch.anchor.dx || 0) * z - V.hw; const y = rc.y + (ch.anchor.dy || 0) * z - V.hh; const w = Math.max(40, ch.w * z); const h = Math.max(30, ch.h * z);
    if (e.drag) continue; // κατά τη μετακίνηση η θέση ορίζεται από το ποντίκι
    Object.assign(e.el.style, { left: x + 'px', top: y + 'px', width: w + 'px', height: h + 'px' });
    e.el.classList.toggle('sel', S.chartSel === ch.id);
    const key = `${ver}|${w}|${h}|${JSON.stringify(ch)}|${S.chartSel === ch.id}`;
    if (e.key !== key) { e.key = key; draw(e.canvas, ch, w, h); }
  }
  for (const [id, e] of cache) if (!keep.has(id) || !list.some((c) => c.id === id)) { e.el.remove(); cache.delete(id); }
}
function draw(canvas, ch, w, h) {
  const dpr = window.devicePixelRatio || 1; canvas.width = Math.round(w * dpr); canvas.height = Math.round(h * dpr); canvas.style.width = w + 'px'; canvas.style.height = h + 'px';
  const ctx = canvas.getContext('2d'); ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
  let data; try { data = resolveChart(S.wb, ch); } catch (e) { console.warn(e); data = { type: ch.type, series: [], cats: [], opts: {} }; }
  renderChart(ctx, w, h, data);
}
function makeEl(ch) {
  const el = document.createElement('div'); el.className = 'chart-box'; el.dataset.id = ch.id;
  el.innerHTML = '<canvas></canvas>' + ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'].map((k) => `<span class="ch-h ch-${k}" data-h="${k}"></span>`).join('');
  const e = { el, canvas: el.querySelector('canvas'), key: null };
  el.addEventListener('mousedown', (ev) => startDrag(ev, ch.id, ev.target.dataset.h || 'move'));
  el.addEventListener('dblclick', (ev) => { ev.preventDefault(); commands.chartData(); });
  el.addEventListener('contextmenu', (ev) => { ev.preventDefault(); select(ch.id); import('./menus.js').then((m) => m.showMenu(ev.clientX, ev.clientY, [{ label: 'Αλλαγή τύπου γραφήματος…', icon: 'bar-chart-3', fn: changeTypeDialog }, { label: 'Επιλογή δεδομένων…', icon: 'table', fn: selectDataDialog }, '-', { label: 'Αντιγραφή', icon: 'copy', fn: copyChart }, { label: 'Διαγραφή', icon: 'trash-2', fn: deleteChart }])); });
  return e;
}
export function select(id) { if (S.chartSel === id) return; S.chartSel = id; if (id && S.shapeSel) commands.shapeDeselect?.(); refreshTab(); layout(); }
commands.chartDeselect = () => select(null);
function startDrag(ev, id, mode) {
  if (ev.button !== 0) return; ev.preventDefault(); ev.stopPropagation();
  if (S.editing) return; select(id); $('#cellInput').focus({ preventScroll: true }); const ch = charts().find((c) => c.id === id); if (!ch) return; const e = cache.get(id); const z = S.zoom;
  const r0 = e.el.getBoundingClientRect(); const start = { x: ev.clientX, y: ev.clientY, l: parseFloat(e.el.style.left), t: parseFloat(e.el.style.top), w: r0.width, h: r0.height }; let moved = false;
  const mv = (m) => {
    const dx = m.clientX - start.x; const dy = m.clientY - start.y; if (!moved && Math.abs(dx) + Math.abs(dy) < 3) return; moved = true; e.drag = true;
    let { l, t, w, h } = start;
    if (mode === 'move') { l += dx; t += dy; }
    else { if (mode.includes('e')) w = Math.max(60, start.w + dx); if (mode.includes('s')) h = Math.max(40, start.h + dy); if (mode.includes('w')) { w = Math.max(60, start.w - dx); l = start.l + start.w - w; } if (mode.includes('n')) { h = Math.max(40, start.h - dy); t = start.t + start.h - h; } }
    Object.assign(e.el.style, { left: l + 'px', top: t + 'px', width: w + 'px', height: h + 'px' });
    if (mode !== 'move') draw(e.canvas, ch, w, h);
  };
  const up = () => {
    removeEventListener('mousemove', mv); removeEventListener('mouseup', up); e.drag = false; if (!moved) return;
    const V = view(); const l = parseFloat(e.el.style.left) + V.hw; const t = parseFloat(e.el.style.top) + V.hh; const w = parseFloat(e.el.style.width) / z; const h = parseFloat(e.el.style.height) / z;
    const hh = hit(Math.max(V.hw + 1, l), Math.max(V.hh + 1, t)); const r = hh.r ?? 0; const c = hh.c ?? 0; const rc = cellRect(r, c);
    update('Μετακίνηση γραφήματος', (x) => { x.anchor = { r, c, dx: Math.max(0, (l - rc.x) / z), dy: Math.max(0, (t - rc.y) / z) }; x.w = Math.round(w); x.h = Math.round(h); });
  };
  addEventListener('mousemove', mv); addEventListener('mouseup', up);
}
// κλικ στο πλέγμα: αποεπιλογή
document.addEventListener('pointerdown', (e) => { if (S.chartSel && !e.target.closest('.chart-box') && !e.target.closest('.ribbon,.menu,dialog,.tabs,[data-tab]')) select(null); }, true);
document.addEventListener('keydown', (e) => {
  if (!S.chartSel || document.querySelector('dialog[open]') || /INPUT|SELECT/.test(document.activeElement?.tagName) && document.activeElement.id !== 'cellInput') return;
  const ctrl = e.ctrlKey || e.metaKey;
  if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); e.stopImmediatePropagation(); deleteChart(); }
  else if (e.key === 'Escape') { e.preventDefault(); select(null); }
  else if (ctrl && e.key.toLowerCase() === 'c') { e.preventDefault(); e.stopImmediatePropagation(); copyChart(); }
  else if (ctrl && e.key.toLowerCase() === 'x') { e.preventDefault(); e.stopImmediatePropagation(); copyChart(); deleteChart(); }
  else if (/^Arrow/.test(e.key)) { e.preventDefault(); e.stopImmediatePropagation(); const d = e.shiftKey ? 10 : 1; update('Μετακίνηση γραφήματος', (x) => { x.anchor.dx = Math.max(0, (x.anchor.dx || 0) + (e.key === 'ArrowRight' ? d : e.key === 'ArrowLeft' ? -d : 0)); x.anchor.dy = Math.max(0, (x.anchor.dy || 0) + (e.key === 'ArrowDown' ? d : e.key === 'ArrowUp' ? -d : 0)); }); }
  else if (!ctrl && !e.altKey && e.key.length === 1) select(null);
}, true);
// επικόλληση γραφήματος (Ctrl+V) όταν το πρόχειρο περιέχει γράφημα αντιγραμμένο από εδώ
let clip = null;
document.addEventListener('paste', (e) => { if (!clip || S.editing) return; const t = e.clipboardData?.getData('text/plain') || ''; if (t !== clip.marker) return; e.preventDefault(); e.stopImmediatePropagation(); const ch = JSON.parse(clip.json); ch.id = newId(); ch.anchor = { r: S.sel.r, c: S.sel.c, dx: 0, dy: 0 }; addChart(ch); }, true);
function copyChart() { const ch = selected(); if (!ch) return; const marker = `​[γράφημα ${ch.id}]`; clip = { json: JSON.stringify(ch), marker }; navigator.clipboard?.writeText(marker).catch(() => {}); toast('Το γράφημα αντιγράφηκε· επίλεξε ένα κελί και πάτησε Ctrl+V.', 2000); }

/* ---------- αλλαγές με αναίρεση ---------- */
export function update(label, fn) { if (denied('objects')) { render(); return; } const id = S.chartSel; S.doc.part(label, S.si, 'charts', () => { const ch = sheet().charts.find((c) => c.id === id); if (ch) fn(ch); }, snapSel()); ver++; render(); refreshTab(); }
function addChart(ch) { S.doc.part('Εισαγωγή γραφήματος', S.si, 'charts', () => { sheet().charts = [...sheet().charts, ch]; }, snapSel()); S.chartSel = ch.id; ver++; render(); refreshTab(); }
export function deleteChart() { const id = S.chartSel; if (!id) return; S.doc.part('Διαγραφή γραφήματος', S.si, 'charts', () => { sheet().charts = sheet().charts.filter((c) => c.id !== id); }, snapSel()); S.chartSel = null; render(); refreshTab(); $('#cellInput').focus(); }

/* ---------- εισαγωγή ---------- */
function sourceRange() {
  const sh = sheet(); const rs = S.sel.ranges;
  if (rs.length > 1) {
    // πολλαπλή επιλογή: οι περιοχές πρέπει να έχουν τις ίδιες γραμμές· το γράφημα παίρνει το πλαίσιο που τις περικλείει
    if (!rs.every((x) => x.r1 === rs[0].r1 && x.r2 === rs[0].r2)) { toast('Για γράφημα από μη συνεχόμενες περιοχές, επιλέξτε στήλες με τις ίδιες γραμμές.'); return null; }
    return { r1: rs[0].r1, r2: rs[0].r2, c1: Math.min(...rs.map((x) => x.c1)), c2: Math.max(...rs.map((x) => x.c2)) };
  }
  const g0 = lastRange(); const multi = g0.r2 > g0.r1 || g0.c2 > g0.c1;
  let g = multi ? { ...g0 } : currentRegion(S.sel.r, S.sel.c);
  if (g.r2 - g.r1 >= MAX_ROWS - 1 || g.c2 - g.c1 >= MAX_COLS - 1) { const u = sh.usedRange(); if (!u) return null; g = { r1: Math.max(g.r1, u.r1), c1: Math.max(g.c1, u.c1), r2: Math.min(g.r2, u.r2), c2: Math.min(g.c2, u.c2) }; }
  let any = false; for (let r = g.r1; r <= g.r2 && !any; r++) for (let c = g.c1; c <= g.c2; c++) if (S.wb.getValue(S.si, r, c) != null) { any = true; break; }
  return any ? g : null;
}
export function insertPivotChart(type = 'colClustered') {
  if (denied('objects')) return; const pv = pivotAt(S.wb, S.si, S.sel.r, S.sel.c);
  if (!pv) { toast('Επιλέξτε ένα κελί μέσα σε συγκεντρωτικό πίνακα για να δημιουργήσετε συγκεντρωτικό γράφημα.'); return; }
  const o = pv.out || { r1: S.sel.r, c2: S.sel.c };
  addChart({ id: newId(), type, pivot: pv.id, series: [], anchor: { r: o.r1, c: Math.min(MAX_COLS - 8, o.c2 + 2), dx: 4, dy: 4 }, w: 480, h: 288, opts: { legend: 'right' } });
}
export function insertChart(type) {
  if (denied('objects')) return;
  const g = sourceRange(); if (!g) { toast('Επίλεξε τα δεδομένα για το γράφημα (π.χ. μια περιοχή με κεφαλίδες και αριθμούς).'); return; }
  if ((g.r2 - g.r1 + 1) * (g.c2 - g.c1 + 1) > 200000) { toast('Η περιοχή είναι πολύ μεγάλη για γράφημα.'); return; }
  let base = fromRange(S.wb, S.si, g, type);
  if (S.sel.ranges.length > 1) {
    // μη συνεχόμενες στήλες με Ctrl (π.χ. A1:A7 και C1:C7), όπως στο Excel: μόνο οι επιλεγμένες στήλες γίνονται σειρές
    const keep = new Set(S.sel.ranges.flatMap((x) => Array.from({ length: x.c2 - x.c1 + 1 }, (_, i) => x.c1 + i)));
    const colOf = (ref) => { const m = /\$?([A-Z]+)\$?\d+(?::|$)/.exec(String(ref || '').split('!').pop()); if (!m) return -1; let n = 0; for (const ch of m[1]) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; };
    base = { ...base, series: base.series.filter((x) => keep.has(colOf(x.val))) };
    if (!base.series.length) { toast('Επίλεξε στήλες με αριθμούς για το γράφημα.'); return; }
  }
  const ch = { id: newId(), type, anchor: { r: g.r1, c: Math.min(MAX_COLS - 8, g.c2 + 2), dx: 4, dy: 4 }, w: 480, h: 288, title: undefined, series: base.series, opts: { ...base.opts, legend: base.series.length > 1 || isPie(type) ? 'bottom' : 'none' }, source: base.source };
  addChart(ch);
}
const FAMILY_ICON = { Στήλες: 'bar-chart-3', Ράβδοι: 'bar-chart-horizontal', Γραμμή: 'line-chart', Περιοχή: 'area-chart', Πίτα: 'pie-chart', Διασπορά: 'scatter-chart', Ραντάρ: 'radar', Συνδυασμός: 'bar-chart-big', Στατιστικά: 'chart-column-stacked', Καταρράκτης: 'chart-column-decreasing', Ιεραρχία: 'layout-dashboard', Μετοχές: 'candlestick-chart' };
/** Παράθυρο με όλους τους τύπους και προεπισκόπηση με τα πραγματικά δεδομένα. */
export function typeGallery({ title, current, onPick }) {
  const g = sourceRange(); const sel = selected();
  return new Promise((resolve) => {
    const d = document.createElement('dialog'); d.className = 'chart-gal';
    const fams = [...new Set(CHART_TYPES.map((t) => t[2]))];
    d.innerHTML = `<form method="dialog"><div class="dlg-h">${title}</div><div class="dlg-b chart-gal-b"><div class="chart-fams">${fams.map((f) => `<button type="button" data-f="${f}"><i data-lucide="${FAMILY_ICON[f]}"></i> ${f}</button>`).join('')}</div><div class="chart-right"><div class="chart-types"></div><canvas class="chart-prev" width="560" height="300"></canvas><div class="chart-name"></div></div></div><div class="dlg-f"><button class="pbtn" type="button" data-x>Άκυρο</button><button class="pbtn primary" value="ok">OK</button></div></form>`;
    document.body.appendChild(d); icons(d); let pick = current || 'colClustered'; let ok = false;
    const prev = d.querySelector('.chart-prev');
    const show = () => {
      const fam = CHART_TYPES.find((t) => t[0] === pick)[2]; d.querySelectorAll('[data-f]').forEach((b) => b.classList.toggle('on', b.dataset.f === fam));
      d.querySelector('.chart-types').innerHTML = CHART_TYPES.filter((t) => t[2] === fam).map(([k, l]) => `<button type="button" data-t="${k}" class="${k === pick ? 'on' : ''}" title="${l}">${l}</button>`).join('');
      d.querySelector('.chart-name').textContent = CHART_TYPES.find((t) => t[0] === pick)[1];
      let ch; if (sel) ch = { ...sel, type: pick, series: adaptSeries(sel, pick) }; else if (g) { const b = fromRange(S.wb, S.si, g, pick); ch = { type: pick, series: b.series, opts: { ...b.opts, legend: b.series.length > 1 || isPie(pick) ? 'bottom' : 'none' } }; } else ch = { type: pick, series: [], opts: {} };
      const ctx = prev.getContext('2d'); const dpr = window.devicePixelRatio || 1; prev.width = 560 * dpr; prev.height = 300 * dpr; prev.style.width = '560px'; prev.style.height = '300px'; ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
      try { renderChart(ctx, 560, 300, resolveChart(S.wb, ch)); } catch (e) { console.warn(e); }
    };
    d.querySelector('.chart-fams').addEventListener('click', (e) => { const b = e.target.closest('[data-f]'); if (b) { pick = CHART_TYPES.find((t) => t[2] === b.dataset.f)[0]; show(); } });
    d.querySelector('.chart-types').addEventListener('click', (e) => { const b = e.target.closest('[data-t]'); if (b) { pick = b.dataset.t; show(); } });
    d.querySelector('.chart-types').addEventListener('dblclick', (e) => { if (e.target.closest('[data-t]')) { ok = true; d.close(); } });
    d.querySelector('[data-x]').addEventListener('click', () => d.close());
    d.querySelector('form').addEventListener('submit', (e) => { e.preventDefault(); ok = true; d.close(); });
    d.addEventListener('close', () => { d.remove(); $('#cellInput').focus(); if (ok) onPick(pick); resolve(ok); });
    d.showModal(); show();
  });
}
/** Προσαρμογή σειρών όταν αλλάζει ο τύπος (π.χ. προς/από διασπορά ή πίτα). */
function adaptSeries(ch, type) {
  let s = ch.series.map((x) => ({ ...x }));
  if (isXY(type) && !isXY(ch.type)) s = s.map((x) => ({ ...x, x: x.x || x.cat }));
  if (!isXY(type) && isXY(ch.type)) s = s.map((x) => ({ ...x, cat: x.cat || x.x }));
  if (type === 'combo') { s.forEach((x, i) => { x.kind = i === s.length - 1 && s.length > 1 ? 'line' : 'col'; if (s.length === 2 && i === 1) x.axis = 'secondary'; else delete x.axis; }); }
  else s.forEach((x) => { delete x.kind; delete x.axis; });
  if (type === 'bubble') s.forEach((x) => { if (!x.size) x.size = x.val; });
  return s;
}
/* ---------- γραμμή τάσης ---------- */
export async function trendlineDialog() {
  const ch = selected(); if (!ch) return toast('Επίλεξε πρώτα ένα γράφημα.'); if (isPie(ch.type) || EXTRA.has(ch.type) || ch.type.startsWith('bar')) return toast('Αυτός ο τύπος γραφήματος δεν υποστηρίζει γραμμές τάσης.');
  let names = []; try { names = resolveChart(S.wb, ch).series.map((x) => x.name); } catch { /* */ }
  const cur = ch.series.find((x) => x.trend)?.trend || {};
  const r = await dialog({ title: 'Γραμμή τάσης', width: '400px', body: `<label class="fld">Σειρά<select name="s"><option value="all">Όλες οι σειρές</option>${names.map((n, i) => `<option value="${i}">${esc(n)}</option>`).join('')}</select></label>
    <label class="fld">Τύπος<select name="type"><option value="">(Καμία — κατάργηση)</option>${Object.entries(TREND_TYPES).map(([k, l]) => `<option value="${k}"${k === (cur.type || 'linear') ? ' selected' : ''}>${l}</option>`).join('')}</select></label>
    <div class="fc-grid2"><label class="fld">Τάξη (πολυωνυμική)<input name="order" type="number" min="2" max="6" value="${cur.order || 2}"></label><label class="fld">Περίοδος (κινητός μ.ό.)<input name="period" type="number" min="2" max="255" value="${cur.period || 2}"></label>
    <label class="fld">Πρόβλεψη μπροστά<input name="forward" type="number" min="0" value="${cur.forward || 0}"></label><label class="fld">Πρόβλεψη πίσω<input name="backward" type="number" min="0" value="${cur.backward || 0}"></label></div>
    <label class="rad"><input type="checkbox" name="eq"${cur.showEq ? ' checked' : ''}> Εμφάνιση εξίσωσης στο γράφημα</label><label class="rad"><input type="checkbox" name="r2"${cur.showR2 ? ' checked' : ''}> Εμφάνιση τιμής R στο τετράγωνο</label>` });
  if (!r) return; const t = r.type ? { type: r.type, ...(r.type === 'poly' ? { order: +r.order || 2 } : {}), ...(r.type === 'movingAvg' ? { period: +r.period || 2 } : {}), ...(+r.forward ? { forward: +r.forward } : {}), ...(+r.backward ? { backward: +r.backward } : {}), ...(r.eq ? { showEq: true } : {}), ...(r.r2 ? { showR2: true } : {}) } : null;
  update(t ? 'Γραμμή τάσης' : 'Κατάργηση γραμμής τάσης', (x) => { x.series.forEach((sr, i) => { if (r.s === 'all' || +r.s === i) { if (t) sr.trend = t; else delete sr.trend; } }); });
}
export function changeTypeDialog() { const ch = selected(); if (!ch) return; typeGallery({ title: 'Αλλαγή τύπου γραφήματος', current: ch.type, onPick: (t) => update('Αλλαγή τύπου γραφήματος', (x) => { x.series = adaptSeries(x, t); x.type = t; if (isPie(t)) x.opts = { ...x.opts, legend: x.opts.legend === 'none' ? 'bottom' : x.opts.legend }; }) }); }

/* ---------- επιλογή δεδομένων ---------- */
export function selectDataDialog() {
  const ch = selected(); if (!ch) return;
  if (ch.pivot) { toast('Τα δεδομένα του συγκεντρωτικού γραφήματος ορίζονται από τον συγκεντρωτικό πίνακα (λίστα πεδίων).'); return; }
  let series = ch.series.map((s) => ({ ...s })); let src = ch.source || ''; let cur = 0; const xy = isXY(ch.type);
  return new Promise((resolve) => {
    const d = document.createElement('dialog'); d.className = 'chart-data';
    d.innerHTML = `<form method="dialog"><div class="dlg-h">Επιλογή προέλευσης δεδομένων</div><div class="dlg-b"><label>Περιοχή δεδομένων γραφήματος:<input data-src value="${esc(src)}" spellcheck="false"></label><div class="cf-row"><button type="button" class="pbtn" data-a="switch">⇄ Εναλλαγή γραμμής/στήλης</button></div>
      <div class="chart-data-cols"><div><div class="fc-lbl">Σειρές (υπόμνημα)</div><div class="cf-row"><button type="button" class="pbtn" data-a="add">Προσθήκη</button><button type="button" class="pbtn" data-a="del">Κατάργηση</button><button type="button" class="pbtn" data-a="up">▲</button><button type="button" class="pbtn" data-a="down">▼</button></div><div class="solver-list" data-list></div></div>
      <div data-ed></div></div></div><div class="dlg-f"><button class="pbtn" type="button" data-x>Άκυρο</button><button class="pbtn primary" value="ok">OK</button></div></form>`;
    document.body.appendChild(d); let ok = false;
    const list = d.querySelector('[data-list]'); const ed = d.querySelector('[data-ed]');
    const draw = () => {
      list.innerHTML = series.map((s, i) => `<div data-i="${i}" class="${i === cur ? 'on' : ''}">${esc(s.name || `Σειρά${i + 1}`)}</div>`).join('');
      const s = series[cur]; if (!s) { ed.innerHTML = ''; return; }
      ed.innerHTML = `<div class="fc-lbl">Επεξεργασία σειράς</div><label>Όνομα σειράς:<input data-k="name" value="${esc(s.name || '')}"></label>${xy ? `<label>Τιμές X:<input data-k="x" value="${esc(s.x || '')}"></label>` : `<label>Ετικέτες κατηγοριών (άξονας):<input data-k="cat" value="${esc(s.cat || '')}"></label>`}<label>Τιμές${xy ? ' Y' : ''}:<input data-k="val" value="${esc(s.val || '')}"></label>${ch.type === 'bubble' ? `<label>Μέγεθος φυσαλίδας:<input data-k="size" value="${esc(s.size || '')}"></label>` : ''}${ch.type === 'combo' ? `<label>Τύπος σειράς:<select data-k="kind"><option value="col"${s.kind !== 'line' ? ' selected' : ''}>Στήλες</option><option value="line"${s.kind === 'line' ? ' selected' : ''}>Γραμμή</option></select></label><label style="flex-direction:row;align-items:center;gap:6px;color:var(--text)"><input type="checkbox" data-k="axis"${s.axis === 'secondary' ? ' checked' : ''}> Δευτερεύων άξονας</label>` : ''}<label>Χρώμα:<input type="color" data-k="color" value="${s.color || (PALETTES[ch.opts?.palette] || PALETTES.office)[cur % 6]}"></label><div class="fc-note">Οι αναφορές γράφονται όπως στους τύπους, π.χ. =Φύλλο1!$B$2:$B$9. Το όνομα μπορεί να είναι κείμενο ή αναφορά.</div>`;
    };
    list.addEventListener('mousedown', (e) => { const x = e.target.closest('[data-i]'); if (x) { cur = +x.dataset.i; draw(); } });
    ed.addEventListener('input', (e) => { const k = e.target.dataset.k; if (!k) return; const s = series[cur]; if (k === 'axis') s.axis = e.target.checked ? 'secondary' : undefined; else s[k] = e.target.value; if (k === 'name') list.querySelector(`[data-i="${cur}"]`).textContent = e.target.value; });
    ed.addEventListener('change', (e) => { const k = e.target.dataset.k; if (k === 'axis') series[cur].axis = e.target.checked ? 'secondary' : undefined; if (k === 'kind') series[cur].kind = e.target.value; });
    const fromSrc = (byRows) => { const t = d.querySelector('[data-src]').value.trim(); const m = /^=?(?:'((?:[^']|'')+)'|([^!]+))!(.+)$/.exec(t); let si = S.si; let ref = t.replace(/^=/, ''); if (m) { si = S.wb.sheetIndex((m[1] || m[2]).replace(/''/g, "'")); ref = m[3]; } const g = parseRange(ref.replace(/\$/g, '').toUpperCase()); if (si < 0 || !g) { toast('Μη έγκυρη περιοχή.'); return; } const b = fromRange(S.wb, si, g, ch.type, byRows); series = b.series; src = b.source; d.querySelector('[data-src]').value = src; cur = 0; draw(); return b; };
    let byRows = !!ch.byRows;
    d.querySelector('[data-src]').addEventListener('change', () => fromSrc(null));
    d.querySelectorAll('[data-a]').forEach((b) => b.addEventListener('click', () => {
      const a = b.dataset.a;
      if (a === 'switch') { byRows = !byRows; if (d.querySelector('[data-src]').value.trim()) fromSrc(byRows); return; }
      if (a === 'add') { series.push({ name: `Σειρά${series.length + 1}`, cat: series[0]?.cat, x: series[0]?.x, val: '' }); cur = series.length - 1; }
      if (a === 'del' && series.length) { series.splice(cur, 1); cur = Math.max(0, cur - 1); }
      if (a === 'up' && cur > 0) { [series[cur - 1], series[cur]] = [series[cur], series[cur - 1]]; cur--; }
      if (a === 'down' && cur < series.length - 1) { [series[cur + 1], series[cur]] = [series[cur], series[cur + 1]]; cur++; }
      draw();
    }));
    d.querySelector('[data-x]').addEventListener('click', () => d.close());
    d.querySelector('form').addEventListener('submit', (e) => { e.preventDefault(); ok = true; d.close(); });
    d.addEventListener('close', () => { d.remove(); $('#cellInput').focus(); if (ok) update('Επιλογή δεδομένων', (x) => { x.series = series.map((s) => { const o = { ...s }; for (const k of Object.keys(o)) if (o[k] === '' || o[k] == null) delete o[k]; if (o.name && !String(o.name).startsWith('=')) o.name = String(o.name); return o; }); x.source = src; x.byRows = byRows; }); resolve(ok); });
    d.showModal(); draw();
  });
}

/* ---------- καρτέλα «Γράφημα» ---------- */
export function refreshTab() {
  const tab = $('[data-tab="chartDesign"]'); if (!tab) return; const ch = selected();
  tab.hidden = !ch;
  if (!ch) { if (tab.classList.contains('active')) { $$('.tab').forEach((x) => x.classList.toggle('active', x.dataset.tab === 'home')); $$('.panel').forEach((p) => { p.hidden = p.dataset.panel !== 'home'; }); } return; }
  if (!tab.classList.contains('active') && !tab.dataset.shown) { tab.dataset.shown = '1'; $$('.tab').forEach((x) => x.classList.toggle('active', x === tab)); $$('.panel').forEach((p) => { p.hidden = p.dataset.panel !== 'chartDesign'; }); }
  const t = $('#chTitle'); if (document.activeElement !== t) t.value = ch.hideTitle ? '' : ch.title ?? (ch.series.length === 1 ? (resolveChart(S.wb, ch).title || '') : '');
  $('#chLegend').value = ch.opts?.legend || 'none'; $('#chLabels').checked = !!ch.opts?.labels; $('#chGrid').checked = ch.opts?.grid !== false;
  $('#chXTitle').value = ch.opts?.xTitle || ''; $('#chYTitle').value = ch.opts?.yTitle || ''; $('#chPalette').value = ch.opts?.palette || 'office';
  $('#chXTitle').disabled = $('#chYTitle').disabled = $('#chGrid').disabled = isPie(ch.type);
}
on('selection', () => { if (!S.chartSel) { const tab = $('[data-tab="chartDesign"]'); if (tab) delete tab.dataset.shown; } });
export function initChartTab() {
  const opt = (id, ev, fn) => $(id)?.addEventListener(ev, (e) => { fn(e.target); });
  opt('#chTitle', 'change', (t) => update('Τίτλος γραφήματος', (x) => { const v = t.value.trim(); if (v) { x.title = v; delete x.hideTitle; } else { x.hideTitle = true; delete x.title; } }));
  opt('#chLegend', 'change', (t) => update('Υπόμνημα', (x) => { x.opts = { ...x.opts, legend: t.value }; }));
  opt('#chLabels', 'change', (t) => update('Ετικέτες δεδομένων', (x) => { x.opts = { ...x.opts, labels: t.checked || undefined }; }));
  opt('#chGrid', 'change', (t) => update('Γραμμές πλέγματος', (x) => { x.opts = { ...x.opts, grid: t.checked }; }));
  opt('#chXTitle', 'change', (t) => update('Τίτλος άξονα', (x) => { x.opts = { ...x.opts, xTitle: t.value.trim() || undefined }; }));
  opt('#chYTitle', 'change', (t) => update('Τίτλος άξονα', (x) => { x.opts = { ...x.opts, yTitle: t.value.trim() || undefined }; }));
  opt('#chPalette', 'change', (t) => update('Χρώματα', (x) => { x.opts = { ...x.opts, palette: t.value === 'office' ? undefined : t.value }; x.series = x.series.map((s) => { const o = { ...s }; delete o.color; return o; }); }));
}

/* ---------- μενού εισαγωγής ---------- */
const famMenu = (fam) => () => CHART_TYPES.filter((t) => t[2] === fam).map(([k, l]) => ({ label: l, icon: FAMILY_ICON[fam], fn: () => insertChart(k) })).concat(['-', { label: 'Περισσότερα γραφήματα…', fn: () => commands.insertChartDialog() }]);
registerMenu('chColMenu', () => [...famMenu('Στήλες')().slice(0, 3), ...famMenu('Ράβδοι')()]);
registerMenu('chLineMenu', () => [...famMenu('Γραμμή')().slice(0, 3), ...famMenu('Περιοχή')()]);
registerMenu('chPieMenu', famMenu('Πίτα'));
registerMenu('chXYMenu', () => [...famMenu('Διασπορά')().slice(0, 3), ...famMenu('Ραντάρ')()]);
Object.assign(commands, {
  insertChartDialog: () => typeGallery({ title: 'Εισαγωγή γραφήματος', current: 'colClustered', onPick: (t) => insertChart(t) }),
  insertChart, chartType: changeTypeDialog, chartData: selectDataDialog, chartDelete: deleteChart, chartTrend: trendlineDialog, insertPivotChart: () => insertPivotChart(),
  chartSwitch: () => { const ch = selected(); if (!ch?.source) { toast('Χρησιμοποίησε «Επιλογή δεδομένων» για να ορίσεις την περιοχή.'); return; } const m = /^=?(?:'((?:[^']|'')+)'|([^!]+))!(.+)$/.exec(ch.source); const si = m ? S.wb.sheetIndex((m[1] || m[2]).replace(/''/g, "'")) : S.si; const g = parseRange((m ? m[3] : ch.source).replace(/\$/g, '')); if (!g || si < 0) return; const b = fromRange(S.wb, si, g, ch.type, !ch.byRows); update('Εναλλαγή γραμμής/στήλης', (x) => { x.series = b.series; x.byRows = b.byRows; }); },
});
void geom;
