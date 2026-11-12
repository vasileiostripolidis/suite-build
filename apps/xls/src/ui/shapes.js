// Εικόνες, σχήματα, πλαίσια κειμένου, SmartArt και στοιχεία ελέγχου φόρμας: στρώση πάνω από το πλέγμα,
// εισαγωγή, επιλογή, μετακίνηση/αλλαγή μεγέθους/περιστροφή, επεξεργασία κειμένου, καρτέλα «Μορφή σχήματος».
import { S, $, $$, sheet, toast, on, emit, commands } from './state.js';
import { render, onAfterDraw, cellRect, hit, view } from './grid.js';
import { registerMenu, showMenu, showRibbonMenu } from './menus.js';
import { dialog } from './dialogs.js';
import { icons } from './icons.js';
import { denied } from './guard.js';
import { PRESETS, geometry, toSvgPath, isLine, newShape, newTextbox, smartChildren } from '../core/shapes.js';
import { LAYOUTS, STYLES, STYLE_NAMES, parseItems, itemsToText, layout as smartLayout } from '../core/smartart.js';
import { readRef } from '../charts/model.js';
import { format as fmtValue } from '../engine/numfmt.js';
import { MAX_ROWS, MAX_COLS, quoteSheet, colName } from '../engine/address.js';

const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
const snapSel = () => ({ ...S.sel, ranges: S.sel.ranges.map((x) => ({ ...x })) });
const shapes = () => sheet()?.shapes || [];
export const selectedShape = () => shapes().find((x) => x.id === S.shapeSel) || null;
let seq = Date.now() % 100000; const newId = () => 'sp' + (++seq).toString(36);
let layer = null; const cache = new Map(); let ver = 0; let editing = null;
on('changed', () => { ver++; }); on('sheetChanged', () => { select(null); ver++; });

/* ---------- εικόνες (wb.media) ---------- */
export const mediaUrl = (id) => { const m = S.wb?.media?.[id]; return m ? `data:${m.mime};base64,${m.data}` : ''; };
const imgCache = new Map(); // id → { img, canvas }
/** Καμβάς με την εικόνα (για εκτύπωση/PDF)· null αν δεν έχει φορτωθεί ακόμα. */
export function mediaCanvas(wb, id) {
  let e = imgCache.get(id); const m = wb?.media?.[id]; if (!m) return null;
  if (!e) { const img = new Image(); e = { img, canvas: null }; imgCache.set(id, e); img.onload = () => { const c = document.createElement('canvas'); c.width = img.naturalWidth || 1; c.height = img.naturalHeight || 1; c.getContext('2d').drawImage(img, 0, 0); e.canvas = c; }; img.src = `data:${m.mime};base64,${m.data}`; }
  return e.canvas;
}
export function preloadMedia(wb) { for (const id of Object.keys(wb?.media || {})) mediaCanvas(wb, id); }

/* ---------- κείμενο συνδεδεμένο με κελί ---------- */
export function shapeText(s, wb = S.wb) {
  if (s.textLink) { const r = readRef(wb, s.textLink); const v = r.vals?.[0]; if (v == null) return ''; if (typeof v === 'number') { const sh = wb.sheets[r.si]; const cell = sh?.cell(r.r1, r.c1); return fmtValue(v, wb.styles[cell?.s || 0]?.numFmt || 'General').text; } return String(v); }
  if (s.kind === 'control' && s.ctl?.type === 'button' && !s.text) return 'Κουμπί';
  return s.text || '';
}
const ctlItems = (s) => { const r = s.ctl?.range ? readRef(S.wb, s.ctl.range) : { vals: [] }; return r.vals.map((v) => (v == null ? '' : typeof v === 'number' ? String(+v.toPrecision(12)) : String(v))); };
const linkValue = (s) => { if (!s.ctl?.link) return undefined; return readRef(S.wb, s.ctl.link).vals?.[0]; };

/* ---------- απεικόνιση (HTML/SVG) ---------- */
function svgShape(s, w, h) {
  const { path, extra } = geometry(s.geom || 'rect', w, h, s.pts); const line = isLine(s.geom); const lw = s.line ? Math.max(0.5, (s.lineW || 1) * 96 / 72) : 0;
  const id = 'm' + Math.random().toString(36).slice(2, 7);
  const marker = line && (s.arrowEnd || s.arrowStart) ? `<defs><marker id="${id}" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="4" markerHeight="4" orient="auto-start-reverse"><path d="M0 0L10 5L0 10z" fill="${s.line || '#000'}"/></marker></defs>` : '';
  const dash = s.dash === 'dot' ? `stroke-dasharray="${lw} ${lw * 2}"` : s.dash === 'dash' ? `stroke-dasharray="${lw * 4} ${lw * 3}"` : '';
  const shadow = s.shadow && !line ? `<path d="${toSvgPath(path)}" transform="translate(3 3)" fill="rgba(0,0,0,.25)"/>` : '';
  const W = Math.max(1, w); const H = Math.max(1, h);
  return `<svg class="shp-svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" overflow="visible">${marker}${shadow}<path d="${toSvgPath(path)}" fill="${line || !s.fill ? 'none' : s.fill}"${s.alpha != null ? ` fill-opacity="${s.alpha}"` : ''} stroke="${s.line || 'none'}" stroke-width="${lw}" ${dash} stroke-linejoin="round"${line && s.arrowEnd ? ` marker-end="url(#${id})"` : ''}${line && s.arrowStart ? ` marker-start="url(#${id})"` : ''}/>${extra && s.line ? `<path d="${toSvgPath(extra)}" fill="none" stroke="${s.line}" stroke-width="${lw}"/>` : ''}</svg>`;
}
function textHtml(s, t) {
  const f = s.font || {};
  const st = `font-size:${((f.size || 11) * 96) / 72}px;color:${f.color || '#000'};${f.b ? 'font-weight:700;' : ''}${f.i ? 'font-style:italic;' : ''}${f.u ? 'text-decoration:underline;' : ''}${f.name ? `font-family:'${esc(f.name)}',Calibri,Carlito,sans-serif;` : ''}text-align:${s.align === 'l' ? 'left' : s.align === 'r' ? 'right' : 'center'};justify-content:${s.valign === 't' ? 'flex-start' : s.valign === 'b' ? 'flex-end' : 'center'}`;
  return `<div class="shp-text" style="${st}"><div class="shp-tin">${esc(t)}</div></div>`;
}
function innerHtml(s) {
  const w = s.w; const h = s.h;
  if (s.kind === 'image') return `<img class="shp-img" src="${mediaUrl(s.media)}" draggable="false" alt="${esc(s.alt || '')}" style="width:${w}px;height:${h}px;${s.line ? `outline:${(s.lineW || 1) * 96 / 72}px solid ${s.line};outline-offset:-${(s.lineW || 1) * 96 / 72}px` : ''}">`;
  if (s.kind === 'smartart') return smartChildren(s).map((c) => `<div class="shp-child" style="left:${c.x}px;top:${c.y}px;width:${c.w}px;height:${c.h}px;${c.rot ? `transform:rotate(${c.rot}deg)${c.flipH ? ' scaleX(-1)' : ''};` : c.flipH ? 'transform:scaleX(-1);' : ''}">${svgShape(c, c.w, c.h)}${c.text ? textHtml(c, c.text) : ''}</div>`).join('');
  if (s.kind === 'control') return controlHtml(s);
  return svgShape(s, w, h) + (isLine(s.geom) ? '' : textHtml(s, shapeText(s)));
}
function controlHtml(s) {
  const c = s.ctl || {}; const t = esc(shapeText(s)); const lv = linkValue(s);
  switch (c.type) {
    case 'button': return `<button class="ctl ctl-btn" tabindex="-1">${t}</button>`;
    case 'checkbox': { const on = c.link ? lv === true || lv === 1 : !!c.checked; return `<label class="ctl ctl-chk"><span class="ctl-box${on ? ' on' : ''}"></span><span>${t}</span></label>`; }
    case 'option': { const on = optionOn(s, lv); return `<label class="ctl ctl-chk"><span class="ctl-radio${on ? ' on' : ''}"></span><span>${t}</span></label>`; }
    case 'combo': { const items = ctlItems(s); const v = c.link ? +lv || 0 : c.val || 0; return `<select class="ctl ctl-combo" tabindex="-1"><option value="0"></option>${items.map((x, i) => `<option value="${i + 1}"${v === i + 1 ? ' selected' : ''}>${esc(x)}</option>`).join('')}</select>`; }
    case 'list': { const items = ctlItems(s); const v = c.link ? +lv || 0 : c.val || 0; return `<select class="ctl ctl-list" size="${Math.max(2, Math.floor(s.h / 17))}" tabindex="-1">${items.map((x, i) => `<option value="${i + 1}"${v === i + 1 ? ' selected' : ''}>${esc(x)}</option>`).join('')}</select>`; }
    case 'spin': return `<div class="ctl ctl-spin"><button data-d="1" tabindex="-1">▲</button><button data-d="-1" tabindex="-1">▼</button></div>`;
    case 'scroll': { const v = c.link ? +lv || 0 : c.val || 0; const vert = s.h > s.w; return `<input class="ctl ctl-scroll${vert ? ' vert' : ''}" type="range" min="${c.min ?? 0}" max="${c.max ?? 100}" step="${c.inc ?? 1}" value="${v}" tabindex="-1">`; }
    case 'label': return `<div class="ctl ctl-label">${t}</div>`;
    case 'group': return `<fieldset class="ctl ctl-group"><legend>${t}</legend></fieldset>`;
    default: return '';
  }
}
function optionOn(s, lv) {
  const grp = shapes().filter((x) => x.kind === 'control' && x.ctl?.type === 'option' && (x.ctl.link || '') === (s.ctl.link || ''));
  if (s.ctl.link) return +lv === grp.indexOf(s) + 1; return !!s.ctl.checked;
}

/* ---------- στρώση ---------- */
function ensureLayer() { if (!layer) { layer = document.createElement('div'); layer.className = 'shape-layer'; $('#gridWrap').appendChild(layer); } return layer; }
onAfterDraw(() => { if (S.wb) layout(); });
export function layout() {
  const L = ensureLayer(); const V = view(); const z = S.zoom;
  L.style.left = V.hw + 'px'; L.style.top = V.hh + 'px'; L.style.width = Math.max(0, V.W - V.hw) + 'px'; L.style.height = Math.max(0, V.H - V.hh) + 'px';
  const list = shapes(); const keep = new Set();
  list.forEach((s, i) => {
    keep.add(s.id); let e = cache.get(s.id);
    if (!e) { e = makeEl(s); cache.set(s.id, e); }
    if (e.el.parentElement !== L || e.el !== L.children[i]) L.insertBefore(e.el, L.children[i] || null);
    if (e.drag) return;
    const rc = cellRect(Math.min(s.anchor.r, MAX_ROWS - 1), Math.min(s.anchor.c, MAX_COLS - 1));
    const x = rc.x + (s.anchor.dx || 0) * z - V.hw; const y = rc.y + (s.anchor.dy || 0) * z - V.hh;
    Object.assign(e.el.style, { left: x + 'px', top: y + 'px', width: s.w * z + 'px', height: s.h * z + 'px', transform: `${s.rot ? `rotate(${s.rot}deg)` : ''}` });
    e.el.classList.toggle('sel', S.shapeSel === s.id); e.el.classList.toggle('ctl', s.kind === 'control'); e.el.classList.toggle('line', isLine(s.geom));
    const key = `${ver}|${JSON.stringify(s)}`;
    if (e.key !== key && editing?.id !== s.id) { e.key = key; e.inner.innerHTML = innerHtml(s); e.inner.style.width = s.w + 'px'; e.inner.style.height = s.h + 'px'; e.inner.style.transform = `scale(${s.flipH ? -1 : 1},${s.flipV ? -1 : 1})`; }
    e.scaler.style.transform = `scale(${z})`;
  });
  for (const [id, e] of cache) if (!keep.has(id)) { e.el.remove(); cache.delete(id); }
}
function makeEl(s) {
  const el = document.createElement('div'); el.className = 'shp'; el.dataset.id = s.id;
  el.innerHTML = `<div class="shp-scale"><div class="shp-in"></div></div><span class="shp-rot" data-h="rot"></span>${['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'].map((k) => `<span class="ch-h ch-${k}" data-h="${k}"></span>`).join('')}`;
  const e = { el, scaler: el.firstElementChild, inner: el.querySelector('.shp-in'), key: null };
  el.addEventListener('mousedown', (ev) => onDown(ev, s.id));
  el.addEventListener('dblclick', (ev) => { const x = byId(s.id); if (!x) return; ev.preventDefault(); ev.stopPropagation(); if (x.kind === 'smartart') return smartTextDialog(); if (x.kind === 'shape' || x.kind === 'textbox') startText(x.id); if (x.kind === 'image') return altTextDialog(); });
  el.addEventListener('contextmenu', (ev) => { ev.preventDefault(); ev.stopPropagation(); select(s.id); contextMenu(ev.clientX, ev.clientY); });
  el.addEventListener('change', (ev) => onControlChange(ev, s.id));
  el.addEventListener('input', (ev) => { if (ev.target.classList.contains('ctl-scroll')) onControlChange(ev, s.id); });
  return e;
}
const byId = (id) => shapes().find((x) => x.id === id);
export function select(id) { if (S.shapeSel === id) return; if (editing) endText(true); S.shapeSel = id; if (id && S.chartSel) commands.chartDeselect?.(); refreshTab(); layout(); }

/* ---------- ποντίκι ---------- */
function onDown(ev, id) {
  const s = byId(id); if (!s || ev.button !== 0) return;
  if (editing?.id === id && ev.target.closest('.shp-text')) return; // επιλογή κειμένου μέσα στο σχήμα
  // στοιχεία ελέγχου: απλό κλικ = χρήση· Ctrl+κλικ ή δεξί κλικ = επιλογή (όπως στο Excel)
  if (s.kind === 'control' && !ev.ctrlKey && S.shapeSel !== id && !ev.target.dataset.h) { ev.stopPropagation(); return controlClick(ev, s); }
  if (s.macro && !ev.ctrlKey && S.shapeSel !== id && s.kind !== 'control') { ev.preventDefault(); ev.stopPropagation(); import('./macros.js').then((m) => m.runMacro(s.macro)); return; }
  ev.preventDefault(); ev.stopPropagation(); if (S.editing) return;
  select(id); $('#cellInput').focus({ preventScroll: true });
  startDrag(ev, id, ev.target.dataset.h || 'move');
}
function startDrag(ev, id, mode) {
  const s = byId(id); const e = cache.get(id); const z = S.zoom;
  const start = { x: ev.clientX, y: ev.clientY, l: parseFloat(e.el.style.left), t: parseFloat(e.el.style.top), w: s.w * z, h: s.h * z, rot: s.rot || 0 };
  const r0 = e.el.getBoundingClientRect(); const cx = r0.left + r0.width / 2; const cy = r0.top + r0.height / 2;
  const keepRatio = s.kind === 'image' || s.kind === 'smartart'; let moved = false; let rot = start.rot;
  const mv = (m) => {
    const dx = m.clientX - start.x; const dy = m.clientY - start.y; if (!moved && Math.abs(dx) + Math.abs(dy) < 3) return; moved = true; e.drag = true;
    if (mode === 'rot') { rot = Math.round((Math.atan2(m.clientY - cy, m.clientX - cx) * 180) / Math.PI + 90); if (m.shiftKey) rot = Math.round(rot / 15) * 15; rot = (rot + 360) % 360; e.el.style.transform = `rotate(${rot}deg)`; return; }
    let { l, t, w, h } = start;
    if (mode === 'move') { l += dx; t += dy; }
    else {
      const a = (-(start.rot) * Math.PI) / 180; const ldx = dx * Math.cos(a) - dy * Math.sin(a); const ldy = dx * Math.sin(a) + dy * Math.cos(a); // κίνηση στο σύστημα του σχήματος
      if (mode.includes('e')) w = start.w + ldx; if (mode.includes('s')) h = start.h + ldy; if (mode.includes('w')) w = start.w - ldx; if (mode.includes('n')) h = start.h - ldy;
      const min = isLine(s.geom) ? 1 : 8; w = Math.max(min, w); h = Math.max(min, h);
      if ((keepRatio || m.shiftKey) && mode.length === 2) { const k = Math.max(w / start.w, h / start.h); w = start.w * k; h = start.h * k; }
      if (mode.includes('w')) l = start.l + start.w - w; if (mode.includes('n')) t = start.t + start.h - h;
    }
    Object.assign(e.el.style, { left: l + 'px', top: t + 'px', width: w + 'px', height: h + 'px' });
    if (mode !== 'move') { const w0 = w / z; const h0 = h / z; const tmp = { ...s, w: w0, h: h0 }; e.inner.innerHTML = innerHtml(tmp); e.inner.style.width = w0 + 'px'; e.inner.style.height = h0 + 'px'; }
  };
  const up = () => {
    removeEventListener('mousemove', mv); removeEventListener('mouseup', up); e.drag = false; if (!moved) return;
    if (mode === 'rot') { update('Περιστροφή', (x) => { x.rot = rot || undefined; }); return; }
    const V = view(); const l = parseFloat(e.el.style.left) + V.hw; const t = parseFloat(e.el.style.top) + V.hh; const w = parseFloat(e.el.style.width) / z; const h = parseFloat(e.el.style.height) / z;
    const pos = anchorAt(l, t);
    update(mode === 'move' ? 'Μετακίνηση' : 'Αλλαγή μεγέθους', (x) => { x.anchor = pos; x.w = Math.round(w * 100) / 100; x.h = Math.round(h * 100) / 100; });
  };
  addEventListener('mousemove', mv); addEventListener('mouseup', up);
}
function anchorAt(l, t) { const V = view(); const z = S.zoom; const hh = hit(Math.max(V.hw + 1, l), Math.max(V.hh + 1, t)); const r = hh.r ?? 0; const c = hh.c ?? 0; const rc = cellRect(r, c); return { r, c, dx: Math.max(0, Math.round(((l - rc.x) / z) * 100) / 100), dy: Math.max(0, Math.round(((t - rc.y) / z) * 100) / 100) }; }
// κλικ εκτός σχήματος: αποεπιλογή
document.addEventListener('pointerdown', (e) => { if (S.shapeSel && !e.target.closest('.shp') && !e.target.closest('.ribbon,.menu,dialog,.tabs,[data-tab],.side')) select(null); }, true);

/* ---------- αλλαγές με αναίρεση ---------- */
export function update(label, fn, id = S.shapeSel) { if (denied('objects')) { layout(); return; } S.doc.part(label, S.si, 'shapes', () => { const x = sheet().shapes.find((q) => q.id === id); if (x) fn(x); }, snapSel()); ver++; render(); refreshTab(); }
function setAll(label, fn) { update(label, fn); }
export function addShape(s, label = 'Εισαγωγή σχήματος') {
  if (denied('objects')) return null;
  s.id = s.id || newId(); s.name = s.name || `${{ image: 'Εικόνα', textbox: 'Πλαίσιο κειμένου', smartart: 'Γραφικό SmartArt', control: 'Στοιχείο ελέγχου' }[s.kind] || 'Σχήμα'} ${shapes().length + 1}`;
  S.doc.part(label, S.si, 'shapes', () => { sheet().shapes = [...(sheet().shapes || []), s]; }, snapSel());
  if (S.doc.readOnly) return null; S.shapeSel = s.id; ver++; render(); refreshTab(); return s;
}
export function deleteShape() { const id = S.shapeSel; if (!id || denied('objects')) return; S.doc.part('Διαγραφή', S.si, 'shapes', () => { sheet().shapes = sheet().shapes.filter((x) => x.id !== id); }, snapSel()); S.shapeSel = null; render(); refreshTab(); $('#cellInput').focus(); }
function reorder(dir) { const id = S.shapeSel; if (!id) return; S.doc.part(dir > 0 ? 'Μεταφορά μπροστά' : 'Μεταφορά πίσω', S.si, 'shapes', () => { const a = [...sheet().shapes]; const i = a.findIndex((x) => x.id === id); const [x] = a.splice(i, 1); const j = dir === 2 ? a.length : dir === -2 ? 0 : Math.max(0, Math.min(a.length, i + dir)); a.splice(j, 0, x); sheet().shapes = a; }, snapSel()); ver++; render(); }

/* ---------- πληκτρολόγιο, πρόχειρο ---------- */
let clip = null;
document.addEventListener('keydown', (e) => {
  if (!S.shapeSel || editing || document.querySelector('dialog[open]') || (/INPUT|SELECT|TEXTAREA/.test(document.activeElement?.tagName) && document.activeElement.id !== 'cellInput')) return;
  const ctrl = e.ctrlKey || e.metaKey; const s = selectedShape(); if (!s) return;
  if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); e.stopImmediatePropagation(); deleteShape(); }
  else if (e.key === 'Escape') { e.preventDefault(); e.stopImmediatePropagation(); select(null); }
  else if (ctrl && e.key.toLowerCase() === 'c') { e.preventDefault(); e.stopImmediatePropagation(); copyShape(); }
  else if (ctrl && e.key.toLowerCase() === 'x') { e.preventDefault(); e.stopImmediatePropagation(); copyShape(); deleteShape(); }
  else if (ctrl && e.key.toLowerCase() === 'd') { e.preventDefault(); e.stopImmediatePropagation(); duplicate(); }
  else if (/^Arrow/.test(e.key)) { e.preventDefault(); e.stopImmediatePropagation(); const d = e.shiftKey ? 10 : 1; nudge(e.key === 'ArrowRight' ? d : e.key === 'ArrowLeft' ? -d : 0, e.key === 'ArrowDown' ? d : e.key === 'ArrowUp' ? -d : 0); }
  else if (e.key === 'F2' || (e.key === 'Enter' && !ctrl)) { if (s.kind === 'shape' || s.kind === 'textbox') { e.preventDefault(); e.stopImmediatePropagation(); startText(s.id); } }
  else if (!ctrl && !e.altKey && e.key.length === 1 && (s.kind === 'shape' || s.kind === 'textbox') && !isLine(s.geom)) { e.preventDefault(); e.stopImmediatePropagation(); startText(s.id, e.key); }
  else if (!ctrl && !e.altKey && e.key.length === 1) select(null);
}, true);
// κείμενο που φτάνει χωρίς keydown (π.χ. IME/επικόλληση χαρακτήρα): πηγαίνει στο επιλεγμένο σχήμα, όχι στο κελί
document.addEventListener('beforeinput', (e) => {
  const s = selectedShape(); if (!s || editing || e.target.id !== 'cellInput' || S.editing || !e.data) return;
  if ((s.kind === 'shape' || s.kind === 'textbox') && !isLine(s.geom)) { e.preventDefault(); e.stopImmediatePropagation(); startText(s.id, e.data); }
}, true);
function nudge(dx, dy) {
  update('Μετακίνηση', (x) => { const V = view(); const z = S.zoom; const rc = cellRect(x.anchor.r, x.anchor.c); x.anchor = anchorAt(rc.x + ((x.anchor.dx || 0) + dx) * z, rc.y + ((x.anchor.dy || 0) + dy) * z); void V; });
}
function copyShape() { const s = selectedShape(); if (!s) return; const marker = `​[σχήμα ${s.id}]`; clip = { json: JSON.stringify(s), marker, media: s.media ? S.wb.media[s.media] : null }; navigator.clipboard?.writeText(marker).catch(() => {}); toast('Αντιγράφηκε· πάτησε Ctrl+V για επικόλληση.', 1800); }
function duplicate() { const s = selectedShape(); if (!s) return; const c = JSON.parse(JSON.stringify(s)); c.id = null; c.name = null; c.anchor = { ...c.anchor, dx: (c.anchor.dx || 0) + 12, dy: (c.anchor.dy || 0) + 12 }; addShape(c, 'Διπλότυπο'); }
document.addEventListener('paste', (e) => {
  if (S.editing || editing) return; const t = e.clipboardData?.getData('text/plain') || '';
  // εικόνα από το πρόχειρο του συστήματος
  const file = [...(e.clipboardData?.files || [])].find((f) => /^image\//.test(f.type));
  if (file && !t.trim()) { e.preventDefault(); e.stopImmediatePropagation(); insertImageFile(file); return; }
  if (!clip || t !== clip.marker) return; e.preventDefault(); e.stopImmediatePropagation();
  const s = JSON.parse(clip.json); s.id = null; s.name = null; s.anchor = { r: S.sel.r, c: S.sel.c, dx: 0, dy: 0 };
  if (clip.media && s.media && !S.wb.media[s.media]) S.wb.media[s.media] = clip.media;
  addShape(s, 'Επικόλληση');
}, true);

/* ---------- κείμενο μέσα στο σχήμα ---------- */
function startText(id, first) {
  const s = byId(id); if (!s || denied('objects') || S.doc.readOnly) return S.doc.readOnly && S.doc.onBlocked?.();
  if (s.textLink) { toast(`Το κείμενο αυτού του σχήματος προέρχεται από το κελί ${s.textLink.slice(1)}. Άλλαξε την αναφορά από τη γραμμή τύπων.`, 3500); return; }
  select(id); const e = cache.get(id); if (!e) return; const box = e.inner.querySelector('.shp-tin'); if (!box) return;
  editing = { id }; e.el.classList.add('editing');
  box.contentEditable = 'plaintext-only'; if (box.contentEditable !== 'plaintext-only') box.contentEditable = 'true';
  if (first != null) box.textContent = (s.text || '') + first;
  box.focus(); const r = document.createRange(); r.selectNodeContents(box); r.collapse(false); const sel = getSelection(); sel.removeAllRanges(); sel.addRange(r);
  const key = (ev) => { ev.stopPropagation(); if (ev.key === 'Escape') { ev.preventDefault(); endText(true); } };
  box.addEventListener('keydown', key); box.addEventListener('blur', () => endText(true), { once: true }); editing.cleanup = () => box.removeEventListener('keydown', key); editing.box = box;
}
function endText(commit) {
  if (!editing) return; const { id, box, cleanup } = editing; editing = null; cleanup?.(); const e = cache.get(id); e?.el.classList.remove('editing');
  if (box) { box.contentEditable = 'false'; const t = box.innerText.replace(/\n$/, ''); const s = byId(id); if (commit && s && t !== (s.text || '')) update('Κείμενο σχήματος', (x) => { x.text = t; }, id); else { if (e) e.key = null; layout(); } }
  $('#cellInput').focus({ preventScroll: true });
}

/* ---------- στοιχεία ελέγχου ---------- */
function writeLink(s, val, label) {
  if (!s.ctl?.link) return false; const r = readRef(S.wb, s.ctl.link); if (r.si == null) { toast('Η σύνδεση κελιού δεν είναι έγκυρη.'); return true; }
  S.doc.change(label, () => S.doc.input(r.si, r.r1, r.c1, val), snapSel()); ver++; emit('changed'); render(); return true;
}
function controlClick(ev, s) {
  const c = s.ctl || {};
  if (c.type === 'button') { ev.preventDefault(); if (c.macro) import('./macros.js').then((m) => m.runMacro(c.macro)); else toast('Δεν έχει αντιστοιχιστεί μακροεντολή σε αυτό το κουμπί (δεξί κλικ → Αντιστοίχιση μακροεντολής).'); return; }
  if (c.type === 'checkbox') { ev.preventDefault(); const on = c.link ? !(linkValue(s) === true || linkValue(s) === 1) : !c.checked; if (!writeLink(s, on ? 'TRUE' : 'FALSE', 'Πλαίσιο ελέγχου')) update('Πλαίσιο ελέγχου', (x) => { x.ctl.checked = on || undefined; }, s.id); else update('Πλαίσιο ελέγχου', (x) => { x.ctl.checked = on || undefined; }, s.id); return; }
  if (c.type === 'option') {
    ev.preventDefault(); const grp = shapes().filter((x) => x.kind === 'control' && x.ctl?.type === 'option' && (x.ctl.link || '') === (c.link || '')); const idx = grp.indexOf(s) + 1;
    writeLink(s, String(idx), 'Κουμπί επιλογής'); S.doc.part('Κουμπί επιλογής', S.si, 'shapes', () => { for (const x of sheet().shapes) if (x.kind === 'control' && x.ctl?.type === 'option' && (x.ctl.link || '') === (c.link || '')) x.ctl.checked = x.id === s.id || undefined; }); ver++; render(); return;
  }
  if (c.type === 'spin') { const b = ev.target.closest('[data-d]'); if (!b) return; ev.preventDefault(); const cur = c.link ? +linkValue(s) || 0 : c.val || 0; const v = Math.max(c.min ?? 0, Math.min(c.max ?? 100, cur + (+b.dataset.d) * (c.inc ?? 1))); if (!writeLink(s, String(v), 'Κουμπί περιστροφής')) update('Κουμπί περιστροφής', (x) => { x.ctl.val = v; }, s.id); }
}
function onControlChange(ev, id) {
  const s = byId(id); if (!s || s.kind !== 'control') return; const c = s.ctl; const v = +ev.target.value || 0;
  const lbl = { combo: 'Σύνθετο πλαίσιο', list: 'Πλαίσιο λίστας', scroll: 'Γραμμή κύλισης' }[c.type]; if (!lbl) return;
  if (ev.type === 'input' && c.type === 'scroll') return; // η αλλαγή καταγράφεται στο «change»
  if (!writeLink(s, String(v), lbl)) update(lbl, (x) => { x.ctl.val = v; }, id);
}

/* ---------- εισαγωγή: σχεδίαση με το ποντίκι ---------- */
function drawMode(make, label) {
  if (denied('objects') || S.doc.readOnly) return S.doc.readOnly && S.doc.onBlocked?.();
  select(null); const wrap = $('#gridWrap'); const ov = document.createElement('div'); ov.className = 'draw-ov'; wrap.appendChild(ov);
  toast('Σύρε στο φύλλο για να σχεδιάσεις (κλικ για προεπιλεγμένο μέγεθος· Esc για ακύρωση).', 2500);
  const done = () => { ov.remove(); removeEventListener('keydown', key, true); };
  const key = (e) => { if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); done(); } };
  addEventListener('keydown', key, true);
  ov.addEventListener('mousedown', (e) => {
    e.preventDefault(); e.stopPropagation(); const r0 = wrap.getBoundingClientRect(); const x0 = e.clientX - r0.left; const y0 = e.clientY - r0.top;
    const rb = document.createElement('div'); rb.className = 'draw-rb'; ov.appendChild(rb);
    const mv = (m) => { const x1 = m.clientX - r0.left; const y1 = m.clientY - r0.top; Object.assign(rb.style, { left: Math.min(x0, x1) + 'px', top: Math.min(y0, y1) + 'px', width: Math.abs(x1 - x0) + 'px', height: Math.abs(y1 - y0) + 'px' }); };
    const up = (m) => {
      removeEventListener('mousemove', mv); removeEventListener('mouseup', up); done();
      const x1 = m.clientX - r0.left; const y1 = m.clientY - r0.top; const z = S.zoom; let w = Math.abs(x1 - x0) / z; let h = Math.abs(y1 - y0) / z;
      const s = make(); const line = isLine(s.geom); const click = w < 4 && h < 4;
      if (click) { w = s.w || (line ? 120 : 96); h = s.h || (line ? 0.01 : 96); }
      if (line && !click) { if ((x1 < x0) !== (y1 < y0)) s.flipH = true; w = Math.max(w, 0.01); h = Math.max(h, 0.01); }
      s.w = Math.round(Math.max(line ? 0.01 : 8, w)); s.h = Math.round(Math.max(line ? 0.01 : 8, h)) || 0.01;
      s.anchor = anchorAt(Math.min(x0, click ? x0 : x1), Math.min(y0, click ? y0 : y1));
      const res = addShape(s, label); if (res && (res.kind === 'textbox')) setTimeout(() => startText(res.id), 30);
    };
    addEventListener('mousemove', mv); addEventListener('mouseup', up);
  });
}
const SHAPE_CATS = [...new Set(PRESETS.map((p) => p[2]))];
const icon = (g) => { const s = newShape(g); const { path, extra } = geometry(g, 22, 18); return `<svg width="24" height="20" viewBox="-1 -1 24 20"><path d="${toSvgPath(path)}" fill="${isLine(g) ? 'none' : '#d7eadf'}" stroke="#2f6b47" stroke-width="1.2"/>${extra ? `<path d="${toSvgPath(extra)}" fill="none" stroke="#2f6b47" stroke-width="1.2"/>` : ''}${s.arrowEnd ? '<path d="M22 18 L16 17 L20 13z" fill="#2f6b47"/>' : ''}</svg>`; };
registerMenu('shapesMenu', () => SHAPE_CATS.flatMap((cat) => [{ header: cat }, { grid: PRESETS.filter((p) => p[2] === cat).map(([g, label]) => ({ html: icon(g), title: label, fn: () => drawMode(() => newShape(g), 'Εισαγωγή σχήματος') })), cols: 10 }]));

/* ---------- εικόνες ---------- */
const MIME = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp', svg: 'image/svg+xml' };
function pickImage() {
  if (denied('objects') || S.doc.readOnly) return S.doc.readOnly && S.doc.onBlocked?.();
  const inp = document.createElement('input'); inp.type = 'file'; inp.accept = 'image/png,image/jpeg,image/gif,image/bmp,image/webp';
  inp.onchange = () => { const f = inp.files?.[0]; if (f) insertImageFile(f); }; inp.click();
}
async function toPng(blobUrl) { const img = await loadImg(blobUrl); const c = document.createElement('canvas'); c.width = img.naturalWidth; c.height = img.naturalHeight; c.getContext('2d').drawImage(img, 0, 0); return c.toDataURL('image/png'); }
const loadImg = (src) => new Promise((res, rej) => { const i = new Image(); i.onload = () => res(i); i.onerror = () => rej(new Error('Η εικόνα δεν μπορεί να διαβαστεί.')); i.src = src; });
export async function insertImageFile(file, at) {
  try {
    if (file.size > 25 * 1024 * 1024) { toast('Η εικόνα είναι πολύ μεγάλη (όριο 25 MB).'); return; }
    let url = await new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(r.result); r.onerror = () => rej(r.error); r.readAsDataURL(file); });
    let mime = /^data:([^;]+);/.exec(url)?.[1] || file.type || 'image/png';
    if (!['image/png', 'image/jpeg', 'image/gif'].includes(mime)) { url = await toPng(url); mime = 'image/png'; } // BMP/WebP → PNG (αποθηκεύονται παντού)
    const img = await loadImg(url); const nw = img.naturalWidth || 100; const nh = img.naturalHeight || 100; const k = Math.min(1, 480 / nw, 360 / nh);
    const id = 'img' + Date.now().toString(36) + Math.random().toString(36).slice(2, 5); S.wb.media[id] = { mime, data: url.slice(url.indexOf(',') + 1) };
    addShape({ kind: 'image', media: id, w: Math.round(nw * k), h: Math.round(nh * k), nw, nh, alt: file.name ? file.name.replace(/\.[^.]+$/, '') : '', anchor: at || { r: S.sel.r, c: S.sel.c, dx: 0, dy: 0 } }, 'Εισαγωγή εικόνας');
  } catch (e) { toast(e.message || String(e)); }
}
// μεταφορά αρχείου εικόνας πάνω στο πλέγμα
document.addEventListener('drop', (e) => {
  const f = [...(e.dataTransfer?.files || [])].find((x) => /^image\//.test(x.type) || /\.(png|jpe?g|gif|bmp|webp)$/i.test(x.name)); if (!f || !e.target.closest?.('#gridWrap')) return;
  e.preventDefault(); e.stopImmediatePropagation(); const r = $('#gridWrap').getBoundingClientRect(); insertImageFile(f, anchorAt(e.clientX - r.left, e.clientY - r.top));
}, true);

/* ---------- SmartArt ---------- */
function smartPreview(lay, items, style, w = 150, h = 100) {
  return `<div class="sa-prev" style="width:${w}px;height:${h}px">${smartLayout(lay, items, w, h, style).map((c) => `<div class="shp-child" style="left:${c.x}px;top:${c.y}px;width:${c.w}px;height:${c.h}px;${c.rot ? `transform:rotate(${c.rot}deg);` : ''}">${svgShape({ ...c, lineW: 0.75 }, c.w, c.h)}</div>`).join('')}</div>`;
}
const SAMPLE = parseItems('Πρώτο\n\tΛεπτομέρεια\nΔεύτερο\nΤρίτο\nΤέταρτο');
async function smartArtDialog(edit) {
  if (!edit && (denied('objects') || S.doc.readOnly)) return S.doc.readOnly && S.doc.onBlocked?.();
  const cur = edit ? selectedShape() : null; let lay = cur?.layout || 'process'; let style = cur?.style || 'green';
  const cats = [...new Set(LAYOUTS.map((l) => l[2]))];
  const body = `<div class="sa-dlg"><div class="sa-gal">${cats.map((c) => `<div class="sa-cat">${c}</div>${LAYOUTS.filter((l) => l[2] === c).map(([id, name]) => `<button type="button" class="sa-item${id === lay ? ' on' : ''}" data-l="${id}" title="${name}">${smartPreview(id, id === 'hierarchy' ? parseItems('Διευθυντής\n\tΤμήμα Α\n\tΤμήμα Β\n\tΤμήμα Γ') : SAMPLE.slice(0, id === 'venn' ? 3 : 5), 'green', 96, 64)}<small>${name}</small></button>`).join('')}`).join('')}</div>
    <div class="sa-side"><label class="fld">Κείμενο (μία γραμμή ανά στοιχείο· Tab για υποστοιχείο)<textarea name="t" rows="9" class="sa-text">${esc(cur ? itemsToText(cur.items) : 'Βήμα 1\nΒήμα 2\nΒήμα 3')}</textarea></label>
    <label class="fld">Χρώματα<select name="style">${Object.entries(STYLE_NAMES).map(([k, v]) => `<option value="${k}"${k === style ? ' selected' : ''}>${v}</option>`).join('')}</select></label><div class="sa-big"></div></div></div>`;
  const res = await dialog({ title: cur ? 'Επεξεργασία γραφικού SmartArt' : 'Εισαγωγή γραφικού SmartArt', body, ok: cur ? 'OK' : 'Εισαγωγή', width: '760px', onOpen: (d) => {
    const ta = d.querySelector('.sa-text'); const big = d.querySelector('.sa-big'); const sel = d.querySelector('[name=style]');
    const refresh = () => { big.innerHTML = smartPreview(lay, parseItems(ta.value), sel.value, 240, 160); };
    d.querySelector('.sa-gal').addEventListener('click', (e) => { const b = e.target.closest('[data-l]'); if (!b) return; lay = b.dataset.l; d.querySelectorAll('.sa-item').forEach((x) => x.classList.toggle('on', x === b)); refresh(); });
    ta.addEventListener('input', refresh); sel.addEventListener('change', refresh);
    ta.addEventListener('keydown', (e) => { if (e.key === 'Tab') { e.preventDefault(); const s0 = ta.selectionStart; const ls = ta.value.lastIndexOf('\n', s0 - 1) + 1; if (e.shiftKey) { if (ta.value[ls] === '\t') { ta.value = ta.value.slice(0, ls) + ta.value.slice(ls + 1); ta.selectionStart = ta.selectionEnd = Math.max(ls, s0 - 1); } } else { ta.value = ta.value.slice(0, ls) + '\t' + ta.value.slice(ls); ta.selectionStart = ta.selectionEnd = s0 + 1; } refresh(); } });
    refresh();
  } });
  if (!res) return; const items = parseItems(res.t); if (!items.length) return toast('Γράψε τουλάχιστον ένα στοιχείο.');
  if (cur) { update('Επεξεργασία SmartArt', (x) => { x.layout = lay; x.items = items; x.style = res.style; }); return; }
  const size = lay === 'hierarchy' ? [520, 300] : lay === 'cycle' || lay === 'radial' || lay === 'venn' || lay === 'pyramid' ? [420, 320] : lay === 'vlist' ? [360, 260] : [520, 220];
  addShape({ kind: 'smartart', layout: lay, items, style: res.style, w: size[0], h: size[1], anchor: { r: S.sel.r, c: S.sel.c, dx: 4, dy: 4 } }, 'Εισαγωγή SmartArt');
}
const smartTextDialog = () => smartArtDialog(true);

/* ---------- στοιχεία ελέγχου φόρμας ---------- */
const CTL = [['button', 'Κουμπί', 'square', [96, 28]], ['checkbox', 'Πλαίσιο ελέγχου', 'square-check', [130, 22]], ['option', 'Κουμπί επιλογής', 'circle-dot', [130, 22]], ['combo', 'Σύνθετο πλαίσιο', 'chevron-down-square', [130, 22]], ['list', 'Πλαίσιο λίστας', 'list', [130, 86]], ['spin', 'Κουμπί περιστροφής', 'chevrons-up-down', [18, 34]], ['scroll', 'Γραμμή κύλισης', 'sliders-horizontal', [160, 18]], ['label', 'Ετικέτα', 'type', [100, 20]], ['group', 'Πλαίσιο ομάδας', 'square-dashed', [180, 110]]];
const CTL_TEXT = { button: 'Κουμπί', checkbox: 'Πλαίσιο ελέγχου', option: 'Κουμπί επιλογής', label: 'Ετικέτα', group: 'Πλαίσιο ομάδας' };
registerMenu('controlsMenu', () => [{ header: 'Στοιχεία ελέγχου φόρμας' }, ...CTL.map(([t, l, ic, [w, h]]) => ({ label: l, icon: ic, fn: () => drawMode(() => { const n = shapes().filter((x) => x.ctl?.type === t).length + 1; return { kind: 'control', w, h, ctl: { type: t, ...(t === 'spin' || t === 'scroll' ? { min: 0, max: 100, inc: 1, page: 10 } : {}), ...(t === 'combo' ? { lines: 8 } : {}) }, text: CTL_TEXT[t] ? `${CTL_TEXT[t]} ${n}` : '' }; }, 'Εισαγωγή στοιχείου ελέγχου') }))]);
const refText = (f) => (f ? String(f).replace(/^=/, '') : '');
function normRef(t) {
  t = String(t || '').trim().replace(/^=/, ''); if (!t) return undefined;
  const m = /^(.*)!(.+)$/.exec(t); const sheetName = m ? m[1] : quoteSheet(sheet().name); const a = (m ? m[2] : t).toUpperCase();
  const abs = a.replace(/\$?([A-Z]{1,3})\$?(\d+)/g, '$$$1$$$2'); return `=${sheetName}!${abs}`;
}
async function formatControlDialog() {
  const s = selectedShape(); if (!s || s.kind !== 'control') return; const c = s.ctl;
  const f = [];
  if (c.type === 'checkbox') f.push(`<fieldset><legend>Τιμή</legend><label class="rad"><input type="radio" name="checked" value="0"${!c.checked ? ' checked' : ''}> Χωρίς επιλογή</label><label class="rad"><input type="radio" name="checked" value="1"${c.checked ? ' checked' : ''}> Επιλεγμένο</label></fieldset>`);
  if (['combo', 'list'].includes(c.type)) f.push(`<label class="fld">Περιοχή εισόδου<input name="range" value="${esc(refText(c.range))}" placeholder="π.χ. $A$1:$A$10"></label>`);
  if (!['button', 'label', 'group'].includes(c.type)) f.push(`<label class="fld">Σύνδεση κελιού<input name="link" value="${esc(refText(c.link))}" placeholder="π.χ. $C$1"></label>`);
  if (c.type === 'combo') f.push(`<label class="fld">Γραμμές αναπτυσσόμενης λίστας<input name="lines" type="number" min="1" max="50" value="${c.lines || 8}"></label>`);
  if (['spin', 'scroll'].includes(c.type)) f.push(`<div class="fc-grid2"><label class="fld">Τρέχουσα τιμή<input name="val" type="number" value="${c.val || 0}"></label><label class="fld">Ελάχιστη τιμή<input name="min" type="number" value="${c.min ?? 0}"></label><label class="fld">Μέγιστη τιμή<input name="max" type="number" value="${c.max ?? 100}"></label><label class="fld">Βήμα αύξησης<input name="inc" type="number" min="1" value="${c.inc ?? 1}"></label></div>`);
  if (['button', 'checkbox', 'option', 'label', 'group'].includes(c.type)) f.push(`<label class="fld">Κείμενο<input name="text" value="${esc(s.text || '')}"></label>`);
  f.push(`<label class="fld">Μακροεντολή (κατά το κλικ)<input name="macro" value="${esc(c.macro || '')}" placeholder="όνομα μακροεντολής"></label>`);
  const r = await dialog({ title: 'Μορφοποίηση στοιχείου ελέγχου', body: f.join(''), width: '420px' }); if (!r) return;
  update('Μορφοποίηση στοιχείου ελέγχου', (x) => {
    const k = x.ctl; if ('link' in r) k.link = normRef(r.link); if ('range' in r) k.range = normRef(r.range); if ('lines' in r) k.lines = +r.lines || 8;
    for (const n of ['val', 'min', 'max', 'inc']) if (n in r) k[n] = +r[n] || 0; if ('checked' in r) k.checked = r.checked === '1' || undefined; if ('text' in r) x.text = r.text; k.macro = r.macro.trim() || undefined;
  });
}
async function assignMacroDialog() {
  const s = selectedShape(); if (!s) return; const M = await import('./macros.js'); const I = M.procList?.() || [];
  const cur = s.kind === 'control' ? s.ctl.macro : s.macro;
  const r = await dialog({ title: 'Αντιστοίχιση μακροεντολής', body: `<label class="fld">Όνομα μακροεντολής<input name="m" list="mlist" value="${esc(cur || '')}"><datalist id="mlist">${I.map((n) => `<option value="${esc(n)}">`).join('')}</datalist></label><p class="fc-note">Κενό για κατάργηση της αντιστοίχισης.</p>` });
  if (!r) return; update('Αντιστοίχιση μακροεντολής', (x) => { const v = r.m.trim() || undefined; if (x.kind === 'control') x.ctl.macro = v; else x.macro = v; });
}

/* ---------- διάλογοι ---------- */
async function altTextDialog() { const s = selectedShape(); if (!s) return; const r = await dialog({ title: 'Εναλλακτικό κείμενο', body: `<label class="fld">Περιγραφή (για αναγνώστες οθόνης)<textarea name="t" rows="4" style="width:360px">${esc(s.alt || '')}</textarea></label>` }); if (r) update('Εναλλακτικό κείμενο', (x) => { x.alt = r.t.trim() || undefined; }); }
async function sizeDialog() {
  const s = selectedShape(); if (!s) return; const cm = (px) => +(px * 2.54 / 96).toFixed(2);
  const r = await dialog({ title: 'Μέγεθος και ιδιότητες', body: `<div class="fc-grid2"><label class="fld">Ύψος (cm)<input name="h" type="number" step="0.01" value="${cm(s.h)}"></label><label class="fld">Πλάτος (cm)<input name="w" type="number" step="0.01" value="${cm(s.w)}"></label><label class="fld">Περιστροφή (°)<input name="rot" type="number" value="${s.rot || 0}"></label><label class="fld">Όνομα<input name="name" value="${esc(s.name || '')}"></label></div>${s.kind === 'shape' || s.kind === 'textbox' ? `<label class="fld">Κείμενο από κελί (προαιρετικό)<input name="link" value="${esc(refText(s.textLink))}" placeholder="π.χ. $A$1"></label>` : ''}` });
  if (!r) return; update('Μέγεθος', (x) => { const px = (v) => Math.max(1, (+v || 0) * 96 / 2.54); x.h = Math.round(px(r.h) * 100) / 100; x.w = Math.round(px(r.w) * 100) / 100; x.rot = ((+r.rot || 0) % 360 + 360) % 360 || undefined; x.name = r.name.trim() || x.name; if ('link' in r) x.textLink = normRef(r.link); });
}
function resetImage() { const s = selectedShape(); if (s?.kind !== 'image') return; update('Επαναφορά μεγέθους εικόνας', (x) => { const k = Math.min(1, 1600 / (x.nw || x.w)); x.w = Math.round((x.nw || x.w) * k); x.h = Math.round((x.nh || x.h) * k); delete x.rot; delete x.flipH; delete x.flipV; }); }

/* ---------- μενού περιβάλλοντος ---------- */
function contextMenu(x, y) {
  const s = selectedShape(); if (!s) return;
  const items = [{ label: 'Αποκοπή', icon: 'scissors', fn: () => { copyShape(); deleteShape(); } }, { label: 'Αντιγραφή', icon: 'copy', fn: copyShape }, { label: 'Διπλότυπο', icon: 'copy-plus', fn: duplicate, kbd: 'Ctrl+D' }, { label: 'Διαγραφή', icon: 'trash-2', fn: deleteShape }, '-'];
  if (s.kind === 'shape' || s.kind === 'textbox') items.push({ label: 'Επεξεργασία κειμένου', icon: 'type', fn: () => startText(s.id) });
  if (s.kind === 'smartart') items.push({ label: 'Επεξεργασία SmartArt…', icon: 'network', fn: smartTextDialog });
  if (s.kind === 'control') items.push({ label: 'Μορφοποίηση στοιχείου ελέγχου…', icon: 'settings-2', fn: formatControlDialog }, { label: 'Επεξεργασία κειμένου…', icon: 'type', fn: formatControlDialog });
  if (s.kind === 'image') items.push({ label: 'Επαναφορά μεγέθους', icon: 'rotate-ccw', fn: resetImage });
  items.push({ label: 'Μεταφορά στο προσκήνιο', icon: 'bring-to-front', fn: () => reorder(2) }, { label: 'Μεταφορά στο παρασκήνιο', icon: 'send-to-back', fn: () => reorder(-2) }, '-',
    { label: 'Αντιστοίχιση μακροεντολής…', icon: 'list-video', fn: assignMacroDialog }, { label: 'Εναλλακτικό κείμενο…', icon: 'text-quote', fn: altTextDialog }, { label: 'Μέγεθος και ιδιότητες…', icon: 'ruler', fn: sizeDialog });
  showMenu(x, y, items);
}

/* ---------- καρτέλα «Μορφή σχήματος» ---------- */
function refreshTab() {
  const s = selectedShape(); const tab = $('[data-tab="shapeFormat"]'); if (!tab) return;
  tab.hidden = !s; tab.textContent = s?.kind === 'image' ? 'Μορφή εικόνας' : s?.kind === 'smartart' ? 'Σχεδίαση SmartArt' : s?.kind === 'control' ? 'Στοιχείο ελέγχου' : 'Μορφή σχήματος';
  const panel = $('[data-panel="shapeFormat"]');
  if (!s) { if (tab.classList.contains('active')) { $$('.tab').forEach((x) => x.classList.toggle('active', x.dataset.tab === 'home')); $$('.panel').forEach((p) => { p.hidden = p.dataset.panel !== 'home'; }); } return; }
  if (!tab.classList.contains('active') && !tab.dataset.auto) { tab.dataset.auto = '1'; $$('.tab').forEach((x) => x.classList.toggle('active', x === tab)); $$('.panel').forEach((p) => { p.hidden = p.dataset.panel !== 'shapeFormat'; }); }
  for (const el of panel.querySelectorAll('[data-for]')) el.hidden = !el.dataset.for.split(' ').includes(s.kind === 'textbox' ? 'shape' : s.kind);
  const f = s.font || {}; const fs = $('#spFontSize'); if (fs) fs.value = String(f.size || 11);
  const tog = (cmd, v) => $$(`[data-cmd="${cmd}"]`).forEach((b) => b.classList.toggle('on', !!v));
  tog('spBold', f.b); tog('spItalic', f.i); tog('spShadow', s.shadow); tog('spAlignL', s.align === 'l'); tog('spAlignC', !s.align || s.align === 'ctr'); tog('spAlignR', s.align === 'r'); tog('spTop', s.valign === 't'); tog('spMid', !s.valign || s.valign === 'ctr'); tog('spBot', s.valign === 'b');
  const cm = (px) => (px * 2.54 / 96).toFixed(2); if ($('#spH')) { $('#spH').value = cm(s.h); $('#spW').value = cm(s.w); }
}
on('sheetChanged', () => { const t = $('[data-tab="shapeFormat"]'); if (t) delete t.dataset.auto; });
const colorMenu = (title, onPick, none = 'Χωρίς') => [{ header: title }, { palette: true, onPick, none }];
registerMenu('spFillMenu', () => colorMenu('Γέμισμα σχήματος', (c) => setAll('Γέμισμα', (x) => { x.fill = c || null; delete x.alpha; }), 'Χωρίς γέμισμα'));
registerMenu('spLineMenu', () => [...colorMenu('Περίγραμμα σχήματος', (c) => setAll('Περίγραμμα', (x) => { x.line = c || null; }), 'Χωρίς περίγραμμα'), '-',
  { label: 'Πάχος', icon: 'minus', sub: () => [0.25, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6].map((w) => ({ label: `${w} στ.`, fn: () => setAll('Πάχος περιγράμματος', (x) => { x.lineW = w; x.line ||= '#000000'; }) })) },
  { label: 'Παύλες', icon: 'more-horizontal', sub: () => [['', 'Συνεχής'], ['dash', 'Παύλες'], ['dot', 'Τελείες']].map(([d, l]) => ({ label: l, fn: () => setAll('Παύλες', (x) => { x.dash = d || undefined; }) })) },
  { label: 'Βέλη', icon: 'move-right', sub: () => [[0, 0, 'Χωρίς'], [0, 1, 'Βέλος στο τέλος'], [1, 0, 'Βέλος στην αρχή'], [1, 1, 'Και στα δύο άκρα']].map(([a, b, l]) => ({ label: l, fn: () => setAll('Βέλη', (x) => { x.arrowStart = !!a || undefined; x.arrowEnd = !!b || undefined; }) })) }]);
registerMenu('spColorMenu', () => colorMenu('Χρώμα κειμένου', (c) => setAll('Χρώμα κειμένου', (x) => { x.font = { ...(x.font || {}), color: c || '#000000' }; }), 'Αυτόματο'));
registerMenu('spRotateMenu', () => [{ label: 'Περιστροφή 90° δεξιά', icon: 'rotate-cw', fn: () => setAll('Περιστροφή', (x) => { x.rot = (((x.rot || 0) + 90) % 360) || undefined; }) }, { label: 'Περιστροφή 90° αριστερά', icon: 'rotate-ccw', fn: () => setAll('Περιστροφή', (x) => { x.rot = (((x.rot || 0) + 270) % 360) || undefined; }) }, { label: 'Κατακόρυφη αναστροφή', icon: 'flip-vertical', fn: () => setAll('Αναστροφή', (x) => { x.flipV = !x.flipV || undefined; }) }, { label: 'Οριζόντια αναστροφή', icon: 'flip-horizontal', fn: () => setAll('Αναστροφή', (x) => { x.flipH = !x.flipH || undefined; }) }]);
registerMenu('spChangeShape', () => SHAPE_CATS.filter((c) => c !== 'Γραμμές').flatMap((cat) => [{ header: cat }, { grid: PRESETS.filter((p) => p[2] === cat).map(([g, label]) => ({ html: icon(g), title: label, fn: () => setAll('Αλλαγή σχήματος', (x) => { x.geom = g; delete x.pts; }) })), cols: 10 }]));
registerMenu('saLayoutMenu', () => [{ grid: LAYOUTS.map(([id, name]) => ({ html: smartPreview(id, id === 'hierarchy' ? parseItems('Α\n\tΒ\n\tΓ') : SAMPLE.slice(0, id === 'venn' ? 3 : 4), 'green', 72, 48), title: name, fn: () => setAll('Διάταξη SmartArt', (x) => { x.layout = id; }) })), cols: 3 }]);
registerMenu('saColorMenu', () => Object.entries(STYLE_NAMES).map(([k, v]) => ({ html: `<span class="sa-sw">${STYLES[k].slice(0, 5).map((c) => `<i style="background:${c}"></i>`).join('')}</span> ${v}`, fn: () => setAll('Χρώματα SmartArt', (x) => { x.style = k; }) })));

Object.assign(commands, {
  insertPicture: pickImage, insertTextbox: () => drawMode(() => newTextbox(), 'Εισαγωγή πλαισίου κειμένου'), insertSmartArt: () => smartArtDialog(false), formatControl: formatControlDialog,
  spBold: () => setAll('Έντονα', (x) => { x.font = { ...(x.font || {}), b: !x.font?.b || undefined }; }), spItalic: () => setAll('Πλάγια', (x) => { x.font = { ...(x.font || {}), i: !x.font?.i || undefined }; }),
  spAlignL: () => setAll('Στοίχιση', (x) => { x.align = 'l'; }), spAlignC: () => setAll('Στοίχιση', (x) => { x.align = 'ctr'; }), spAlignR: () => setAll('Στοίχιση', (x) => { x.align = 'r'; }),
  spTop: () => setAll('Στοίχιση', (x) => { x.valign = 't'; }), spMid: () => setAll('Στοίχιση', (x) => { x.valign = 'ctr'; }), spBot: () => setAll('Στοίχιση', (x) => { x.valign = 'b'; }),
  spShadow: () => setAll('Σκιά', (x) => { x.shadow = !x.shadow || undefined; }), spFront: () => reorder(1), spBack: () => reorder(-1), spAltText: altTextDialog, spSize: sizeDialog, spReset: resetImage,
  spEditSmart: smartTextDialog, spAssignMacro: assignMacroDialog, spDelete: deleteShape, spEditText: () => { const s = selectedShape(); if (s) startText(s.id); },
});
export function initShapesTab() {
  $('#spFontSize')?.addEventListener('change', (e) => { setAll('Μέγεθος γραμματοσειράς', (x) => { x.font = { ...(x.font || {}), size: +e.target.value || 11 }; }); });
  for (const [id, k] of [['#spH', 'h'], ['#spW', 'w']]) $(id)?.addEventListener('change', (e) => { const v = Math.max(0.05, +e.target.value || 0) * 96 / 2.54; setAll('Μέγεθος', (x) => { if (x.kind === 'image' && x.nw) { const r = x.h / x.w; if (k === 'w') { x.w = v; x.h = v * r; } else { x.h = v; x.w = v / r; } } else x[k] = v; }); });
}
export function bump() { ver++; }
commands.shapeDeselect = () => select(null);
void showRibbonMenu; void colName;
