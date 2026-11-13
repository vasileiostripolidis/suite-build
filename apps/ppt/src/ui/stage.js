// Η διαφάνεια σε επεξεργασία: σχεδίαση, επιλογή, μετακίνηση, αλλαγή μεγέθους, περιστροφή, έξυπνοι οδηγοί, εισαγωγή σχημάτων.
import { S, $, on, emit, slide, selected, commands, toast } from './state.js';
import { animBadges } from './anims.js';
import { commentMarkers } from './comments.js';
import { drawSlide, neededHeight } from '../core/render.js';
import { isLine } from '../../../../shared/draw/shapes.js';
import { imageGetter } from './images.js';
import { startEdit, endEdit, editingId, editorEl } from './textedit.js';
import { showMenu } from './menus.js';
import { uid, emptyPara, phShape } from '../core/model.js';

const canvas = () => $('#slideCanvas'); const overlay = () => $('#overlay');
const images = imageGetter();
let raf = 0;
/** Ξανασχεδίαση (μία φορά ανά καρέ). */
export function renderStage() { if (raf) return; raf = requestAnimationFrame(() => { raf = 0; paint(); drawOverlay(); }); }
export function renderNow() { cancelAnimationFrame(raf); raf = 0; paint(); drawOverlay(); }

function paint() {
  const sl = slide(); if (!sl) return;
  const { w, h } = S.pres.size; const z = S.zoom; const dpr = window.devicePixelRatio || 1;
  const cv = canvas(); const st = $('#stage');
  const cw = Math.round(w * z); const ch = Math.round(h * z);
  st.style.width = cw + 'px'; st.style.height = ch + 'px';
  if (cv.width !== Math.round(cw * dpr) || cv.height !== Math.round(ch * dpr)) { cv.width = Math.round(cw * dpr); cv.height = Math.round(ch * dpr); cv.style.width = cw + 'px'; cv.style.height = ch + 'px'; }
  const ctx = cv.getContext('2d'); ctx.setTransform(dpr, 0, 0, dpr, 0, 0); ctx.clearRect(0, 0, cw, ch);
  drawSlide(ctx, S.pres, sl, { scale: z, images, edit: true, skipText: editingId(), skipCell: S.editing?.cell });
}

/* ---------- ζουμ ---------- */
export function fitZoom() {
  const wrap = $('#stageWrap'); if (!wrap || !S.pres) return;
  const pad = 36; const z = Math.min((wrap.clientWidth - pad) / S.pres.size.w, (wrap.clientHeight - pad) / S.pres.size.h);
  setZoom(Math.max(0.1, z), true);
}
export function setZoom(z, fit = false) {
  S.zoom = Math.max(0.1, Math.min(4, Math.round(z * 1000) / 1000)); S.fit = fit;
  $('#zoomRange').value = Math.round(S.zoom * 100); $('#zoomPct').textContent = Math.round(S.zoom * 100) + '%';
  if (S.editing) endEdit(true);
  renderNow();
}
new ResizeObserver(() => { if (S.fit && S.view === 'normal') fitZoom(); }).observe(document.documentElement);

/* ---------- συντεταγμένες ---------- */
export function toSlide(e) { const r = canvas().getBoundingClientRect(); return { x: (e.clientX - r.left) / S.zoom, y: (e.clientY - r.top) / S.zoom }; }
const rad = (d) => (d * Math.PI) / 180;
function toLocal(s, p) { const cx = s.x + s.w / 2; const cy = s.y + s.h / 2; const a = -rad(s.rot || 0); const dx = p.x - cx; const dy = p.y - cy; return { x: dx * Math.cos(a) - dy * Math.sin(a), y: dx * Math.sin(a) + dy * Math.cos(a) }; }
function fromLocal(s, l) { const cx = s.x + s.w / 2; const cy = s.y + s.h / 2; const a = rad(s.rot || 0); return { x: cx + l.x * Math.cos(a) - l.y * Math.sin(a), y: cy + l.x * Math.sin(a) + l.y * Math.cos(a) }; }
/** Άκρα γραμμής (λαμβάνοντας υπόψη τις αναστροφές). */
export function lineEnds(s) { const x1 = s.flipH ? s.x + s.w : s.x; const y1 = s.flipV ? s.y + s.h : s.y; const x2 = s.flipH ? s.x : s.x + s.w; const y2 = s.flipV ? s.y : s.y + s.h; return [{ x: x1, y: y1 }, { x: x2, y: y2 }]; }
function setLine(s, a, b) { s.x = Math.min(a.x, b.x); s.y = Math.min(a.y, b.y); s.w = Math.abs(b.x - a.x); s.h = Math.abs(b.y - a.y); s.flipH = a.x > b.x || undefined; s.flipV = a.y > b.y || undefined; s.rot = 0; }
function distSeg(p, a, b) { const dx = b.x - a.x; const dy = b.y - a.y; const L = dx * dx + dy * dy || 1; const t = Math.max(0, Math.min(1, ((p.x - a.x) * dx + (p.y - a.y) * dy) / L)); return Math.hypot(p.x - a.x - t * dx, p.y - a.y - t * dy); }
export function hitTest(p, shapes = slide().shapes) {
  const tol = 4 / S.zoom;
  for (let i = shapes.length - 1; i >= 0; i--) {
    const s = shapes[i];
    if (s.kind === 'sp' && isLine(s.geom)) { const [a, b] = lineEnds(s); if (distSeg(p, a, b) <= tol + (s.line?.w || 1) / 2) return s; continue; }
    const l = toLocal(s, p); if (Math.abs(l.x) <= s.w / 2 + tol && Math.abs(l.y) <= s.h / 2 + tol) return s;
  }
  return null;
}
/** Πλαίσιο που περικλείει το σχήμα (με την περιστροφή). */
export function bbox(s) {
  if (!s.rot) return { x: s.x, y: s.y, w: s.w, h: s.h };
  const pts = [[-1, -1], [1, -1], [1, 1], [-1, 1]].map(([a, b]) => fromLocal(s, { x: (a * s.w) / 2, y: (b * s.h) / 2 }));
  const xs = pts.map((p) => p.x); const ys = pts.map((p) => p.y); return { x: Math.min(...xs), y: Math.min(...ys), w: Math.max(...xs) - Math.min(...xs), h: Math.max(...ys) - Math.min(...ys) };
}

/* ---------- επιλογή ---------- */
export function select(ids, { add = false, toggle = false } = {}) {
  if (S.editing && !(ids.length === 1 && ids[0] === editingId())) endEdit(true);
  let sel = add ? [...S.sel] : [];
  for (const id of ids) { if (toggle && sel.includes(id)) sel = sel.filter((x) => x !== id); else if (!sel.includes(id)) sel.push(id); }
  S.sel = sel; S.tableCell = null; emit('selection'); renderStage();
}
on('slide', () => { S.sel = []; S.tableCell = null; emit('selection'); });

/* ---------- επικάλυψη: πλαίσια επιλογής, λαβές, οδηγοί ---------- */
let guides = []; let band = null; let preview = null;
function drawOverlay() {
  const ov = overlay(); if (!ov) return; const z = S.zoom;
  for (const el of [...ov.children]) if (!el.classList.contains('text-editor')) el.remove();
  if (S.grid) { const g = document.createElement('div'); g.className = 'gridlines'; g.style.inset = '40px'; const step = 36 * z; g.style.backgroundSize = `${step}px ${step}px`; ov.appendChild(g); }
  animBadges(ov, z); commentMarkers(ov, z);
  const sel = selected(); const single = sel.length === 1 ? sel[0] : null;
  for (const s of sel) {
    const line = s.kind === 'sp' && isLine(s.geom);
    if (line) {
      for (const [k, p] of lineEnds(s).entries()) { const hd = document.createElement('div'); hd.className = 'handle'; hd.dataset.h = k ? 'p2' : 'p1'; hd.dataset.id = s.id; hd.style.left = 40 + p.x * z + 'px'; hd.style.top = 40 + p.y * z + 'px'; ov.appendChild(hd); }
      continue;
    }
    const box = document.createElement('div'); box.className = 'sel-box' + (s === single ? ' main' : '') + (S.editing?.id === s.id ? ' edit' : '');
    Object.assign(box.style, { left: 40 + s.x * z + 'px', top: 40 + s.y * z + 'px', width: s.w * z + 'px', height: s.h * z + 'px', transform: s.rot ? `rotate(${s.rot}deg)` : '' });
    ov.appendChild(box);
    if (s !== single) continue;
    const H = { nw: [-1, -1], n: [0, -1], ne: [1, -1], e: [1, 0], se: [1, 1], s: [0, 1], sw: [-1, 1], w: [-1, 0] };
    for (const [k, [sx, sy]] of Object.entries(H)) {
      if (s.kind === 'table' && (k === 'n' || k === 's' || k === 'e' || k === 'w')) continue;
      const p = fromLocal(s, { x: (sx * s.w) / 2, y: (sy * s.h) / 2 }); const hd = document.createElement('div'); hd.className = 'handle'; hd.dataset.h = k; hd.dataset.id = s.id;
      hd.style.left = 40 + p.x * z + 'px'; hd.style.top = 40 + p.y * z + 'px'; ov.appendChild(hd);
    }
    if (s.kind !== 'table') {
      const top = fromLocal(s, { x: 0, y: -s.h / 2 }); const rp = fromLocal(s, { x: 0, y: -s.h / 2 - 22 / z });
      const rh = document.createElement('div'); rh.className = 'handle rot'; rh.dataset.h = 'rot'; rh.dataset.id = s.id; rh.title = 'Περιστροφή (Shift: ανά 15°)';
      rh.style.left = 40 + rp.x * z + 'px'; rh.style.top = 40 + rp.y * z + 'px'; ov.appendChild(rh);
      void top;
    }
  }
  for (const g of guides) { const d = document.createElement('div'); d.className = 'guide ' + g.dir; if (g.dir === 'v') Object.assign(d.style, { left: 40 + g.at * z + 'px', top: 40 + g.from * z + 'px', height: (g.to - g.from) * z + 'px' }); else Object.assign(d.style, { top: 40 + g.at * z + 'px', left: 40 + g.from * z + 'px', width: (g.to - g.from) * z + 'px' }); ov.appendChild(d); }
  if (band) { const d = document.createElement('div'); d.className = 'band'; Object.assign(d.style, { left: 40 + band.x * z + 'px', top: 40 + band.y * z + 'px', width: band.w * z + 'px', height: band.h * z + 'px' }); ov.appendChild(d); }
  if (preview) { const d = document.createElement('div'); d.className = 'band'; Object.assign(d.style, { left: 40 + preview.x * z + 'px', top: 40 + preview.y * z + 'px', width: preview.w * z + 'px', height: preview.h * z + 'px' }); ov.appendChild(d); }
}

/* ---------- έξυπνοι οδηγοί ---------- */
function snapMove(moving, dx, dy, alt) {
  guides = []; if (alt || !S.guides) return { dx, dy };
  const { w: W, h: H } = S.pres.size; const tol = 6 / S.zoom;
  const boxes = moving.map((m) => bbox({ ...m.orig, x: m.orig.x + dx, y: m.orig.y + dy }));
  const B = { x: Math.min(...boxes.map((b) => b.x)), y: Math.min(...boxes.map((b) => b.y)) }; B.w = Math.max(...boxes.map((b) => b.x + b.w)) - B.x; B.h = Math.max(...boxes.map((b) => b.y + b.h)) - B.y;
  const ids = new Set(moving.map((m) => m.id)); const others = slide().shapes.filter((s) => !ids.has(s.id)).map(bbox);
  const xs = [[0, 0, H], [W / 2, 0, H], [W, 0, H]]; const ys = [[0, 0, W], [H / 2, 0, W], [H, 0, W]];
  for (const o of others) { for (const x of [o.x, o.x + o.w / 2, o.x + o.w]) xs.push([x, o.y, o.y + o.h]); for (const y of [o.y, o.y + o.h / 2, o.y + o.h]) ys.push([y, o.x, o.x + o.w]); }
  let bx = null; for (const [x, f, t] of xs) for (const v of [B.x, B.x + B.w / 2, B.x + B.w]) { const d = x - v; if (Math.abs(d) <= tol && (!bx || Math.abs(d) < Math.abs(bx.d))) bx = { d, x, f, t }; }
  let by = null; for (const [y, f, t] of ys) for (const v of [B.y, B.y + B.h / 2, B.y + B.h]) { const d = y - v; if (Math.abs(d) <= tol && (!by || Math.abs(d) < Math.abs(by.d))) by = { d, y, f, t }; }
  if (bx) { dx += bx.d; guides.push({ dir: 'v', at: bx.x, from: Math.min(bx.f, B.y + (by?.d || 0)), to: Math.max(bx.t, B.y + B.h + (by?.d || 0)) }); }
  if (by) { dy += by.d; guides.push({ dir: 'h', at: by.y, from: Math.min(by.f, B.x + (bx?.d || 0)), to: Math.max(by.t, B.x + B.w + (bx?.d || 0)) }); }
  return { dx, dy };
}

/* ---------- ποντίκι ---------- */
let drag = null;
function onDown(e) {
  if (e.button === 2) return;
  if (e.target.closest('.text-editor')) return;
  const p = toSlide(e); const sl = slide();
  if (S.insert) { e.preventDefault(); drag = { mode: 'insert', start: p, p }; capture(e); return; }
  const hd = e.target.closest('.handle');
  if (hd) {
    e.preventDefault(); const s = sl.shapes.find((x) => x.id === hd.dataset.id); if (!s) return;
    if (S.editing) endEdit(true);
    drag = { mode: hd.dataset.h === 'rot' ? 'rotate' : /^p[12]$/.test(hd.dataset.h) ? 'line' : 'resize', h: hd.dataset.h, s, orig: structuredClone(s), start: p };
    capture(e); return;
  }
  const hit = hitTest(p);
  if (!hit) {
    if (S.editing) endEdit(true);
    if (!e.shiftKey && !e.ctrlKey) select([]);
    drag = { mode: 'band', start: p }; capture(e); return;
  }
  // κλικ σε εικόνα κενού συμβόλου κράτησης θέσης → εισαγωγή εικόνας
  if (hit.ph?.type === 'pic' && hit.kind === 'sp') { select([hit.id]); commands.insertImage({ into: hit.id }); return; }
  if (e.shiftKey || e.ctrlKey) { if (S.sel.includes(hit.id) && e.ctrlKey && !e.shiftKey) { drag = { mode: 'maybeToggle', hit, start: p }; capture(e); return; } select([hit.id], { add: true }); }
  else if (!S.sel.includes(hit.id)) select([hit.id]);
  const moving = selected().map((s) => ({ id: s.id, s, orig: structuredClone(s) }));
  drag = { mode: 'move', hit, start: p, moving, wasSelected: S.sel.includes(hit.id), t: Date.now() };
  capture(e);
}
function capture(e) { try { overlay().setPointerCapture(e.pointerId); } catch { /* */ } }
function onMove(e) {
  if (!drag) { overlay().style.cursor = S.insert ? 'crosshair' : hitTest(toSlide(e)) ? 'move' : 'default'; return; }
  const p = toSlide(e); const dx = p.x - drag.start.x; const dy = p.y - drag.start.y;
  if (drag.mode === 'maybeToggle') { if (Math.hypot(dx, dy) * S.zoom > 3) { drag = { mode: 'move', start: drag.start, moving: selected().map((s) => ({ id: s.id, s, orig: structuredClone(s) })) }; } else return; }
  if (drag.mode === 'move') {
    if (!drag.active && Math.hypot(dx, dy) * S.zoom < 3) return;
    drag.active = true; if (S.editing) endEdit(true);
    let ddx = dx; let ddy = dy; if (e.shiftKey) { if (Math.abs(dx) > Math.abs(dy)) ddy = 0; else ddx = 0; }
    ({ dx: ddx, dy: ddy } = snapMove(drag.moving, ddx, ddy, e.altKey));
    for (const m of drag.moving) { m.s.x = m.orig.x + ddx; m.s.y = m.orig.y + ddy; }
    drag.d = { dx: ddx, dy: ddy }; renderStage(); return;
  }
  if (drag.mode === 'band') { band = { x: Math.min(drag.start.x, p.x), y: Math.min(drag.start.y, p.y), w: Math.abs(dx), h: Math.abs(dy) }; drawOverlay(); return; }
  if (drag.mode === 'insert') { const sq = e.shiftKey; let w = dx; let h = dy; if (sq) { const m = Math.max(Math.abs(w), Math.abs(h)); w = Math.sign(w || 1) * m; h = Math.sign(h || 1) * m; } preview = { x: Math.min(drag.start.x, drag.start.x + w), y: Math.min(drag.start.y, drag.start.y + h), w: Math.abs(w), h: Math.abs(h) }; drag.box = { ...preview, x2: drag.start.x + w, y2: drag.start.y + h }; drawOverlay(); return; }
  if (drag.mode === 'rotate') {
    const s = drag.s; const c = { x: s.x + s.w / 2, y: s.y + s.h / 2 }; let a = (Math.atan2(p.y - c.y, p.x - c.x) * 180) / Math.PI + 90;
    if (e.shiftKey) a = Math.round(a / 15) * 15; s.rot = ((Math.round(a) % 360) + 360) % 360; drag.changed = true; renderStage(); return;
  }
  if (drag.mode === 'line') {
    const s = drag.s; const [a, b] = lineEnds(drag.orig); let np = p;
    const other = drag.h === 'p1' ? b : a;
    if (e.shiftKey) { const ang = Math.round(Math.atan2(p.y - other.y, p.x - other.x) / (Math.PI / 4)) * (Math.PI / 4); const L = Math.hypot(p.x - other.x, p.y - other.y); np = { x: other.x + L * Math.cos(ang), y: other.y + L * Math.sin(ang) }; }
    if (drag.h === 'p1') setLine(s, np, b); else setLine(s, a, np); drag.changed = true; renderStage(); return;
  }
  if (drag.mode === 'resize') {
    const s = drag.s; const o = drag.orig; const [sx, sy] = { nw: [-1, -1], n: [0, -1], ne: [1, -1], e: [1, 0], se: [1, 1], s: [0, 1], sw: [-1, 1], w: [-1, 0] }[drag.h];
    const L = toLocal(o, p); const center = e.ctrlKey; const min = 4 / S.zoom;
    const ax = center ? 0 : (-sx * o.w) / 2; const ay = center ? 0 : (-sy * o.h) / 2;
    let w = sx ? Math.max(min, (sx * (L.x - ax)) * (center ? 2 : 1)) : o.w; let h = sy ? Math.max(min, (sy * (L.y - ay)) * (center ? 2 : 1)) : o.h;
    const keep = e.shiftKey || o.lockAspect || $('#lockAspect')?.checked || (o.kind === 'pic' && sx && sy && !e.shiftKey);
    if (keep && sx && sy) { const k = Math.max(w / o.w, h / o.h); w = o.w * k; h = o.h * k; } else if (keep && sx) { h = o.h * (w / o.w); } else if (keep && sy) { w = o.w * (h / o.h); }
    const nc = center ? { x: 0, y: 0 } : { x: ax + (sx * w) / 2 + (sx ? 0 : 0), y: ay + (sy * h) / 2 };
    if (!sx) nc.x = 0; if (!sy) nc.y = 0;
    const g = fromLocal(o, nc); s.w = w; s.h = h; s.x = g.x - w / 2; s.y = g.y - h / 2;
    if (s.kind === 'table') { const k = h / o.h; s.table.rows.forEach((r, i) => { r.h = o.table.rows[i].h * k; }); }
    drag.changed = true; renderStage();
  }
}
function onUp(e) {
  const d = drag; drag = null; band = null; preview = null; guides = [];
  if (!d) return;
  try { overlay().releasePointerCapture(e.pointerId); } catch { /* */ }
  const p = toSlide(e);
  if (d.mode === 'maybeToggle') { select([d.hit.id], { add: true, toggle: true }); return; }
  if (d.mode === 'band') {
    if (d.start && Math.hypot(p.x - d.start.x, p.y - d.start.y) * S.zoom > 3) {
      const B = { x: Math.min(d.start.x, p.x), y: Math.min(d.start.y, p.y), x2: Math.max(d.start.x, p.x), y2: Math.max(d.start.y, p.y) };
      const ids = slide().shapes.filter((s) => { const b = bbox(s); return b.x >= B.x && b.y >= B.y && b.x + b.w <= B.x2 && b.y + b.h <= B.y2; }).map((s) => s.id);
      select(ids, { add: e.shiftKey || e.ctrlKey });
    } else renderStage();
    return;
  }
  if (d.mode === 'insert') { finishInsert(d, p, e); return; }
  if (d.mode === 'move') {
    if (!d.active) {
      // απλό κλικ: σε πλαίσιο κειμένου/σύμβολο κράτησης θέσης ξεκινά η επεξεργασία (όπως στο PowerPoint)
      const s = d.hit; if (s && !e.shiftKey && !e.ctrlKey && S.sel.length === 1 && canEditText(s) && (s.ph || s.textbox || d.wasSelected && s.text)) startEdit(s, { at: e });
      else renderStage();
      return;
    }
    const final = d.moving.map((m) => ({ id: m.id, x: m.s.x, y: m.s.y })); const copy = e.ctrlKey;
    for (const m of d.moving) { m.s.x = m.orig.x; m.s.y = m.orig.y; }
    S.hist.change(copy ? 'Αντιγραφή με σύρσιμο' : 'Μετακίνηση', () => {
      if (copy) { const sl = slide(); const ids = []; for (const f of final) { const o = sl.shapes.find((x) => x.id === f.id); const c = { ...structuredClone(o), id: uid('sh'), x: f.x, y: f.y }; delete c.ph; sl.shapes.push(c); ids.push(c.id); } S.sel = ids; }
      else for (const f of final) { const s = slide().shapes.find((x) => x.id === f.id); s.x = f.x; s.y = f.y; }
    });
    return;
  }
  if ((d.mode === 'resize' || d.mode === 'rotate' || d.mode === 'line') && d.changed) {
    const fin = structuredClone(d.s); Object.assign(d.s, structuredClone(d.orig));
    S.hist.change(d.mode === 'rotate' ? 'Περιστροφή' : 'Αλλαγή μεγέθους', () => {
      const s = slide().shapes.find((x) => x.id === fin.id); Object.assign(s, fin);
      if (s.text?.autofit === 'shape' && d.mode === 'resize') s.h = neededHeight(canvas().getContext('2d'), S.pres, slide(), s);
    });
  }
}
export const canEditText = (s) => s && s.kind === 'sp' && !isLine(s.geom) && s.ph?.type !== 'pic';

function finishInsert(d, p, e) {
  const ins = S.insert; S.insert = null; $('#stage').classList.remove('inserting');
  const b = d.box && (d.box.w > 4 / S.zoom || d.box.h > 4 / S.zoom) ? d.box : null;
  const sl = slide(); let shape;
  if (ins.kind === 'textbox') {
    shape = { id: uid('sh'), kind: 'sp', name: `Πλαίσιο κειμένου ${sl.shapes.length + 1}`, geom: 'rect', textbox: true, x: b ? b.x : p.x, y: b ? b.y : p.y, w: b ? Math.max(30, b.w) : 260, h: 40, fill: null, line: null, text: { paras: [emptyPara()], anchor: 't', inset: [7.2, 3.6, 7.2, 3.6], wrap: true, autofit: 'shape' } };
  } else {
    const geom = ins.geom; const line = isLine(geom);
    if (line) { const a = d.start; const z = b ? { x: d.box.x2, y: d.box.y2 } : { x: a.x + 144, y: a.y }; shape = { id: uid('sh'), kind: 'sp', name: `Γραμμή ${sl.shapes.length + 1}`, geom, x: 0, y: 0, w: 0, h: 0, fill: null, line: { color: 'accent1', w: 1.5, tail: geom === 'straightConnector1' || geom === 'lineDouble' || undefined, head: geom === 'lineDouble' || undefined } }; setLine(shape, a, z); if (geom === 'lineDouble') shape.geom = 'line'; }
    else shape = { id: uid('sh'), kind: 'sp', name: `${ins.name || 'Σχήμα'} ${sl.shapes.length + 1}`, geom, x: b ? b.x : p.x - 36, y: b ? b.y : p.y - 36, w: b ? b.w : 72, h: b ? b.h : 72, fill: 'accent1', line: { color: 'accent1/lm50000', w: 1 }, text: { paras: [emptyPara()], anchor: 'ctr', inset: [7.2, 3.6, 7.2, 3.6], wrap: true, autofit: 'none' }, def: { sz: 18, font: 'minor', color: 'bg1', algn: 'ctr', bullets: false } };
  }
  S.hist.change('Εισαγωγή σχήματος', () => { sl.shapes.push(shape); S.sel = [shape.id]; });
  emit('selection');
  if (ins.kind === 'textbox') setTimeout(() => startEdit(slide().shapes.find((s) => s.id === shape.id), { placeCaret: 'end' }), 0);
}
export function startInsert(ins) { if (S.editing) endEdit(true); S.insert = ins; $('#stage').classList.add('inserting'); toast(ins.kind === 'textbox' ? 'Κάντε κλικ ή σύρετε στη διαφάνεια για να δημιουργήσετε πλαίσιο κειμένου.' : 'Σύρετε στη διαφάνεια για να σχεδιάσετε το σχήμα (Shift: ίσες πλευρές).', 2600); }

function onDbl(e) {
  if (e.target.closest('.text-editor')) return;
  const p = toSlide(e); const s = hitTest(p); if (!s) return;
  if (s.kind === 'table') { const c = cellAt(s, p); if (c) { S.sel = [s.id]; startEdit(s, { cell: c, at: e }); } return; }
  if (s.kind === 'pic') { commands.changePicture?.(); return; }
  if (canEditText(s)) { select([s.id]); startEdit(s, { at: e }); }
}
export function cellAt(s, p) {
  const l = toLocal(s, p); const x = l.x + s.w / 2; const y = l.y + s.h / 2; const t = s.table;
  const sw = t.cols.reduce((a, b) => a + b, 0); const sh = t.rows.reduce((a, r) => a + r.h, 0); const kx = s.w / sw; const ky = Math.max(1, s.h / sh);
  let acc = 0; let c = 0; for (; c < t.cols.length; c++) { acc += t.cols[c] * kx; if (x < acc) break; }
  acc = 0; let r = 0; for (; r < t.rows.length; r++) { acc += t.rows[r].h * ky; if (y < acc) break; }
  return `${Math.min(r, t.rows.length - 1)},${Math.min(c, t.cols.length - 1)}`;
}

function onContext(e) {
  e.preventDefault(); if (e.target.closest('.text-editor')) { commands.textContextMenu?.(e); return; }
  const p = toSlide(e); const s = hitTest(p);
  if (s && !S.sel.includes(s.id)) select([s.id]);
  if (s) {
    showMenu(e.clientX, e.clientY, [
      { label: 'Αποκοπή', icon: 'scissors', cmd: 'cut', kbd: 'Ctrl+X' }, { label: 'Αντιγραφή', icon: 'copy', cmd: 'copy', kbd: 'Ctrl+C' }, { label: 'Επικόλληση', icon: 'clipboard-paste', cmd: 'paste', kbd: 'Ctrl+V' }, '-',
      canEditText(s) ? { label: 'Επεξεργασία κειμένου', icon: 'type', fn: () => startEdit(s, { placeCaret: 'end' }) } : null,
      s.kind === 'pic' ? { label: 'Αλλαγή εικόνας…', icon: 'image', cmd: 'changePicture' } : null,
      s.kind === 'table' ? { label: 'Εισαγωγή γραμμής κάτω', icon: 'between-horizontal-end', cmd: 'rowBelow' } : null,
      { label: 'Μεταφορά στο προσκήνιο', icon: 'bring-to-front', sub: () => [{ label: 'Μεταφορά στο προσκήνιο', cmd: 'bringToFront' }, { label: 'Μεταφορά μπροστά', cmd: 'bringForward' }] },
      { label: 'Μεταφορά στο παρασκήνιο', icon: 'send-to-back', sub: () => [{ label: 'Μεταφορά στο παρασκήνιο', cmd: 'sendToBack' }, { label: 'Μεταφορά πίσω', cmd: 'sendBackward' }] },
      '-', { label: 'Γέμισμα', icon: 'paint-bucket', sub: () => [{ palette: true, none: 'Χωρίς γέμισμα', onPick: (c) => commands.shapeFill(c) }] },
      { label: 'Περίγραμμα', icon: 'square-dashed', sub: () => [{ palette: true, none: 'Χωρίς περίγραμμα', onPick: (c) => commands.shapeLine(c) }] },
      { label: 'Εναλλακτικό κείμενο…', icon: 'message-square-text', cmd: 'altText' }, '-',
      { label: 'Διαγραφή', icon: 'trash-2', cmd: 'deleteSelection', kbd: 'Delete' },
    ]);
  } else {
    showMenu(e.clientX, e.clientY, [
      { label: 'Επικόλληση', icon: 'clipboard-paste', cmd: 'paste', kbd: 'Ctrl+V' }, '-',
      { label: 'Διάταξη', icon: 'layout-template', sub: () => commands.layoutItems() }, { label: 'Επαναφορά διαφάνειας', icon: 'rotate-ccw', cmd: 'resetSlide' }, '-',
      { label: 'Μορφοποίηση φόντου…', icon: 'paint-roller', cmd: 'formatBackground' }, { label: 'Νέα διαφάνεια', icon: 'file-plus-2', cmd: 'newSlide', kbd: 'Ctrl+M' },
      { label: S.grid ? 'Απόκρυψη πλέγματος' : 'Εμφάνιση πλέγματος', icon: 'grid-3x3', cmd: 'toggleGrid' },
    ]);
  }
}

export function initStage() {
  const ov = overlay();
  ov.addEventListener('pointerdown', onDown); ov.addEventListener('pointermove', onMove); ov.addEventListener('pointerup', onUp); ov.addEventListener('pointercancel', onUp);
  ov.addEventListener('dblclick', onDbl); ov.addEventListener('contextmenu', onContext);
  $('#stageWrap').addEventListener('pointerdown', (e) => { if (e.target === $('#stageWrap')) { if (S.editing) endEdit(true); select([]); } });
  $('#stageWrap').addEventListener('wheel', (e) => { if (e.ctrlKey) { e.preventDefault(); setZoom(S.zoom * (e.deltaY < 0 ? 1.1 : 1 / 1.1)); } }, { passive: false });
  on('changed', renderStage); on('slide', renderNow); on('selection', renderStage); on('imageLoaded', renderStage);
}
export { editorEl, phShape };
