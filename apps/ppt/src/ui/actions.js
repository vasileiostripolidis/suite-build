// Εντολές της κορδέλας και των μενού: διαφάνειες, σχήματα, κείμενο, σχεδίαση, μεταβάσεις, πίνακες, πρόχειρο.
import { S, $, $$, emit, on, slide, selected, commands, toast, esc, selectedSlides } from './state.js';
import { uid, newSlide, phShape, layoutOf, textDefaults, levelDefaults, emptyPara, textFrom, plainText, applyTheme, resize, SIZES, THEMES, PALETTES, resolveColor, newPresentation, isEmptyText } from '../core/model.js';
import { runStyle, bulletOf } from '../core/text.js';
import { drawSlide, neededHeight } from '../core/render.js';
import { PRESETS, geometry, toSvgPath, isLine } from '../../../../shared/draw/shapes.js';
import { registerMenu, closeMenus } from './menus.js';
import { dialog } from './dialogs.js';
import { startEdit, endEdit, isEditing, applyText, setParaProp, paraState, indentText, stepSize, caretStyle, editingId, restoreRange } from './textedit.js';
import { select, renderStage, startInsert, fitZoom, setZoom, bbox } from './stage.js';
import { goTo, renderThumbs, slideCanvas } from './thumbs.js';
import { startShow, previewTransition } from './show.js';
import { addImageFile } from './images.js';
import * as F from './files.js';
import { icons } from './icons.js';

const change = (label, fn, opts) => S.hist.change(label, fn, opts);
const ctx2d = () => document.createElement('canvas').getContext('2d');

/* ================= διαφάνειες ================= */
function insertSlideAfter(sl, at = S.cur + 1) { change('Νέα διαφάνεια', () => { S.pres.slides.splice(at, 0, sl); }); goTo(at); }
function nextLayoutId() { const cur = slide(); const L = cur ? layoutOf(S.pres, cur) : null; if (!L || L.type === 'title') return (S.pres.layouts.find((l) => l.type === 'obj') || S.pres.layouts[0]).id; return L.id; }
Object.assign(commands, {
  newSlide: (layoutId) => insertSlideAfter(newSlide(S.pres, typeof layoutId === 'string' ? layoutId : nextLayoutId())),
  // οι εντολές διαφανειών εφαρμόζονται σε όλες τις επιλεγμένες (Ctrl/Shift στη λίστα), όπως στο PowerPoint
  duplicateSlide: () => {
    const sel = selectedSlides(); const last = S.pres.slides.indexOf(sel.at(-1));
    const copies = sel.map((sl) => { const c = structuredClone(sl); c.id = uid('sl'); for (const x of c.shapes) x.id = uid('sh'); return c; });
    change(sel.length > 1 ? 'Διπλότυπο διαφανειών' : 'Διπλότυπο διαφάνειας', () => { S.pres.slides.splice(last + 1, 0, ...copies); });
    S.slideSel = copies.map((c) => c.id); goTo(last + 1, { keepSel: true });
  },
  deleteSlide: () => {
    if (S.editing) endEdit(true);
    const ids = new Set(selectedSlides().map((s) => s.id)); const first = S.pres.slides.findIndex((s) => ids.has(s.id));
    change(ids.size > 1 ? 'Διαγραφή διαφανειών' : 'Διαγραφή διαφάνειας', () => { S.pres.slides = S.pres.slides.filter((s) => !ids.has(s.id)); if (!S.pres.slides.length) S.pres.slides.push(newSlide(S.pres, (S.pres.layouts.find((l) => l.type === 'title') || S.pres.layouts[0]).id)); });
    goTo(Math.min(first, S.pres.slides.length - 1));
  },
  hideSlide: () => { const sel = selectedSlides(); const hide = !slide().hidden; change(hide ? 'Απόκρυψη διαφάνειας' : 'Εμφάνιση διαφάνειας', () => { for (const sl of sel) sl.hidden = hide || undefined; }); renderThumbs(true); },
  moveSlide: (d) => { const sel = selectedSlides(); const idx = sel.map((s) => S.pres.slides.indexOf(s)); const to = d < 0 ? Math.max(0, idx[0] - 1) : Math.min(S.pres.slides.length, idx.at(-1) + 2); commands.moveSlidesTo(to); },
  moveSlideTo: (f, t) => { if (f === t) return; change('Μετακίνηση διαφάνειας', () => { const [x] = S.pres.slides.splice(f, 1); S.pres.slides.splice(t, 0, x); }); goTo(t); },
  /** Μετακίνηση των επιλεγμένων διαφανειών πριν από τη θέση «to» (δείκτης στην αρχική σειρά). */
  moveSlidesTo: (to) => {
    const sel = selectedSlides(); const ids = new Set(sel.map((s) => s.id)); const cur = slide().id;
    const before = S.pres.slides.slice(0, to).filter((s) => !ids.has(s.id)).length;
    const order = S.pres.slides.filter((s) => !ids.has(s.id)); order.splice(before, 0, ...sel);
    if (order.every((s, i) => s === S.pres.slides[i])) return;
    change(sel.length > 1 ? 'Μετακίνηση διαφανειών' : 'Μετακίνηση διαφάνειας', () => { S.pres.slides = order; });
    S.slideSel = sel.length > 1 ? [...ids] : []; goTo(S.pres.slides.findIndex((s) => s.id === cur), { keepSel: sel.length > 1 });
  },
  copySlide: () => { const sel = selectedSlides(); S.slideClip = structuredClone(sel); toast(sel.length > 1 ? `Αντιγράφηκαν ${sel.length} διαφάνειες.` : 'Η διαφάνεια αντιγράφηκε.', 1500); },
  cutSlide: () => { commands.copySlide(); commands.deleteSlide(); },
  pasteSlide: () => {
    if (!S.slideClip) return; const list = (Array.isArray(S.slideClip) ? S.slideClip : [S.slideClip]).map((sl) => { const c = structuredClone(sl); c.id = uid('sl'); for (const x of c.shapes) x.id = uid('sh'); if (!S.pres.layouts.some((l) => l.id === c.layout)) c.layout = nextLayoutId(); return c; });
    const at = S.cur + 1; change('Επικόλληση διαφανειών', () => { S.pres.slides.splice(at, 0, ...list); }); S.slideSel = list.map((c) => c.id); goTo(at, { keepSel: true });
  },
  layoutItems: () => S.pres.layouts.map((L) => ({ label: L.name, checked: slide()?.layout === L.id, fn: () => changeLayout(L.id) })),
  resetSlide: () => {
    const list = selectedSlides();
    change('Επαναφορά διαφάνειας', () => { for (const sl of list) { const L = layoutOf(S.pres, sl);
      for (const lp of L.phs) {
        const s = sl.shapes.find((x) => x.ph && x.ph.type === lp.ph.type && (x.ph.idx || 0) === (lp.ph.idx || 0)) || sl.shapes.find((x) => x.ph && sameKind(x.ph.type, lp.ph.type) && !x._reset);
        if (s) { Object.assign(s, { x: lp.x, y: lp.y, w: lp.w, h: lp.h, rot: 0, fill: null, line: null, flipH: undefined, flipV: undefined }); s._reset = true; if (s.text) { s.text = { ...structuredClone(lp.text), paras: s.text.paras.map((p) => ({ runs: p.runs.map((r) => ({ t: r.t, br: r.br })), lvl: p.lvl })) }; } }
        else sl.shapes.push(phShape(lp));
      }
      for (const s of sl.shapes) delete s._reset;
    } });
  },
});
const sameKind = (a, b) => a === b || (/title|ctrTitle/.test(a) && /title|ctrTitle/.test(b));
export function changeLayout(id) {
  const L = S.pres.layouts.find((l) => l.id === id); if (!L) return;
  const list = selectedSlides().filter((x) => x.layout !== id); if (!list.length) return;
  change('Αλλαγή διάταξης', () => { for (const sl of list) relayout(sl, L, id); });
}
function relayout(sl, L, id) {
  {
    const olds = sl.shapes.filter((s) => s.ph); const used = new Set(); const out = sl.shapes.filter((s) => !s.ph);
    const pick = (lp) => { const cand = olds.filter((s) => !used.has(s) && (s.ph.type === lp.ph.type || sameKind(s.ph.type, lp.ph.type) || (lp.ph.type === 'body' && ['body', 'subTitle', 'obj'].includes(s.ph.type)) || (lp.ph.type === 'subTitle' && s.ph.type === 'body'))); return cand[0]; };
    const placed = [];
    for (const lp of L.phs) {
      const s = pick(lp);
      if (s) { used.add(s); Object.assign(s, { x: lp.x, y: lp.y, w: lp.w, h: lp.h, ph: { ...lp.ph }, name: lp.name }); if (s.text) s.text = { ...lp.text, paras: s.text.paras }; placed.push(s); }
      else placed.push(phShape(lp));
    }
    for (const s of olds) if (!used.has(s) && (s.kind !== 'sp' || !isEmptyText(s.text))) { delete s.ph; s.textbox = true; out.push(s); }
    sl.shapes = [...placed, ...out]; sl.layout = id;
  }
}
/** Μικρογραφία διάταξης (για τις συλλογές). */
function layoutCanvas(L, w = 120) {
  const fake = { id: 'tmp', layout: L.id, shapes: L.phs.map((lp) => ({ ...phShape(lp), text: lp.ph.type === 'pic' ? null : { ...lp.text, paras: [emptyPara()] } })) };
  const cv = document.createElement('canvas'); const dpr = devicePixelRatio || 1; const k = w / S.pres.size.w; cv.width = w * dpr; cv.height = Math.round(S.pres.size.h * k * dpr); cv.style.width = w + 'px'; cv.style.height = Math.round(S.pres.size.h * k) + 'px';
  const c = cv.getContext('2d'); c.setTransform(dpr, 0, 0, dpr, 0, 0); drawSlide(c, S.pres, fake, { scale: k, edit: true }); return cv;
}
function layoutGallery(onPick, current) {
  const g = document.createElement('div'); g.className = 'gal'; g.style.gridTemplateColumns = 'repeat(3, auto)';
  for (const L of S.pres.layouts) { const b = document.createElement('button'); b.className = 'gal-item' + (L.id === current ? ' on' : ''); b.appendChild(layoutCanvas(L)); const sp = document.createElement('span'); sp.textContent = L.name; b.appendChild(sp); b.addEventListener('mousedown', (e) => { e.preventDefault(); closeMenus(); onPick(L.id); }); g.appendChild(b); }
  return g;
}
registerMenu('newSlideMenu', () => [{ header: S.pres.theme.name }, { el: () => layoutGallery((id) => commands.newSlide(id)) }, '-', { label: 'Διπλότυπο επιλεγμένης διαφάνειας', icon: 'copy-plus', cmd: 'duplicateSlide' }, { label: 'Επαναχρησιμοποίηση διαφανειών από αρχείο…', icon: 'file-input', cmd: 'reuseSlides' }]);
registerMenu('layoutMenu', () => [{ header: S.pres.theme.name }, { el: () => layoutGallery(changeLayout, slide()?.layout) }]);

/* ================= σχήματα: επιλογή, διαγραφή, πρόχειρο ================= */
const byId = (id) => slide().shapes.find((s) => s.id === id);
Object.assign(commands, {
  selectAll: () => { if (isEditing()) return; select(slide().shapes.map((s) => s.id)); },
  deleteAny: () => { if (isEditing()) { document.execCommand('delete'); return; } if (S.sel.length) commands.deleteSelection(); else commands.deleteSlide(); },
  deleteSelection: () => { if (!S.sel.length) return; change('Διαγραφή', () => { const sl = slide(); sl.shapes = sl.shapes.filter((s) => !S.sel.includes(s.id)); S.sel = []; }); emit('selection'); },
  duplicate: () => {
    const sel = selected(); if (!sel.length) return; const ids = [];
    change('Διπλότυπο', () => { for (const s of sel) { const c = { ...structuredClone(s), id: uid('sh'), x: s.x + 12, y: s.y + 12 }; delete c.ph; if (c.kind === 'sp' && c.text) c.textbox = c.textbox || !!s.ph; slide().shapes.push(c); ids.push(c.id); } });
    select(ids);
  },
  copy: () => {
    if (isEditing()) { document.execCommand('copy'); return; }
    const sel = selected(); if (!sel.length) { commands.copySlide(); return; }
    const media = {}; for (const s of sel) for (const id of mediaIds(s)) media[id] = S.pres.media[id];
    const text = sel.map((s) => (s.kind === 'table' ? s.table.rows.map((r) => r.cells.map((c) => plainText(c.text)).join('\t')).join('\n') : plainText(s.text))).filter(Boolean).join('\n');
    S.clip = { shapes: structuredClone(sel), media, text, t: Date.now(), slide: slide().id };
    navigator.clipboard?.writeText(text || ' ').catch(() => {});
  },
  cut: () => { if (isEditing()) { document.execCommand('cut'); return; } if (!S.sel.length) { commands.cutSlide(); return; } commands.copy(); commands.deleteSelection(); },
  paste: async () => {
    if (isEditing()) { restoreRange(); try { const t = await navigator.clipboard.readText(); if (t) applyText('insert', t); } catch { toast('Χρησιμοποιήστε Ctrl+V για επικόλληση.'); } return; }
    try {
      const items = await navigator.clipboard.read();
      for (const it of items) { const ty = it.types.find((t) => t.startsWith('image/')); if (ty) { await commands.pasteImage(new File([await it.getType(ty)], 'image', { type: ty })); return; } }
      const t = await navigator.clipboard.readText().catch(() => '');
      if (S.clip && (t === S.clip.text || t === ' ' || !t)) { pasteShapes(); return; }
      if (t) { pasteText(t); return; }
    } catch { /* χωρίς πρόσβαση στο πρόχειρο */ }
    if (S.clip) pasteShapes();
  },
  pasteImage: async (file) => { if (!file) return; const { id, w, h } = await addImageFile(file); placeImage(id, w, h); },
});
function mediaIds(s) { const out = []; if (s.media) out.push(s.media); if (s.fill?.img) out.push(s.fill.img); return out; }
function pasteShapes() {
  const c = S.clip; const sameSlide = c.slide === slide().id; const ids = [];
  for (const [id, m] of Object.entries(c.media || {})) if (m && !S.pres.media[id]) S.pres.media[id] = m;
  change('Επικόλληση', () => { for (const s of c.shapes) { const n = { ...structuredClone(s), id: uid('sh') }; if (sameSlide) { n.x += 12; n.y += 12; } if (n.ph && slide().shapes.some((x) => x.ph && x.ph.type === n.ph.type && isEmptyText(x.text))) { const tgt = slide().shapes.find((x) => x.ph && x.ph.type === n.ph.type && isEmptyText(x.text)); tgt.text = n.text; ids.push(tgt.id); continue; } delete n.ph; if (n.kind === 'sp' && n.text) n.textbox = true; slide().shapes.push(n); ids.push(n.id); } });
  if (sameSlide) for (const s of c.shapes) { s.x += 12; s.y += 12; }
  select(ids);
}
function pasteText(t) {
  const sh = { id: uid('sh'), kind: 'sp', name: 'Πλαίσιο κειμένου', geom: 'rect', textbox: true, x: S.pres.size.w * 0.15, y: S.pres.size.h * 0.35, w: S.pres.size.w * 0.7, h: 40, fill: null, line: null, text: { paras: textFrom(t.replace(/\r\n?/g, '\n')), anchor: 't', inset: [7.2, 3.6, 7.2, 3.6], wrap: true, autofit: 'shape' } };
  sh.h = neededHeight(ctx2d(), S.pres, slide(), sh);
  change('Επικόλληση', () => { slide().shapes.push(sh); }); select([sh.id]);
}
document.addEventListener('paste', (e) => {
  if (isEditing() || e.target.closest?.('input, textarea, dialog') || S.view !== 'normal') return;
  const dt = e.clipboardData; if (!dt) return; e.preventDefault();
  const f = [...dt.files].find((x) => x.type.startsWith('image/')); if (f) { commands.pasteImage(f); return; }
  const t = dt.getData('text/plain');
  if (S.clip && (t === S.clip.text || t === ' ' || !t)) { pasteShapes(); return; }
  if (t) pasteText(t);
});

/* ================= εικόνες ================= */
function placeImage(id, pw, ph, into) {
  const W = S.pres.size.w; const H = S.pres.size.h; const target = into ? byId(into) : selected().find((s) => s.ph?.type === 'pic' || (s.ph && isEmptyText(s.text) && s.ph.type === 'body'));
  let box; const ar = pw / ph || 1;
  if (target) { const k = Math.min(target.w / pw, target.h / ph); box = { w: pw * k, h: ph * k }; box.x = target.x + (target.w - box.w) / 2; box.y = target.y + (target.h - box.h) / 2; }
  else { const k = Math.min(1, (W * 0.7) / (pw * 0.75), (H * 0.7) / (ph * 0.75)); box = { w: pw * 0.75 * k, h: pw * 0.75 * k / ar }; box.x = (W - box.w) / 2; box.y = (H - box.h) / 2; }
  const shape = { id: uid('sh'), kind: 'pic', name: `Εικόνα ${slide().shapes.length + 1}`, media: id, ...box, rot: 0, ph: target?.ph ? { ...target.ph } : undefined };
  change('Εισαγωγή εικόνας', () => { const sl = slide(); if (target) { const i = sl.shapes.indexOf(target); sl.shapes.splice(i, 1, shape); } else sl.shapes.push(shape); });
  select([shape.id]);
}
Object.assign(commands, {
  insertImage: async ({ into } = {}) => { const f = await F.pickImage(); if (!f) return; const { id, w, h } = await addImageFile(f); placeImage(id, w, h, into); },
  changePicture: async () => { const s = selected().find((x) => x.kind === 'pic'); if (!s) return; const f = await F.pickImage(); if (!f) return; const { id, w, h } = await addImageFile(f); change('Αλλαγή εικόνας', () => { s.media = id; s.crop = undefined; const k = Math.min(s.w / w, s.h / h); const nw = w * k; const nh = h * k; s.x += (s.w - nw) / 2; s.y += (s.h - nh) / 2; s.w = nw; s.h = nh; }); },
  screenshotHint: () => toast('Πατήστε Win+Shift+S για να πάρετε στιγμιότυπο και μετά Ctrl+V εδώ.', 5000),
});
/** Εικόνα που σύρθηκε στο παράθυρο. */
export async function dropImage(file) { const { id, w, h } = await addImageFile(file); placeImage(id, w, h); }

/* ================= μορφοποίηση κειμένου ================= */
/** Όλα τα «κείμενα» της επιλογής (σχήματα και κελιά πινάκων). */
function texts() {
  const out = [];
  for (const s of selected()) {
    if (s.kind === 'table') { for (const [r, row] of s.table.rows.entries()) for (const [c, cell] of row.cells.entries()) { if (S.tableCell && S.tableCell !== `${r},${c}` && S.tableCellOnly) continue; cell.text ||= { paras: [emptyPara()] }; out.push({ s, text: cell.text, def: { sz: 18, font: 'minor', color: r === 0 && s.table.style?.firstRow !== false ? 'bg1' : 'tx1', algn: 'l', bullets: false } }); } }
    else if (s.kind === 'sp' && !isLine(s.geom) && s.ph?.type !== 'pic') { s.text ||= { paras: [emptyPara()], anchor: 'ctr', inset: [7.2, 3.6, 7.2, 3.6], wrap: true, autofit: 'none' }; out.push({ s, text: s.text, def: textDefaults(S.pres, slide(), s) }); }
  }
  return out;
}
function eachRun(label, fn) { if (!S.sel.length) return; change(label, () => { for (const { text, def } of texts()) for (const p of text.paras) { for (const r of p.runs) fn(r, p, def); p.end = { ...(p.end || {}) }; fn(p.end, p, def); } }); }
function eachPara(label, fn) { if (!S.sel.length) return; change(label, () => { for (const { text, def } of texts()) for (const p of text.paras) fn(p, def); }); }
const allRuns = () => texts().flatMap(({ text, def }) => text.paras.flatMap((p) => p.runs.filter((r) => r.t).map((r) => runStyle(r, p, def, S.pres.theme))));
function toggle(prop, cmd) {
  if (isEditing()) { applyText(cmd); refreshRibbon(); return; }
  const on = allRuns().length && allRuns().every((r) => r[prop]); eachRun('Μορφοποίηση', (r) => { r[prop] = !on; if (prop === 'b') r.b = !on; else if (on) delete r[prop]; });
}
Object.assign(commands, {
  bold: () => toggle('b', 'bold'), italic: () => toggle('i', 'italic'), underline: () => toggle('u', 'underline'), strike: () => toggle('s', 'strike'),
  superscript: () => { if (isEditing()) applyText('superscript'); else eachRun('Εκθέτης', (r) => { r.sup = r.sup > 0 ? undefined : 30; }); },
  subscript: () => { if (isEditing()) applyText('subscript'); else eachRun('Δείκτης', (r) => { r.sup = r.sup < 0 ? undefined : -25; }); },
  fontName: (f) => { if (isEditing()) applyText('font', f); else eachRun('Γραμματοσειρά', (r) => { r.font = f; }); },
  fontSize: (sz) => { sz = +sz; if (!(sz > 0)) return; if (isEditing()) applyText('size', sz); else { eachRun('Μέγεθος γραμματοσειράς', (r) => { r.sz = sz; }); for (const t of texts()) if (t.text.autofit === 'norm') t.text.autofit = 'none'; } },
  fontGrow: () => { if (isEditing()) applyText('sizeBy', 1); else eachRun('Αύξηση μεγέθους', (r, p, def) => { r.sz = stepSize(r.sz ?? levelDefaults(def, p.lvl || 0).sz, 1); }); },
  fontShrink: () => { if (isEditing()) applyText('sizeBy', -1); else eachRun('Μείωση μεγέθους', (r, p, def) => { r.sz = stepSize(r.sz ?? levelDefaults(def, p.lvl || 0).sz, -1); }); },
  clearFormat: () => { if (isEditing()) applyText('clear'); else eachRun('Απαλοιφή μορφοποίησης', (r) => { for (const k of ['b', 'i', 'u', 's', 'sz', 'color', 'font', 'hl', 'sup']) delete r[k]; }); },
  fontColor: (c) => { S.lastFont = c; $('#fcBar').style.background = resolveColor(c, S.pres.theme) || '#000'; if (isEditing()) applyText('color', c); else eachRun('Χρώμα γραμματοσειράς', (r) => { if (c) r.color = c; else delete r.color; }); },
  fontColorLast: () => commands.fontColor(S.lastFont || '#c00000'),
  highlight: (c) => { if (c) { S.lastHl = c; $('#hlBar').style.background = resolveColor(c, S.pres.theme); } if (isEditing()) applyText('hl', c); else eachRun('Επισήμανση', (r) => { if (c) r.hl = c; else delete r.hl; }); },
  highlightLast: () => commands.highlight(S.lastHl || '#ffff00'),
  changeCase: (m) => { if (isEditing()) applyText('case', m); else eachRun('Αλλαγή πεζών-κεφαλαίων', (r) => { const t = r.t || ''; r.t = m === 'upper' ? t.toLocaleUpperCase('el') : m === 'lower' ? t.toLocaleLowerCase('el') : m === 'title' ? t.toLocaleLowerCase('el').replace(/(^|\s)(\S)/g, (x, a, b) => a + b.toLocaleUpperCase('el')) : m === 'sentence' ? t.toLocaleLowerCase('el').replace(/^(\s*)(\S)/, (x, a, b) => a + b.toLocaleUpperCase('el')) : [...t].map((c) => (c === c.toLocaleUpperCase('el') ? c.toLocaleLowerCase('el') : c.toLocaleUpperCase('el'))).join(''); }); },
});
registerMenu('fontColorMenu', () => [{ palette: true, none: 'Αυτόματο', onPick: (c) => commands.fontColor(c) }]);
registerMenu('highlightMenu', () => [{ palette: true, none: 'Χωρίς χρώμα', onPick: (c) => commands.highlight(c) }]);
registerMenu('caseMenu', () => [['sentence', 'Κεφαλαίο πρώτο γράμμα πρότασης.'], ['lower', 'πεζά'], ['upper', 'ΚΕΦΑΛΑΙΑ'], ['title', 'Κεφαλαίο Πρώτο Γράμμα Κάθε Λέξης'], ['toggle', 'εΝΑΛΛΑΓΗ πΕΖΩΝ-κΕΦΑΛΑΙΩΝ']].map(([m, l]) => ({ label: l, fn: () => commands.changeCase(m) })));

/* παράγραφος */
function para(label, patchFn) {
  if (isEditing()) { const st = paraState() || {}; setParaProp(patchFn(st, null)); refreshRibbon(); return; }
  eachPara(label, (p, def) => { Object.assign(p, patchFn(p, def)); for (const k of Object.keys(p)) if (p[k] === undefined) delete p[k]; });
}
const curDef = () => (isEditing() ? null : texts()[0]?.def);
Object.assign(commands, {
  alignLeft: () => para('Στοίχιση', () => ({ algn: 'l' })), alignCenter: () => para('Στοίχιση', () => ({ algn: 'ctr' })), alignRight: () => para('Στοίχιση', () => ({ algn: 'r' })), alignJustify: () => para('Στοίχιση', () => ({ algn: 'just' })),
  bullets: (b) => para('Κουκκίδες', (p, def) => { const d = def || curDef() || {}; const cur = bulletOf(p, d); const want = b !== undefined ? b : cur && !cur.num ? 'none' : { char: '•' }; return { bullet: want, ...(want !== 'none' && !d.bullets && p.marL == null ? levelBul(p) : {}), ...(want === 'none' && !d.bullets ? { marL: undefined, indent: undefined } : {}) }; }),
  numbering: (n) => para('Αρίθμηση', (p, def) => { const d = def || curDef() || {}; const cur = bulletOf(p, d); const want = n !== undefined ? n : cur?.num ? 'none' : { num: 'arabicPeriod' }; return { bullet: want, ...(want !== 'none' && !d.bullets && p.marL == null ? levelBul(p) : {}) }; }),
  indent: () => { if (isEditing()) indentText(1); else eachPara('Αύξηση επιπέδου', (p) => { p.lvl = Math.min(8, (p.lvl || 0) + 1); }); },
  outdent: () => { if (isEditing()) indentText(-1); else eachPara('Μείωση επιπέδου', (p) => { p.lvl = Math.max(0, (p.lvl || 0) - 1) || undefined; }); },
  lineSpacing: (v) => para('Διάστιχο', () => ({ lnSpc: v, lnPts: undefined })),
  anchor: (a) => { const ts = texts(); if (!ts.length) return; change('Στοίχιση κειμένου', () => { for (const t of ts) t.text.anchor = a; }); },
});
const levelBul = (p) => { const ld = levelDefaults({ bullets: true, sz: 18 }, p.lvl || 0); return { marL: ld.marL, indent: ld.indent }; };
registerMenu('bulletMenu', () => [['•', 'Στρογγυλές κουκκίδες'], ['○', 'Κούφιες κουκκίδες'], ['▪', 'Τετράγωνες κουκκίδες'], ['➢', 'Βέλη'], ['✓', 'Σημάδια ελέγχου'], ['–', 'Παύλες']].map(([c, l]) => ({ label: l, swatch: c, fn: () => commands.bullets({ char: c }) })).concat(['-', { label: 'Χωρίς κουκκίδες', fn: () => commands.bullets('none') }]));
registerMenu('numberMenu', () => [['arabicPeriod', '1. 2. 3.'], ['arabicParenR', '1) 2) 3)'], ['romanUcPeriod', 'I. II. III.'], ['alphaUcPeriod', 'A. B. C.'], ['alphaLcParenR', 'a) b) c)'], ['alphaLcPeriod', 'a. b. c.'], ['romanLcPeriod', 'i. ii. iii.']].map(([n, l]) => ({ label: l, fn: () => commands.numbering({ num: n }) })).concat(['-', { label: 'Χωρίς αρίθμηση', fn: () => commands.numbering('none') }]));
registerMenu('lineSpacingMenu', () => [[100, '1,0'], [115, '1,15'], [150, '1,5'], [200, '2,0'], [250, '2,5'], [300, '3,0']].map(([v, l]) => ({ label: l, fn: () => commands.lineSpacing(v) })));
registerMenu('anchorMenu', () => [['t', 'Επάνω', 'align-vertical-justify-start'], ['ctr', 'Στη μέση', 'align-vertical-justify-center'], ['b', 'Κάτω', 'align-vertical-justify-end']].map(([a, l, i]) => ({ label: l, icon: i, fn: () => commands.anchor(a) })));

/* ================= σχήματα: εισαγωγή, μορφή, τακτοποίηση ================= */
function shapeIcon(g) {
  const { path, extra } = geometry(g, 20, 16); const d = toSvgPath(path) + (extra ? ' ' + toSvgPath(extra) : '');
  return `<svg viewBox="-1 -1 22 18"><path d="${d}"/></svg>`;
}
function shapesGrid(onPick) {
  const box = document.createElement('div'); const cats = [...new Set(PRESETS.map((p) => p[2]))];
  for (const c of cats) {
    const h = document.createElement('div'); h.className = 'menu-h'; h.textContent = c; box.appendChild(h);
    const g = document.createElement('div'); g.className = 'shape-grid';
    for (const [geom, name] of PRESETS.filter((p) => p[2] === c)) { const b = document.createElement('button'); b.title = name; b.innerHTML = shapeIcon(geom); b.addEventListener('mousedown', (e) => { e.preventDefault(); closeMenus(); onPick(geom, name); }); g.appendChild(b); }
    box.appendChild(g);
  }
  return box;
}
registerMenu('shapesMenu', () => [{ el: () => shapesGrid((geom, name) => startInsert({ kind: 'shape', geom, name })) }]);
registerMenu('changeShapeMenu', () => [{ el: () => shapesGrid((geom) => { const sel = selected().filter((s) => s.kind === 'sp' && !isLine(s.geom)); if (sel.length) change('Αλλαγή σχήματος', () => { for (const s of sel) s.geom = geom; }); }) }]);
Object.assign(commands, {
  insertTextbox: () => startInsert({ kind: 'textbox' }),
  shapeFill: (c) => { const sel = selected().filter((s) => s.kind === 'sp' || s.kind === 'table'); if (!sel.length) return; change('Γέμισμα σχήματος', () => { for (const s of sel) { if (s.kind === 'table') { for (const r of s.table.rows) for (const cl of r.cells) cl.fill = c; } else s.fill = c; } }); },
  shapeGradient: () => { const sel = selected().filter((s) => s.kind === 'sp'); if (!sel.length) return; change('Διαβάθμιση', () => { for (const s of sel) { const base = typeof s.fill === 'string' ? s.fill.split('/')[0] : 'accent1'; s.fill = { grad: [`${base}/lm60000/lo40000`, base], ang: 90 }; } }); },
  shapeLine: (c) => { const sel = selected().filter((s) => s.kind !== 'table'); if (!sel.length) return; change('Περίγραμμα σχήματος', () => { for (const s of sel) s.line = c ? { w: 1, ...(s.line || {}), color: c } : null; }); },
  lineWeight: (w) => { const sel = selected(); change('Πάχος γραμμής', () => { for (const s of sel) s.line = { color: 'tx1', ...(s.line || {}), w }; }); },
  lineDash: (d) => { const sel = selected(); change('Παύλες', () => { for (const s of sel) s.line = { color: 'tx1', w: 1, ...(s.line || {}), dash: d }; }); },
  lineArrows: (head, tail) => { const sel = selected(); change('Βέλη', () => { for (const s of sel) s.line = { color: 'tx1', w: 1, ...(s.line || {}), head: head || undefined, tail: tail || undefined }; }); },
  toggleShadow: () => { const sel = selected(); if (!sel.length) return; const on = sel.every((s) => s.shadow); change('Σκιά', () => { for (const s of sel) s.shadow = !on || undefined; }); },
  quickStyle: (st) => { const sel = selected().filter((s) => s.kind === 'sp'); if (!sel.length) return; change('Γρήγορο στυλ', () => { for (const s of sel) { const line = isLine(s.geom); if (line) { s.line = { ...(s.line || {}), color: st.line || st.fill, w: st.w || 2 }; continue; } s.fill = st.fill; s.line = st.line ? { color: st.line, w: st.w || 1 } : null; if (s.text) for (const p of s.text.paras) for (const r of p.runs) r.color = st.text; s.def = { ...(s.def || { sz: 18, font: 'minor', algn: 'ctr', bullets: false }), color: st.text }; } }); },
});
const QUICK = () => {
  const out = [];
  for (let i = 1; i <= 6; i++) out.push({ fill: `accent${i}`, line: `accent${i}/lm50000`, text: 'bg1' });
  out.push({ fill: 'tx1', line: 'tx1', text: 'bg1' });
  for (let i = 1; i <= 6; i++) out.push({ fill: 'bg1', line: `accent${i}`, text: `accent${i}`, w: 1.5 });
  out.push({ fill: 'bg1', line: 'tx1', text: 'tx1', w: 1.5 });
  for (let i = 1; i <= 6; i++) out.push({ fill: `accent${i}/lm20000/lo80000`, line: null, text: `accent${i}/lm50000` });
  out.push({ fill: 'tx1/lm15000/lo85000', line: null, text: 'tx1' });
  return out;
};
registerMenu('quickStyleMenu', () => [{ header: 'Στυλ θέματος' }, { el: () => { const g = document.createElement('div'); g.className = 'gal'; g.style.gridTemplateColumns = 'repeat(7, auto)'; for (const st of QUICK()) { const b = document.createElement('button'); b.className = 'gal-item'; b.style.padding = '3px'; b.innerHTML = `<span style="display:grid;place-items:center;width:44px;height:30px;border-radius:4px;background:${resolveColor(st.fill, S.pres.theme)};${st.line ? `border:${st.w || 1}px solid ${resolveColor(st.line, S.pres.theme)};` : ''}color:${resolveColor(st.text, S.pres.theme)};font-weight:600">Abc</span>`; b.addEventListener('mousedown', (e) => { e.preventDefault(); closeMenus(); commands.quickStyle(st); }); g.appendChild(b); } return g; } }]);
registerMenu('fillMenu', () => [{ palette: true, none: 'Χωρίς γέμισμα', onPick: (c) => commands.shapeFill(c) }, '-', { label: 'Διαβάθμιση', icon: 'blend', cmd: 'shapeGradient' }, { label: 'Εικόνα…', icon: 'image', fn: async () => { const f = await F.pickImage(); if (!f) return; const { id } = await addImageFile(f); commands.shapeFill({ img: id }); } }]);
registerMenu('outlineMenu', () => [{ palette: true, none: 'Χωρίς περίγραμμα', onPick: (c) => commands.shapeLine(c) }, '-',
  { label: 'Πάχος', icon: 'minus', sub: () => [0.25, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6].map((w) => ({ label: `${String(w).replace('.', ',')} στ.`, fn: () => commands.lineWeight(w) })) },
  { label: 'Παύλες', icon: 'ellipsis', sub: () => [['solid', 'Συνεχής'], ['sysDot', 'Τετράγωνες τελείες'], ['dash', 'Παύλα'], ['dashDot', 'Παύλα-τελεία'], ['lgDash', 'Μεγάλη παύλα']].map(([d, l]) => ({ label: l, fn: () => commands.lineDash(d) })) },
  { label: 'Βέλη', icon: 'arrow-right', sub: () => [{ label: 'Χωρίς βέλη', fn: () => commands.lineArrows(false, false) }, { label: 'Βέλος στο τέλος', fn: () => commands.lineArrows(false, true) }, { label: 'Βέλος στην αρχή', fn: () => commands.lineArrows(true, false) }, { label: 'Βέλη και στα δύο άκρα', fn: () => commands.lineArrows(true, true) }] }]);

/* τακτοποίηση */
function zorder(label, fn) { const ids = new Set(S.sel); if (!ids.size) return; change(label, () => { const sl = slide(); sl.shapes = fn(sl.shapes, ids); }); }
Object.assign(commands, {
  bringToFront: () => zorder('Μεταφορά στο προσκήνιο', (a, ids) => [...a.filter((s) => !ids.has(s.id)), ...a.filter((s) => ids.has(s.id))]),
  sendToBack: () => zorder('Μεταφορά στο παρασκήνιο', (a, ids) => [...a.filter((s) => ids.has(s.id)), ...a.filter((s) => !ids.has(s.id))]),
  bringForward: () => zorder('Μεταφορά μπροστά', (a, ids) => { const b = [...a]; for (let i = b.length - 2; i >= 0; i--) if (ids.has(b[i].id) && !ids.has(b[i + 1].id)) [b[i], b[i + 1]] = [b[i + 1], b[i]]; return b; }),
  sendBackward: () => zorder('Μεταφορά πίσω', (a, ids) => { const b = [...a]; for (let i = 1; i < b.length; i++) if (ids.has(b[i].id) && !ids.has(b[i - 1].id)) [b[i], b[i - 1]] = [b[i - 1], b[i]]; return b; }),
  alignShapes: (how) => {
    const sel = selected(); if (!sel.length) return; const W = S.pres.size.w; const H = S.pres.size.h;
    const boxes = sel.map(bbox); const B = sel.length === 1 ? { x: 0, y: 0, x2: W, y2: H } : { x: Math.min(...boxes.map((b) => b.x)), y: Math.min(...boxes.map((b) => b.y)), x2: Math.max(...boxes.map((b) => b.x + b.w)), y2: Math.max(...boxes.map((b) => b.y + b.h)) };
    change('Στοίχιση αντικειμένων', () => {
      if (how === 'distH' || how === 'distV') {
        const h = how === 'distH'; const order = sel.map((s, i) => ({ s, b: boxes[i] })).sort((a, b) => (h ? a.b.x - b.b.x : a.b.y - b.b.y)); if (order.length < 3) return;
        const total = order.reduce((a, o) => a + (h ? o.b.w : o.b.h), 0); const span = h ? order.at(-1).b.x + order.at(-1).b.w - order[0].b.x : order.at(-1).b.y + order.at(-1).b.h - order[0].b.y; const gap = (span - total) / (order.length - 1);
        let acc = h ? order[0].b.x : order[0].b.y; for (const o of order) { const d = acc - (h ? o.b.x : o.b.y); if (h) o.s.x += d; else o.s.y += d; acc += (h ? o.b.w : o.b.h) + gap; } return;
      }
      sel.forEach((s, i) => { const b = boxes[i]; const dx = how === 'left' ? B.x - b.x : how === 'center' ? (B.x + B.x2) / 2 - (b.x + b.w / 2) : how === 'right' ? B.x2 - (b.x + b.w) : 0; const dy = how === 'top' ? B.y - b.y : how === 'middle' ? (B.y + B.y2) / 2 - (b.y + b.h / 2) : how === 'bottom' ? B.y2 - (b.y + b.h) : 0; s.x += dx; s.y += dy; });
    });
  },
  rotateBy: (d) => { const sel = selected(); change('Περιστροφή', () => { for (const s of sel) s.rot = (((s.rot || 0) + d) % 360 + 360) % 360; }); },
  flip: (axis) => { const sel = selected(); change('Αναστροφή', () => { for (const s of sel) { if (axis === 'h') s.flipH = !s.flipH || undefined; else s.flipV = !s.flipV || undefined; } }); },
  altText: async () => { const s = selected()[0]; if (!s) return; const r = await dialog({ title: 'Εναλλακτικό κείμενο', body: `<label>Περιγραφή για άτομα με προβλήματα όρασης<textarea name="alt" rows="4" style="width:380px">${esc(s.alt || '')}</textarea></label>` }); if (r) change('Εναλλακτικό κείμενο', () => { s.alt = r.alt.trim() || undefined; }); },
});
registerMenu('arrangeMenu', () => [{ header: 'Ταξινόμηση αντικειμένων' }, { label: 'Μεταφορά στο προσκήνιο', icon: 'bring-to-front', cmd: 'bringToFront' }, { label: 'Μεταφορά στο παρασκήνιο', icon: 'send-to-back', cmd: 'sendToBack' }, { label: 'Μεταφορά μπροστά', cmd: 'bringForward' }, { label: 'Μεταφορά πίσω', cmd: 'sendBackward' }, '-', { header: 'Τοποθέτηση αντικειμένων' }, { label: 'Στοίχιση', icon: 'align-horizontal-justify-center', sub: alignItems }, { label: 'Περιστροφή', icon: 'rotate-cw', sub: rotateItems }]);
const alignItems = () => [['left', 'Στοίχιση αριστερά', 'align-start-vertical'], ['center', 'Στοίχιση στο κέντρο', 'align-center-vertical'], ['right', 'Στοίχιση δεξιά', 'align-end-vertical'], ['top', 'Στοίχιση επάνω', 'align-start-horizontal'], ['middle', 'Στοίχιση στη μέση', 'align-center-horizontal'], ['bottom', 'Στοίχιση κάτω', 'align-end-horizontal'], ['distH', 'Οριζόντια κατανομή', 'align-horizontal-distribute-center'], ['distV', 'Κατακόρυφη κατανομή', 'align-vertical-distribute-center']].map(([h, l, i]) => ({ label: l, icon: i, fn: () => commands.alignShapes(h) }));
const rotateItems = () => [{ label: 'Περιστροφή δεξιά κατά 90°', icon: 'rotate-cw', fn: () => commands.rotateBy(90) }, { label: 'Περιστροφή αριστερά κατά 90°', icon: 'rotate-ccw', fn: () => commands.rotateBy(-90) }, { label: 'Κατακόρυφη αναστροφή', icon: 'flip-vertical-2', fn: () => commands.flip('v') }, { label: 'Οριζόντια αναστροφή', icon: 'flip-horizontal-2', fn: () => commands.flip('h') }];
registerMenu('alignMenu', alignItems); registerMenu('rotateMenu', rotateItems);

/* ================= εισαγωγή: πίνακας, εικονίδια, σύμβολα, σύνδεσμος, υποσέλιδο ================= */
function insertTable(rows, cols) {
  const W = S.pres.size.w; const w = Math.min(W * 0.8, cols * 120); const rh = 30;
  const t = { id: uid('sh'), kind: 'table', name: `Πίνακας ${slide().shapes.length + 1}`, x: (W - w) / 2, y: Math.max(40, (S.pres.size.h - rows * rh) / 2), w, h: rows * rh, rot: 0, table: { cols: Array(cols).fill(w / cols), rows: Array.from({ length: rows }, () => ({ h: rh, cells: Array.from({ length: cols }, () => ({ text: { paras: [emptyPara()] } })) })), style: { firstRow: true, bandRow: true, accent: 'accent1' } } };
  const ph = selected().find((s) => s.ph && isEmptyText(s.text) && s.ph.type === 'body');
  change('Εισαγωγή πίνακα', () => { const sl = slide(); if (ph) { t.x = ph.x; t.y = ph.y; t.w = ph.w; t.table.cols = Array(cols).fill(ph.w / cols); sl.shapes.splice(sl.shapes.indexOf(ph), 1, t); } else sl.shapes.push(t); });
  select([t.id]); setTimeout(() => startEdit(byId(t.id), { cell: '0,0' }), 0);
}
registerMenu('tableMenu', () => [{ header: 'Εισαγωγή πίνακα' }, { el: () => {
  const box = document.createElement('div'); box.style.padding = '6px 10px'; const lab = document.createElement('div'); lab.style.cssText = 'font-size:12px;color:var(--muted);margin-bottom:6px'; lab.textContent = 'Πίνακας'; box.appendChild(lab);
  const g = document.createElement('div'); g.style.cssText = 'display:grid;grid-template-columns:repeat(10,16px);gap:2px';
  for (let r = 0; r < 8; r++) for (let c = 0; c < 10; c++) { const d = document.createElement('div'); d.style.cssText = 'width:16px;height:16px;border:1px solid var(--border-2);background:var(--surface);cursor:pointer'; d.dataset.r = r; d.dataset.c = c; g.appendChild(d); }
  g.addEventListener('mouseover', (e) => { const t = e.target.dataset; if (t.r == null) return; for (const d of g.children) { const on = +d.dataset.r <= +t.r && +d.dataset.c <= +t.c; d.style.background = on ? 'var(--accent-soft)' : 'var(--surface)'; d.style.borderColor = on ? 'var(--accent)' : 'var(--border-2)'; } lab.textContent = `Πίνακας ${+t.c + 1}×${+t.r + 1}`; });
  g.addEventListener('mousedown', (e) => { e.preventDefault(); const t = e.target.dataset; if (t.r == null) return; closeMenus(); insertTable(+t.r + 1, +t.c + 1); });
  box.appendChild(g); return box;
} }, '-', { label: 'Εισαγωγή πίνακα…', icon: 'table', fn: async () => { const r = await dialog({ title: 'Εισαγωγή πίνακα', body: '<label>Αριθμός στηλών<input name="c" type="number" min="1" max="30" value="5"></label><label>Αριθμός γραμμών<input name="r" type="number" min="1" max="60" value="2"></label>' }); if (r) insertTable(Math.max(1, Math.min(60, +r.r || 2)), Math.max(1, Math.min(30, +r.c || 5))); } }]);
const ICONS = ['lightbulb', 'rocket', 'target', 'trophy', 'users', 'user', 'heart', 'star', 'check-circle', 'x-circle', 'alert-triangle', 'info', 'clock', 'calendar', 'mail', 'phone', 'map-pin', 'globe', 'home', 'building-2', 'briefcase', 'chart-bar', 'chart-pie', 'trending-up', 'trending-down', 'dollar-sign', 'euro', 'shopping-cart', 'gift', 'graduation-cap', 'book-open', 'camera', 'music', 'film', 'cloud', 'sun', 'moon', 'leaf', 'flame', 'zap', 'shield', 'lock', 'key', 'settings', 'wrench', 'cpu', 'smartphone', 'laptop', 'wifi', 'message-circle', 'thumbs-up', 'flag', 'puzzle', 'compass', 'anchor', 'bike', 'car', 'plane', 'coffee', 'smile'];
registerMenu('iconsMenu', () => [{ header: 'Εικονίδια' }, { el: () => {
  const g = document.createElement('div'); g.className = 'shape-grid'; g.style.gridTemplateColumns = 'repeat(10, 30px)';
  for (const n of ICONS) { const b = document.createElement('button'); b.style.width = b.style.height = '30px'; b.title = n; b.innerHTML = `<i data-lucide="${n}"></i>`; b.addEventListener('mousedown', (e) => { e.preventDefault(); closeMenus(); insertIcon(n); }); g.appendChild(b); }
  icons(g); return g;
} }]);
async function insertIcon(name) {
  const host = document.createElement('div'); host.innerHTML = `<i data-lucide="${name}"></i>`; await icons(host); const svg = host.querySelector('svg'); if (!svg) return;
  svg.setAttribute('width', 512); svg.setAttribute('height', 512); svg.setAttribute('stroke', resolveColor('accent1', S.pres.theme)); svg.setAttribute('stroke-width', '1.6');
  const url = URL.createObjectURL(new Blob([svg.outerHTML], { type: 'image/svg+xml' })); const im = new Image(); await new Promise((r) => { im.onload = r; im.onerror = r; im.src = url; });
  const cv = document.createElement('canvas'); cv.width = cv.height = 512; cv.getContext('2d').drawImage(im, 0, 0, 512, 512); URL.revokeObjectURL(url);
  const blob = await new Promise((r) => cv.toBlob(r, 'image/png')); const { id } = await addImageFile(new File([blob], name + '.png', { type: 'image/png' }));
  const s = { id: uid('sh'), kind: 'pic', name: `Γραφικό ${name}`, media: id, x: S.pres.size.w / 2 - 48, y: S.pres.size.h / 2 - 48, w: 96, h: 96, rot: 0, alt: name };
  change('Εισαγωγή εικονιδίου', () => slide().shapes.push(s)); select([s.id]);
}
const SYMBOLS = '€ £ $ ¥ © ® ™ ° ± × ÷ ≠ ≈ ≤ ≥ ∞ √ ∑ π Ω µ α β γ δ λ σ φ ½ ¼ ¾ ² ³ → ← ↑ ↓ ↔ ⇒ • · … – — « » “ ” § ¶ ✓ ✗ ★ ☆ ♥ ◆ ■ □ ● ○ ▲ ▼'.split(' ');
registerMenu('symbolMenu', () => [{ header: 'Σύμβολα' }, { el: () => { const g = document.createElement('div'); g.className = 'shape-grid'; for (const c of SYMBOLS) { const b = document.createElement('button'); b.textContent = c; b.style.fontSize = '14px'; b.addEventListener('mousedown', (e) => { e.preventDefault(); closeMenus(); insertTextAtCaret(c); }); g.appendChild(b); } return g; } }]);
function insertTextAtCaret(t) {
  if (isEditing()) { applyText('insert', t); return; }
  const s = selected().find((x) => x.kind === 'sp' && x.text); if (s) { startEdit(s, { placeCaret: 'end' }); setTimeout(() => applyText('insert', t), 0); return; }
  const sh = { id: uid('sh'), kind: 'sp', name: 'Πλαίσιο κειμένου', geom: 'rect', textbox: true, x: S.pres.size.w / 2 - 100, y: S.pres.size.h / 2 - 20, w: 200, h: 40, fill: null, line: null, text: { paras: textFrom(t), anchor: 't', inset: [7.2, 3.6, 7.2, 3.6], wrap: true, autofit: 'shape' } };
  change('Εισαγωγή κειμένου', () => slide().shapes.push(sh)); select([sh.id]);
}
Object.assign(commands, {
  insertDate: () => insertTextAtCaret(new Date().toLocaleDateString('el-GR')),
  insertSlideNumber: () => insertTextAtCaret(String(S.cur + 1)),
  insertLink: async () => {
    const r = await dialog({ title: 'Εισαγωγή συνδέσμου', body: '<label>Διεύθυνση<input name="url" placeholder="https://" style="width:380px"></label>' }); if (!r?.url?.trim()) return;
    let url = r.url.trim(); if (!/^(https?:|mailto:)/i.test(url)) url = 'https://' + url;
    if (isEditing()) { restoreRange(); if (getSelection().isCollapsed) applyText('insert', url); applyText('link', url); return; }
    eachRun('Σύνδεσμος', (x) => { if (x.t) { x.link = url; x.color = 'hlink'; x.u = true; } });
  },
  headerFooter: async () => {
    const r = await dialog({ title: 'Κεφαλίδα και υποσέλιδο', body: `<label class="tg" style="flex-direction:row"><input type="checkbox" name="date"> Ημερομηνία</label><label class="tg" style="flex-direction:row"><input type="checkbox" name="num" checked> Αριθμός διαφάνειας</label><label class="tg" style="flex-direction:row"><input type="checkbox" name="ftr" checked> Υποσέλιδο</label><label>Κείμενο υποσέλιδου<input name="text" value="${esc(S.pres.props?.title || '')}" style="width:360px"></label><label class="tg" style="flex-direction:row"><input type="checkbox" name="notitle" checked> Να μην εμφανίζονται στη διαφάνεια τίτλου</label>`, ok: 'Εφαρμογή σε όλες' });
    if (!r) return; const W = S.pres.size.w; const H = S.pres.size.h; const y = H * 0.927; const h = H * 0.053;
    change('Κεφαλίδα και υποσέλιδο', () => {
      S.pres.slides.forEach((sl, i) => {
        sl.shapes = sl.shapes.filter((s) => !['dt', 'ftr', 'sldNum'].includes(s.ph?.type));
        if (r.notitle && layoutOf(S.pres, sl).type === 'title') return;
        const mk = (type, x, w, t, algn) => ({ id: uid('sh'), kind: 'sp', name: { dt: 'Ημερομηνία', ftr: 'Υποσέλιδο', sldNum: 'Αριθμός διαφάνειας' }[type], geom: 'rect', ph: { type, idx: { dt: 10, ftr: 11, sldNum: 12 }[type] }, x, y, w, h, fill: null, line: null, text: { paras: [{ runs: [{ t, sz: 12, color: 'tx1/lm65000/lo35000' }], algn, bullet: 'none' }], anchor: 'ctr', inset: [7.2, 3.6, 7.2, 3.6], wrap: true, autofit: 'none' } });
        if (r.date) sl.shapes.push(mk('dt', W * 0.069, W * 0.225, new Date().toLocaleDateString('el-GR'), 'l'));
        if (r.ftr && r.text.trim()) sl.shapes.push(mk('ftr', W * 0.331, W * 0.338, r.text.trim(), 'ctr'));
        if (r.num) sl.shapes.push(mk('sldNum', W * 0.706, W * 0.225, String(i + 1), 'r'));
      });
    });
  },
  reuseSlides: async () => {
    const inp = document.createElement('input'); inp.type = 'file'; inp.accept = '.pptx,.ppsx,.potx'; inp.onchange = async () => {
      const f = inp.files[0]; if (!f) return; const { readPptx } = await import('../io/pptx-read.js'); const { pres } = readPptx(new Uint8Array(await f.arrayBuffer()));
      const L = S.pres.layouts.find((l) => l.type === 'obj') || S.pres.layouts[0];
      change('Επαναχρησιμοποίηση διαφανειών', () => { Object.assign(S.pres.media, pres.media); const k = S.pres.size.w / pres.size.w; const add = pres.slides.map((sl) => { const src = pres.layouts.find((l) => l.id === sl.layout); const tgt = S.pres.layouts.find((l) => l.type === src?.type) || L; for (const s of sl.shapes) { s.x *= k; s.y *= k; s.w *= k; s.h *= k; } return { ...sl, id: uid('sl'), layout: tgt.id }; }); S.pres.slides.splice(S.cur + 1, 0, ...add); });
      goTo(S.cur + 1); toast(`Προστέθηκαν ${pres.slides.length} διαφάνειες.`);
    }; inp.click();
  },
});

/* ================= σχεδίαση: θέματα, παραλλαγές, μέγεθος, φόντο ================= */
const themeThumbs = new Map();
function themeCanvas(t, w = 96) {
  const key = `${t.id}|${S.pres.size.w}x${S.pres.size.h}|${w}`; if (themeThumbs.has(key)) return cloneCanvas(themeThumbs.get(key));
  const p = newPresentation({ theme: t.id }); p.size = { ...S.pres.size }; const sl = p.slides[0];
  sl.shapes[0].text.paras = textFrom('Aa'); sl.shapes[1].text.paras = textFrom(t.name);
  const save = S.pres; S.pres = p; const cv = slideCanvas(sl, w); S.pres = save; themeThumbs.set(key, cv); return cloneCanvas(cv);
}
function cloneCanvas(c) { const n = document.createElement('canvas'); n.width = c.width; n.height = c.height; n.style.cssText = c.style.cssText; n.getContext('2d').drawImage(c, 0, 0); return n; }
export function renderDesignGalleries() {
  const g = $('#themeGal'); if (!g) return; g.textContent = '';
  for (const t of THEMES) { const b = document.createElement('button'); b.className = 'gal-item' + (S.pres.theme.id === t.id ? ' on' : ''); b.title = t.name; b.appendChild(themeCanvas(t)); b.addEventListener('click', () => commands.applyTheme(t.id)); g.appendChild(b); }
  const v = $('#variantGal'); v.textContent = '';
  for (const [name, c] of PALETTES.slice(0, 6)) { const b = document.createElement('button'); b.className = 'gal-item'; b.title = `Χρώματα: ${name}`; b.innerHTML = `<span style="display:grid;grid-template-columns:repeat(4,12px);gap:2px;padding:6px 4px">${['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'dk2', 'lt2'].map((k) => `<i style="width:12px;height:12px;border-radius:2px;background:${c[k]}"></i>`).join('')}</span><span>${name}</span>`; b.addEventListener('click', () => commands.applyPalette(name)); v.appendChild(b); }
}
Object.assign(commands, {
  applyTheme: (id) => { change('Θέμα', () => applyTheme(S.pres, id)); emit('pres'); renderDesignGalleries(); },
  applyPalette: (name) => { const p = PALETTES.find((x) => x[0] === name); if (!p) return; change('Χρώματα θέματος', () => { S.pres.theme.colors = { ...p[1] }; }); emit('pres'); },
  slideSize: (k) => { const sz = SIZES[k]; if (!sz || (Math.abs(sz.w - S.pres.size.w) < 1 && Math.abs(sz.h - S.pres.size.h) < 1)) return; change('Μέγεθος διαφάνειας', () => resize(S.pres, sz)); emit('pres'); fitZoom(); renderDesignGalleries(); },
  formatBackground: async () => {
    const sl = slide(); const bg = sl.bg || null; const cur = typeof bg === 'string' ? resolveColor(bg, S.pres.theme) : bg?.grad ? resolveColor(bg.grad[0], S.pres.theme) : '#ffffff';
    const g2 = bg?.grad ? resolveColor(bg.grad.at(-1), S.pres.theme) : '#d9d9d9';
    const r = await dialog({ title: 'Μορφοποίηση φόντου', width: '420px', ok: 'Εφαρμογή', body: `
      <label class="tg" style="flex-direction:row"><input type="radio" name="kind" value="none" ${!bg ? 'checked' : ''}> Όπως το θέμα</label>
      <label class="tg" style="flex-direction:row"><input type="radio" name="kind" value="solid" ${typeof bg === 'string' ? 'checked' : ''}> Συμπαγές γέμισμα <input type="color" name="c1" value="${cur}" style="width:60px;height:26px;padding:0"></label>
      <label class="tg" style="flex-direction:row"><input type="radio" name="kind" value="grad" ${bg?.grad ? 'checked' : ''}> Διαβάθμιση έως <input type="color" name="c2" value="${g2}" style="width:60px;height:26px;padding:0"> γωνία <input name="ang" type="number" value="${bg?.ang ?? 90}" style="width:60px"></label>
      <label class="tg" style="flex-direction:row"><input type="radio" name="kind" value="img" ${bg?.img ? 'checked' : ''}> Εικόνα (επιλογή αρχείου μετά το OK)</label>
      <label class="tg" style="flex-direction:row"><input type="checkbox" name="hide" ${sl.hideDecor ? 'checked' : ''}> Απόκρυψη γραφικών φόντου</label>
      <label class="tg" style="flex-direction:row"><input type="checkbox" name="all"> Εφαρμογή σε όλες τις διαφάνειες</label>` });
    if (!r) return;
    let fill = null;
    if (r.kind === 'solid') fill = r.c1; else if (r.kind === 'grad') fill = { grad: [r.c1, r.c2], ang: +r.ang || 90 };
    else if (r.kind === 'img') { const f = await F.pickImage(); if (!f) return; const { id } = await addImageFile(f); fill = { img: id }; }
    change('Μορφοποίηση φόντου', () => { for (const s of r.all ? S.pres.slides : selectedSlides()) { s.bg = fill || undefined; s.hideDecor = r.hide || undefined; } });
  },
});
registerMenu('slideSizeMenu', () => Object.entries(SIZES).map(([k, v]) => ({ label: v.label, checked: Math.abs(v.w - S.pres.size.w) < 1 && Math.abs(v.h - S.pres.size.h) < 1, fn: () => commands.slideSize(k) })));

/* ================= μεταβάσεις ================= */
export const TRANSITIONS = [['none', 'Καμία', 'ban'], ['fade', 'Εξασθένιση', 'blend'], ['push', 'Ώθηση', 'arrow-up-from-line'], ['wipe', 'Σάρωση', 'move-right'], ['split', 'Διαίρεση', 'columns-2'], ['pull', 'Αποκάλυψη', 'panel-left-open'], ['cover', 'Κάλυψη', 'layers'], ['zoom', 'Ζουμ', 'zoom-in'], ['circle', 'Κύκλος', 'circle'], ['diamond', 'Ρόμβος', 'diamond']];
export function renderTransitions() {
  const g = $('#transGal'); if (!g) return; const cur = slide()?.transition?.type || 'none';
  if (!g.children.length) { for (const [t, l, i] of TRANSITIONS) { const b = document.createElement('button'); b.className = 'trans-btn'; b.dataset.trans = t; b.innerHTML = `<i data-lucide="${i}"></i><span>${l}</span>`; b.addEventListener('click', () => commands.setTransition(t)); g.appendChild(b); } icons(g); }
  for (const b of g.children) b.classList.toggle('on', b.dataset.trans === cur);
  const tr = slide()?.transition || {}; $('#transDur').value = tr.dur ?? 0.75; $('#advClick').checked = tr.advClick !== false; $('#advAfterOn').checked = tr.advAfter != null; $('#advAfter').value = tr.advAfter ?? 5;
}
Object.assign(commands, {
  setTransition: (t) => { const list = selectedSlides(); change('Μετάβαση', () => { for (const sl of list) sl.transition = t === 'none' ? (sl.transition?.advAfter != null ? { type: 'none', advAfter: sl.transition.advAfter } : null) : { dur: 0.75, ...(sl.transition || {}), type: t, dir: undefined }; }); renderTransitions(); if (t !== 'none') previewTransition(); },
  transitionToAll: () => { const tr = slide().transition; change('Εφαρμογή μετάβασης σε όλες', () => { for (const s of S.pres.slides) s.transition = tr ? structuredClone(tr) : null; }); toast('Η μετάβαση εφαρμόστηκε σε όλες τις διαφάνειες.', 1800); },
  previewTransition: () => previewTransition(),
});
registerMenu('transDirMenu', () => {
  const t = slide()?.transition?.type; const set = (d) => () => { const list = selectedSlides(); change('Επιλογές εφέ', () => { for (const sl of list) if (sl.transition) sl.transition = { ...sl.transition, dir: d }; }); previewTransition(); };
  if (t === 'split') return [{ label: 'Κατακόρυφα', fn: set('vert') }, { label: 'Οριζόντια', fn: set('horz') }];
  if (['push', 'wipe', 'cover', 'pull'].includes(t)) return [['u', 'Από κάτω', 'arrow-up'], ['l', 'Από δεξιά', 'arrow-left'], ['d', 'Από επάνω', 'arrow-down'], ['r', 'Από αριστερά', 'arrow-right']].map(([d, l, i]) => ({ label: l, icon: i, fn: set(t === 'wipe' ? { u: 'u', l: 'l', d: 'd', r: 'r' }[d] : d) }));
  return [{ label: 'Δεν υπάρχουν επιλογές για αυτή τη μετάβαση', disabled: true }];
});
function wireTransitionInputs() {
  const upd = (fn) => { const list = selectedSlides(); if (!list.length) return; change('Χρονισμός', () => { for (const sl of list) { sl.transition = { type: 'none', ...(sl.transition || {}) }; fn(sl.transition); } }, { key: 'timing' }); };
  $('#transDur').addEventListener('change', (e) => upd((t) => { t.dur = Math.max(0.1, Math.min(10, +e.target.value || 0.75)); }));
  $('#advClick').addEventListener('change', (e) => upd((t) => { t.advClick = e.target.checked ? undefined : false; }));
  const after = () => upd((t) => { t.advAfter = $('#advAfterOn').checked ? Math.max(0, +$('#advAfter').value || 0) : undefined; });
  $('#advAfterOn').addEventListener('change', after); $('#advAfter').addEventListener('change', after);
}

/* ================= πίνακες ================= */
function tableTarget() { const s = selected().find((x) => x.kind === 'table'); if (!s) return null; const [r, c] = (S.editing?.cell || S.tableCell || `${s.table.rows.length - 1},${s.table.cols.length - 1}`).split(',').map(Number); return { s, r, c }; }
function tableOp(label, fn) { const t = tableTarget(); if (!t) return; if (S.editing) endEdit(true); change(label, () => fn(t)); }
const newCell = () => ({ text: { paras: [emptyPara()] } });
Object.assign(commands, {
  rowAbove: () => tableOp('Εισαγωγή γραμμής', ({ s, r }) => { s.table.rows.splice(r, 0, { h: s.table.rows[r].h, cells: s.table.cols.map(newCell) }); s.h += s.table.rows[r].h; }),
  rowBelow: () => tableOp('Εισαγωγή γραμμής', ({ s, r }) => { s.table.rows.splice(r + 1, 0, { h: s.table.rows[r].h, cells: s.table.cols.map(newCell) }); s.h += s.table.rows[r].h; }),
  deleteRow: () => tableOp('Διαγραφή γραμμής', ({ s, r }) => { if (s.table.rows.length < 2) { slide().shapes = slide().shapes.filter((x) => x !== s); return; } s.h -= s.table.rows[r].h; s.table.rows.splice(r, 1); }),
  colLeft: () => tableOp('Εισαγωγή στήλης', ({ s, c }) => { const w = s.table.cols[c]; s.table.cols.splice(c, 0, w); for (const row of s.table.rows) row.cells.splice(c, 0, newCell()); s.w += w; }),
  colRight: () => tableOp('Εισαγωγή στήλης', ({ s, c }) => { const w = s.table.cols[c]; s.table.cols.splice(c + 1, 0, w); for (const row of s.table.rows) row.cells.splice(c + 1, 0, newCell()); s.w += w; }),
  deleteCol: () => tableOp('Διαγραφή στήλης', ({ s, c }) => { if (s.table.cols.length < 2) { slide().shapes = slide().shapes.filter((x) => x !== s); return; } s.w -= s.table.cols[c]; s.table.cols.splice(c, 1); for (const row of s.table.rows) row.cells.splice(c, 1); }),
  tableStyle: (patch) => { const s = selected().find((x) => x.kind === 'table'); if (!s) return; change('Στυλ πίνακα', () => { s.table.style = { ...(s.table.style || {}), ...patch }; if (patch.accent) for (const r of s.table.rows) for (const c of r.cells) delete c.fill; }); },
  nextCell: (back) => {
    const t = tableTarget(); if (!t) return; const { s } = t; let { r, c } = t; const R = s.table.rows.length; const C = s.table.cols.length;
    if (back) { c--; if (c < 0) { c = C - 1; r--; } if (r < 0) return; } else { c++; if (c >= C) { c = 0; r++; } }
    if (r >= R) { endEdit(true); change('Εισαγωγή γραμμής', () => { s.table.rows.push({ h: s.table.rows[R - 1].h, cells: s.table.cols.map(newCell) }); s.h += s.table.rows[R - 1].h; }); }
    endEdit(true); startEdit(byId(s.id), { cell: `${r},${c}`, selectAll: true });
  },
});
function renderTableTab() {
  const s = selected().find((x) => x.kind === 'table'); if (!s) return; const st = s.table.style || {};
  $('#tblHeader').checked = st.firstRow !== false; $('#tblBand').checked = st.bandRow !== false;
  const g = $('#tblStyles'); g.textContent = '';
  for (let i = 1; i <= 6; i++) { const b = document.createElement('button'); b.className = 'gal-item' + ((st.accent || 'accent1') === `accent${i}` ? ' on' : ''); b.title = `Χρώμα έμφασης ${i}`; b.innerHTML = `<span style="display:grid;grid-template-rows:8px 6px 6px 6px;width:46px;gap:1px">${[`accent${i}`, `accent${i}/lm20000/lo80000`, `accent${i}/lm10000/lo90000`, `accent${i}/lm20000/lo80000`].map((c) => `<i style="background:${resolveColor(c, S.pres.theme)}"></i>`).join('')}</span>`; b.addEventListener('click', () => commands.tableStyle({ accent: `accent${i}` })); g.appendChild(b); }
}

/* ================= προβολή, ζουμ, αναθεώρηση ================= */
Object.assign(commands, {
  showFromStart: () => { if (S.editing) endEdit(true); startShow(0); },
  showFromCurrent: () => { if (S.editing) endEdit(true); startShow(S.cur); },
  presenterView: () => { if (S.editing) endEdit(true); startShow(0, { presenter: true }); },
  zoomIn: () => setZoom(S.zoom * 1.1), zoomOut: () => setZoom(S.zoom / 1.1), zoomFit: () => fitZoom(),
  zoomDialog: async () => { const r = await dialog({ title: 'Ζουμ', body: `<div class="zoom-opts">${[400, 200, 150, 100, 66, 50, 33].map((z) => `<label class="tg" style="flex-direction:row"><input type="radio" name="z" value="${z}"${Math.round(S.zoom * 100) === z ? ' checked' : ''}> ${z}%</label>`).join('')}<label class="tg" style="flex-direction:row"><input type="radio" name="z" value="fit"${S.fit ? ' checked' : ''}> Προσαρμογή</label><label>Ποσοστό<input name="pct" type="number" min="10" max="400" value="${Math.round(S.zoom * 100)}"></label></div>` }); if (!r) return; if (r.z === 'fit') fitZoom(); else setZoom((+(r.z || r.pct) || 100) / 100); },
  toggleGrid: () => { S.grid = !S.grid; $('#chkGrid').checked = S.grid; renderStage(); },
  toggleNotes: () => { S.showNotes = !S.showNotes; $('#chkNotes').checked = S.showNotes; document.body.classList.toggle('no-notes', !S.showNotes); if (S.fit) setTimeout(fitZoom, 0); },
  toggleSpell: () => { S.spell = S.spell === false; $('#notes').spellcheck = S.spell; toast(S.spell ? 'Ο ορθογραφικός έλεγχος ενεργοποιήθηκε.' : 'Ο ορθογραφικός έλεγχος απενεργοποιήθηκε.', 1800); },
  wordCount: () => {
    let words = 0; let chars = 0; let notesW = 0; const cnt = (t) => (t.match(/[\p{L}\p{N}]+/gu) || []).length;
    for (const sl of S.pres.slides) { for (const s of sl.shapes) { const t = s.kind === 'table' ? s.table.rows.flatMap((r) => r.cells.map((c) => plainText(c.text))).join(' ') : plainText(s.text); words += cnt(t); chars += t.replace(/\s/g, '').length; } notesW += cnt(sl.notes || ''); }
    dialog({ title: 'Καταμέτρηση λέξεων', cancel: null, body: `<table class="names-tbl"><tr><td>Διαφάνειες</td><td>${S.pres.slides.length}</td></tr><tr><td>Κρυφές διαφάνειες</td><td>${S.pres.slides.filter((s) => s.hidden).length}</td></tr><tr><td>Λέξεις στις διαφάνειες</td><td>${words}</td></tr><tr><td>Χαρακτήρες (χωρίς κενά)</td><td>${chars}</td></tr><tr><td>Λέξεις στις σημειώσεις</td><td>${notesW}</td></tr></table>` });
  },
  formatPainter: () => {
    const s = selected()[0]; if (!s) { toast('Επιλέξτε πρώτα ένα σχήμα.'); return; }
    const r0 = s.text?.paras?.[0]?.runs?.find((r) => r.t) || {};
    S.painter = { fill: s.fill, line: s.line, shadow: s.shadow, run: { b: r0.b, i: r0.i, u: r0.u, sz: r0.sz, color: r0.color, font: r0.font }, from: s.id };
    $$('[data-cmd="formatPainter"]').forEach((b) => b.classList.add('on')); toast('Κάντε κλικ σε σχήμα για να εφαρμόσετε τη μορφοποίηση.', 2400);
  },
});
on('selection', () => {
  if (!S.painter) return; const s = selected()[0]; if (!s || s.id === S.painter.from) return; const P = S.painter; S.painter = null;
  $$('[data-cmd="formatPainter"]').forEach((b) => b.classList.remove('on'));
  change('Πινέλο μορφοποίησης', () => { if (s.kind === 'sp') { s.fill = structuredClone(P.fill ?? null); s.line = structuredClone(P.line ?? null); s.shadow = P.shadow; } if (s.text) for (const p of s.text.paras) for (const r of p.runs) for (const [k, v] of Object.entries(P.run)) { if (v === undefined) delete r[k]; else r[k] = v; } });
});

/* ================= εύρεση / αντικατάσταση ================= */
let findState = { q: '', i: 0, s: -1 };
function* textTargets() {
  const n = S.pres.slides.length;
  for (let k = 0; k < n; k++) { const si = (S.cur + k) % n; const sl = S.pres.slides[si]; for (const sh of sl.shapes) if (sh.kind === 'sp' && sh.text) yield { si, sh }; }
}
async function findDialog(replace = false) {
  if (S.editing) endEdit(true);
  const r = await dialog({ title: replace ? 'Αντικατάσταση' : 'Εύρεση', ok: replace ? 'Αντικατάσταση όλων' : 'Εύρεση επόμενου', body: `<label>Εύρεση<input name="q" value="${esc(findState.q)}" style="width:340px"></label>${replace ? '<label>Αντικατάσταση με<input name="rep" style="width:340px"></label>' : ''}<label class="tg" style="flex-direction:row"><input type="checkbox" name="mc"> Ταίριασμα πεζών-κεφαλαίων</label>` });
  if (!r || !r.q) return; findState.q = r.q; const norm = (t) => (r.mc ? t : t.toLocaleLowerCase('el')); const q = norm(r.q);
  if (replace) {
    let n = 0; const re = new RegExp(r.q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), r.mc ? 'g' : 'gi');
    change('Αντικατάσταση', () => { for (const sl of S.pres.slides) for (const sh of sl.shapes) { const all = sh.kind === 'table' ? sh.table.rows.flatMap((x) => x.cells.map((c) => c.text).filter(Boolean)) : sh.text ? [sh.text] : []; for (const t of all) for (const p of t.paras) for (const run of p.runs) if (run.t) { const m = run.t.match(re); if (m) { n += m.length; run.t = run.t.replace(re, r.rep); } } } });
    toast(n ? `Έγιναν ${n} αντικαταστάσεις.` : 'Δεν βρέθηκε.'); return;
  }
  for (const { si, sh } of textTargets()) {
    const t = norm(plainText(sh.text)); const at = t.indexOf(q); if (at < 0 || (si === findState.s && sh.id === findState.id && at <= findState.at)) continue;
    findState = { ...findState, s: si, id: sh.id, at };
    goTo(si); select([sh.id]); startEdit(sh, { placeCaret: 'start' }); setTimeout(() => selectTextRange(at, r.q.length), 0); return;
  }
  findState = { q: r.q, i: 0, s: -1 }; toast('Η αναζήτηση ολοκληρώθηκε. Δεν βρέθηκαν άλλα αποτελέσματα.');
}
function selectTextRange(start, len) {
  const ed = document.querySelector('.text-editor .ed'); if (!ed) return; let pos = 0; const range = document.createRange(); let set = 0;
  const ps = [...ed.children];
  ps.forEach((p, pi) => { const w = document.createTreeWalker(p, NodeFilter.SHOW_TEXT); let n; while ((n = w.nextNode())) { const L = n.data.length; if (!set && start <= pos + L) { range.setStart(n, start - pos); set = 1; } if (set === 1 && start + len <= pos + L) { range.setEnd(n, start + len - pos); set = 2; } pos += L; } if (pi < ps.length - 1) pos += 1; });
  if (set === 2) { const s = getSelection(); s.removeAllRanges(); s.addRange(range); }
}
Object.assign(commands, { find: () => findDialog(false), replace: () => findDialog(true) });

/* ================= κατάσταση κορδέλας ================= */
const FONTS = ['Aptos', 'Aptos Display', 'Arial', 'Arial Black', 'Bahnschrift', 'Calibri', 'Calibri Light', 'Cambria', 'Candara', 'Century Gothic', 'Comic Sans MS', 'Consolas', 'Constantia', 'Corbel', 'Courier New', 'Franklin Gothic Medium', 'Gabriola', 'Garamond', 'Georgia', 'Impact', 'Palatino Linotype', 'Segoe Print', 'Segoe Script', 'Segoe UI', 'Segoe UI Black', 'Segoe UI Light', 'Segoe UI Semibold', 'Sitka Text', 'Tahoma', 'Times New Roman', 'Trebuchet MS', 'Verdana'];
const SIZES_PT = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 48, 54, 60, 66, 72, 80, 88, 96];
export function initRibbonInputs() {
  const fn = $('#fontName'); const fs = $('#fontSize');
  fn.innerHTML = `<optgroup label="Γραμματοσειρές θέματος"><option value="major">${esc(S.pres.theme.fonts.major)} (Επικεφαλίδες)</option><option value="minor">${esc(S.pres.theme.fonts.minor)} (Σώμα)</option></optgroup><optgroup label="Όλες οι γραμματοσειρές">${FONTS.map((f) => `<option value="${f}">${f}</option>`).join('')}</optgroup>`;
  fs.innerHTML = SIZES_PT.map((s) => `<option>${s}</option>`).join('');
  for (const el of [fn, fs]) el.addEventListener('mousedown', () => { S.keepEdit = true; });
  fn.addEventListener('change', () => { commands.fontName(fn.value); S.keepEdit = false; });
  fs.addEventListener('change', () => { commands.fontSize(+fs.value); S.keepEdit = false; });
  $('#chkGrid').addEventListener('change', (e) => { S.grid = e.target.checked; renderStage(); });
  $('#chkGuides').addEventListener('change', (e) => { S.guides = e.target.checked; });
  $('#chkNotes').addEventListener('change', (e) => { if (e.target.checked !== S.showNotes) commands.toggleNotes(); });
  $('#loopShow').addEventListener('change', (e) => change('Συνεχής επανάληψη', () => { S.pres.loop = e.target.checked || undefined; }));
  $('#tblHeader').addEventListener('change', (e) => commands.tableStyle({ firstRow: e.target.checked }));
  $('#tblBand').addEventListener('change', (e) => commands.tableStyle({ bandRow: e.target.checked }));
  const cm = (pt) => (pt * 2.54) / 72; const pt = (c) => (c * 72) / 2.54;
  const sizeIn = (prop) => (e) => { const sel = selected(); if (!sel.length) return; const v = pt(+e.target.value); if (!(v > 0)) return; const lock = $('#lockAspect').checked; change('Μέγεθος', () => { for (const s of sel) { const k = v / s[prop]; s[prop] = v; if (lock) { const o = prop === 'w' ? 'h' : 'w'; s[o] *= k; } } }); };
  $('#shapeW').addEventListener('change', sizeIn('w')); $('#shapeH').addEventListener('change', sizeIn('h'));
  S.cmOf = cm; wireTransitionInputs();
}
export function refreshRibbon() {
  if (!S.pres) return;
  const tog = (cmd, on) => $$(`[data-cmd="${cmd}"]`).forEach((b) => b.classList.toggle('on', !!on));
  let st = caretStyle();
  if (!st) { const t = texts()[0]; const p = t?.text.paras[0]; const r = p?.runs.find((x) => x.t) || p?.runs[0]; st = r ? { ...runStyle(r, p, t.def, S.pres.theme), font: r.font || t.def.font || 'minor', para: { ...p, algn: p.algn || t.def.algn } } : null; if (st && r) { st.b = r.b ?? !!t.def.b; } }
  tog('bold', st?.b); tog('italic', st?.i); tog('underline', st?.u); tog('strike', st?.s);
  const al = st?.para?.algn || 'l'; tog('alignLeft', st && al === 'l'); tog('alignCenter', al === 'ctr' && st); tog('alignRight', al === 'r' && st); tog('alignJustify', al === 'just' && st);
  const fn = $('#fontName'); const fs = $('#fontSize');
  if (document.activeElement !== fn) { const f = st?.font || ''; if (f && ![...fn.options].some((o) => o.value === f)) fn.add(new Option(f, f)); fn.value = f; }
  if (document.activeElement !== fs) { const z = st ? String(+(+st.sz).toFixed(1)) : ''; if (z && ![...fs.options].some((o) => o.value === z)) fs.add(new Option(z, z)); fs.value = z; }
  const sel = selected(); const has = sel.length > 0;
  $$('[data-tab="shapeFormat"]').forEach((t) => { t.hidden = !has || sel.every((s) => s.kind === 'table'); });
  $$('[data-tab="tableDesign"]').forEach((t) => { t.hidden = !sel.some((s) => s.kind === 'table'); });
  if (sel.some((s) => s.kind === 'table')) renderTableTab();
  const active = document.querySelector('.tab.active'); if (active?.hidden) commands.selectTab('home');
  if (sel.length === 1) { $('#shapeW').value = (S.cmOf?.(sel[0].w) || 0).toFixed(2); $('#shapeH').value = (S.cmOf?.(sel[0].h) || 0).toFixed(2); }
  tog('hideSlide', slide()?.hidden); tog('toggleShadow', has && sel.every((s) => s.shadow));
  $('#loopShow').checked = !!S.pres.loop;
  renderTransitions();
}
on('selection', refreshRibbon); on('textSelection', refreshRibbon); on('changed', refreshRibbon); on('slide', refreshRibbon);
export { editingId };
