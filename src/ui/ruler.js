// Χάρακες όπως στο Word.
// Οριζόντιος: γκρι περιθώρια, αρίθμηση από το αριστερό περιθώριο, σημάδια εσοχών της τρέχουσας παραγράφου
// (πρώτη γραμμή ▽, προεξοχή △, αριστερή εσοχή ▭, δεξιά εσοχή △) που σέρνονται, και όρια περιθωρίων που σέρνονται.
// Κατακόρυφος: πάνω/κάτω περιθώριο κάθε σελίδας, με όρια που σέρνονται.
import { $, ch, commands, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { pageCount } from './home.js';
import { changeLayout, pageDims } from './page.js';

const H = 24; // ύψος οριζόντιου χάρακα
const GAP = 28; // κενό ανάμεσα στις σελίδες
const MIN_TEXT = 72; // ελάχιστο πλάτος/ύψος κειμένου (px)

const unitPx = () => (store.get('unit', 'cm') === 'in' ? 96 : 96 / 2.54);
const fmt = (px) => {
  const inch = store.get('unit', 'cm') === 'in';
  return (px / (inch ? 96 : 96 / 2.54)).toFixed(2).replace(/\.?0+$/, '').replace('.', ',') + (inch ? '″' : ' cm');
};
const colors = () => {
  const dark = document.documentElement.classList.contains('dark');
  return dark
    ? { margin: '#2b2b2b', text: '#3a3a3a', tick: '#a8a8a8', mark: '#d0d0d0', markEdge: '#6a6a6a', accent: '#6ea8ff' }
    : { margin: '#dde3ec', text: '#ffffff', tick: '#5f6b80', mark: '#ffffff', markEdge: '#6b7a90', accent: '#1b5cb8' };
};

/** Εσοχές της παραγράφου στον κέρσορα, σε px: L αριστερά, F πρώτη γραμμή (σχετικά με L), R δεξιά. */
function currentIndents() {
  const p = editor.state.selection.$from.parent;
  const a = p.isTextblock ? p.attrs : {};
  return { L: (a.indent || 0) * 48, F: ((a.firstLine || 0) * 4) / 3, R: ((a.indentRight || 0) * 4) / 3 };
}

/* ---------------- Στηλοθέτες στον χάρακα ---------------- */
const TAB_KINDS = ['left', 'center', 'right', 'decimal', 'bar', 'first', 'hanging'];
const TAB_NAMES = { left: 'Αριστερός στηλοθέτης', center: 'Κεντρικός στηλοθέτης', right: 'Δεξιός στηλοθέτης', decimal: 'Δεκαδικός στηλοθέτης', bar: 'Στηλοθέτης ράβδου', first: 'Εσοχή πρώτης γραμμής', hanging: 'Προεξοχή' };
let tabSel = 'left';
const PTPX = 96 / 72;
function currentTabs() { const p = editor.state.selection.$from.parent; return p.isTextblock ? [...(p.attrs.tabs || [])] : []; }
function setTabs(fn) {
  const { from, to } = editor.state.selection; const tr = editor.state.tr;
  editor.state.doc.nodesBetween(from, to, (n, pos) => { if (n.isTextblock) { const t = fn([...(n.attrs.tabs || [])]).sort((a, b) => a.pos - b.pos); tr.setNodeMarkup(pos, undefined, { ...n.attrs, tabs: t.length ? t : null }); return false; } return true; });
  editor.view.dispatch(tr);
}
function drawTabGlyph(g, x, type, c) {
  g.strokeStyle = c.markEdge === '#6b7a90' ? '#222' : '#ddd'; g.lineWidth = 2; g.beginPath();
  const y0 = H - 9; const y1 = H - 3;
  if (type === 'left') { g.moveTo(x, y0); g.lineTo(x, y1); g.lineTo(x + 6, y1); }
  else if (type === 'right') { g.moveTo(x, y0); g.lineTo(x, y1); g.lineTo(x - 6, y1); }
  else if (type === 'center') { g.moveTo(x, y0); g.lineTo(x, y1); g.moveTo(x - 4, y1); g.lineTo(x + 4, y1); }
  else if (type === 'decimal') { g.moveTo(x, y0); g.lineTo(x, y1); g.moveTo(x - 4, y1); g.lineTo(x + 4, y1); g.stroke(); g.beginPath(); g.arc(x + 3.5, y0 + 2, 1.2, 0, 7); g.fillStyle = g.strokeStyle; g.fill(); return; }
  else if (type === 'bar') { g.moveTo(x, y0 - 3); g.lineTo(x, y1); }
  g.stroke(); g.lineWidth = 1;
}
function paintTabSel() {
  const b = document.getElementById('tabSel'); if (!b) return; const cv = b.querySelector('canvas'); const g = cv.getContext('2d'); const c = colors();
  g.clearRect(0, 0, 18, 18); g.save(); g.translate(5, -3);
  if (tabSel === 'first' || tabSel === 'hanging') { g.fillStyle = c.mark; g.strokeStyle = c.markEdge; g.beginPath(); if (tabSel === 'first') { g.moveTo(-1, 6); g.lineTo(9, 6); g.lineTo(4, 12); } else { g.moveTo(-1, 18); g.lineTo(9, 18); g.lineTo(4, 12); } g.closePath(); g.fill(); g.stroke(); }
  else drawTabGlyph(g, 3, tabSel, c);
  g.restore(); b.title = TAB_NAMES[tabSel] + ' — κλικ για αλλαγή· κλικ στον χάρακα για τοποθέτηση';
}

/* ---------------- Οριζόντιος ---------------- */
let hDrag = null;
let queued = false;
export function drawRuler() {
  if (queued) return;
  queued = true;
  requestAnimationFrame(() => { queued = false; paintH(); });
}
function paintH() {
  const cv = $('#ruler'); if (!cv) return;
  const d = pageDims(); const z = state.zoom / 100; const c = colors();
  const W = Math.round(d.w * z); const dpr = window.devicePixelRatio || 1;
  if (cv.width !== W * dpr || cv.height !== H * dpr) { cv.width = W * dpr; cv.height = H * dpr; cv.style.width = W + 'px'; cv.style.height = H + 'px'; }
  const g = cv.getContext('2d'); g.setTransform(dpr, 0, 0, dpr, 0, 0);
  const ml = hDrag?.ml ?? d.ml; const mr = hDrag?.mr ?? d.mr;
  g.fillStyle = c.margin; g.fillRect(0, 0, W, H);
  g.fillStyle = c.text; g.fillRect(ml * z, 3, (d.w - ml - mr) * z, H - 6);
  // υποδιαιρέσεις: αρίθμηση από το αριστερό περιθώριο, προς τις δύο κατευθύνσεις
  g.fillStyle = c.tick; g.strokeStyle = c.tick; g.lineWidth = 1;
  g.font = '9px "Segoe UI", sans-serif'; g.textAlign = 'center'; g.textBaseline = 'middle';
  const step = unitPx() / 4;
  for (let i = -Math.floor(ml / step); ml + i * step <= d.w; i++) {
    const x = Math.round((ml + i * step) * z) + 0.5;
    if (i % 4 === 0) { const n = Math.abs(i / 4); if (n) g.fillText(String(n), x, H / 2); }
    else { const h = i % 2 ? 2 : 5; g.beginPath(); g.moveTo(x, H / 2 - h / 2); g.lineTo(x, H / 2 + h / 2); g.stroke(); }
  }
  // σημάδια εσοχών
  const ind = hDrag?.ind || currentIndents();
  const xL = (ml + ind.L) * z; const xF = (ml + ind.L + ind.F) * z; const xR = (d.w - mr - ind.R) * z;
  g.fillStyle = c.mark; g.strokeStyle = c.markEdge;
  const tri = (x, down) => {
    g.beginPath();
    if (down) { g.moveTo(x - 5, 0.5); g.lineTo(x + 5, 0.5); g.lineTo(x, 7); }
    else { g.moveTo(x - 5, 14); g.lineTo(x + 5, 14); g.lineTo(x, 7.5); }
    g.closePath(); g.fill(); g.stroke();
  };
  tri(xF, true); tri(xL, false);
  g.fillRect(xL - 5, 14.5, 10, 6); g.strokeRect(xL - 5 + 0.5, 14.5, 9, 6);
  tri(xR, false);
  // στηλοθέτες της παραγράφου
  for (const t of (hDrag?.tabs || currentTabs())) { if (t._gone) continue; drawTabGlyph(g, Math.round((ml + ind.L + t.pos * PTPX) * z) + 0.5, t.type || 'left', c); }
}

function hitH(e) {
  const cv = $('#ruler'); const r = cv.getBoundingClientRect();
  const z = state.zoom / 100; const d = pageDims(); const ind = currentIndents();
  const x = (e.clientX - r.left) / z; const y = e.clientY - r.top;
  const near = (v) => Math.abs(x - v) <= 6 / z;
  const xL = d.ml + ind.L; const xF = xL + ind.F; const xR = d.w - d.mr - ind.R;
  // όπως στο Word: ▽ πάνω = πρώτη γραμμή, △ κάτω = προεξοχή, ▭ = αριστερή εσοχή,
  // η λωρίδα ανάμεσα στα τρίγωνα πάνω στο όριο γκρι/λευκού = περιθώριο
  if (y >= 12) { const ts = currentTabs(); const i = ts.findIndex((t) => near(xL + t.pos * PTPX)); if (i >= 0) return 'tab:' + i; }
  if (y <= 7 && near(xF)) return 'first';
  if (y >= 15 && near(xL)) return 'left';
  if (y >= 11 && near(xL)) return 'hanging';
  if (y >= 11 && near(xR)) return 'right';
  if (Math.abs(x - d.ml) <= 4 / z) return 'ml';
  if (Math.abs(x - (d.w - d.mr)) <= 4 / z) return 'mr';
  if (y > 7 && near(xL)) return 'hanging';
  if (y > 7 && near(xR)) return 'right';
  return null;
}
const TIPS = { first: 'Εσοχή πρώτης γραμμής', hanging: 'Προεξοχή', left: 'Αριστερή εσοχή', right: 'Δεξιά εσοχή', ml: 'Αριστερό περιθώριο', mr: 'Δεξί περιθώριο' };

/* ---------------- Κατακόρυφος ---------------- */
/** Ύψος και αρχή κάθε σελίδας (λαμβάνει υπόψη ενότητες με άλλο μέγεθος/προσανατολισμό). */
function pageGeom(total, d) {
  const st = editor.storage.PaginationPlus || {}; const hs = []; const tops = []; let y = 0;
  for (let p = 0; p < total; p++) { const h = (st.pageHeightOf && st.pageHeightOf(p + 1)) || d.h; tops.push(y); hs.push(h); y += h + GAP; }
  return { hs, tops };
}
let vDrag = null;
/**
 * Κατακόρυφος χάρακας όπως στο Word: στενή λωρίδα ακριβώς αριστερά της σελίδας, με ύψος όσο το ορατό τμήμα.
 * Ζωγραφίζονται μόνο οι σελίδες που φαίνονται, οπότε το κόστος δεν εξαρτάται από το μήκος του εγγράφου.
 */
export function drawVRuler() {
  const cv = $('#vruler'); const wrap = $('#vrulerWrap'); if (!cv || !wrap || wrap.hidden) return;
  const pageEl = $('#page'); const canvasEl = $('#canvas'); if (!pageEl || !canvasEl) return;
  const d = pageDims(); const z = state.zoom / 100; const c = colors();
  const rw = $('#rulerWrap'); const stick = rw && !rw.hidden ? rw.offsetHeight : 0;
  if (wrap.style.top !== stick + 'px') wrap.style.top = stick + 'px';
  const cr = canvasEl.getBoundingClientRect(); const top = wrap.getBoundingClientRect().top;
  const H = Math.max(0, Math.round(cr.bottom - top));
  const dpr = window.devicePixelRatio || 1;
  if (cv.width !== 22 * dpr || cv.height !== H * dpr) { cv.width = 22 * dpr; cv.height = H * dpr; cv.style.width = '22px'; cv.style.height = H + 'px'; }
  const g = cv.getContext('2d'); g.setTransform(dpr, 0, 0, dpr, 0, 0); g.clearRect(0, 0, 22, H);
  const pr = pageEl.getBoundingClientRect(); const off = pr.top - top; // θέση της 1ης σελίδας μέσα στον χάρακα
  const total = pageCount(); const pg = pageGeom(total, d);
  const mt = vDrag?.mt ?? d.mt; const mb = vDrag?.mb ?? d.mb;
  g.font = '9px "Segoe UI", sans-serif'; g.textAlign = 'center'; g.textBaseline = 'middle';
  const step = unitPx() / 4;
  for (let p = 0; p < total; p++) {
    const y0 = off + pg.tops[p] * z; const ph = pg.hs[p] * z;
    if (y0 > H || y0 + ph < 0) continue; // εκτός οθόνης
    g.fillStyle = c.margin; g.fillRect(0, y0, 22, ph);
    g.fillStyle = c.text; g.fillRect(3, y0 + mt * z, 16, ph - (mt + mb) * z);
    g.fillStyle = c.tick; g.strokeStyle = c.tick;
    for (let i = -Math.floor(mt / step); mt + i * step <= pg.hs[p]; i++) {
      const y = Math.round(y0 + (mt + i * step) * z) + 0.5; if (y < -8 || y > H + 8) continue;
      if (i % 4 === 0) { const n = Math.abs(i / 4); if (n) g.fillText(String(n), 11, y); }
      else { const w = i % 2 ? 2 : 5; g.beginPath(); g.moveTo(11 - w / 2, y); g.lineTo(11 + w / 2, y); g.stroke(); }
    }
  }
}
let vRaf = 0;
/** Ξαναζωγράφισμα στο επόμενο καρέ (για κύλιση/αλλαγή μεγέθους) — το πολύ μία φορά ανά καρέ. */
export function drawVRulerFrame() { if (!vRaf) vRaf = requestAnimationFrame(() => { vRaf = 0; drawVRuler(); }); }
function hitV(e) {
  const z = state.zoom / 100; const d = pageDims(); const pg = pageGeom(pageCount(), d);
  const yPage = (e.clientY - $('#page').getBoundingClientRect().top) / z; let p = 0; while (p < pg.tops.length - 1 && yPage > pg.tops[p + 1]) p++; const y = yPage - pg.tops[p];
  if (Math.abs(y - d.mt) <= 4 / z) return { kind: 'mt', page: p, top: pg.tops[p], h: pg.hs[p] };
  if (Math.abs(y - (pg.hs[p] - d.mb)) <= 4 / z) return { kind: 'mb', page: p, top: pg.tops[p], h: pg.hs[p] };
  return null;
}

/* ---------------- Οδηγός & ετικέτα κατά το σύρσιμο ---------------- */
let guide; let tip;
function showGuide(vertical, pos, text, e) {
  if (!guide) { guide = document.createElement('div'); guide.className = 'ruler-guide'; document.body.appendChild(guide); tip = document.createElement('div'); tip.className = 'ruler-tip'; document.body.appendChild(tip); }
  const cr = $('#canvas').getBoundingClientRect();
  guide.hidden = false; tip.hidden = false;
  guide.classList.toggle('h', !vertical);
  if (vertical) Object.assign(guide.style, { left: pos + 'px', top: cr.top + 'px', width: '0px', height: cr.height + 'px' });
  else Object.assign(guide.style, { top: pos + 'px', left: cr.left + 'px', height: '0px', width: cr.width + 'px' });
  tip.textContent = text;
  tip.style.left = Math.min(window.innerWidth - 220, e.clientX + 14) + 'px'; tip.style.top = (e.clientY + 16) + 'px';
}
const hideGuide = () => { if (guide) { guide.hidden = true; tip.hidden = true; } };

function setMargins(patch) {
  const d = pageDims();
  changeLayout({ margins: 'custom', custom: { t: d.mt, b: d.mb, l: d.ml, r: d.mr, ...patch } });
}

export function init() {
  const cv = $('#ruler'); const vcv = $('#vruler');
  // ο κατακόρυφος χάρακας ακολουθεί την κύλιση και το μέγεθος του παραθύρου
  $('#canvas')?.addEventListener('scroll', drawVRulerFrame, { passive: true });
  window.addEventListener('resize', drawVRulerFrame);
  // αλλαγή θέματος (φωτεινό/σκούρο): ξαναζωγραφίζονται και οι δύο χάρακες
  new MutationObserver(() => { drawRuler(); requestAnimationFrame(() => drawVRuler()); }).observe(document.documentElement, { attributes: true, attributeFilter: ['class', 'data-theme'] });
  matchMedia('(prefers-color-scheme: dark)').addEventListener?.('change', () => { drawRuler(); drawVRuler(); });
  const snap = (v, e) => (e.altKey ? v : Math.round(v / (unitPx() / 8)) * (unitPx() / 8));

  cv.addEventListener('mousemove', (e) => {
    if (hDrag) return;
    const k = hitH(e);
    cv.style.cursor = k === 'ml' || k === 'mr' ? 'col-resize' : k ? 'pointer' : 'default';
    cv.title = k ? (k.startsWith('tab:') ? 'Στηλοθέτης — σύρε για μετακίνηση, έξω από τον χάρακα για κατάργηση, διπλό κλικ για ρυθμίσεις' : TIPS[k]) : `Κλικ: ${TAB_NAMES[tabSel]} εδώ · Διπλό κλικ: Διαμόρφωση σελίδας`;
  });
  cv.addEventListener('mousedown', (e) => {
    const kind = hitH(e);
    const r0 = cv.getBoundingClientRect(); const z0 = state.zoom / 100; const d0 = pageDims(); const ind0 = currentIndents();
    if (kind && kind.startsWith('tab:')) {
      e.preventDefault(); const i = +kind.slice(4); const tabs = currentTabs().map((t) => ({ ...t })); hDrag = { kind, ml: d0.ml, mr: d0.mr, ind: ind0, tabs };
      const move = (ev) => { const x = (ev.clientX - r0.left) / z0; const pos = Math.max(0, snap(x - d0.ml - ind0.L, ev)) / PTPX; tabs[i].pos = Math.round(pos * 10) / 10; tabs[i]._gone = Math.abs(ev.clientY - (r0.top + H / 2)) > 30; showGuide(true, r0.left + (d0.ml + ind0.L + tabs[i].pos * PTPX) * z0, tabs[i]._gone ? 'Κατάργηση στηλοθέτη' : `Στηλοθέτης: ${fmt(tabs[i].pos * PTPX)}`, ev); drawRuler(); };
      const up = () => { document.removeEventListener('mousemove', move); document.removeEventListener('mouseup', up); hideGuide(); hDrag = null; const old = currentTabs()[i]; setTabs((ts) => { const k = ts.findIndex((t) => t.pos === old.pos && t.type === old.type); if (k < 0) return ts; if (tabs[i]._gone) ts.splice(k, 1); else ts[k] = { ...ts[k], pos: tabs[i].pos }; return ts; }); drawRuler(); };
      document.addEventListener('mousemove', move); document.addEventListener('mouseup', up); return;
    }
    if (!kind) {
      // κλικ στη λευκή περιοχή: νέος στηλοθέτης (ή εσοχή, ανάλογα με τον επιλογέα)
      const x = (e.clientX - r0.left) / z0; if (x <= d0.ml || x >= d0.w - d0.mr || e.clientY - r0.top < 6 || e.detail > 1) return;
      e.preventDefault(); const rel = Math.max(0, snap(x - d0.ml - ind0.L, e));
      if (tabSel === 'first') { ch().setParagraphSpacing({ firstLine: Math.round(rel * 0.75 * 10) / 10 || null }).run(); return drawRuler(); }
      if (tabSel === 'hanging') { const L = Math.max(0, snap(x - d0.ml, e)); ch().setParagraphSpacing({ indent: L / 48, firstLine: Math.round((ind0.L + ind0.F - L) * 0.75 * 10) / 10 || null }).run(); return drawRuler(); }
      const pos = Math.round((rel / PTPX) * 10) / 10; setTabs((ts) => (ts.some((t) => Math.abs(t.pos - pos) < 1) ? ts : [...ts, { pos, type: tabSel, leader: 'none' }])); drawRuler(); return;
    }
    e.preventDefault();
    const d = pageDims();
    hDrag = { kind, ml: d.ml, mr: d.mr, ind: { ...currentIndents() }, start: { ...currentIndents() } };
    const r = cv.getBoundingClientRect(); const z = state.zoom / 100;
    const move = (ev) => {
      const raw = (ev.clientX - r.left) / z; const x = hDrag.ml + snap(raw - hDrag.ml, ev);
      const s = hDrag.start; const ind = hDrag.ind; let label = '';
      if (kind === 'ml') { hDrag.ml = Math.max(0, Math.min(d.w - hDrag.mr - MIN_TEXT, snap(raw, ev))); label = fmt(hDrag.ml); }
      else if (kind === 'mr') { hDrag.mr = Math.max(0, Math.min(d.w - hDrag.ml - MIN_TEXT, d.w - snap(raw, ev))); label = fmt(hDrag.mr); }
      else if (kind === 'first') { ind.F = Math.max(-s.L, Math.min(x - hDrag.ml - ind.L, d.w - hDrag.ml - hDrag.mr - ind.R - 20 - ind.L)); label = fmt(ind.F); }
      else if (kind === 'hanging') { const L = Math.max(0, Math.min(x - hDrag.ml, d.w - hDrag.ml - hDrag.mr - ind.R - 20)); ind.F = s.L + s.F - L; ind.L = L; label = fmt(L); }
      else if (kind === 'left') { ind.L = Math.max(Math.max(0, -s.F), Math.min(x - hDrag.ml, d.w - hDrag.ml - hDrag.mr - ind.R - 20)); label = fmt(ind.L); }
      else if (kind === 'right') { ind.R = Math.max(0, Math.min(d.w - hDrag.mr - x, d.w - hDrag.ml - hDrag.mr - ind.L - 20)); label = fmt(ind.R); }
      const gx = r.left + (kind === 'ml' ? hDrag.ml : kind === 'mr' ? d.w - hDrag.mr : kind === 'right' ? d.w - hDrag.mr - ind.R : kind === 'first' ? hDrag.ml + ind.L + ind.F : hDrag.ml + ind.L) * z;
      showGuide(true, gx, `${TIPS[kind]}: ${label}`, ev);
      drawRuler();
    };
    const up = () => {
      document.removeEventListener('mousemove', move); document.removeEventListener('mouseup', up);
      hideGuide();
      const k = hDrag.kind; const ind = hDrag.ind; const dd = hDrag; hDrag = null;
      if (k === 'ml' || k === 'mr') { if (dd.ml !== d.ml || dd.mr !== d.mr) setMargins({ l: Math.round(dd.ml), r: Math.round(dd.mr) }); else drawRuler(); return; }
      ch().setParagraphSpacing({ indent: ind.L / 48, firstLine: Math.round(ind.F * 0.75 * 10) / 10 || null, indentRight: Math.round(ind.R * 0.75 * 10) / 10 || null }).run();
      drawRuler();
    };
    document.addEventListener('mousemove', move); document.addEventListener('mouseup', up);
  });
  cv.addEventListener('dblclick', (e) => { const k = hitH(e); if (k && k.startsWith('tab:')) return commands.tabsDialog?.(); if (!k) { const r = cv.getBoundingClientRect(); const x = (e.clientX - r.left) / (state.zoom / 100); const d = pageDims(); if (x > d.ml && x < d.w - d.mr) return commands.tabsDialog?.(); } commands.pageSetupDialog?.(); });
  // επιλογέας στηλοθέτη (πάνω αριστερά, όπως στο Word)
  if (!document.getElementById('tabSel')) {
    const b = document.createElement('button'); b.id = 'tabSel'; b.className = 'tab-sel'; b.type = 'button'; b.innerHTML = '<canvas width="18" height="18"></canvas>';
    $('#rulerWrap')?.prepend(b); b.addEventListener('mousedown', (e) => e.preventDefault());
    b.addEventListener('click', () => { tabSel = TAB_KINDS[(TAB_KINDS.indexOf(tabSel) + 1) % TAB_KINDS.length]; paintTabSel(); });
    paintTabSel();
  }

  vcv.addEventListener('mousemove', (e) => { if (!vDrag) { const h = hitV(e); vcv.style.cursor = h ? 'row-resize' : 'default'; vcv.title = h ? (h.kind === 'mt' ? 'Πάνω περιθώριο' : 'Κάτω περιθώριο') : ''; } });
  vcv.addEventListener('mousedown', (e) => {
    const h = hitV(e); if (!h) return;
    e.preventDefault();
    const d = { ...pageDims(), h: h.h }; const z = state.zoom / 100; const top = $('#page').getBoundingClientRect().top + h.top * z;
    vDrag = { mt: d.mt, mb: d.mb };
    const move = (ev) => {
      const y = snap((ev.clientY - top) / z, ev);
      if (h.kind === 'mt') vDrag.mt = Math.max(0, Math.min(d.h - vDrag.mb - MIN_TEXT, y));
      else vDrag.mb = Math.max(0, Math.min(d.h - vDrag.mt - MIN_TEXT, d.h - y));
      const yy = top + (h.kind === 'mt' ? vDrag.mt : d.h - vDrag.mb) * z;
      showGuide(false, yy, `${h.kind === 'mt' ? 'Πάνω' : 'Κάτω'} περιθώριο: ${fmt(h.kind === 'mt' ? vDrag.mt : vDrag.mb)}`, ev);
      drawVRuler();
    };
    const up = () => {
      document.removeEventListener('mousemove', move); document.removeEventListener('mouseup', up);
      hideGuide(); const v = vDrag; vDrag = null;
      if (v.mt !== d.mt || v.mb !== d.mb) setMargins({ t: Math.round(v.mt), b: Math.round(v.mb) }); else drawVRuler();
    };
    document.addEventListener('mousemove', move); document.addEventListener('mouseup', up);
  });
}
