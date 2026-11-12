// Η σελίδα: τίτλος, ελεύθερα τοποθετημένα πλαίσια σημειώσεων (κλικ οπουδήποτε και γράφεις, όπως στο OneNote),
// μελάνι (πένα, μαρκαδόρος, γόμα), αναίρεση δομικών αλλαγών και εύρεση στη σελίδα.
import { S, $, $$, emit, on, commands, toast } from './state.js';
import { newBlock, uid } from '../core/model.js';
import { sanitize } from '../core/sanitize.js';

const canvas = () => $('#canvas');
const NS = 'http://www.w3.org/2000/svg';
let touchHook = () => {};
/** Κάθε αλλαγή περιεχομένου περνά από εδώ (σήμανση τροποποίησης και αυτόματη αποθήκευση). */
export function touch() { if (!S.page) return; S.page.modified = Date.now(); touchHook(); }
export function initPage({ onTouch }) {
  touchHook = onTouch;
  const cv = canvas();
  cv.addEventListener('pointerdown', onCanvasDown);
  cv.addEventListener('input', onInput);
  cv.addEventListener('focusout', onFocusOut);
  cv.addEventListener('click', onClick);
  cv.addEventListener('keydown', onKey);
  cv.addEventListener('focusin', () => emit('selection'));
  document.addEventListener('selectionchange', () => { const b = activeBody(); if (b) lastBody = b; emit('selection'); });
  const t = $('#pageTitle');
  t.addEventListener('input', () => { if (!S.page) return; S.page.title = t.innerText.replace(/\n/g, ' ').trim(); touch(); emit('pageTitle'); });
  t.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); focusFirstBlock(); } });
  t.addEventListener('paste', (e) => { e.preventDefault(); document.execCommand('insertText', false, (e.clipboardData.getData('text/plain') || '').replace(/\s+/g, ' ')); });
  new ResizeObserver(() => sizeCanvas()).observe($('#pageScroll'));
}

/* ---------- απόδοση ---------- */
export function renderPage() {
  const p = S.page; const cv = canvas();
  $$('.note', cv).forEach((n) => n.remove());
  $('#page').hidden = !p; if (!p) return;
  const t = $('#pageTitle'); if (t.innerText !== p.title) t.innerText = p.title;
  $('#page').classList.toggle('no-title', !!p.hideTitle);
  const d = new Date(p.created);
  $('#pageDate').textContent = `${d.toLocaleDateString('el-GR', { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' })}   ${d.toLocaleTimeString('el-GR', { hour: '2-digit', minute: '2-digit' })}`;
  const pg = $('#page'); pg.style.background = p.bg || ''; pg.dataset.rules = p.rules || 'none';
  for (const b of p.blocks) cv.appendChild(blockEl(b));
  drawInk(); sizeCanvas(); applyZoom();
}
function blockEl(b) {
  const el = document.createElement('div'); el.className = 'note'; el.dataset.id = b.id;
  el.style.left = b.x + 'px'; el.style.top = b.y + 'px'; el.style.width = b.w + 'px';
  el.innerHTML = '<div class="note-bar" title="Μετακίνηση πλαισίου"><span></span></div><div class="note-body" contenteditable="true" spellcheck="true"></div><div class="note-rs" title="Αλλαγή πλάτους"></div>';
  el.querySelector('.note-body').innerHTML = sanitize(b.html);
  return el;
}
const blockOf = (el) => S.page?.blocks.find((b) => b.id === el?.closest('.note')?.dataset.id);
export function sizeCanvas() {
  const cv = canvas(); const sc = $('#pageScroll'); if (!S.page || !sc) return;
  let bottom = 0; let right = 0;
  for (const n of $$('.note', cv)) { bottom = Math.max(bottom, n.offsetTop + n.offsetHeight); right = Math.max(right, n.offsetLeft + n.offsetWidth); }
  for (const s of S.page.ink) for (const [x, y] of s.pts) { bottom = Math.max(bottom, y + 20); right = Math.max(right, x + 20); }
  const z = S.zoom || 1;
  cv.style.minHeight = Math.max(bottom + 360, (sc.clientHeight - 120) / z) + 'px';
  cv.style.minWidth = Math.max(right + 160, (sc.clientWidth - 40) / z) + 'px';
}
export function applyZoom() { $('#page').style.zoom = S.zoom; sizeCanvas(); }

/* ---------- αναίρεση δομικών αλλαγών (μετακίνηση, διαγραφή, μελάνι) ---------- */
// Το κείμενο μέσα σε ένα πλαίσιο έχει τη δική του (ενσωματωμένη) αναίρεση του browser.
const undo = []; const redo = [];
// ποια αλλαγή έγινε τελευταία (κείμενο ή δομή), ώστε το Ctrl+Z να αναιρεί πάντα την πιο πρόσφατη, όπως στο OneNote
let lastText = 0; let lastStruct = 0; let tick = 0;
export const structIsNewer = () => lastStruct > lastText;
const snap = () => JSON.stringify({ blocks: S.page.blocks, ink: S.page.ink });
export function pushUndo(label) { if (!S.page) return; lastStruct = ++tick; undo.push({ id: S.page.id, label, s: snap(), t: tick }); if (undo.length > 100) undo.shift(); redo.length = 0; emit('undo'); }
export function clearUndo() { undo.length = 0; redo.length = 0; emit('undo'); }
function restore(from, to) {
  while (from.length && from.at(-1).id !== S.page?.id) from.pop();
  const e = from.pop(); if (!e) return false;
  to.push({ id: S.page.id, label: e.label, s: snap(), t: e.t });
  lastStruct = from === undo ? (undo.filter((x) => x.id === S.page.id).at(-1)?.t || 0) : ++tick;
  const keep = activeBody()?.closest('.note')?.dataset.id;
  const o = JSON.parse(e.s); S.page.blocks = o.blocks; S.page.ink = o.ink; renderPage(); touch(); emit('undo');
  // ο κέρσορας μένει στο ίδιο πλαίσιο (αν υπάρχει ακόμα)
  const el = keep && $(`.note[data-id="${keep}"] .note-body`, canvas());
  if (el) { el.focus(); const r = document.createRange(); r.selectNodeContents(el); r.collapse(false); const sel = getSelection(); sel.removeAllRanges(); sel.addRange(r); }
  return true;
}
export const undoInfo = () => ({ undo: undo.filter((e) => e.id === S.page?.id).at(-1)?.label, redo: redo.filter((e) => e.id === S.page?.id).at(-1)?.label });
export function pageUndo() { return restore(undo, redo); }
export function pageRedo() { return restore(redo, undo); }

/* ---------- πλαίσια ---------- */
let lastBody = null;
/** Το πλαίσιο (note-body) όπου βρίσκεται η επιλογή κειμένου. */
export function activeBody() {
  const s = getSelection(); const n = s.rangeCount ? s.anchorNode : null;
  const el = n ? (n.nodeType === 1 ? n : n.parentElement) : null;
  return el?.closest?.('.note-body') || (document.activeElement?.classList?.contains('note-body') ? document.activeElement : null);
}
export const lastActiveBody = () => (lastBody?.isConnected ? lastBody : null);
const isEmptyBody = (body) => !body.innerText.trim() && !body.querySelector('img, table, hr');
function pt(e) { const r = canvas().getBoundingClientRect(); const z = S.zoom || 1; return { x: (e.clientX - r.left) / z, y: (e.clientY - r.top) / z }; }
/** Νέο πλαίσιο στη θέση (x, y) και εστίαση. */
export function addBlock(x, y, html, { focus = true, w } = {}) {
  pushUndo('Νέο πλαίσιο');
  const b = newBlock(Math.max(0, x), Math.max(0, y), html ? sanitize(html) : undefined, w); S.page.blocks.push(b);
  const el = blockEl(b); canvas().appendChild(el); sizeCanvas();
  if (focus) { const body = el.querySelector('.note-body'); body.focus(); const r = document.createRange(); r.selectNodeContents(body); r.collapse(false); const s = getSelection(); s.removeAllRanges(); s.addRange(r); }
  touch(); return el;
}
/** Θέση για νέο πλαίσιο κάτω από ό,τι υπάρχει ήδη. */
export function freeSpot() {
  let y = 0; for (const n of $$('.note', canvas())) y = Math.max(y, n.offsetTop + n.offsetHeight);
  return { x: 40, y: S.page.blocks.length ? y + 24 : 12 };
}
export function focusFirstBlock() {
  const n = $('.note .note-body', canvas()); if (n) { n.focus(); return; }
  addBlock(40, 12);
}
export function deleteBlock(el) {
  const b = blockOf(el); if (!b) return; pushUndo('Διαγραφή πλαισίου');
  S.page.blocks = S.page.blocks.filter((x) => x !== b); el.closest('.note').remove(); sizeCanvas(); touch();
}
function onInput(e) {
  const body = e.target.closest('.note-body'); if (!body) return;
  const b = blockOf(body); if (!b) return;
  if (!body.firstElementChild && body.textContent) { document.execCommand('formatBlock', false, 'p'); }
  b.html = body.innerHTML; if (e.isTrusted) lastText = ++tick; touch(); sizeCanvasSoon();
}
let sizeT = 0; const sizeCanvasSoon = () => { cancelAnimationFrame(sizeT); sizeT = requestAnimationFrame(sizeCanvas); };
function onFocusOut(e) {
  const body = e.target.closest?.('.note-body'); if (!body) return;
  setTimeout(() => {
    if (!body.isConnected || body.contains(document.activeElement)) return;
    if (isEmptyBody(body)) { const b = blockOf(body); if (b) { S.page.blocks = S.page.blocks.filter((x) => x !== b); body.closest('.note').remove(); touch(); sizeCanvas(); } }
  }, 0);
}
function onClick(e) {
  // ετικέτα εκκρεμότητας: κλικ στο κουτάκι
  const p = e.target.closest('.note-body .tag-todo');
  if (p && e.offsetX < 22 && e.target === p) { e.preventDefault(); p.classList.toggle('done'); const b = blockOf(p); b.html = p.closest('.note-body').innerHTML; touch(); return; }
  const a = e.target.closest('.note-body a[href]');
  if (a && (e.ctrlKey || e.metaKey)) { e.preventDefault(); commands.openUrl?.(a.getAttribute('href')); }
}
function onKey(e) {
  const body = e.target.closest('.note-body'); if (!body) return;
  if (e.key === 'Tab') {
    const cell = getSelection().anchorNode?.parentElement?.closest('td, th');
    if (cell && body.contains(cell)) { e.preventDefault(); commands.nextCell(e.shiftKey); return; }
    e.preventDefault(); document.execCommand(e.shiftKey ? 'outdent' : 'indent'); return;
  }
  if (e.key === 'Escape') { e.preventDefault(); body.blur(); getSelection().removeAllRanges(); }
  if ((e.ctrlKey || e.metaKey) && !e.altKey && (e.key.toLowerCase() === 'z' || e.key.toLowerCase() === 'y') && structIsNewer() && e.key.toLowerCase() === 'z') { e.preventDefault(); pageUndo(); }
}

/* ---------- σύρσιμο, αλλαγή πλάτους, νέο πλαίσιο με κλικ, μελάνι ---------- */
function onCanvasDown(e) {
  if (e.button !== 0) return;
  const cv = canvas();
  if (S.tool !== 'type') { inkDown(e); return; }
  const bar = e.target.closest('.note-bar'); const rs = e.target.closest('.note-rs');
  if (bar || rs) {
    e.preventDefault(); const el = e.target.closest('.note'); const b = blockOf(el); if (!b) return;
    const start = pt(e); const x0 = b.x; const y0 = b.y; const w0 = b.w; let moved = false;
    el.classList.add('dragging'); cv.setPointerCapture(e.pointerId);
    const mv = (ev) => {
      const p = pt(ev); const dx = p.x - start.x; const dy = p.y - start.y;
      if (!moved && Math.hypot(dx, dy) < 2) return;
      if (!moved) { moved = true; pushUndo(bar ? 'Μετακίνηση πλαισίου' : 'Αλλαγή πλάτους'); }
      if (bar) { b.x = Math.max(0, Math.round(x0 + dx)); b.y = Math.max(0, Math.round(y0 + dy)); el.style.left = b.x + 'px'; el.style.top = b.y + 'px'; }
      else { b.w = Math.max(80, Math.round(w0 + dx)); el.style.width = b.w + 'px'; }
    };
    const up = () => { cv.removeEventListener('pointermove', mv); cv.removeEventListener('pointerup', up); el.classList.remove('dragging'); if (moved) { touch(); sizeCanvas(); } else if (bar) el.querySelector('.note-body').focus(); };
    cv.addEventListener('pointermove', mv); cv.addEventListener('pointerup', up);
    return;
  }
  if (e.target === cv || e.target.closest('#ink')) {
    // κλικ σε κενό σημείο: νέο πλαίσιο εκεί (όπως στο OneNote)
    e.preventDefault(); const p = pt(e); addBlock(p.x - 6, p.y - 10);
  }
}

/* ---------- μελάνι ---------- */
const pathD = (pts) => {
  if (!pts.length) return '';
  if (pts.length === 1) return `M${pts[0][0]} ${pts[0][1]} l0.01 0`;
  let d = `M${pts[0][0]} ${pts[0][1]}`;
  for (let i = 1; i < pts.length - 1; i++) { const [x, y] = pts[i]; const [nx, ny] = pts[i + 1]; d += ` Q${x} ${y} ${(x + nx) / 2} ${(y + ny) / 2}`; }
  const l = pts.at(-1); return d + ` L${l[0]} ${l[1]}`;
};
function strokeEl(s) {
  const p = document.createElementNS(NS, 'path'); p.setAttribute('d', pathD(s.pts)); p.dataset.id = s.id;
  p.setAttribute('stroke', s.color); p.setAttribute('stroke-width', s.size); p.setAttribute('class', s.tool === 'hl' ? 'hl' : 'pen');
  return p;
}
export function drawInk() { const svg = $('#ink'); svg.textContent = ''; for (const s of S.page?.ink || []) svg.appendChild(strokeEl(s)); }
function inkDown(e) {
  e.preventDefault(); const cv = canvas(); cv.setPointerCapture(e.pointerId);
  if (S.tool === 'eraser') {
    let pushed = false; const R = 6;
    const erase = (ev) => {
      const p = pt(ev); const hit = S.page.ink.filter((s) => s.pts.some(([x, y]) => Math.hypot(x - p.x, y - p.y) <= R + s.size / 2));
      if (!hit.length) return; if (!pushed) { pushUndo('Γόμα'); pushed = true; }
      S.page.ink = S.page.ink.filter((s) => !hit.includes(s)); for (const s of hit) $(`#ink [data-id="${s.id}"]`)?.remove();
    };
    erase(e);
    const up = () => { cv.removeEventListener('pointermove', erase); cv.removeEventListener('pointerup', up); if (pushed) touch(); };
    cv.addEventListener('pointermove', erase); cv.addEventListener('pointerup', up); return;
  }
  const cfg = S.tool === 'hl' ? S.hl : S.pen;
  const s = { id: uid(), tool: S.tool === 'hl' ? 'hl' : 'pen', color: cfg.color, size: cfg.size, pts: [] };
  const add = (ev) => { const p = pt(ev); const l = s.pts.at(-1); if (l && Math.hypot(l[0] - p.x, l[1] - p.y) < 1) return; s.pts.push([Math.round(p.x * 10) / 10, Math.round(p.y * 10) / 10]); };
  add(e); const el = strokeEl(s); $('#ink').appendChild(el);
  const mv = (ev) => { for (const c of ev.getCoalescedEvents?.() || [ev]) add(c); el.setAttribute('d', pathD(s.pts)); };
  const up = () => { cv.removeEventListener('pointermove', mv); cv.removeEventListener('pointerup', up); pushUndo(s.tool === 'hl' ? 'Μαρκαδόρος' : 'Πένα'); S.page.ink.push(s); touch(); sizeCanvas(); };
  cv.addEventListener('pointermove', mv); cv.addEventListener('pointerup', up);
}
export function setTool(t) {
  S.tool = t; canvas().classList.toggle('drawing', t !== 'type'); canvas().dataset.tool = t;
  if (t !== 'type') { document.activeElement?.blur?.(); getSelection().removeAllRanges(); }
  emit('tool');
}
on('page', () => setTool(S.tool));

/* ---------- εύρεση στη σελίδα ---------- */
/** Κανονικοποίηση χαρακτήρα για αναζήτηση χωρίς τόνους και πεζά-κεφαλαία (1 προς 1, ώστε να μένουν οι θέσεις). */
export const normCh = (c) => { const n = c.normalize('NFD').replace(/\p{M}/gu, '').toLowerCase(); return n.length === 1 ? n : c.toLowerCase().slice(0, 1) || c; };
export const norm = (s) => [...s].map(normCh).join('');
let found = []; let cur = -1;
export function findInPage(q) {
  found = []; cur = -1; const roots = [$('#pageTitle'), ...$$('.note-body', canvas())];
  const nq = norm(q);
  if (nq) for (const root of roots) {
    const w = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
    for (let n = w.nextNode(); n; n = w.nextNode()) {
      const t = [...n.data].map(normCh).join(''); // ίδιο μήκος σε UTF-16 για τους συνηθισμένους χαρακτήρες
      if (t.length !== n.data.length) continue;
      let i = t.indexOf(nq); while (i >= 0) { const r = new Range(); r.setStart(n, i); r.setEnd(n, i + nq.length); found.push(r); i = t.indexOf(nq, i + nq.length); }
    }
  }
  paint(); return found.length;
}
function paint() {
  if (!window.CSS?.highlights) return;
  CSS.highlights.set('find', new Highlight(...found));
  if (cur >= 0 && found[cur]) CSS.highlights.set('find-cur', new Highlight(found[cur])); else CSS.highlights.delete('find-cur');
}
export function findStep(d) {
  if (!found.length) return 0; cur = (cur + d + found.length) % found.length; paint();
  const r = found[cur].getBoundingClientRect(); const sc = $('#pageScroll'); const sr = sc.getBoundingClientRect();
  if (r.top < sr.top + 40 || r.bottom > sr.bottom - 40) sc.scrollTop += r.top - sr.top - sc.clientHeight / 3;
  return cur + 1;
}
export function clearFind() { found = []; cur = -1; if (window.CSS?.highlights) { CSS.highlights.delete('find'); CSS.highlights.delete('find-cur'); } }
export const findState = () => ({ n: found.length, cur: cur + 1 });
void toast;
