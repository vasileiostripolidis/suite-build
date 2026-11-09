// Μελάνι απευθείας πάνω στη σελίδα: διάφανη επιφάνεια πάνω από το έγγραφο· οι πινελιές μιας «συνεδρίας»
// γίνονται ένα αντικείμενο μελανιού μπροστά από το κείμενο, στη θέση όπου σχεδιάστηκαν (επεξεργάσιμο με διπλό κλικ).
import { $, commands, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { setDirty, toast } from '../app/ui.js';
import { svgToDataUrl } from '../graphics/svg.js';
import { inkSvg } from './draw17.js';
import { icons } from '../core/icons.js';

let on = false; let ov = null; let items = []; let tool = 'pen'; let cur = null;
const PAD = 6;
const host = () => editor.view.dom.parentElement;
const scale = () => { const r = editor.view.dom.getBoundingClientRect(); return r.width / (editor.view.dom.offsetWidth || 1) || 1; };
function pt(e) { const r = editor.view.dom.getBoundingClientRect(); const s = scale(); return [+((e.clientX - r.left) / s).toFixed(1), +((e.clientY - r.top) / s).toFixed(1)]; }
function place() { if (!ov) return; const d = editor.view.dom; Object.assign(ov.style, { left: d.offsetLeft + 'px', top: d.offsetTop + 'px', width: d.offsetWidth + 'px', height: d.offsetHeight + 'px' }); }
function render() { if (!ov) return; const d = editor.view.dom; ov.innerHTML = inkSvg({ w: d.offsetWidth, h: d.offsetHeight, items }).replace('<svg ', '<svg style="position:absolute;inset:0" '); }

/** Αντικείμενα μελανιού σελίδας (για τη γόμα / επανεπεξεργασία). */
function pageInkAt(e) {
  ov.style.pointerEvents = 'none'; const el = document.elementFromPoint(e.clientX, e.clientY); ov.style.pointerEvents = '';
  const img = el?.closest?.('img[data-ink]'); if (!img || !editor.view.dom.contains(img)) return null;
  const pos = editor.view.posAtDOM(img.closest('[data-resize-container]') || img, 0); const n = editor.state.doc.nodeAt(pos);
  return n?.type.name === 'image' && n.attrs.ink?.page ? { pos, n, img } : null;
}
/** Επαναφέρει ένα δεσμευμένο αντικείμενο στη συνεδρία (για να σβηστεί ή να συμπληρωθεί). */
function absorb(hit) {
  const r = hit.img.getBoundingClientRect(); const v = editor.view.dom.getBoundingClientRect(); const s = scale();
  const ox = (r.left - v.left) / s; const oy = (r.top - v.top) / s; const k = (r.width / s) / (hit.n.attrs.ink.w || 1);
  for (const it of hit.n.attrs.ink.items || []) if (it.t === 'stroke') items.push({ ...it, width: it.width * k, pts: it.pts.map(([x, y]) => [+(ox + x * k).toFixed(1), +(oy + y * k).toFixed(1)]) });
  editor.view.dispatch(editor.state.tr.delete(hit.pos, hit.pos + hit.n.nodeSize));
  render();
}

export function commit() {
  const strokes = items.filter((i) => i.t === 'stroke' && i.pts.length); items = []; cur = null; render();
  if (!strokes.length) return false;
  let x1 = Infinity; let y1 = Infinity; let x2 = -Infinity; let y2 = -Infinity;
  for (const s of strokes) for (const [x, y] of s.pts) { x1 = Math.min(x1, x - s.width); y1 = Math.min(y1, y - s.width); x2 = Math.max(x2, x + s.width); y2 = Math.max(y2, y + s.width); }
  x1 -= PAD; y1 -= PAD; x2 += PAD; y2 += PAD;
  const w = Math.ceil(x2 - x1); const h = Math.ceil(y2 - y1);
  const ink = { w, h, bg: '', page: true, items: strokes.map((s) => ({ ...s, pts: s.pts.map(([x, y]) => [+(x - x1).toFixed(1), +(y - y1).toFixed(1)]) })) };
  // αγκύρωση στο μπλοκ πρώτου επιπέδου που βρίσκεται στο ύψος της πάνω-αριστερής γωνίας
  const v = editor.view.dom.getBoundingClientRect(); const s = scale();
  const hit = editor.view.posAtCoords({ left: v.left + (editor.view.dom.offsetWidth / 2) * s, top: v.top + Math.max(0, y1) * s }) || { pos: 0 };
  const $p = editor.state.doc.resolve(Math.min(hit.pos, editor.state.doc.content.size)); const at = $p.depth ? $p.before(1) : 0;
  const tr0 = editor.state.tr; const selBefore = editor.state.selection.from;
  editor.view.dispatch(tr0.insert(at, editor.schema.nodes.image.create({ src: svgToDataUrl(inkSvg(ink)), width: w, ink, alt: 'Μελάνι', wrap: 'front', posX: 0, posY: 0 })));
  // διόρθωση θέσης με βάση την πραγματική θέση του περιέκτη
  requestAnimationFrame(() => {
    const n = editor.state.doc.nodeAt(at); const dom = editor.view.nodeDOM(at); if (!n || !dom) return;
    const r = dom.getBoundingClientRect(); const v2 = editor.view.dom.getBoundingClientRect(); const s2 = scale();
    const posX = Math.round(x1 - (r.left - v2.left) / s2); const posY = Math.round(y1 - (r.top - v2.top) / s2);
    editor.view.dispatch(editor.state.tr.setNodeMarkup(at, undefined, { ...n.attrs, posX, posY }).setMeta('addToHistory', false));
    setDirty(true);
  });
  return true;
}

function down(e) {
  if (e.button !== 0 && e.pointerType === 'mouse') return;
  e.preventDefault(); ov.setPointerCapture(e.pointerId); const p = pt(e);
  if (tool === 'eraser') { const hit = pageInkAt(e); if (hit) absorb(hit); cur = { t: 'erase' }; erase(p); return; }
  const width = +store.get('ink.width', 2); const t = store.get('ink.tool', 'pen');
  cur = { t: 'stroke', tool: t, color: store.get('ink.color', '#1f1f1f'), width: t === 'highlighter' ? Math.max(width, 10) : e.pointerType === 'pen' && e.pressure ? +(width * (0.4 + e.pressure * 1.2)).toFixed(2) : width, pts: [p] };
  items.push(cur); render();
}
function erase(p) { const rad = Math.max(8, +store.get('ink.width', 2) * 2); const n = items.length; items = items.filter((it) => !it.pts.some((q) => Math.hypot(q[0] - p[0], q[1] - p[1]) < rad)); if (n !== items.length) render(); }
function move(e) {
  if (!cur) return; const p = pt(e);
  if (cur.t === 'erase') { const hit = pageInkAt(e); if (hit) absorb(hit); erase(p); return; }
  const l = cur.pts[cur.pts.length - 1]; if (Math.hypot(p[0] - l[0], p[1] - l[1]) < 1.2) return; cur.pts.push(p); render();
}
function up() { cur = null; }

export function setMode(v, t) {
  if (t) tool = t;
  if (v === on) { document.querySelectorAll('[data-cmd="inkPage"],[data-cmd="inkPageEraser"]').forEach((b) => b.classList.toggle('on', on && (b.dataset.cmd === 'inkPageEraser') === (tool === 'eraser'))); return; }
  on = v;
  if (on) {
    ov = document.createElement('div'); ov.className = 'page-ink-layer'; ov.title = 'Σχεδίαση στη σελίδα — Esc για τέλος';
    host().appendChild(ov); place(); render();
    ov.addEventListener('pointerdown', down); ov.addEventListener('pointermove', move); ov.addEventListener('pointerup', up); ov.addEventListener('pointercancel', up);
    toast('Σχεδίαση στη σελίδα: σχεδίασε με το ποντίκι ή τη γραφίδα. Esc ή ξανά το κουμπί για τέλος.');
  } else { commit(); ov?.remove(); ov = null; }
  document.body.classList.toggle('page-ink-on', on);
  document.querySelectorAll('[data-cmd="inkPage"],[data-cmd="inkPageEraser"]').forEach((b) => b.classList.toggle('on', on && (b.dataset.cmd === 'inkPageEraser') === (tool === 'eraser')));
}
export const isOn = () => on;

export function init() {
  commands.inkPage = () => setMode(!(on && tool === 'pen'), 'pen');
  commands.inkPageEraser = () => setMode(!(on && tool === 'eraser'), 'eraser');
  document.addEventListener('keydown', (e) => { if (on && e.key === 'Escape') { e.preventDefault(); setMode(false); } }, true);
  new ResizeObserver(() => { place(); }).observe(editor.view.dom);
  document.addEventListener('click', (e) => { if (on && e.target.closest?.('.tabs .tab:not([data-tab="draw"])')) setMode(false); }, true);
  window.__grafidaPageInk = { commit, setMode, isOn };
  const grp = $('[data-panel="draw"] .group');
  grp?.querySelector('.row')?.insertAdjacentHTML('afterbegin', '<button class="btn big" data-cmd="inkPage" title="Σχεδίαση απευθείας πάνω στη σελίδα"><i data-lucide="pen-tool"></i><span>Σχεδίαση στη σελίδα</span></button><button class="btn big" data-cmd="inkPageEraser" title="Γόμα για το μελάνι της σελίδας"><i data-lucide="eraser"></i><span>Γόμα</span></button>');
  icons();
}
