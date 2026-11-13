// Προβολή παρουσίασης σε πλήρη οθόνη: μεταβάσεις, πλοήγηση, αυτόματη προώθηση, μαύρη/λευκή οθόνη, προβολή παρουσιαστή.
import { S, $, toast } from './state.js';
import { drawSlide, drawShape } from '../core/render.js';
import { stepsOf, initiallyHidden } from '../core/anim.js';
import { imageGetter, preloadAll } from './images.js';
import { icons } from './icons.js';

const images = imageGetter();
const isDesktop = typeof window !== 'undefined' && !!window.__TAURI_INTERNALS__;
let show = null;

async function fullscreen(on) {
  try {
    if (isDesktop) { const { getCurrentWindow } = await import('@tauri-apps/api/window'); await getCurrentWindow().setFullscreen(on); }
    else if (on) await document.documentElement.requestFullscreen?.(); else if (document.fullscreenElement) await document.exitFullscreen();
  } catch { /* */ }
}
function renderTo(cv, sl, w, h, hidden) {
  const dpr = window.devicePixelRatio || 1; cv.width = Math.round(w * dpr); cv.height = Math.round(h * dpr); cv.style.width = w + 'px'; cv.style.height = h + 'px';
  const ctx = cv.getContext('2d'); ctx.setTransform(dpr, 0, 0, dpr, 0, 0); drawSlide(ctx, S.pres, sl, { scale: w / S.pres.size.w, images, hidden });
}
/** Ποια σχήματα είναι κρυφά αφού παιχτούν n βήματα κινήσεων. */
function hiddenAfter(sl, n) {
  const h = initiallyHidden(sl); const steps = stepsOf(sl);
  for (let i = 0; i < Math.min(n, steps.length); i++) for (const { a } of steps[i].items) { if (a.cls === 'entr') h.delete(a.sp); else if (a.cls === 'exit') h.add(a.sp); }
  return h;
}
/** Καμβάς μόνο με ένα σχήμα (για την κίνησή του). */
function shapeCanvas(sl, sp, w, h) {
  const cv = document.createElement('canvas'); const dpr = window.devicePixelRatio || 1; cv.width = Math.round(w * dpr); cv.height = Math.round(h * dpr);
  Object.assign(cv.style, { position: 'absolute', left: 0, top: 0, width: w + 'px', height: h + 'px', zIndex: 3, pointerEvents: 'none' });
  const ctx = cv.getContext('2d'); const k = w / S.pres.size.w; ctx.setTransform(dpr * k, 0, 0, dpr * k, 0, 0); drawShape(ctx, S.pres, sl, sp, { images }); return cv;
}
/** Βασικά καρέ κάθε εφέ (σε px του καμβά προβολής). */
function frames(a, box, W, H) {
  const { x, y, w, h } = box; const cx = x + w / 2; const cy = y + h / 2; const d = a.dir || 'b'; const px = (v) => `${Math.round(v)}px`;
  const fly = { b: `translate(0,${px(H - y)})`, t: `translate(0,${px(-(y + h))})`, l: `translate(${px(-(x + w))},0)`, r: `translate(${px(W - x)},0)` }[d] || 'none';
  const wipe = { b: `inset(${px(y + h)} 0 0 0)`, t: `inset(0 0 ${px(H - y)} 0)`, l: `inset(0 ${px(W - x)} 0 0)`, r: `inset(0 0 0 ${px(x + w)})` }[d];
  const R = Math.hypot(w, h) / 2 + 2; const origin = `${px(cx)} ${px(cy)}`;
  switch (a.fx) {
    case 'appear': return { k: [{ opacity: 0 }, { opacity: 1 }], instant: true };
    case 'disappear': return { k: [{ opacity: 1 }, { opacity: 0 }], instant: true };
    case 'fade': return { k: [{ opacity: 0 }, { opacity: 1 }] };
    case 'fadeOut': return { k: [{ opacity: 1 }, { opacity: 0 }] };
    case 'fly': return { k: [{ transform: fly }, { transform: 'none' }], easing: 'cubic-bezier(.2,.8,.3,1)' };
    case 'flyOut': return { k: [{ transform: 'none' }, { transform: fly }], easing: 'cubic-bezier(.7,0,.8,.2)' };
    case 'float': return { k: [{ opacity: 0, transform: `translate(0,${px(H * 0.1)})` }, { opacity: 1, transform: 'none' }], easing: 'ease-out' };
    case 'split': return { k: [{ clipPath: d === 'horz' ? `inset(${px(cy)} 0 ${px(H - cy)} 0)` : `inset(0 ${px(W - cx)} 0 ${px(cx)})` }, { clipPath: 'inset(0 0 0 0)' }] };
    case 'wipe': return { k: [{ clipPath: wipe }, { clipPath: 'inset(0 0 0 0)' }] };
    case 'wipeOut': return { k: [{ clipPath: 'inset(0 0 0 0)' }, { clipPath: wipe }] };
    case 'wheel': return { k: [{ clipPath: `circle(0px at ${origin})` }, { clipPath: `circle(${px(R)} at ${origin})` }] };
    case 'zoom': return { k: [{ opacity: 0, transform: 'scale(.05)' }, { opacity: 1, transform: 'none' }], origin, easing: 'ease-out' };
    case 'zoomOut': return { k: [{ opacity: 1, transform: 'none' }, { opacity: 0, transform: 'scale(.05)' }], origin, easing: 'ease-in' };
    case 'pulse': return { k: [{ transform: 'none' }, { transform: 'scale(1.1)' }, { transform: 'none' }], origin };
    case 'spin': return { k: [{ transform: 'rotate(0)' }, { transform: 'rotate(360deg)' }], origin };
    case 'grow': return { k: [{ transform: 'none' }, { transform: 'scale(1.5)' }], origin, hold: true };
    case 'teeter': return { k: [{ transform: 'none' }, { transform: 'rotate(4deg)' }, { transform: 'rotate(-4deg)' }, { transform: 'rotate(4deg)' }, { transform: 'rotate(-4deg)' }, { transform: 'none' }], origin };
    default: return { k: [{ opacity: 0 }, { opacity: 1 }] };
  }
}
const FX_HOLD = new Set(['grow']);
/** Κίνηση ενός καμβά-σχήματος (χρησιμοποιείται και στην προεπισκόπηση της καρτέλας «Κινήσεις»). */
export function animateItem(cv, a, t, box, W, H) {
  const f = frames(a, box, W, H); if (f.origin) cv.style.transformOrigin = f.origin;
  return cv.animate(f.k, { duration: f.instant ? 1 : Math.max(1, (a.dur || 0.5) * 1000), delay: t * 1000, easing: f.easing || 'ease-in-out', fill: 'both' });
}
/** Παίζει το επόμενο βήμα κινήσεων της τρέχουσας διαφάνειας. */
async function playStep() {
  const sl = S.pres.slides[show.order[show.pos]]; const st = show.steps[show.step]; if (!st) return;
  const before = hiddenAfter(sl, show.step); show.step++;
  if (show.presenter) { draw(); return; }
  const stage = show.root.querySelector('.show-stage'); const b = stageBox(); const k = b.w / S.pres.size.w;
  const moving = new Set(st.items.map((i) => i.a.sp));
  const base = stage.querySelector('.c1'); renderTo(base, sl, b.w, b.h, new Set([...before, ...moving, ...show.held]));
  const overlays = []; const anims = [];
  for (const { a, t } of st.items) {
    const sp = sl.shapes.find((x) => x.id === a.sp); if (!sp) continue;
    if (a.cls !== 'entr' && before.has(a.sp)) continue; // κρυφό σχήμα: δεν έχει τι να δείξει
    const cv = shapeCanvas(sl, sp, b.w, b.h); stage.appendChild(cv); overlays.push(cv);
    const an = animateItem(cv, a, t, { x: sp.x * k, y: sp.y * k, w: sp.w * k, h: sp.h * k }, b.w, b.h);
    anims.push(an); if (FX_HOLD.has(a.fx)) { show.held.add(a.sp); show.heldEls.push(cv); }
  }
  show.playing = anims;
  try { await Promise.all(anims.map((x) => x.finished)); } catch { /* */ }
  if (!show || show.playing !== anims) return;
  show.playing = null;
  renderTo(base, sl, b.w, b.h, new Set([...hiddenAfter(sl, show.step), ...show.held]));
  for (const cv of overlays) if (!show.heldEls.includes(cv)) cv.remove();
  if (show.step < show.steps.length && show.steps[show.step].items[0]?.a.start !== 'click') playStep();
}
function clearHeld() { for (const cv of show?.heldEls || []) cv.remove(); if (show) { show.held = new Set(); show.heldEls = []; } }
const visible = () => S.pres.slides.map((s, i) => i).filter((i) => !S.pres.slides[i].hidden);

/** Έναρξη προβολής. from: δείκτης διαφάνειας. presenter: προβολή παρουσιαστή. */
export async function startShow(from = 0, { presenter = false, windowed = false, rehearse = false } = {}) {
  if (show) return; if (!S.pres.slides.length) return;
  await preloadAll();
  const order = visible(); if (!order.length) { toast('Όλες οι διαφάνειες είναι κρυφές.'); return; }
  let pos = Math.max(0, order.findIndex((i) => i >= from)); if (pos < 0) pos = 0;
  const root = document.createElement('div'); root.className = presenter ? 'presenter' : 'show'; root.tabIndex = 0;
  document.body.appendChild(root);
  show = { root, order, pos, presenter, windowed, t0: Date.now(), timer: 0, blank: null, typed: '', ended: false, steps: [], step: 0, held: new Set(), heldEls: [], playing: null, rehearse, times: {}, slideT0: Date.now(), paused: 0 };
  if (!windowed) await fullscreen(true);
  if (presenter) buildPresenter(); else buildShow();
  if (rehearse) buildRehearse();
  root.focus();
  root.addEventListener('keydown', onKey);
  root.addEventListener('wheel', (e) => { if (e.deltaY > 0) next(); else prev(); }, { passive: true });
  if (!presenter) {
    root.addEventListener('mousedown', (e) => { if (e.target.closest('.show-bar')) return; if (e.button === 0) next(); else if (e.button === 2) prev(); });
    root.addEventListener('contextmenu', (e) => e.preventDefault());
    let mt = 0; root.addEventListener('mousemove', () => { root.classList.add('cursor'); clearTimeout(mt); mt = setTimeout(() => root.classList.remove('cursor'), 2200); });
  }
  addEventListener('resize', layout);
  go(pos, false);
}
export const isShowing = () => !!show;

function buildShow() {
  const r = show.root;
  r.innerHTML = `<div class="show-stage"><canvas class="c1"></canvas><canvas class="c2"></canvas></div><div class="show-bar"><button data-a="prev" title="Προηγούμενη"><i data-lucide="chevron-left"></i></button><button data-a="next" title="Επόμενη"><i data-lucide="chevron-right"></i></button><button data-a="black" title="Μαύρη οθόνη (B)"><i data-lucide="square"></i></button><button data-a="end" title="Τέλος προβολής (Esc)"><i data-lucide="x"></i></button></div>`;
  icons(r);
  r.querySelector('.show-bar').addEventListener('click', (e) => { const a = e.target.closest('button')?.dataset.a; if (a === 'prev') prev(); else if (a === 'next') next(); else if (a === 'black') blank('#000'); else if (a === 'end') endShow(); });
  layout();
}
/** Πρόβα χρονισμών: χρονόμετρο διαφάνειας και συνολικό, με παύση. */
function buildRehearse() {
  const r = show.root; const box = document.createElement('div'); box.className = 'show-rehearse';
  box.innerHTML = '<small>Διαφάνεια</small><b class="rh-s">0:00</b><small>Σύνολο</small><b class="rh-t">0:00:00</b><button data-rh="pause">Παύση</button><button data-rh="next">Επόμενη ›</button>';
  r.appendChild(box); show.rhT0 = Date.now();
  box.addEventListener('mousedown', (e) => e.stopPropagation());
  box.addEventListener('click', (e) => { const a = e.target.closest('[data-rh]')?.dataset.rh; if (a === 'next') next(); if (a === 'pause') { if (show.pauseAt) { const d = Date.now() - show.pauseAt; show.slideT0 += d; show.rhT0 += d; show.pauseAt = 0; e.target.textContent = 'Παύση'; } else { show.pauseAt = Date.now(); e.target.textContent = 'Συνέχεια'; } } });
  const f = (n) => String(n).padStart(2, '0');
  show.rhTimer = setInterval(() => { if (!show || show.pauseAt) return; const s = Math.floor((Date.now() - show.slideT0) / 1000); const t = Math.floor((Date.now() - show.rhT0) / 1000); box.querySelector('.rh-s').textContent = `${Math.floor(s / 60)}:${f(s % 60)}`; box.querySelector('.rh-t').textContent = `${Math.floor(t / 3600)}:${f(Math.floor(t / 60) % 60)}:${f(t % 60)}`; }, 250);
}
function buildPresenter() {
  const r = show.root;
  r.innerHTML = `<div class="pv-top"><span class="pv-timer">0:00:00</span><button data-a="reset">Επαναφορά χρονομέτρου</button><span class="pv-clock"></span><span style="flex:1"></span><button data-a="swap">Μόνο διαφάνεια</button><button data-a="end">Τέλος προβολής</button></div>
    <div class="pv-cur"><canvas></canvas></div><div class="pv-side"><div class="pv-next"><h4>Επόμενη</h4><canvas></canvas></div><div class="pv-notes"></div></div>
    <div class="pv-bottom"><button data-a="prev" title="Προηγούμενη">‹</button><span class="pv-count"></span><button data-a="next" title="Επόμενη">›</button><button data-a="black" title="Μαύρη οθόνη (B)">■</button></div>`;
  r.addEventListener('click', (e) => {
    const a = e.target.closest('button')?.dataset.a;
    if (a === 'prev') prev(); else if (a === 'next') next(); else if (a === 'end') endShow(); else if (a === 'reset') show.t0 = Date.now(); else if (a === 'black') blank('#000');
    else if (a === 'swap') { const p = show.order[show.pos]; endShow().then(() => startShow(p)); }
    else if (e.target.closest('.pv-cur canvas')) next();
  });
  show.timer = setInterval(tick, 500); tick();
}
function tick() {
  if (!show) return; const s = Math.floor((Date.now() - show.t0) / 1000); const f = (n) => String(n).padStart(2, '0');
  const t = show.root.querySelector('.pv-timer'); if (t) t.textContent = `${Math.floor(s / 3600)}:${f(Math.floor(s / 60) % 60)}:${f(s % 60)}`;
  const c = show.root.querySelector('.pv-clock'); if (c) c.textContent = new Date().toLocaleTimeString('el-GR', { hour: '2-digit', minute: '2-digit' });
}
function stageBox() { const W = innerWidth; const H = innerHeight; const k = Math.min(W / S.pres.size.w, H / S.pres.size.h); const w = Math.round(S.pres.size.w * k); const h = Math.round(S.pres.size.h * k); return { left: Math.round((W - w) / 2), top: Math.round((H - h) / 2), w, h }; }
function layout() {
  if (!show) return;
  if (show.presenter) { draw(); return; }
  const b = stageBox(); const st = show.root.querySelector('.show-stage'); Object.assign(st.style, { left: b.left + 'px', top: b.top + 'px', width: b.w + 'px', height: b.h + 'px' }); draw();
}
function draw() {
  if (!show || show.ended) return; const sl = S.pres.slides[show.order[show.pos]];
  if (show.presenter) {
    const cur = show.root.querySelector('.pv-cur'); const cc = cur.querySelector('canvas'); const r = cur.getBoundingClientRect(); const k = Math.min(r.width / S.pres.size.w, r.height / S.pres.size.h);
    renderTo(cc, sl, Math.floor(S.pres.size.w * k), Math.floor(S.pres.size.h * k), hiddenAfter(sl, show.step));
    const nx = S.pres.slides[show.order[show.pos + 1]]; const nc = show.root.querySelector('.pv-next canvas'); const nw = Math.min(show.root.querySelector('.pv-side').clientWidth, 520);
    if (nx) { nc.style.display = ''; renderTo(nc, nx, nw, Math.round(nw * S.pres.size.h / S.pres.size.w)); } else nc.style.display = 'none';
    show.root.querySelector('.pv-next h4').textContent = nx ? 'Επόμενη διαφάνεια' : 'Τέλος της προβολής';
    show.root.querySelector('.pv-notes').textContent = sl.notes || 'Δεν υπάρχουν σημειώσεις για αυτή τη διαφάνεια.';
    show.root.querySelector('.pv-count').textContent = `Διαφάνεια ${show.pos + 1} από ${show.order.length}`;
    return;
  }
  const b = stageBox(); const c1 = show.root.querySelector('.c1'); renderTo(c1, sl, b.w, b.h, new Set([...hiddenAfter(sl, show.step), ...show.held]));
}

const TR = {
  fade: (a, b, d) => [a.animate([{ opacity: 1 }, { opacity: 0 }], d), b.animate([{ opacity: 0 }, { opacity: 1 }], d)],
  dissolve: (a, b, d) => TR.fade(a, b, d),
  push: (a, b, d, dir) => { const v = { l: ['-100%', '0', '100%', '0'], r: ['100%', '0', '-100%', '0'], u: ['0', '-100%', '0', '100%'], d: ['0', '100%', '0', '-100%'] }[dir || 'u']; return [a.animate([{ transform: 'none' }, { transform: `translate(${v[0]},${v[1]})` }], d), b.animate([{ transform: `translate(${v[2]},${v[3]})` }, { transform: 'none' }], d)]; },
  cover: (a, b, d, dir) => { const v = { l: '100%,0', r: '-100%,0', u: '0,100%', d: '0,-100%' }[dir || 'l']; return [b.animate([{ transform: `translate(${v})` }, { transform: 'none' }], d)]; },
  pull: (a, b, d, dir) => { const v = { l: '-100%,0', r: '100%,0', u: '0,-100%', d: '0,100%' }[dir || 'l']; a.style.zIndex = 2; return [a.animate([{ transform: 'none' }, { transform: `translate(${v})` }], d)]; },
  wipe: (a, b, d, dir) => { const from = { r: 'inset(0 100% 0 0)', l: 'inset(0 0 0 100%)', d: 'inset(0 0 100% 0)', u: 'inset(100% 0 0 0)' }[dir || 'r']; return [b.animate([{ clipPath: from }, { clipPath: 'inset(0 0 0 0)' }], d)]; },
  split: (a, b, d, dir) => [b.animate([{ clipPath: dir === 'vert' ? 'inset(0 50% 0 50%)' : 'inset(50% 0 50% 0)' }, { clipPath: 'inset(0 0 0 0)' }], d)],
  zoom: (a, b, d) => [b.animate([{ transform: 'scale(.3)', opacity: 0 }, { transform: 'none', opacity: 1 }], d), a.animate([{ opacity: 1 }, { opacity: 0 }], d)],
  circle: (a, b, d) => [b.animate([{ clipPath: 'circle(0% at 50% 50%)' }, { clipPath: 'circle(75% at 50% 50%)' }], d)],
  diamond: (a, b, d) => [b.animate([{ clipPath: 'polygon(50% 50%,50% 50%,50% 50%,50% 50%)' }, { clipPath: 'polygon(50% -50%,150% 50%,50% 150%,-50% 50%)' }], d)],
  plus: (a, b, d) => TR.diamond(a, b, d),
  randomBar: (a, b, d) => TR.wipe(a, b, d, 'd'), blinds: (a, b, d) => TR.wipe(a, b, d, 'd'), checker: (a, b, d) => TR.wipe(a, b, d, 'r'), wheel: (a, b, d) => TR.circle(a, b, d), newsflash: (a, b, d) => TR.zoom(a, b, d),
};
/** Μετάβαση από την τρέχουσα στη διαφάνεια pos. */
async function go(pos, animate = true, built = false) {
  if (!show) return; clearTimeout(show.auto); show.blank?.remove(); show.blank = null;
  for (const x of show.playing || []) x.finish(); show.playing = null; show.root.querySelectorAll('.show-stage canvas:not(.c1):not(.c2)').forEach((c) => c.remove()); clearHeld();
  const prevPos = show.pos;
  if (show.rehearse && prevPos != null) { const k = show.order[prevPos]; show.times[k] = (show.times[k] || 0) + (Date.now() - show.slideT0); show.slideT0 = Date.now(); }
  show.pos = pos; show.ended = false; show.root.querySelector('.show-end')?.remove();
  const sl = S.pres.slides[show.order[pos]]; const tr = sl.transition;
  show.steps = stepsOf(sl); show.step = built ? show.steps.length : 0;
  if (!show.presenter && animate && tr?.type && tr.type !== 'none' && tr.type !== 'cut' && prevPos !== pos) {
    const st = show.root.querySelector('.show-stage'); const b = stageBox(); const a = st.querySelector('.c1'); const n = st.querySelector('.c2');
    renderTo(n, sl, b.w, b.h, hiddenAfter(sl, show.step)); n.style.opacity = 1; a.style.zIndex = ''; n.style.zIndex = 1;
    const d = { duration: Math.max(100, (tr.dur || 0.75) * 1000), easing: 'ease-in-out', fill: 'none' };
    const anims = (TR[tr.type] || TR.fade)(a, n, d, tr.dir);
    try { await Promise.all(anims.map((x) => x.finished)); } catch { /* */ }
    if (!show) return;
    a.classList.replace('c1', 'c2'); n.classList.replace('c2', 'c1'); a.style.zIndex = 0; n.style.zIndex = 1; a.style.opacity = 0;
  } else draw();
  if (show.presenter) draw();
  if (!built && show.steps[0]?.auto) playStep();
  if (!show.rehearse && tr?.advAfter != null && $('#useTimings')?.checked !== false) show.auto = setTimeout(next, tr.advAfter * 1000);
}
function next() {
  if (!show) return; if (show.blank) { show.blank.remove(); show.blank = null; return; }
  if (show.ended) { endShow(); return; }
  if (show.playing) { for (const x of show.playing) x.finish(); return; }
  if (show.step < show.steps.length) { playStep(); return; }
  if (show.pos < show.order.length - 1) go(show.pos + 1);
  else if (S.pres.loop || $('#loopShow')?.checked) go(0);
  else { if (show.rehearse) { const k = show.order[show.pos]; show.times[k] = (show.times[k] || 0) + (Date.now() - show.slideT0); show.slideT0 = Date.now(); } show.ended = true; if (show.presenter) { endShow(); return; } const e = document.createElement('div'); e.className = 'show-end'; e.textContent = 'Τέλος της προβολής παρουσίασης. Κάντε κλικ για έξοδο.'; show.root.appendChild(e); show.root.querySelector('.show-stage').style.visibility = 'hidden'; }
}
function prev() {
  if (!show) return; if (show.blank) { show.blank.remove(); show.blank = null; return; }
  if (show.ended) { show.ended = false; show.root.querySelector('.show-end')?.remove(); show.root.querySelector('.show-stage').style.visibility = ''; draw(); return; }
  if (show.playing) { for (const x of show.playing) x.finish(); }
  if (show.step > 0 && !(show.step === 1 && show.steps[0]?.auto)) { show.step--; clearHeld(); show.root.querySelectorAll('.show-stage canvas:not(.c1):not(.c2)').forEach((c) => c.remove()); draw(); return; }
  if (show.pos > 0) go(show.pos - 1, false, true);
}
function blank(color) {
  if (!show) return; if (show.blank) { show.blank.remove(); show.blank = null; return; }
  const b = document.createElement('div'); b.className = 'show-blank'; b.style.background = color; b.style.zIndex = 10; show.root.appendChild(b); show.blank = b;
}
function onKey(e) {
  const k = e.key; e.preventDefault();
  if (k === 'Escape' || k === '-' && e.ctrlKey) { endShow(); return; }
  if (/^\d$/.test(k)) { show.typed += k; return; }
  if (k === 'Enter' && show.typed) { const n = +show.typed - 1; show.typed = ''; const i = show.order.indexOf(n); if (i >= 0) go(i, false); else if (n >= 0 && n < S.pres.slides.length) { show.order = visible(); const j = show.order.indexOf(n); if (j >= 0) go(j, false); } return; }
  show.typed = '';
  if (['ArrowRight', 'ArrowDown', 'PageDown', ' ', 'Enter', 'n', 'N'].includes(k)) next();
  else if (['ArrowLeft', 'ArrowUp', 'PageUp', 'Backspace', 'p', 'P'].includes(k)) prev();
  else if (k === 'Home') go(0, false); else if (k === 'End') go(show.order.length - 1, false, true);
  else if (k === 'b' || k === 'B' || k === '.') blank('#000'); else if (k === 'w' || k === 'W' || k === ',') blank('#fff');
}
export async function endShow() {
  if (!show) return; const s = show; show = null; clearTimeout(s.auto); clearInterval(s.timer); clearInterval(s.rhTimer); removeEventListener('resize', layout);
  if (s.rehearse && !s.ended) { const k = s.order[s.pos]; s.times[k] = (s.times[k] || 0) + (Date.now() - s.slideT0); }
  s.root.remove(); if (!s.windowed) await fullscreen(false);
  const i = s.order[Math.min(s.pos, s.order.length - 1)]; if (i != null) { S.cur = i; }
  document.dispatchEvent(new CustomEvent('ppt-show-ended', { detail: s.rehearse ? { times: s.times } : null }));
}
/** Προεπισκόπηση της μετάβασης της τρέχουσας διαφάνειας μέσα στην περιοχή επεξεργασίας. */
export async function previewTransition() {
  const sl = S.pres.slides[S.cur]; const tr = sl?.transition; if (!tr?.type || tr.type === 'none') { toast('Αυτή η διαφάνεια δεν έχει μετάβαση.'); return; }
  const stage = $('#stage'); const r = stage.getBoundingClientRect(); const w = Math.round(r.width); const h = Math.round(r.height);
  const host = document.createElement('div'); Object.assign(host.style, { position: 'absolute', inset: '0', overflow: 'hidden', zIndex: 5 }); stage.appendChild(host);
  const a = document.createElement('canvas'); const b = document.createElement('canvas'); for (const c of [a, b]) Object.assign(c.style, { position: 'absolute', inset: '0' });
  const prevSl = S.pres.slides[S.cur - 1];
  if (prevSl) renderTo(a, prevSl, w, h); else { a.width = w; a.height = h; const x = a.getContext('2d'); x.fillStyle = '#000'; x.fillRect(0, 0, w, h); a.style.width = w + 'px'; a.style.height = h + 'px'; }
  renderTo(b, sl, w, h); host.append(a, b); b.style.zIndex = 1;
  const d = { duration: Math.max(100, (tr.dur || 0.75) * 1000), easing: 'ease-in-out' };
  try { await Promise.all((TR[tr.type] || TR.fade)(a, b, d, tr.dir).map((x) => x.finished)); } catch { /* */ }
  host.remove();
}
