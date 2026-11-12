// Μικρογραφίες διαφανειών (πλαϊνή λίστα και ταξινόμηση): επιλογή, σύρσιμο για αλλαγή σειράς, μενού.
import { S, $, on, emit, commands } from './state.js';
import { drawSlide } from '../core/render.js';
import { imageGetter } from './images.js';
import { showMenu } from './menus.js';
import { icons } from './icons.js';

const images = imageGetter();
const cache = new Map(); // id διαφάνειας → { key, canvas }
/** Σχεδίαση μικρογραφίας διαφάνειας σε canvas πλάτους w (px). */
export function slideCanvas(sl, w, cv = document.createElement('canvas')) {
  const dpr = window.devicePixelRatio || 1; const k = w / S.pres.size.w; const h = Math.round(S.pres.size.h * k);
  cv.width = Math.round(w * dpr); cv.height = Math.round(h * dpr); cv.style.width = w + 'px'; cv.style.height = h + 'px';
  const ctx = cv.getContext('2d'); ctx.setTransform(dpr, 0, 0, dpr, 0, 0); drawSlide(ctx, S.pres, sl, { scale: k, images });
  return cv;
}

function item(sl, i, w) {
  const d = document.createElement('div'); d.className = 'thumb-item' + (i === S.cur ? ' on' : '') + (sl.hidden ? ' hidden-slide' : ''); d.dataset.i = i; d.draggable = true;
  d.innerHTML = `<div class="thumb-num"><span>${i + 1}</span>${sl.transition?.type && sl.transition.type !== 'none' ? '<i data-lucide="sparkles" title="Μετάβαση"></i>' : ''}${sl.notes?.trim() ? '<i data-lucide="sticky-note" title="Έχει σημειώσεις"></i>' : ''}</div><div class="thumb-box"></div>`;
  const key = JSON.stringify([sl, S.pres.theme, S.pres.size, w, S.pres.layouts.find((l) => l.id === sl.layout)?.decor?.length, window.devicePixelRatio, imgVer]);
  let c = cache.get(sl.id + '|' + w);
  if (!c || c.key !== key) { c = { key, canvas: slideCanvas(sl, w) }; cache.set(sl.id + '|' + w, c); }
  d.querySelector('.thumb-box').appendChild(c.canvas);
  return d;
}
let imgVer = 0;
function build(host, w) {
  host.textContent = '';
  S.pres.slides.forEach((sl, i) => host.appendChild(item(sl, i, w)));
  icons(host);
}
let t = 0;
export function renderThumbs(now = false) {
  clearTimeout(t);
  const run = () => {
    if (S.view === 'sorter') build($('#sorter'), 230); else build($('#thumbs'), 160);
    const on = (S.view === 'sorter' ? $('#sorter') : $('#thumbs')).querySelector('.thumb-item.on'); on?.scrollIntoView({ block: 'nearest' });
  };
  if (now) run(); else t = setTimeout(run, 150);
}

export function goTo(i) {
  if (!S.pres.slides.length) return; i = Math.max(0, Math.min(S.pres.slides.length - 1, i));
  if (S.editing) commands.endEdit?.();
  S.cur = i; emit('slide'); renderThumbs(true);
}

function wire(host) {
  host.addEventListener('mousedown', (e) => { const it = e.target.closest('.thumb-item'); if (!it || e.button !== 0) return; host.focus(); goTo(+it.dataset.i); });
  host.addEventListener('dblclick', (e) => { const it = e.target.closest('.thumb-item'); if (it && S.view === 'sorter') commands.viewNormal(); });
  host.addEventListener('contextmenu', (e) => {
    e.preventDefault(); const it = e.target.closest('.thumb-item'); if (it) goTo(+it.dataset.i);
    const sl = S.pres.slides[S.cur];
    showMenu(e.clientX, e.clientY, [
      { label: 'Αποκοπή', icon: 'scissors', cmd: 'cutSlide' }, { label: 'Αντιγραφή', icon: 'copy', cmd: 'copySlide' }, { label: 'Επικόλληση', icon: 'clipboard-paste', cmd: 'pasteSlide' }, '-',
      { label: 'Νέα διαφάνεια', icon: 'file-plus-2', cmd: 'newSlide', kbd: 'Ctrl+M' }, { label: 'Διπλότυπο διαφάνειας', icon: 'copy-plus', cmd: 'duplicateSlide', kbd: 'Ctrl+D' }, { label: 'Διαγραφή διαφάνειας', icon: 'trash-2', cmd: 'deleteSlide', kbd: 'Delete' }, '-',
      { label: 'Διάταξη', icon: 'layout-template', sub: () => commands.layoutItems() }, { label: 'Επαναφορά διαφάνειας', icon: 'rotate-ccw', cmd: 'resetSlide' }, { label: 'Μορφοποίηση φόντου…', icon: 'paint-roller', cmd: 'formatBackground' }, '-',
      { label: sl?.hidden ? 'Εμφάνιση διαφάνειας' : 'Απόκρυψη διαφάνειας', icon: sl?.hidden ? 'eye' : 'eye-off', cmd: 'hideSlide' },
    ]);
  });
  host.addEventListener('keydown', (e) => {
    if (e.target !== host) return;
    const k = e.key;
    if (k === 'ArrowDown' || k === 'ArrowRight' || k === 'PageDown') { e.preventDefault(); if (e.ctrlKey && e.shiftKey) commands.moveSlide(1); else goTo(S.cur + 1); }
    else if (k === 'ArrowUp' || k === 'ArrowLeft' || k === 'PageUp') { e.preventDefault(); if (e.ctrlKey && e.shiftKey) commands.moveSlide(-1); else goTo(S.cur - 1); }
    else if (k === 'Home') { e.preventDefault(); goTo(0); } else if (k === 'End') { e.preventDefault(); goTo(S.pres.slides.length - 1); }
    else if (k === 'Delete' || k === 'Backspace') { e.preventDefault(); commands.deleteSlide(); }
    else if (k === 'Enter') { e.preventDefault(); commands.newSlide(); }
    else if (e.ctrlKey && (k === 'd' || k === 'D')) { e.preventDefault(); commands.duplicateSlide(); }
    else if (e.ctrlKey && (k === 'c' || k === 'C')) { e.preventDefault(); commands.copySlide(); }
    else if (e.ctrlKey && (k === 'x' || k === 'X')) { e.preventDefault(); commands.cutSlide(); }
    else if (e.ctrlKey && (k === 'v' || k === 'V') && S.slideClip) { e.preventDefault(); commands.pasteSlide(); }
  });
  // σύρσιμο για αλλαγή σειράς
  let from = -1;
  host.addEventListener('dragstart', (e) => { const it = e.target.closest('.thumb-item'); if (!it) return; from = +it.dataset.i; e.dataTransfer.effectAllowed = 'move'; e.dataTransfer.setData('text/x-ppt-slide', String(from)); });
  const clear = () => host.querySelectorAll('.drop-before, .drop-after').forEach((x) => x.classList.remove('drop-before', 'drop-after'));
  host.addEventListener('dragover', (e) => {
    if (from < 0) return; e.preventDefault(); clear(); const it = e.target.closest('.thumb-item'); if (!it) return;
    const r = it.getBoundingClientRect(); const after = S.view === 'sorter' ? e.clientX > r.left + r.width / 2 : e.clientY > r.top + r.height / 2; it.classList.add(after ? 'drop-after' : 'drop-before');
  });
  host.addEventListener('dragleave', (e) => { if (!host.contains(e.relatedTarget)) clear(); });
  host.addEventListener('drop', (e) => {
    if (from < 0) return; e.preventDefault(); const it = e.target.closest('.thumb-item'); clear(); if (!it) { from = -1; return; }
    const r = it.getBoundingClientRect(); const after = S.view === 'sorter' ? e.clientX > r.left + r.width / 2 : e.clientY > r.top + r.height / 2;
    let to = +it.dataset.i + (after ? 1 : 0); const f = from; from = -1; if (to > f) to--; if (to !== f) commands.moveSlideTo(f, to);
  });
  host.addEventListener('dragend', () => { from = -1; clear(); });
}

export function initThumbs() {
  wire($('#thumbs')); wire($('#sorter'));
  on('changed', () => renderThumbs()); on('pres', () => { cache.clear(); renderThumbs(true); });
  on('imageLoaded', () => { imgVer++; renderThumbs(); });
}
