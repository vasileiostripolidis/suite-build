// Μικρογραφίες διαφανειών (πλαϊνή λίστα και ταξινόμηση): επιλογή, σύρσιμο για αλλαγή σειράς, μενού.
import { S, $, on, emit, commands, selectedSlides } from './state.js';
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
  const d = document.createElement('div'); d.className = 'thumb-item' + (i === S.cur ? ' on' : S.slideSel.includes(sl.id) ? ' msel' : '') + (sl.hidden ? ' hidden-slide' : ''); d.dataset.i = i; d.draggable = true;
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

export function goTo(i, { keepSel = false } = {}) {
  if (!S.pres.slides.length) return; i = Math.max(0, Math.min(S.pres.slides.length - 1, i));
  if (S.editing) commands.endEdit?.();
  if (!keepSel) { S.slideSel = []; S.slideAnchor = i; }
  S.cur = i; emit('slide'); renderThumbs(true);
}
/** Κλικ σε μικρογραφία: απλό, με Ctrl (προσθήκη/αφαίρεση) ή με Shift (συνεχόμενη περιοχή), όπως στο PowerPoint. */
function clickSlide(i, e) {
  const ids = S.pres.slides.map((s) => s.id);
  if (e.shiftKey) { const a = S.slideAnchor ?? S.cur; const [x, y] = a < i ? [a, i] : [i, a]; S.slideSel = ids.slice(x, y + 1); goTo(i, { keepSel: true }); return; }
  if (e.ctrlKey || e.metaKey) {
    const id = ids[i]; const cur = selectedSlides().map((s) => s.id);
    if (cur.includes(id)) {
      if (cur.length === 1) return; // μένει πάντα μία επιλεγμένη
      const rest = cur.filter((x) => x !== id); S.slideSel = rest;
      goTo(id === ids[S.cur] ? ids.indexOf(rest.at(-1)) : S.cur, { keepSel: true });
    } else { S.slideSel = [...cur, id]; S.slideAnchor = i; goTo(i, { keepSel: true }); }
    return;
  }
  if (S.slideSel.length > 1 && S.slideSel.includes(ids[i]) && e.button === 2) { goTo(i, { keepSel: true }); return; }
  goTo(i);
}

function wire(host) {
  host.addEventListener('mousedown', (e) => { const it = e.target.closest('.thumb-item'); if (!it || (e.button !== 0 && e.button !== 2)) return; host.focus(); if (e.button === 2 && selectedSlides().some((s) => s.id === S.pres.slides[+it.dataset.i].id)) { goTo(+it.dataset.i, { keepSel: true }); return; } const i = +it.dataset.i; const multi = selectedSlides().length > 1;
    // απλό κλικ σε ήδη επιλεγμένη (σε πολλαπλή επιλογή): η επιλογή μένει για σύρσιμο και αλλάζει στο άφημα
    if (multi && !e.shiftKey && !e.ctrlKey && !e.metaKey && selectedSlides().some((s) => s.id === S.pres.slides[i].id)) { pendingSingle = i; goTo(i, { keepSel: true }); return; }
    clickSlide(i, e); });
  let pendingSingle = null;
  host.addEventListener('mouseup', () => { if (pendingSingle != null) { const i = pendingSingle; pendingSingle = null; goTo(i); } });
  host.addEventListener('dragstart', () => { pendingSingle = null; }, true);
  host.addEventListener('dblclick', (e) => { const it = e.target.closest('.thumb-item'); if (it && S.view === 'sorter') commands.viewNormal(); });
  host.addEventListener('contextmenu', (e) => {
    e.preventDefault();
    const sl = S.pres.slides[S.cur]; const n = selectedSlides().length; const many = n > 1 ? ` (${n})` : '';
    showMenu(e.clientX, e.clientY, [
      { label: 'Αποκοπή', icon: 'scissors', cmd: 'cutSlide' }, { label: 'Αντιγραφή', icon: 'copy', cmd: 'copySlide' }, { label: 'Επικόλληση', icon: 'clipboard-paste', cmd: 'pasteSlide' }, '-',
      { label: 'Νέα διαφάνεια', icon: 'file-plus-2', cmd: 'newSlide', kbd: 'Ctrl+M' }, { label: (n > 1 ? 'Διπλότυπο διαφανειών' : 'Διπλότυπο διαφάνειας') + many, icon: 'copy-plus', cmd: 'duplicateSlide', kbd: 'Ctrl+D' }, { label: (n > 1 ? 'Διαγραφή διαφανειών' : 'Διαγραφή διαφάνειας') + many, icon: 'trash-2', cmd: 'deleteSlide', kbd: 'Delete' }, '-',
      { label: 'Διάταξη', icon: 'layout-template', sub: () => commands.layoutItems() }, { label: 'Επαναφορά διαφάνειας', icon: 'rotate-ccw', cmd: 'resetSlide' }, { label: 'Μορφοποίηση φόντου…', icon: 'paint-roller', cmd: 'formatBackground' }, '-',
      { label: (sl?.hidden ? 'Εμφάνιση διαφάνειας' : 'Απόκρυψη διαφάνειας') + many, icon: sl?.hidden ? 'eye' : 'eye-off', cmd: 'hideSlide' },
    ]);
  });
  host.addEventListener('keydown', (e) => {
    if (e.target !== host) return;
    const k = e.key;
    if (k === 'ArrowDown' || k === 'ArrowRight' || k === 'PageDown') { e.preventDefault(); if (e.ctrlKey && e.shiftKey) commands.moveSlide(1); else if (e.shiftKey) clickSlide(Math.min(S.pres.slides.length - 1, S.cur + 1), { shiftKey: true }); else goTo(S.cur + 1); }
    else if (k === 'ArrowUp' || k === 'ArrowLeft' || k === 'PageUp') { e.preventDefault(); if (e.ctrlKey && e.shiftKey) commands.moveSlide(-1); else if (e.shiftKey) clickSlide(Math.max(0, S.cur - 1), { shiftKey: true }); else goTo(S.cur - 1); }
    else if (k === 'Home') { e.preventDefault(); goTo(0); } else if (k === 'End') { e.preventDefault(); goTo(S.pres.slides.length - 1); }
    else if (k === 'Delete' || k === 'Backspace') { e.preventDefault(); commands.deleteSlide(); }
    else if (k === 'Enter') { e.preventDefault(); commands.newSlide(); }
    else if (e.ctrlKey && (k === 'd' || k === 'D')) { e.preventDefault(); commands.duplicateSlide(); }
    else if (e.ctrlKey && (k === 'a' || k === 'A')) { e.preventDefault(); S.slideSel = S.pres.slides.map((s) => s.id); renderThumbs(true); }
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
    const to = +it.dataset.i + (after ? 1 : 0); from = -1; commands.moveSlidesTo(to);
  });
  host.addEventListener('dragend', () => { from = -1; clear(); });
}

export function initThumbs() {
  wire($('#thumbs')); wire($('#sorter'));
  on('changed', () => renderThumbs()); on('pres', () => { cache.clear(); renderThumbs(true); });
  on('imageLoaded', () => { imgVer++; renderThumbs(); });
}
