// Μενού περιβάλλοντος και αναπτυσσόμενα μενού της κορδέλας.
import { S, commands } from './state.js';
import { icons } from './icons.js';
import { themeGrid, STANDARD, resolveColor } from '../core/model.js';

let open = null; let sub = null;
export function closeMenus() { closeSub(); if (open) { open.remove(); open = null; } }
function closeSub() { if (sub) { sub.remove(); sub = null; } }
document.addEventListener('mousedown', (e) => { if (open && !open.contains(e.target) && !sub?.contains(e.target)) closeMenus(); }, true);
document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && open) { e.stopPropagation(); closeMenus(); } }, true);
const NAMES = { bg1: 'Λευκό, φόντο 1', tx1: 'Μαύρο, κείμενο 1', bg2: 'Φόντο 2', tx2: 'Κείμενο 2' };

/** Παλέτα χρωμάτων θέματος (όπως του Office): 6 γραμμές × 10 + τυπικά χρώματα. */
function palette(onPick, it) {
  const box = document.createElement('div');
  const head = (t) => { const h = document.createElement('div'); h.className = 'menu-h'; h.textContent = t; box.appendChild(h); };
  const grid = (cols, list) => {
    const p = document.createElement('div'); p.className = 'palette';
    for (const c of list) { const s = document.createElement('span'); s.style.background = resolveColor(c, S.pres.theme); s.title = NAMES[c] || (c[0] === '#' ? c : c.replace(/\/.*/, '')); s.addEventListener('mousedown', (e) => { e.preventDefault(); closeMenus(); onPick(c); }); p.appendChild(s); }
    box.appendChild(p);
  };
  head('Χρώματα θέματος'); const rows = themeGrid(); grid(10, rows.flat());
  head('Τυπικά χρώματα'); grid(10, STANDARD);
  if (it.none) { const b = document.createElement('button'); b.innerHTML = `<span style="width:15px"></span><span>${it.none}</span>`; b.addEventListener('mousedown', (e) => { e.preventDefault(); closeMenus(); onPick(null); }); box.appendChild(b); }
  const more = document.createElement('button'); more.innerHTML = '<span style="width:15px"></span><span>Περισσότερα χρώματα…</span>';
  more.addEventListener('mousedown', (e) => { e.preventDefault(); const inp = document.createElement('input'); inp.type = 'color'; inp.value = '#c00000'; inp.addEventListener('change', () => onPick(inp.value)); closeMenus(); inp.click(); });
  box.appendChild(more);
  return box;
}

/** Μενού από λίστα: [{label, cmd|fn, icon, kbd, disabled, checked, sub, html}] | '-' | {header} | {palette, onPick, none} | {el} */
export function showMenu(x, y, items, { anchor, child, cls } = {}) {
  if (!child) closeMenus(); else closeSub();
  const m = document.createElement('div'); m.className = 'menu' + (cls ? ' ' + cls : '');
  m.addEventListener('mousedown', (e) => { if (e.target.tagName !== 'INPUT' && e.target.tagName !== 'SELECT') e.preventDefault(); });
  for (const it of items) {
    if (!it) continue;
    if (it === '-') { m.insertAdjacentHTML('beforeend', '<div class="menu-sep"></div>'); continue; }
    if (it.header) { m.insertAdjacentHTML('beforeend', `<div class="menu-h">${it.header}</div>`); continue; }
    if (it.palette) { m.appendChild(palette(it.onPick, it)); continue; }
    if (it.el) { m.appendChild(typeof it.el === 'function' ? it.el() : it.el); continue; }
    const b = document.createElement('button'); b.disabled = !!it.disabled;
    b.innerHTML = `${it.icon ? `<i data-lucide="${it.icon}"></i>` : it.swatch ? `<span class="menu-sw">${it.swatch}</span>` : `<span style="width:15px">${it.checked ? '✓' : ''}</span>`}<span>${it.html || it.label}</span>${it.kbd ? `<kbd>${it.kbd}</kbd>` : ''}${it.sub ? '<span class="menu-arrow">›</span>' : ''}`;
    if (it.sub) {
      const openSub = () => { const r = b.getBoundingClientRect(); const sm = showMenu(r.right - 2, r.top - 4, it.sub(), { child: true }); sub = sm; const sr = sm.getBoundingClientRect(); if (r.right + sr.width > innerWidth) sm.style.left = Math.max(0, r.left - sr.width + 2) + 'px'; };
      b.addEventListener('mouseenter', openSub); b.addEventListener('mousedown', (e) => { e.preventDefault(); openSub(); });
    } else {
      b.addEventListener('mouseenter', () => { if (sub && !sub.contains(b)) closeSub(); });
      b.addEventListener('mousedown', (e) => { e.preventDefault(); if (b.disabled) return; closeMenus(); (it.fn || commands[it.cmd])?.(); });
    }
    m.appendChild(b);
  }
  document.body.appendChild(m); icons(m); if (!child) open = m;
  const r = m.getBoundingClientRect();
  if (anchor) { const a = anchor.getBoundingClientRect(); x = a.left; y = a.bottom + 2; }
  m.style.left = Math.max(4, Math.min(x, innerWidth - r.width - 6)) + 'px'; m.style.top = Math.max(4, Math.min(y, innerHeight - r.height - 6)) + 'px';
  return m;
}
const MENUS = {};
export function registerMenu(name, fn) { MENUS[name] = fn; }
export function showRibbonMenu(name, anchor) { const f = MENUS[name]; if (f) showMenu(0, 0, f(), { anchor }); }
