// Μενού περιβάλλοντος και αναπτυσσόμενα μενού της κορδέλας.
import { commands } from './state.js';
import { icons } from './icons.js';

let open = null; let sub = null;
export function closeMenus() { closeSub(); if (open) { open.remove(); open = null; } }
function closeSub() { if (sub) { sub.remove(); sub = null; } }
document.addEventListener('mousedown', (e) => { if (open && !open.contains(e.target) && !sub?.contains(e.target)) closeMenus(); }, true);
document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && open) { e.stopPropagation(); closeMenus(); } }, true);
/** Μενού από λίστα: [{label, cmd|fn, icon, kbd, disabled, checked, sub, html}] | '-' | {header} | {palette, onPick, none} | {el} */
export function showMenu(x, y, items, { anchor, child, cls } = {}) {
  if (!child) closeMenus(); else closeSub();
  const m = document.createElement('div'); m.className = 'menu' + (cls ? ' ' + cls : '');
  m.addEventListener('mousedown', (e) => { if (e.target.tagName !== 'INPUT' && e.target.tagName !== 'SELECT') e.preventDefault(); });
  for (const it of items) {
    if (!it) continue;
    if (it === '-') { m.insertAdjacentHTML('beforeend', '<div class="menu-sep"></div>'); continue; }
    if (it.header) { m.insertAdjacentHTML('beforeend', `<div class="menu-h">${it.header}</div>`); continue; }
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
