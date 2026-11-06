// Προσαρμοστικό πλάτος κορδέλας.
import { $, $$ } from '../app/context.js';

function fitRibbon() {
  const rb = $('.ribbon'); const panel = $('.panel.active'); if (!panel) return;
  rb.classList.remove('c1', 'c2', 'c3');
  for (const c of ['c1', 'c2', 'c3']) { if (panel.scrollWidth <= panel.clientWidth + 2) break; rb.classList.add(c); }
}

/** Συνδέει τα στοιχεία της διεπαφής (καλείται μία φορά στην εκκίνηση). */
export function init() {
  /* ---------- Προσαρμοστική κορδέλα ---------- */
  $$('.btn.lbl, .btn.big').forEach((b) => { if (!b.title) { const t = b.querySelector('span')?.textContent.trim(); if (t) b.title = t; } });
  window.addEventListener('resize', () => { clearTimeout(fitRibbon.t); fitRibbon.t = setTimeout(fitRibbon, 80); });
  $$('.tab').forEach((t) => t.addEventListener('click', () => setTimeout(fitRibbon, 0)));
  $('.ribbon').addEventListener('wheel', (e) => { const p = $('.panel.active'); if (p && p.scrollWidth > p.clientWidth && Math.abs(e.deltaY) > Math.abs(e.deltaX)) { p.scrollLeft += e.deltaY; e.preventDefault(); } }, { passive: false });
  setTimeout(fitRibbon, 100);
}
