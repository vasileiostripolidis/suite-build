// Προσαρμοστικό πλάτος κορδέλας.
import { $, $$, commands } from '../app/context.js';
import { initRibbonFit } from '../../../../shared/js/ribbonfit.js';
let arrows = null; // βέλη κύλισης όταν η κορδέλα δεν χωράει ούτε συμπτυγμένη

// Μέγιστος επιπλέον χώρος ανά πλευρά ομάδας: σε φαρδιές οθόνες οι ομάδες ανοίγουν λίγο,
// αλλά δεν απλώνονται από άκρη σε άκρη (ο υπόλοιπος χώρος μένει δεξιά, όπως στο Word).
const MAX_GAP = 14;
function fitRibbon() {
  const rb = $('.ribbon'); const panel = $('.panel.active'); if (!panel) return;
  rb.classList.remove('c1', 'c2', 'c3', 'c4');
  panel.style.setProperty('--gx', '0px');
  for (const c of ['c1', 'c2', 'c3', 'c4']) { if (panel.scrollWidth <= panel.clientWidth + 2) break; rb.classList.add(c); }
  const free = panel.clientWidth - panel.scrollWidth;
  const groups = panel.querySelectorAll(':scope > .group').length;
  if (free > 0 && groups && !rb.classList.contains('c2')) panel.style.setProperty('--gx', Math.min(MAX_GAP, Math.floor(free / (groups * 2))) + 'px');
  arrows?.update();
}

/** Συνδέει τα στοιχεία της διεπαφής (καλείται μία φορά στην εκκίνηση). */
export function init() {
  /* ---------- Προσαρμοστική κορδέλα ---------- */
  $$('.btn.lbl, .btn.big').forEach((b) => { if (!b.title) { const t = b.querySelector('span')?.textContent.trim(); if (t) b.title = t; } });
  window.addEventListener('resize', () => { clearTimeout(fitRibbon.t); fitRibbon.t = setTimeout(fitRibbon, 80); });
  commands.fitRibbon = fitRibbon;
  arrows = initRibbonFit({ ribbon: '.ribbon', activePanel: () => $('.panel.active'), levels: [], after: () => {} });
  $$('.tab').forEach((t) => t.addEventListener('click', () => setTimeout(fitRibbon, 0)));
  $('.ribbon').addEventListener('wheel', (e) => { const p = $('.panel.active'); if (p && p.scrollWidth > p.clientWidth && Math.abs(e.deltaY) > Math.abs(e.deltaX)) { p.scrollLeft += e.deltaY; e.preventDefault(); } }, { passive: false });
  setTimeout(fitRibbon, 100);
}
