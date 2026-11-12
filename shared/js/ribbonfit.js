// Προσαρμογή της κορδέλας στο πλάτος του παραθύρου (κοινό για DOC, XLS, PPT), όπως στο Office:
// 1) βαθμιαία συμπύκνωση (κλάσεις c1…c4 στην κορδέλα: κρύβονται ετικέτες, μικραίνουν τα κενά και τα μεγάλα κουμπιά),
// 2) αν και πάλι δεν χωράει, βέλη κύλισης αριστερά/δεξιά (και κύλιση με τη ροδέλα), ώστε να φαίνεται κάθε κουμπί.

/**
 * ribbon: το στοιχείο της κορδέλας· activePanel(): η ορατή καρτέλα· levels: κλάσεις συμπύκνωσης ([] αν τη χειρίζεται η εφαρμογή).
 * Επιστρέφει { fit, update } (fit: ξανά υπολογισμός, update: μόνο τα βέλη).
 */
export function initRibbonFit({ ribbon, activePanel, levels = ['c1', 'c2', 'c3', 'c4'], after }) {
  const rb = typeof ribbon === 'string' ? document.querySelector(ribbon) : ribbon; if (!rb) return { fit() {}, update() {} };
  if (getComputedStyle(rb).position === 'static') rb.style.position = 'relative';
  const mk = (dir) => {
    const b = document.createElement('button'); b.type = 'button'; b.className = `rb-arrow rb-${dir}`; b.hidden = true; b.title = dir === 'left' ? 'Κύλιση αριστερά' : 'Κύλιση δεξιά';
    b.innerHTML = `<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="${dir === 'left' ? 'm15 18-6-6 6-6' : 'm9 18 6-6-6-6'}"/></svg>`;
    Object.assign(b.style, { position: 'absolute', top: '0', bottom: '0', [dir]: '0', width: '22px', zIndex: '5', border: '0', padding: '0', display: 'grid', placeItems: 'center', cursor: 'pointer', color: 'var(--text)', background: 'var(--surface)', boxShadow: dir === 'left' ? '4px 0 8px -4px rgba(0,0,0,.25)' : '-4px 0 8px -4px rgba(0,0,0,.25)', borderRadius: dir === 'left' ? '7px 0 0 7px' : '0 7px 7px 0' });
    b.addEventListener('mousedown', (e) => e.preventDefault());
    b.addEventListener('click', () => { const p = activePanel(); if (p) p.scrollBy({ left: (dir === 'left' ? -1 : 1) * Math.max(160, p.clientWidth * 0.6), behavior: 'smooth' }); });
    rb.appendChild(b); return b;
  };
  const L = mk('left'); const R = mk('right');
  const update = () => {
    const p = activePanel(); const over = !!p && p.scrollWidth > p.clientWidth + 2;
    const hl = !over || p.scrollLeft <= 1; const hr = !over || p.scrollLeft + p.clientWidth >= p.scrollWidth - 2;
    for (const [b, h] of [[L, hl], [R, hr]]) if (b.hidden !== h) { b.hidden = h; b.style.display = h ? 'none' : 'grid'; }
    mo.takeRecords(); // οι δικές μας αλλαγές δεν ξαναπυροδοτούν τον υπολογισμό
  };
  const fit = () => {
    const p = activePanel(); if (!p) { update(); return; }
    if (levels.length) {
      const before = levels.filter((c) => rb.classList.contains(c)).join();
      rb.classList.remove(...levels); for (const c of levels) { if (p.scrollWidth <= p.clientWidth + 2) break; rb.classList.add(c); }
      if (levels.filter((c) => rb.classList.contains(c)).join() === before) mo.takeRecords();
    }
    after?.(p); update(); mo.takeRecords();
  };
  let t = 0; const later = () => { cancelAnimationFrame(t); t = requestAnimationFrame(fit); };
  window.addEventListener('resize', later);
  // μόνο αλλαγή καρτέλας (hidden ή class «active» σε .panel) ή εμφάνιση/απόκρυψη κουμπιών· όχι η κατάσταση των κουμπιών
  const mo = new MutationObserver((recs) => { if (recs.some((r) => r.target !== rb && !r.target.classList?.contains('rb-arrow') && (r.attributeName === 'hidden' || r.target.classList?.contains('panel')))) later(); });
  mo.observe(rb, { subtree: true, attributes: true, attributeFilter: ['hidden', 'class'] });
  rb.addEventListener('scroll', update, true);
  // ροδέλα πάνω στην κορδέλα: οριζόντια κύλιση όταν δεν χωράει
  rb.addEventListener('wheel', (e) => { const p = activePanel(); if (!p || p.scrollWidth <= p.clientWidth + 2 || e.target.closest('select, .menu')) return; if (Math.abs(e.deltaY) > Math.abs(e.deltaX)) { e.preventDefault(); p.scrollLeft += e.deltaY; update(); } }, { passive: false });
  setTimeout(fit, 0);
  return { fit, update };
}
