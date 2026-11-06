// Εκτύπωση: σελίδα προεπισκόπησης στο Αρχείο (όπως το Αρχείο → Εκτύπωση του Word) και άνοιγμα του παραθύρου εκτύπωσης.
import { $, commands, state, store, PAGE_SIZES } from '../app/context.js';
import { setDirty } from '../app/ui.js';
import { pageCount } from './home.js';
import { applyPage, pageDims } from './page.js';
import { closeBackstage, openBackstage } from './file.js';
import * as P from '../core/platform.js';

const GAP = 28;
let cur = 1; let scale = 0.6;

/** Ανοίγει το παράθυρο εκτύπωσης του συστήματος (Windows: επιλογή εκτυπωτή, αντιγράφων, σελίδων). */
export async function printNow() {
  closeBackstage();
  await new Promise((r) => setTimeout(r, 150));
  if (P.isDesktop) {
    try { const { invoke } = await import('@tauri-apps/api/core'); await invoke('print_system'); return; } catch { /* παλαιότερο WebView2 */ }
  }
  window.print();
}

/** Σχεδιάζει την προεπισκόπηση: αντίγραφο των σελίδων, σε κλίμακα ώστε να χωράει μία σελίδα. */
export function renderPreview() {
  const box = $('#pvPages'); const wrap = $('#pvScroll');
  if (!box || $('#backstage').hidden) return;
  const d = pageDims();
  scale = Math.max(0.2, Math.min(1, ((wrap.clientHeight - 40) / d.h) * (+$('#pvZoom').value / 100)));
  const clone = $('#page').cloneNode(true);
  clone.removeAttribute('id');
  clone.querySelectorAll('[contenteditable]').forEach((e) => e.setAttribute('contenteditable', 'false'));
  clone.querySelectorAll('[id]').forEach((e) => e.removeAttribute('id'));
  clone.classList.add('pv-clone');
  box.replaceChildren(clone);
  box.style.width = d.w * scale + 'px';
  box.style.height = clone.offsetHeight * scale + 'px';
  clone.style.transform = `scale(${scale})`;
  syncControls();
  goto(Math.min(cur, pageCount()));
}

function goto(n) {
  const total = pageCount();
  cur = Math.max(1, Math.min(total, n));
  $('#pvScroll').scrollTop = (cur - 1) * (pageDims().h + GAP) * scale;
  $('#pvInfo').textContent = `${cur} από ${total}`;
}

function syncControls() {
  $('#prSize').value = state.page.size; $('#prOrient').value = state.page.orientation;
  $('#prMargins').value = state.page.margins in { normal: 1, narrow: 1, moderate: 1, wide: 1 } ? state.page.margins : 'custom';
  $('#prBg').checked = store.get('printBg', true);
  $('#prDocTitle').textContent = state.name;
}

export function init() {
  $('#prSize').innerHTML = Object.keys(PAGE_SIZES).map((k) => `<option value="${k}">${k}</option>`).join('');
  const change = (fn) => (e) => { fn(e.target.value); applyPage(); setDirty(true); setTimeout(renderPreview, 120); };
  $('#prSize').addEventListener('change', change((v) => { state.page.size = v; }));
  $('#prOrient').addEventListener('change', change((v) => { state.page.orientation = v; }));
  $('#prMargins').addEventListener('change', change((v) => { if (v !== 'custom') state.page.margins = v; }));
  $('#prBg').addEventListener('change', (e) => { store.set('printBg', e.target.checked); document.body.classList.toggle('print-no-bg', !e.target.checked); });
  $('#pvZoom').addEventListener('input', renderPreview);
  $('#pvScroll').addEventListener('scroll', () => {
    const n = Math.floor($('#pvScroll').scrollTop / ((pageDims().h + GAP) * scale) + 0.5) + 1;
    $('#pvInfo').textContent = `${Math.min(n, pageCount())} από ${pageCount()}`; cur = n;
  }, { passive: true });
  window.addEventListener('resize', () => { if (!$('#backstage').hidden && !$('[data-bs-page="print"]').hidden) renderPreview(); });
  Object.assign(commands, {
    print: () => openBackstage('print'),
    printNow,
    pvPrev: () => goto(cur - 1), pvNext: () => goto(cur + 1),
  });
}
