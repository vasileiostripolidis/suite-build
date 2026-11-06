// Σελίδα: διαστάσεις, περιθώρια, κεφαλίδες/υποσέλιδα, χάρακες, ζουμ, γραμμή κατάστασης.
import { $, $$, MARGINS, PAGE_SIZES, debounce, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { dialog, setDirty } from '../app/ui.js';
import { icons } from '../core/icons.js';
import { layoutPageBreaks } from '../editor/layout.js';
import { applyDesign } from './design.js';
import { pageCount, refreshPages, refreshStatus } from './home.js';

/* ================= Page setup ================= */
export function pageDims() {
  const [w, h, wTw, hTw] = PAGE_SIZES[state.page.size] || PAGE_SIZES.A4;
  const land = state.page.orientation === 'landscape';
  const m = state.page.margins === 'custom' && state.page.custom ? state.page.custom : MARGINS[state.page.margins] || 96;
  return { w: land ? h : w, h: land ? w : h, wTw, hTw, land, m: typeof m === 'number' ? m : 96 };
}
const hfHtml = (t) => escHtml(t).replace(/\{total\}/g, String(pageCount())).replace(/&#123;|\{page\}/g, '{page}');
export function applyHeaderFooter() {
  const { header: h, footer: f } = state.page;
  editor.chain().updateHeaderContent(hfHtml(h.left), hfHtml(h.right)).updateFooterContent(hfHtml(f.left), hfHtml(f.right)).run();
}
export function applyPage() {
  const d = pageDims();
  const half = Math.round(d.m / 2);
  const cm = Math.max(6, d.m - half - 16);
  editor.chain().updatePageWidth(d.w).updatePageHeight(d.h).updateMargins({ top: half, bottom: half, left: d.m, right: d.m })
    .updateContentMargins({ top: cm, bottom: cm }).run();
  applyHeaderFooter();
  // εκτύπωση: μέγεθος σελίδας, περιθώρια και κεφαλίδες/υποσέλιδα σε κάθε σελίδα
  let ps = document.getElementById('printPageStyle');
  if (!ps) { ps = document.createElement('style'); ps.id = 'printPageStyle'; document.head.appendChild(ps); }
  const mm = (d.m / 96) * 25.4;
  const css = (t) => '"' + String(t || '').replace(/\\/g, '\\\\').replace(/"/g, '\\"').split(/(\{page\}|\{total\})/).map((p) => (p === '{page}' ? '" counter(page) "' : p === '{total}' ? '" counter(pages) "' : p)).join('') + '"';
  // Όλα τα πλαίσια περιθωρίου ορίζονται πάντα (έστω κενά): έτσι ο εκτυπωτής δεν προσθέτει δικές του κεφαλίδες
  // (ημερομηνία, τίτλο παραθύρου, διεύθυνση, αριθμό σελίδας).
  const box = (pos, t) => `@${pos} { content: ${css(t)}; font: 9pt Calibri, sans-serif; color: #777; }`;
  const { header: h, footer: f } = state.page;
  ps.textContent = `@media print { @page { size: ${d.w * 0.2646}mm ${d.h * 0.2646}mm; margin: ${mm}mm;
    ${box('top-left', h.left)} ${box('top-center', '')} ${box('top-right', h.right)}
    ${box('bottom-left', f.left)} ${box('bottom-center', '')} ${box('bottom-right', f.right)} } }`;
  drawRuler();
  applyDesign();
  setTimeout(() => { setZoom(state.zoom); layoutPageBreaks(editor); refreshStatus(); }, 50);
}
export function drawRuler() {
  const cv = $('#ruler');
  const d = pageDims();
  const z = state.zoom / 100;
  const W = Math.round(d.w * z);
  const dpr = window.devicePixelRatio || 1;
  cv.width = W * dpr; cv.height = 22 * dpr; cv.style.width = W + 'px'; cv.style.height = '22px';
  const g = cv.getContext('2d');
  g.scale(dpr, dpr);
  const dark = document.documentElement.classList.contains('dark');
  g.fillStyle = dark ? '#2a2838' : '#e8edf6'; g.fillRect(0, 0, W, 22);
  g.fillStyle = dark ? '#33304a' : '#ffffff'; g.fillRect(d.m * z, 0, (d.w - 2 * d.m) * z, 22);
  g.fillStyle = dark ? '#a19db9' : '#5f6b80'; g.strokeStyle = g.fillStyle;
  g.font = '9px "Segoe UI", sans-serif'; g.textAlign = 'center';
  const unitPx = store.get('unit', 'cm') === 'in' ? 96 : 96 / 2.54;
  const pxPerCm = unitPx * z;
  for (let i = 0; i * pxPerCm / 4 <= W; i++) {
    const x = Math.round(i * pxPerCm / 4) + 0.5;
    const cmFromMargin = (i / 4) - (d.m / unitPx);
    if (i % 4 === 0) {
      const n = Math.round(Math.abs(cmFromMargin));
      if (n) g.fillText(String(n), x, 14); else { g.beginPath(); g.moveTo(x, 6); g.lineTo(x, 16); g.stroke(); }
    } else { g.beginPath(); const h = i % 2 ? 3 : 6; g.moveTo(x, 11 - h / 2); g.lineTo(x, 11 + h / 2); g.stroke(); }
  }
  // σημάδια περιθωρίων
  g.fillStyle = dark ? '#6ea8ff' : '#1b5cb8';
  for (const x of [d.m * z, (d.w - d.m) * z]) { g.beginPath(); g.moveTo(x - 5, 22); g.lineTo(x + 5, 22); g.lineTo(x, 16); g.fill(); }
}
export function setZoom(z) {
  state.zoom = Math.max(30, Math.min(300, Math.round(z / 10) * 10));
  const zm = $('#zoomer');
  zm.style.transform = `scale(${state.zoom / 100})`;
  const h = $('#page').offsetHeight;
  zm.style.height = (h * state.zoom) / 100 + 'px';
  zm.style.width = (pageDims().w * state.zoom) / 100 + 'px';
  zm.style.transformOrigin = 'top left';
  $('#zoomRange').value = state.zoom; $('#stZoom').textContent = state.zoom + '%';
  drawRuler(); drawVRuler();
}
export function setTheme(dark) {
  document.documentElement.classList.toggle('dark', dark);
  store.set('dark', dark);
  $$('[data-cmd="theme"]').forEach((b) => {
    const old = b.querySelector('svg, i'); const i = document.createElement('i'); i.setAttribute('data-lucide', dark ? 'sun' : 'moon'); old?.replaceWith(i);
    const label = b.querySelector('span'); if (label) label.textContent = dark ? 'Φωτεινό θέμα' : 'Σκούρο θέμα';
  });
  icons();
  drawRuler();
}
/* ================= Header / footer ================= */
export async function editHeaderFooter(kind = 'header', focusPageNumber = false) {
  const cur = state.page[kind];
  const r = await dialog(kind === 'header' ? 'Κεφαλίδα' : 'Υποσέλιδο', `
    <p class="muted small" style="margin-top:-6px">Εμφανίζεται σε κάθε σελίδα. Το <b>{page}</b> γίνεται ο αριθμός σελίδας και το <b>{total}</b> το σύνολο σελίδων.</p>
    <div class="two">
      <div><label>Αριστερά</label><input type="text" id="hfL" value="${escHtml(cur.left)}"></div>
      <div><label>Δεξιά</label><input type="text" id="hfR" value="${escHtml(cur.right)}"></div>
    </div>
    <div class="chips">
      <button type="button" class="pill sm" data-ins="{page}">+ Αριθμός σελίδας</button>
      <button type="button" class="pill sm" data-ins="Σελίδα {page} από {total}">+ «Σελίδα Χ από Υ»</button>
      <button type="button" class="pill sm" data-ins="${escHtml(state.name.replace(/\.[^.]+$/, ''))}">+ Τίτλος εγγράφου</button>
      <button type="button" class="pill sm" data-ins="${new Date().toLocaleDateString('el-GR')}">+ Ημερομηνία</button>
    </div>`, [{ label: 'Αφαίρεση', value: 'remove', danger: true }, { label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }],
  (d) => {
    let last = d.querySelector(focusPageNumber ? '#hfR' : '#hfL');
    d.querySelectorAll('#hfL,#hfR').forEach((i) => i.addEventListener('focus', () => (last = i)));
    d.querySelectorAll('[data-ins]').forEach((b) => b.addEventListener('click', () => {
      last.value = (last.value ? last.value + ' ' : '') + b.dataset.ins; last.focus();
    }));
    if (focusPageNumber && !cur.right) d.querySelector('#hfR').value = 'Σελίδα {page} από {total}';
  });
  if (r === 'remove') state.page[kind] = { left: '', right: '' };
  else if (r === 'ok') state.page[kind] = { left: $('#hfL').value.trim(), right: $('#hfR').value.trim() };
  else return;
  applyPage(); setDirty(true);
}
/* ---------- Κατακόρυφος χάρακας ---------- */
export function drawVRuler() {
  const cv = $('#vruler'); if (!cv) return;
  const d = pageDims(); const z = state.zoom / 100;
  const total = pageCount(); const stride = d.h + 28;
  const H = Math.round(((total * stride) - 28) * z);
  const dpr = window.devicePixelRatio || 1;
  cv.width = 22 * dpr; cv.height = Math.min(H, 32000) * dpr; cv.style.width = '22px'; cv.style.height = H + 'px';
  const g = cv.getContext('2d'); g.scale(dpr, dpr);
  const dark = document.documentElement.classList.contains('dark');
  const unit = store.get('unit', 'cm'); const pxPerUnit = (unit === 'in' ? 96 : 96 / 2.54) * z;
  g.font = '9px "Segoe UI", sans-serif'; g.textAlign = 'center'; g.textBaseline = 'middle';
  const half = Math.round(d.m / 2); const cm = Math.max(6, d.m - half - 16);
  const top = half + cm; // αρχή κειμένου (περίπου όπως η σελιδοποίηση)
  for (let p = 0; p < total; p++) {
    const y0 = p * stride * z; const ph = d.h * z;
    g.fillStyle = dark ? '#2a2f3d' : '#e8edf6'; g.fillRect(0, y0, 22, ph);
    g.fillStyle = dark ? '#343b4d' : '#ffffff'; g.fillRect(0, y0 + top * z, 22, ph - 2 * top * z);
    g.fillStyle = dark ? '#a3aec2' : '#5f6b80'; g.strokeStyle = g.fillStyle;
    for (let i = -Math.floor(top * z / (pxPerUnit / 4)); y0 + top * z + (i * pxPerUnit) / 4 <= y0 + ph; i++) {
      const y = Math.round(y0 + top * z + (i * pxPerUnit) / 4) + 0.5;
      if (y < y0) continue;
      if (i % 4 === 0) { const n = Math.abs(i / 4); if (n) g.fillText(String(n), 11, y); }
      else { const w = i % 2 ? 3 : 6; g.beginPath(); g.moveTo(11 - w / 2, y); g.lineTo(11 + w / 2, y); g.stroke(); }
    }
  }
}
export const drawVRulerSoon = debounce(drawVRuler, 300);

/** Συνδέει τα στοιχεία της διεπαφής (καλείται μία φορά στην εκκίνηση). */
export function init() {
  new ResizeObserver(() => { setZoom(state.zoom); refreshPages(); }).observe($('#page'));
}
