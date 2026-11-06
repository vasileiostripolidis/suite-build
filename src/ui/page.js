// Σελίδα: διαστάσεις, περιθώρια, κεφαλίδες/υποσέλιδα, χάρακες, ζουμ, γραμμή κατάστασης.
import { $, $$, MARGINS, PAGE_SIZES, commands, debounce, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { dialog, setDirty } from '../app/ui.js';
import { icons } from '../core/icons.js';
import { layoutPageBreaks } from '../editor/layout.js';
import { applyDesign } from './design.js';
import { drawRuler, drawVRuler } from './ruler.js';
import { refreshAll as refreshStyles } from './styles.js';
import { applyHeaderVariants, applyGrid } from './pagesetup.js';
export { drawRuler, drawVRuler };
import { pageCount, refreshPages, refreshStatus } from './home.js';

/* ================= Page setup ================= */
export function pageDims() {
  const [w, h, wTw, hTw] = PAGE_SIZES[state.page.size] || PAGE_SIZES.A4;
  const land = state.page.orientation === 'landscape';
  const c = state.page.margins === 'custom' && state.page.custom ? state.page.custom : MARGINS[state.page.margins] || 96;
  // περιθώρια ανά πλευρά (px στα 96 dpi)· παλιά έγγραφα έχουν έναν αριθμό για όλες τις πλευρές
  const M = typeof c === 'number' ? { t: c, b: c, l: c, r: c } : { t: c.t ?? 96, b: c.b ?? 96, l: c.l ?? 96, r: c.r ?? 96 };
  // βιβλιοδεσία (gutter): προστίθεται στο αριστερό ή στο επάνω περιθώριο
  const g = Math.round((state.page.setup?.gutter || 0) * (96 / 2.54)); const gTop = state.page.setup?.gutterPos === 'top';
  return { w: land ? h : w, h: land ? w : h, wTw, hTw, land, m: M.l + (gTop ? 0 : g), ml: M.l + (gTop ? 0 : g), mr: M.r, mt: M.t + (gTop ? g : 0), mb: M.b, gutterL: gTop ? 0 : g, gutterT: gTop ? g : 0, gutter: g };
}
const hfHtml = (t) => escHtml(t).replace(/\{total\}/g, String(pageCount())).replace(/&#123;|\{page\}/g, '{page}');
export function applyHeaderFooter() {
  const { header: h, footer: f } = state.page;
  applyHeaderVariants(hfHtml);
  editor.chain().updateHeaderContent(hfHtml(h.left), hfHtml(h.right)).updateFooterContent(hfHtml(f.left), hfHtml(f.right)).run();
}
/* ---------- Αλλαγές διάταξης με αναίρεση ---------- */
const LAYOUT_KEYS = ['size', 'orientation', 'margins', 'custom'];
const layoutSnapshot = () => JSON.parse(JSON.stringify(Object.fromEntries(LAYOUT_KEYS.map((k) => [k, state.page[k] ?? null]))));
/** Αλλάζει τη διάταξη σελίδας (μέγεθος, προσανατολισμό, περιθώρια) ώστε να αναιρείται με Ctrl+Z. */
export function changeLayout(patch) {
  const before = layoutSnapshot();
  const view = editor.view;
  if (JSON.stringify(view.state.doc.attrs.pageLayout) !== JSON.stringify(before)) {
    view.dispatch(view.state.tr.setDocAttribute('pageLayout', before).setMeta('addToHistory', false).setMeta('preventTrack', true));
  }
  Object.assign(state.page, patch);
  view.dispatch(view.state.tr.setDocAttribute('pageLayout', layoutSnapshot()).setMeta('preventTrack', true));
  applyPage(); setDirty(true);
}
/** Μετά από αναίρεση/επανάληψη: εφαρμόζει τη διάταξη που έχει το έγγραφο. */
export function syncLayoutFromDoc() {
  const a = editor.state.doc.attrs.pageLayout;
  if (!a || JSON.stringify(a) === JSON.stringify(layoutSnapshot())) return;
  Object.assign(state.page, JSON.parse(JSON.stringify(a)));
  applyPage();
}
export function applyPage() {
  const d = pageDims();
  // η σελιδοποίηση χωρίζει το περιθώριο σε ζώνη κεφαλίδας + απόσταση· το κείμενο αρχίζει ακριβώς στο περιθώριο
  const su = state.page.setup || {}; const cmPx = (v) => Math.round(v * (96 / 2.54));
  const halfT = su.headerDist != null ? Math.min(d.mt - 6, cmPx(su.headerDist)) : Math.round(d.mt / 2);
  const halfB = su.footerDist != null ? Math.min(d.mb - 6, cmPx(su.footerDist)) : Math.round(d.mb / 2);
  editor.chain().updatePageWidth(d.w).updatePageHeight(d.h).updateMargins({ top: halfT, bottom: halfB, left: d.ml, right: d.mr })
    .updateContentMargins({ top: Math.max(6, d.mt - halfT), bottom: Math.max(6, d.mb - halfB) }).run();
  applyHeaderFooter();
  // εκτύπωση: μέγεθος σελίδας, περιθώρια και κεφαλίδες/υποσέλιδα σε κάθε σελίδα
  let ps = document.getElementById('printPageStyle');
  if (!ps) { ps = document.createElement('style'); ps.id = 'printPageStyle'; document.head.appendChild(ps); }
  const mm = (px) => ((px / 96) * 25.4).toFixed(2) + 'mm';
  const css = (t) => '"' + String(t || '').replace(/\\/g, '\\\\').replace(/"/g, '\\"').split(/(\{page\}|\{total\})/).map((p) => (p === '{page}' ? `" counter(page${{ lowerRoman: ', lower-roman', upperRoman: ', upper-roman', lowerLetter: ', lower-alpha', upperLetter: ', upper-alpha' }[state.page.pageNum?.fmt] || ''}) "` : p === '{total}' ? '" counter(pages) "' : p)).join('') + '"';
  // Όλα τα πλαίσια περιθωρίου ορίζονται πάντα (έστω κενά): έτσι ο εκτυπωτής δεν προσθέτει δικές του κεφαλίδες
  // (ημερομηνία, τίτλο παραθύρου, διεύθυνση, αριθμό σελίδας).
  const box = (pos, t) => `@${pos} { content: ${css(t)}; font: 9pt Calibri, sans-serif; color: #777; }`;
  const { header: h, footer: f } = state.page;
  const su2 = state.page.setup || {};
  const boxes = (hh, ff) => `${box('top-left', hh?.left)} ${box('top-center', '')} ${box('top-right', hh?.right)} ${box('bottom-left', ff?.left)} ${box('bottom-center', '')} ${box('bottom-right', ff?.right)}`;
  ps.textContent = `@media print { @page { size: ${d.w * 0.2646}mm ${d.h * 0.2646}mm; margin: ${mm(d.mt)} ${mm(d.mr)} ${mm(d.mb)} ${mm(d.ml)};
    ${boxes(h, f)} }
    ${su2.multi === 'mirror' ? `@page :left { margin-left: ${mm(d.mr)}; margin-right: ${mm(d.ml)}; }` : ''}
    ${su2.oddEven ? `@page :left { ${boxes(su2.headerEven, su2.footerEven)} }` : ''}
    ${su2.firstDiff ? `@page :first { ${boxes(su2.headerFirst, su2.footerFirst)} }` : ''} }`;
  drawRuler();
  applyDesign();
  applyGrid();
  commands.refsSync?.();
  refreshStyles();
  setTimeout(() => { setZoom(state.zoom); layoutPageBreaks(editor); refreshStatus(); }, 50);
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
/** Θέμα εφαρμογής (Λευκό / Σκούρο γκρι / Μαύρο / Σύστημα) και, ξεχωριστά, χρώμα σελίδας εγγράφου. */
export function themeMode() {
  const t = store.get('appTheme', 'system');
  if (t === 'system') return window.matchMedia?.('(prefers-color-scheme: dark)').matches ? 'black' : 'light';
  return t === 'dark' ? 'black' : t;
}
export function applyTheme() {
  const mode = themeMode(); const R = document.documentElement.classList;
  const dark = mode !== 'light';
  R.toggle('dark', dark); R.toggle('theme-gray', mode === 'gray');
  const pm = state.pageMode || 'auto';
  R.toggle('page-dark', pm === 'dark' || (pm === 'auto' && dark && !store.get('neverPageDark', false)));
  $$('[data-cmd="switchModes"]').forEach((b) => b.classList.toggle('on', R.contains('page-dark')));
  setTheme(dark);
}
export function setTheme(dark) {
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
export const drawVRulerSoon = debounce(drawVRuler, 300);

/** Συνδέει τα στοιχεία της διεπαφής (καλείται μία φορά στην εκκίνηση). */
export function init() {
  new ResizeObserver(() => { setZoom(state.zoom); refreshPages(); }).observe($('#page'));
}
