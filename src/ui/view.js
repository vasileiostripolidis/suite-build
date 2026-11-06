// Προβολή: διατάξεις, ζουμ, συμπαγής ανάγνωση.
import { $, $$, commands, state, store } from '../app/context.js';
import { closeMenus, dialog, toast } from '../app/ui.js';
import { openFind } from './find.js';
import { refreshPages } from './home.js';
import { pageDims, setZoom } from './page.js';
import { renderNav } from './panes.js';

/* ---------- Προβολή ---------- */
export function setView(v) {
  const B = document.body.classList;
  B.toggle('web-layout', v === 'web');
  B.toggle('read-mode', v === 'read');
  B.toggle('outline-view', v === 'outline');
  B.toggle('draft-view', v === 'draft');
  $$('[data-view]').forEach((b) => b.classList.toggle('on', b.dataset.view === (v === 'read' ? 'print' : v)));
  if (v === 'read') toast('Λειτουργία ανάγνωσης. Πάτησε Esc για επιστροφή.');
  setTimeout(() => { setZoom(state.zoom); refreshPages(); }, 50);
}
const toggleView = (v) => setView(document.body.classList.contains({ read: 'read-mode', outline: 'outline-view', draft: 'draft-view' }[v]) ? 'print' : v);

/** Συνδέει τα στοιχεία της διεπαφής (καλείται μία φορά στην εκκίνηση). */
export function init() {
  Object.assign(commands, {
    readMode: () => toggleView('read'), outlineView: () => toggleView('outline'), draftView: () => toggleView('draft'),
    printLayout: () => setView('print'), webLayout: () => setView('web'),
    zoomOnePage: () => setZoom(Math.floor((($('#canvas').clientHeight - 40) / pageDims().h) * 10) * 10),
    zoomDialog: async () => {
      const r = await dialog('Ζουμ', `<div class="checks2">${[200, 150, 125, 100, 75, 50].map((z) => `<label><input type="radio" name="zr" value="${z}" ${z === state.zoom ? 'checked' : ''}> ${z}%</label>`).join('')}
        <label><input type="radio" name="zr" value="width"> Πλάτος σελίδας</label><label><input type="radio" name="zr" value="page"> Ολόκληρη σελίδα</label></div>
        <label>Ποσοστό</label><input type="number" id="zPct" min="30" max="300" value="${state.zoom}">`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }],
      (d) => d.querySelectorAll('[name=zr]').forEach((x) => x.addEventListener('change', () => { if (/^\d+$/.test(x.value)) d.querySelector('#zPct').value = x.value; })));
      if (r !== 'ok') return;
      const sel = document.querySelector('[name=zr]:checked')?.value;
      if (sel === 'width') commands.zoomWidth(); else if (sel === 'page') commands.zoomOnePage(); else setZoom(+$('#zPct').value);
    },
  });
  $('#chkRuler').checked = store.get('ruler', true);
  $('#chkRuler').addEventListener('change', (e) => { $('#rulerWrap').hidden = $('#vrulerWrap').hidden = !e.target.checked; store.set('ruler', e.target.checked); });
  $('#chkGrid').addEventListener('change', (e) => document.body.classList.toggle('gridlines', e.target.checked));
  $('#chkNav').addEventListener('change', (e) => { $('#navPane').hidden = !e.target.checked; if (e.target.checked) renderNav(); });
  $('#navSearch').addEventListener('keydown', (e) => { if (e.key === 'Enter') { $('#findInput').value = e.target.value; openFind(false); } });
  /* ---------- Προβολή: διάρθρωση, πρόχειρο, συμπαγής ανάγνωση ---------- */
  document.addEventListener('click', (e) => {
    const w = e.target.closest('[data-im-width]'); const c = e.target.closest('[data-im-color]'); const sp = e.target.closest('[data-im-space]'); const ln = e.target.closest('[data-im-line]');
    if (!w && !c && !sp && !ln) return;
    closeMenus(); const B = document.body.classList;
    if (w) { B.remove('im-narrow', 'im-medium'); if (w.dataset.imWidth) B.add('im-' + w.dataset.imWidth); }
    if (c) { B.remove('im-sepia', 'im-dark'); if (c.dataset.imColor) B.add('im-' + c.dataset.imColor); }
    if (sp) B.toggle('im-space', !!sp.dataset.imSpace);
    if (ln) B.toggle('im-line', !!ln.dataset.imLine);
  });
}
