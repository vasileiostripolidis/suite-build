// Εύρεση και αντικατάσταση.
import { $ } from '../app/context.js';
import { editor } from '../app/editor.js';
import { search } from '../editor/search.js';

/* ================= Find ================= */
export function openFind(replace = false) {
  const fb = $('#findbar');
  fb.hidden = false;
  fb.querySelector('.replace-part').hidden = !replace;
  const { from, to } = editor.state.selection;
  if (to > from && to - from < 100) $('#findInput').value = editor.state.doc.textBetween(from, to);
  $('#findInput').focus(); $('#findInput').select();
  runFind();
}
export function runFind() {
  search.set(editor, $('#findInput').value, $('#findCase').checked);
  const n = editor.storage.search.results.length;
  $('#findCount').textContent = $('#findInput').value ? (n ? `${editor.storage.search.index + 1} από ${n}` : 'Κανένα') : '';
}
export function closeFind() { $('#findbar').hidden = true; search.set(editor, ''); editor.commands.focus(); }

/** Συνδέει τα στοιχεία της διεπαφής (καλείται μία φορά στην εκκίνηση). */
export function init() {
  $('#findInput').addEventListener('input', runFind);
  $('#findCase').addEventListener('change', runFind);
  $('#findInput').addEventListener('keydown', (e) => {
    if (e.key === 'Enter') { e.preventDefault(); search.next(editor, e.shiftKey ? -1 : 1); runFind(); }
    if (e.key === 'Escape') closeFind();
  });
  $('#replaceInput').addEventListener('keydown', (e) => { if (e.key === 'Escape') closeFind(); });
}
