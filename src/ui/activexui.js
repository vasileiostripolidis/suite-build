// Προγραμματιστής → Στοιχεία ελέγχου ActiveX: εισαγωγή, ιδιότητες, προβολή κώδικα (όπως στο Word).
import { $, commands, escHtml } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, setDirty, toast } from '../app/ui.js';
import { newControl } from '../editor/activex.js';
import { KIND_NAME, himToPx, pxToHim } from '../io/activex.js';

function selected() {
  const s = editor.state.selection; const n = s.node || editor.state.doc.nodeAt(s.from);
  if (n?.type.name === 'activex') return { n, pos: s.node ? s.from : s.from };
  const b = editor.state.doc.nodeAt(s.from - 1); if (b?.type.name === 'activex') return { n: b, pos: s.from - 1 };
  return null;
}
async function props() {
  closeMenus(); const hit = selected(); if (!hit) return toast('Επίλεξε πρώτα ένα στοιχείο ελέγχου ActiveX (κλικ στο πλαίσιό του).');
  const c = hit.n.attrs.ctl; const p = c.props || {};
  const r = await dialog(`Ιδιότητες: ${escHtml(c.name)}`, `<div class="grid2">
    <div><label>(Name)</label><input id="axName" value="${escHtml(c.name)}"></div><div><label>Τύπος</label><input disabled value="${escHtml(KIND_NAME[c.kind] || c.kind)}"></div>
    ${'caption' in p || ['checkbox', 'option', 'toggle', 'button', 'label'].includes(c.kind) ? `<div><label>Caption</label><input id="axCap" value="${escHtml(p.caption ?? '')}"></div>` : ''}
    <div><label>Value</label><input id="axVal" value="${escHtml(p.value ?? '')}"></div>
    ${c.kind === 'option' ? `<div><label>GroupName</label><input id="axGrp" value="${escHtml(p.groupName ?? '')}"></div>` : ''}
    <div><label>Width (px)</label><input type="number" id="axW" value="${himToPx(p.width || 2540)}"></div><div><label>Height (px)</label><input type="number" id="axH" value="${himToPx(p.height || 635)}"></div></div>
    ${['combobox', 'listbox'].includes(c.kind) ? `<label>Λίστα τιμών (μία ανά γραμμή· στο Word συμπληρώνεται με κώδικα AddItem)</label><textarea id="axItems" rows="4" style="width:100%">${escHtml((c.items || []).join('\n'))}</textarea>` : ''}`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r !== 'ok') return;
  const np = { ...p, value: $('#axVal').value, width: pxToHim(+$('#axW').value || 96), height: pxToHim(+$('#axH').value || 24) };
  if ($('#axCap')) np.caption = $('#axCap').value; if ($('#axGrp')) np.groupName = $('#axGrp').value;
  const name = ($('#axName').value.trim() || c.name).replace(/[^\p{L}\d_]/gu, '_');
  const items = $('#axItems') ? $('#axItems').value.split('\n').map((x) => x.trim()).filter(Boolean) : c.items;
  editor.view.dispatch(editor.state.tr.setNodeMarkup(hit.pos, undefined, { ctl: { ...c, name, props: np, items, dirty: true } })); setDirty(true);
}
async function code() {
  closeMenus(); const hit = selected(); const V = window.__grafidaVba; if (!V) return;
  const name = hit?.n.attrs.ctl.name; const ev = hit && ['textbox', 'combobox'].includes(hit.n.attrs.ctl.kind) ? 'Change' : 'Click';
  const cur = V.get(); const mods = cur?.modules ? cur.modules.map((m) => ({ ...m })) : [];
  let td = mods.find((m) => m.name === 'ThisDocument'); if (!td) { td = { name: 'ThisDocument', type: 'document', code: '' }; mods.unshift(td); }
  if (name && !new RegExp(`Sub\\s+${name}_${ev}\\b`, 'i').test(td.code)) { td.code = `${td.code.trim()}\n\nPrivate Sub ${name}_${ev}()\n    \nEnd Sub\n`.trimStart(); V.setModules(mods); }
  V.openEditor?.('ThisDocument');
}
export function init() {
  document.addEventListener('click', (e) => {
    const b = e.target.closest('[data-axnew]'); if (!b) return; closeMenus();
    const node = newControl(editor, b.dataset.axnew); editor.chain().focus().insertContent(node).run(); setDirty(true);
    toast(`Προστέθηκε το «${node.attrs.ctl.name}». Δεξί κλικ ή Προγραμματιστής → Ιδιότητες για αλλαγές, «Προβολή κώδικα» για μακροεντολή.`);
  });
  Object.assign(commands, { axProps: props, axCode: code });
}
