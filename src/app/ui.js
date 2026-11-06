// Κοινά στοιχεία διεπαφής: ειδοποιήσεις, διάλογοι, μενού, καρτέλες.
import { $, $$, state, editor } from './context.js';
import { setWindowTitle } from '../core/platform.js';

export function toast(msg, actions = null, isErr = false) {
  const t = document.createElement('div');
  t.className = 'toast' + (isErr ? ' err' : '');
  const body = document.createElement('div');
  body.innerHTML = `<div>${msg}</div>`;
  t.appendChild(body);
  const close = () => t.remove();
  if (actions?.length) {
    const box = document.createElement('div');
    box.className = 't-actions';
    for (const a of actions) {
      const b = document.createElement('button');
      b.className = 'pill sm' + (a.primary ? ' primary' : '');
      b.textContent = a.label;
      b.onclick = () => { close(); a.run?.(); };
      box.appendChild(b);
    }
    body.appendChild(box);
  } else setTimeout(close, 4200);
  $('#toasts').appendChild(t);
}

/** Διάλογος· επιστρέφει την τιμή του κουμπιού που πατήθηκε. */
export function dialog(title, bodyHtml, buttons, onOpen) {
  return new Promise((resolve) => {
    const d = $('#dlg');
    $('#dlgTitle').textContent = title;
    $('#dlgBody').innerHTML = bodyHtml;
    const act = $('#dlgActions');
    act.innerHTML = '';
    for (const b of buttons) {
      const el = document.createElement('button');
      el.className = 'pill' + (b.primary ? ' primary' : '') + (b.danger ? ' danger' : '');
      el.value = b.value; el.textContent = b.label;
      act.appendChild(el);
    }
    d.onclose = () => resolve(d.returnValue);
    d.returnValue = '';
    d.showModal();
    onOpen?.(d);
    d.querySelector('input, textarea')?.focus();
  });
}
export const ok = (label = 'OK') => [{ label: 'Άκυρο', value: 'cancel' }, { label, value: 'ok', primary: true }];

/* ---------- μενού ---------- */
export const closeMenus = () => $$('.menu.open').forEach((x) => x.classList.remove('open'));
export function positionMenu(m) {
  const dd = m.closest('.dropdown');
  const trig = dd?.querySelector(':scope > button, :scope > input') || dd;
  if (!trig || !m.closest('.ribbon, .tabs, .statusbar')) return;
  m.classList.add('floating');
  const r = trig.getBoundingClientRect();
  m.style.left = '0px'; m.style.top = (r.bottom + 4) + 'px'; m.style.right = 'auto';
  requestAnimationFrame(() => {
    const w = m.offsetWidth;
    let left = dd.classList.contains('right') ? r.right - w : (dd.classList.contains('font-picker') ? dd.getBoundingClientRect().left : r.left);
    left = Math.max(8, Math.min(left, window.innerWidth - w - 8));
    m.style.left = left + 'px';
    m.style.maxHeight = (window.innerHeight - r.bottom - 16) + 'px';
  });
}
export function toggleMenu(sel) {
  const m = $(sel); const open = !m.classList.contains('open');
  closeMenus();
  m.classList.toggle('open', open);
  if (open) positionMenu(m);
}

export function selectTab(name) {
  $$('.tab').forEach((x) => x.classList.toggle('active', x.dataset.tab === name));
  $$('.panel').forEach((p) => p.classList.toggle('active', p.dataset.panel === name));
}

/* ---------- έγγραφο ---------- */
export function setDirty(v) {
  state.dirty = v; window.__dirty = v;
  $('#saveState').textContent = v ? '• Μη αποθηκευμένο' : (state.path ? '✓ Αποθηκεύτηκε' : '');
  setWindowTitle(`${v ? '• ' : ''}${state.name} — DOC`);
}
export function setDocName(name, path) {
  state.name = name; state.path = path || null;
  $('#docName').textContent = name;
  const fl = $('#docFlags'); if (fl) fl.textContent = state.readOnly ? ' [Μόνο για ανάγνωση]' : '';
  setDirty(state.dirty);
}
export function gotoPos(p) {
  editor.chain().focus().setTextSelection(p).run();
  const dom = editor.view.domAtPos(p);
  (dom.node.nodeType === 1 ? dom.node : dom.node.parentElement)?.scrollIntoView({ block: 'center', behavior: 'smooth' });
}
export const fmtDate = (d) => { try { return d ? new Date(d).toLocaleString('el-GR', { day: 'numeric', month: 'short', hour: '2-digit', minute: '2-digit' }) : ''; } catch { return ''; } };
/** Επιλέγει τη λέξη στη θέση του κέρσορα· επιστρέφει {from,to} ή null. */
export function wordAtCursor() {
  const { $from, from } = editor.state.selection;
  const t = $from.parent.textContent; const off = $from.parentOffset;
  const a = t.slice(0, off).match(/[\p{L}\p{N}]*$/u)[0].length; const b = t.slice(off).match(/^[\p{L}\p{N}]*/u)[0].length;
  return a || b ? { from: from - a, to: from + b } : null;
}
