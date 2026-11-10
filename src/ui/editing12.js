// Συμπεριφορές επεξεργασίας όπως στο Word: αντικατάσταση χαρακτήρων (Insert), αδιάσπαστα κενά/ενωτικά, Alt+X, λίστα αναίρεσης,
// Spike, μενού δεξιού συρσίματος, αυτόματη επιλογή ολόκληρης λέξης, «Καλώς ήρθατε ξανά», F4 (επανάληψη), έξυπνη αποκοπή/επικόλληση,
// τρίγωνα σύμπτυξης επικεφαλίδων, Click and Type, αντικατάσταση γραμματοσειρών, προβλέψεις κειμένου (Tab).
import { Plugin, PluginKey, TextSelection } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';
import { undo, undoDepth, redoDepth } from '@tiptap/pm/history';
import { $, $$, commands, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, toast, toggleMenu } from '../app/ui.js';
import { outlineCtx, okey } from '../editor/viewext.js';

export const opts = { overtype: false };
const opt = (k, d = true) => store.get('ed.' + k, d);

/* ---------- Αντικατάσταση χαρακτήρων ---------- */
function setOvertype(v) {
  opts.overtype = v; let el = $('#stOvr');
  if (!el) { $('#stProtect')?.insertAdjacentHTML('afterend', '<button class="st-item" id="stOvr" data-cmd="toggleOvertype" hidden>Αντικατάσταση</button>'); el = $('#stOvr'); }
  el.hidden = !v;
}

/* ---------- Alt+X ---------- */
function altX() {
  const { from, empty } = editor.state.selection; if (!empty) return false;
  const $p = editor.state.doc.resolve(from); const before = $p.parent.textBetween(0, $p.parentOffset, undefined, '￼');
  const m = before.match(/(?:U\+)?([0-9A-Fa-f]{2,6})$/);
  if (m && (m[0].startsWith('U+') || m[1].length >= 4 || /[a-f]/i.test(m[1]))) {
    const cp = parseInt(m[1], 16); if (cp > 0x1f && cp <= 0x10ffff) { editor.chain().focus().insertContentAt({ from: from - m[0].length, to: from }, String.fromCodePoint(cp)).run(); return true; }
  }
  const ch = [...before].pop(); if (!ch) return false;
  const code = 'U+' + ch.codePointAt(0).toString(16).toUpperCase().padStart(4, '0');
  editor.chain().focus().insertContentAt({ from: from - ch.length, to: from }, code).run(); return true;
}

/* ---------- Λίστα αναίρεσης ---------- */
const labels = [];
function labelFor(tr, prev) {
  const ui = tr.getMeta('uiEvent'); if (ui === 'paste') return 'Επικόλληση'; if (ui === 'cut') return 'Αποκοπή'; if (ui === 'drop') return 'Μετακίνηση';
  let ins = ''; let del = 0; let marks = false;
  for (const st of tr.steps) { const j = st.toJSON(); if (j.stepType === 'replace') { if (j.slice) ins += (JSON.stringify(j.slice).match(/"text":"([^"]*)"/g) || []).map((x) => x.slice(8, -1)).join(''); if (j.to > j.from) del += j.to - j.from; } else if (/Mark/.test(j.stepType)) marks = true; else if (j.stepType === 'replaceAround') return 'Αλλαγή μορφής'; }
  if (marks) return 'Μορφοποίηση';
  if (ins) return `Πληκτρολόγηση «${(prev?.startsWith('Πληκτρολόγηση «') ? prev.slice(15, -1) : '') + ins}»`;
  if (del) return 'Διαγραφή';
  return 'Ενέργεια';
}
function trackHistory(tr, before) {
  const d = undoDepth(editor.state);
  if (d > labels.length) labels.push(labelFor(tr));
  else if (d < labels.length) labels.length = d;
  else if (tr.docChanged && d && before === d && tr.getMeta('addToHistory') !== false) labels[d - 1] = labelFor(tr, labels[d - 1]);
  if (labels.length > 100) labels.splice(0, labels.length - 100);
}
function undoMenu() {
  let m = $('#undoListMenu');
  if (!m) { $('[data-cmd="undo"].qbtn').insertAdjacentHTML('afterend', '<div class="dropdown qdd"><button class="qbtn qarrow" data-cmd="undoList" title="Λίστα αναίρεσης"><i data-lucide="chevron-down" class="mini"></i></button><div class="menu list-menu undo-list" id="undoListMenu"></div></div>'); m = $('#undoListMenu'); }
  return m;
}
function showUndoList() {
  const m = undoMenu(); const d = undoDepth(editor.state);
  const list = Array.from({ length: d }, (_, i) => labels[i] || 'Ενέργεια').reverse().slice(0, 30);
  m.innerHTML = list.length ? list.map((l, i) => `<button data-undo-n="${i + 1}">${escHtml(l.length > 48 ? l.slice(0, 46) + '…»' : l)}</button>`).join('') + '<div class="menu-h" id="undoCount">Αναίρεση 1 ενέργειας</div>' : '<div class="menu-h">Δεν υπάρχει τίποτα για αναίρεση</div>';
  m.querySelectorAll('[data-undo-n]').forEach((b) => b.addEventListener('mouseenter', () => { const n = +b.dataset.undoN; m.querySelectorAll('[data-undo-n]').forEach((x) => x.classList.toggle('hl', +x.dataset.undoN <= n)); $('#undoCount').textContent = `Αναίρεση ${n} ${n === 1 ? 'ενέργειας' : 'ενεργειών'}`; }));
  toggleMenu('#undoListMenu');
}

/* ---------- Spike ---------- */
function spikeCut() {
  const { from, to, empty } = editor.state.selection; if (empty) return toast('Επίλεξε κείμενο για να το προσθέσεις στο Spike.');
  const html = (() => { const div = document.createElement('div'); const frag = editor.view.serializeForClipboard(editor.state.selection.content()).dom; div.appendChild(frag); return div.innerHTML; })();
  store.set('spike', [...store.get('spike', []), html]); editor.chain().focus().deleteRange({ from, to }).run();
  toast(`Προστέθηκε στο Spike (${store.get('spike', []).length} τμήματα). Ctrl+Shift+F3 για επικόλληση.`);
}
function spikePaste(keep = false) {
  const sp = store.get('spike', []); if (!sp.length) return toast('Το Spike είναι κενό.');
  editor.chain().focus().insertContent(sp.join('')).run(); if (!keep) store.set('spike', []);
}

/* ---------- F4 / επανάληψη ---------- */
let last = null; let typing = '';
const NO_REPEAT = /Menu$|^(undo|redo|undoList|repeat|save|saveAs|open|newDoc|print|find|replace|zoom|navPane|.*Pane|.*Dialog|macro.*|file.*)$/;
function repeatLast() {
  if (last?.cmd && commands[last.cmd]) { commands[last.cmd](); return true; }
  if (last?.text) { editor.chain().focus().insertContent(last.text).run(); return true; }
  return false;
}

/* ---------- Δεξί σύρσιμο ---------- */
function rightDrag() {
  let start = null;
  editor.view.dom.addEventListener('mousedown', (e) => { if (e.button !== 2) return; const { from, to, empty } = editor.state.selection; if (empty) return; const p = editor.view.posAtCoords({ left: e.clientX, top: e.clientY })?.pos; if (p == null || p < from || p > to) return; start = { x: e.clientX, y: e.clientY, from, to }; });
  window.addEventListener('mouseup', (e) => {
    if (e.button !== 2 || !start) return; const s = start; start = null;
    if (Math.hypot(e.clientX - s.x, e.clientY - s.y) < 8) return;
    const drop = editor.view.posAtCoords({ left: e.clientX, top: e.clientY })?.pos; if (drop == null || (drop >= s.from && drop <= s.to)) return;
    setTimeout(() => {
      $('#ctxMenu') && ($('#ctxMenu').hidden = true);
      let m = $('#rdragMenu'); if (!m) { m = document.createElement('div'); m.id = 'rdragMenu'; m.className = 'cc-menu'; document.body.appendChild(m); }
      m.innerHTML = '<button data-rd="move">Μετακίνηση εδώ</button><button data-rd="copy">Αντιγραφή εδώ</button><button data-rd="link">Δημιουργία υπερσύνδεσης εδώ</button><button data-rd="cancel">Άκυρο</button>';
      Object.assign(m.style, { left: e.clientX + 'px', top: e.clientY + 'px', display: 'flex' });
      m.onmousedown = (ev) => {
        const b = ev.target.closest('[data-rd]'); if (!b) return; ev.preventDefault(); m.style.display = 'none';
        const slice = editor.state.doc.slice(s.from, s.to); const txt = editor.state.doc.textBetween(s.from, s.to, ' ');
        if (b.dataset.rd === 'copy') editor.chain().focus().command(({ tr }) => { tr.replace(drop, drop, slice); return true; }).run();
        if (b.dataset.rd === 'move') editor.chain().focus().command(({ tr }) => { tr.replace(drop, drop, slice); const a = tr.mapping.map(s.from); const z = tr.mapping.map(s.to); tr.delete(a, z); return true; }).run();
        if (b.dataset.rd === 'link') { const id = 'r' + Math.random().toString(36).slice(2, 8); editor.chain().focus().command(({ tr }) => { tr.insert(drop, editor.schema.text(txt, [editor.schema.marks.link.create({ href: '#' + id })])); return true; }).run(); try { editor.chain().setTextSelection({ from: s.from, to: s.to }).run(); commands.bookmarkAt?.(id); } catch { /* */ } }
      };
      const close = (ev) => { if (!m.contains(ev.target)) { m.style.display = 'none'; document.removeEventListener('mousedown', close, true); } }; setTimeout(() => document.addEventListener('mousedown', close, true), 0);
    }, 0);
  });
  editor.view.dom.addEventListener('contextmenu', (e) => { if ($('#rdragMenu')?.style.display === 'flex') { e.preventDefault(); e.stopImmediatePropagation(); } }, true);
}

/* ---------- αυτόματη επιλογή ολόκληρης λέξης ---------- */
function smartWordSelect() {
  editor.view.dom.addEventListener('mouseup', (e) => {
    if (e.button !== 0 || e.shiftKey || e.altKey || !opt('wordSelect')) return;
    setTimeout(() => {
      const sel = editor.state.selection; if (!(sel instanceof TextSelection) || sel.empty) return;
      const $a = sel.$from; const $b = sel.$to; if ($a.parent !== $b.parent || !$a.parent.isTextblock) return;
      const t = $a.parent.textContent; let a = $a.parentOffset; let b = $b.parentOffset;
      if (!/\s/.test(t.slice(a, b))) return; // μόνο όταν η επιλογή περνά από λέξη σε λέξη
      const W = /[\p{L}\p{N}]/u; while (a > 0 && W.test(t[a - 1]) && W.test(t[a])) a--; while (b < t.length && W.test(t[b]) && W.test(t[b - 1])) b++;
      if (b < t.length && t[b] === ' ' && sel.head === sel.to) b++;
      const s0 = $a.start(); if (a + s0 !== sel.from || b + s0 !== sel.to) { const anchorFirst = sel.anchor <= sel.head; editor.view.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, anchorFirst ? a + s0 : b + s0, anchorFirst ? b + s0 : a + s0))); }
    }, 0);
  });
}

/* ---------- Καλώς ήρθατε ξανά ---------- */
const posKey = () => state.path || null;
function rememberPos() { const k = posKey(); if (!k) return; const all = store.get('lastPositions', {}); all[k] = { pos: editor.state.selection.head, t: Date.now() }; const keys = Object.keys(all); if (keys.length > 50) delete all[keys.sort((x, y) => all[x].t - all[y].t)[0]]; store.set('lastPositions', all); }
function welcomeBack() {
  const k = posKey(); if (!k) return; const lp = store.get('lastPositions', {})[k]; if (!lp || lp.pos < 40 || lp.pos >= editor.state.doc.content.size) return;
  let hd = ''; editor.state.doc.nodesBetween(0, lp.pos, (n) => { if (n.type.name === 'heading') hd = n.textContent; return n.isBlock && !n.isTextblock; });
  toast(`<b>Καλώς ήρθατε ξανά!</b> Συνεχίστε από εκεί που σταματήσατε${hd ? `: «${escHtml(hd.slice(0, 40))}»` : ''}.`, [{ label: 'Μετάβαση', run: () => { editor.chain().focus().setTextSelection(lp.pos).scrollIntoView().run(); } }]);
}

/* ---------- έξυπνη αποκοπή/επικόλληση ---------- */
const smartPaste = new Plugin({
  key: new PluginKey('smartCutPaste'),
  appendTransaction(trs, oldS, newS) {
    if (!opt('smartCut')) return null;
    const tr0 = trs.find((t) => t.getMeta('uiEvent') === 'paste' || t.getMeta('uiEvent') === 'cut'); if (!tr0) return null;
    const ev = tr0.getMeta('uiEvent'); const tr = newS.tr; const isW = (c) => /[\p{L}\p{N}]/u.test(c || '');
    if (ev === 'cut') {
      const p = newS.selection.from; const $p = newS.doc.resolve(p); const t = $p.parent.textContent; const o = $p.parentOffset;
      if (t[o - 1] === ' ' && (t[o] === ' ' || /[.,;:!?·]/.test(t[o] || ''))) tr.delete(p - 1, p); else if (o === 0 && t[0] === ' ') tr.delete(p, p + 1);
      return tr.docChanged ? tr : null;
    }
    const from = tr0.mapping.map(oldS.selection.from, -1); const to = newS.selection.to;
    const $a = newS.doc.resolve(from); const $b = newS.doc.resolve(to);
    if ($b.parent.isTextblock) { const t = $b.parent.textContent; const o = $b.parentOffset; if (isW(t[o - 1]) && isW(t[o]) && $a.parent === $b.parent && from !== to && !/\s/.test(t[$a.parentOffset - 1] || ' ')) { /* μέσα σε λέξη: τίποτα */ } else if (isW(t[o - 1]) && isW(t[o])) tr.insertText(' ', to); else if (t[o - 1] === ' ' && t[o] === ' ') tr.delete(to, to + 1); }
    if ($a.parent.isTextblock) { const t = $a.parent.textContent; const o = $a.parentOffset; if (o > 0 && isW(t[o - 1]) && isW(t[o]) && from !== to) tr.insertText(' ', from); else if (t[o - 1] === ' ' && t[o] === ' ') tr.delete(from, from + 1); }
    return tr.docChanged ? tr.setMeta('addToHistory', true) : null;
  },
});

/* ---------- προβλέψεις κειμένου ---------- */
const pkey = new PluginKey('predict');
let vocab = null; let vocabAt = -1;
function buildVocab() {
  if (vocabAt === editor.state.doc.content.size && vocab) return vocab;
  const freq = new Map(); for (const w of editor.state.doc.textBetween(0, editor.state.doc.content.size, ' ').split(/[^\p{L}\p{N}'’-]+/u)) if (w.length >= 5) freq.set(w, (freq.get(w) || 0) + 1);
  for (const w of store.get('predictWords', [])) freq.set(w, (freq.get(w) || 0) + 2);
  vocab = [...freq.entries()].sort((a, b) => b[1] - a[1]).map(([w]) => w); vocabAt = editor.state.doc.content.size; return vocab;
}
const predictPlugin = new Plugin({
  key: pkey,
  state: {
    init: () => null,
    apply(tr, v, _o, ns) {
      if (tr.getMeta(pkey) === 'clear') return null;
      if (!tr.docChanged || !opt('predict') || !ns.selection.empty) return tr.selectionSet ? null : v;
      const $p = ns.selection.$from; if (!$p.parent.isTextblock || $p.parentOffset !== $p.parent.content.size && /[\p{L}\p{N}]/u.test($p.parent.textContent[$p.parentOffset] || '')) return null;
      const m = $p.parent.textBetween(0, $p.parentOffset, undefined, ' ').match(/([\p{L}\p{N}'’-]{3,})$/u); if (!m) return null;
      const pre = m[1]; const low = pre.toLocaleLowerCase('el');
      const hit = buildVocab().find((w) => w.length > pre.length + 1 && w.toLocaleLowerCase('el').startsWith(low)); if (!hit) return null;
      return { pos: ns.selection.from, rest: hit.slice(pre.length) };
    },
  },
  props: {
    decorations(st) { const p = pkey.getState(st); if (!p) return null; return DecorationSet.create(st.doc, [Decoration.widget(p.pos, () => { const s = document.createElement('span'); s.className = 'predict-ghost'; s.textContent = p.rest; s.title = 'Tab για αποδοχή'; return s; }, { side: 1, key: 'pg' + p.rest })]); },
    handleKeyDown(view, e) {
      const p = pkey.getState(view.state); if (!p) return false;
      if (e.key === 'Tab' && !e.shiftKey && !e.ctrlKey) { e.preventDefault(); view.dispatch(view.state.tr.insertText(p.rest, p.pos).setMeta(pkey, 'clear')); return true; }
      if (e.key === 'Escape') { view.dispatch(view.state.tr.setMeta(pkey, 'clear')); return true; }
      return false;
    },
  },
});

/* ---------- Click and Type ---------- */
function clickAndType() {
  editor.view.dom.addEventListener('mousedown', (e) => {
    if (e.detail !== 2 || e.button !== 0 || !opt('clickType') || !editor.isEditable) return;
    const root = editor.view.dom; const lastEl = [...root.children].filter((c) => c.offsetParent && !c.classList.contains('ProseMirror-widget') && !c.matches('[data-rm-pagination], .rm-pagination-gap, .breaker')).pop(); if (!lastEl) return;
    const r = lastEl.getBoundingClientRect(); if (e.clientY < r.bottom + 6) return;
    const lh = parseFloat(getComputedStyle(lastEl).lineHeight) || 20; const n = Math.min(60, Math.max(1, Math.round((e.clientY - r.bottom) / lh)));
    const rr = root.getBoundingClientRect(); const x = e.clientX - rr.left; const w = rr.width;
    const align = Math.abs(x - w / 2) < 60 ? 'center' : x > w - 80 ? 'right' : 'left';
    const last = editor.state.doc.lastChild; const end = editor.state.doc.content.size;
    const paras = Array.from({ length: n }, (_, i) => ({ type: 'paragraph', attrs: i === n - 1 && align !== 'left' ? { textAlign: align } : {} }));
    const startAt = last?.type.name === 'paragraph' && !last.textContent ? end - last.nodeSize : end;
    editor.chain().insertContentAt(startAt === end ? end : startAt, paras).run();
    const endPos = editor.state.doc.content.size - 1;
    let indent = 0; if (align === 'left' && x > 40) indent = Math.round(x / 48) * 48;
    editor.chain().focus().setTextSelection(endPos).run();
    if (indent) editor.chain().focus().updateAttributes('paragraph', { indent: Math.round(indent / 48) }).run();
    e.preventDefault(); e.stopPropagation();
  }, true);
}

/* ---------- αντικατάσταση γραμματοσειρών ---------- */
async function replaceFonts() {
  closeMenus(); const used = new Map();
  editor.state.doc.descendants((n) => { if (n.isText) for (const m of n.marks) if (m.type.name === 'textStyle' && m.attrs.fontFamily) used.set(m.attrs.fontFamily, (used.get(m.attrs.fontFamily) || 0) + n.text.length); return true; });
  if (!used.size) return toast('Το έγγραφο χρησιμοποιεί μόνο την προεπιλεγμένη γραμματοσειρά.');
  const { FONTS } = await import('../app/context.js');
  const r = await dialog('Αντικατάσταση γραμματοσειράς', `<label>Γραμματοσειρές στο έγγραφο</label><select id="rfFrom" size="6" style="width:100%">${[...used.keys()].map((f) => `<option>${escHtml(f)}</option>`).join('')}</select><label>Αντικατάσταση με</label><input type="text" id="rfTo" list="rfList" value="${escHtml(FONTS[0])}"><datalist id="rfList">${FONTS.map((f) => `<option>${f}</option>`).join('')}</datalist>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Αντικατάσταση', value: 'ok', primary: true }], (d) => { d.querySelector('#rfFrom').selectedIndex = 0; });
  if (r !== 'ok') return; const from = $('#rfFrom').value; const to = $('#rfTo').value.trim(); if (!from || !to) return;
  const tr = editor.state.tr; let k = 0;
  editor.state.doc.descendants((n, pos) => { if (n.isText) for (const m of n.marks) if (m.type.name === 'textStyle' && m.attrs.fontFamily === from) { tr.addMark(pos, pos + n.nodeSize, m.type.create({ ...m.attrs, fontFamily: to })); k++; } return true; });
  editor.view.dispatch(tr); toast(`Η «${escHtml(from)}» αντικαταστάθηκε με «${escHtml(to)}» (${k} τμήματα).`);
}

async function editingOptions() {
  closeMenus();
  const items = [['wordSelect', 'Κατά την επιλογή, αυτόματη επιλογή ολόκληρης λέξης'], ['smartCut', 'Έξυπνη αποκοπή και επικόλληση (προσαρμογή διαστημάτων)'], ['predict', 'Εμφάνιση προβλέψεων κειμένου κατά την πληκτρολόγηση (Tab για αποδοχή)'], ['clickType', 'Ενεργοποίηση Click and Type (διπλό κλικ σε κενό σημείο)'], ['insertKey', 'Χρήση του πλήκτρου Insert για τη λειτουργία αντικατάστασης'], ['triangles', 'Εμφάνιση τριγώνων σύμπτυξης στις επικεφαλίδες'], ['welcome', '«Καλώς ήρθατε ξανά»: συνέχεια από το σημείο που σταμάτησες']];
  const r = await dialog('Επιλογές επεξεργασίας', items.map(([k, l]) => `<label class="tg"><input type="checkbox" data-eo="${k}" ${opt(k) ? 'checked' : ''}> ${l}</label><br>`).join(''), [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r !== 'ok') return;
  $$('[data-eo]').forEach((c) => store.set('ed.' + c.dataset.eo, c.checked));
  outlineCtx.triangles = opt('triangles'); editor.view.dispatch(editor.state.tr.setMeta(okey, Date.now()).setMeta(pkey, 'clear').setMeta('addToHistory', false));
}

const overtypePlugin = new Plugin({ key: new PluginKey('overtype'), props: { handleTextInput: (view, from, to, text) => {
  if (!opts.overtype || from !== to) return false;
  const $p = view.state.doc.resolve(from); const rest = $p.parent.content.size - $p.parentOffset; if (!rest) return false;
  const n = Math.min(text.length, rest); const next = $p.parent.textBetween($p.parentOffset, $p.parentOffset + n, undefined, '\ufffc'); if (next.includes('\ufffc')) return false;
  const tr = view.state.tr.insertText(text, from, from + n); tr.setSelection(TextSelection.create(tr.doc, from + text.length)); view.dispatch(tr); return true;
} } });

export function init() {
  const first = (pl, list) => [pl, ...list];
  editor.registerPlugin(overtypePlugin, first); editor.registerPlugin(smartPaste); editor.registerPlugin(predictPlugin, first);
  outlineCtx.triangles = opt('triangles');
  setOvertype(false); undoMenu();
  // ιστορικό για τη λίστα αναίρεσης + F4
  let before = 0;
  editor.on('beforeTransaction', () => { before = undoDepth(editor.state); });
  editor.on('transaction', ({ transaction: tr }) => {
    if (tr.docChanged) trackHistory(tr, before);
    if (tr.docChanged && tr.getMeta('uiEvent') == null && !tr.getMeta('history$')) { const txt = tr.steps.map((s) => s.toJSON()).filter((j) => j.stepType === 'replace' && j.slice && !(j.to > j.from)).map((j) => (JSON.stringify(j.slice).match(/"text":"([^"]*)"/) || [])[1] || '').join(''); if (txt && txt.length < 4 && editor.isFocused) { typing = (last?.text != null ? typing : '') + txt; last = { text: typing }; } }
  });
  document.addEventListener('click', (e) => { const b = e.target.closest('[data-cmd]'); if (!b || b.closest('#dlg') || NO_REPEAT.test(b.dataset.cmd)) return; last = { cmd: b.dataset.cmd }; typing = ''; }, true);
  // πλήκτρα
  document.addEventListener('keydown', (e) => {
    if (document.querySelector('#dlg[open]')) return;
    const inEd = editor.isFocused || e.target === document.body;
    if (e.key === 'Insert' && !e.ctrlKey && !e.shiftKey && opt('insertKey')) { e.preventDefault(); setOvertype(!opts.overtype); return; }
    if (!inEd) return;
    if (e.ctrlKey && e.shiftKey && e.code === 'Space') { e.preventDefault(); editor.chain().focus().insertContent(' ').run(); return; }
    if (e.ctrlKey && e.shiftKey && (e.key === '_' || e.code === 'Minus')) { e.preventDefault(); editor.chain().focus().insertContent('‑').run(); return; }
    if (e.ctrlKey && !e.shiftKey && !e.altKey && (e.key === '-' || e.code === 'Minus') && e.code !== 'NumpadSubtract') { e.preventDefault(); editor.chain().focus().insertContent('­').run(); return; }
    if (e.altKey && !e.ctrlKey && (e.key === 'x' || e.key === 'X' || e.code === 'KeyX')) { if (altX()) e.preventDefault(); return; }
    if (e.key === 'F3' && e.ctrlKey && !e.shiftKey) { e.preventDefault(); spikeCut(); return; }
    if (e.key === 'F3' && e.ctrlKey && e.shiftKey) { e.preventDefault(); spikePaste(); return; }
    if (e.key === 'F4' && !e.ctrlKey && !e.altKey && !e.shiftKey) { e.preventDefault(); repeatLast(); return; }
    if (e.ctrlKey && !e.shiftKey && (e.key === 'y' || e.key === 'Y') && !redoDepth(editor.state)) { if (repeatLast()) { e.preventDefault(); e.stopImmediatePropagation(); } }
  }, true);
  // λίστα αναίρεσης
  $('#undoListMenu').addEventListener('click', (e) => { const b = e.target.closest('[data-undo-n]'); if (!b) return; closeMenus(); for (let i = 0; i < +b.dataset.undoN; i++) undo(editor.state, editor.view.dispatch); editor.commands.focus(); });
  // τρίγωνα επικεφαλίδων
  editor.view.dom.addEventListener('mousedown', (e) => {
    const t = e.target.closest('.hd-tri'); if (!t) return; e.preventDefault(); e.stopPropagation();
    // η τρέχουσα θέση της επικεφαλίδας υπολογίζεται από το DOM (το τρίγωνο δεν κρατά παλιά θέση)
    let pos; try { pos = editor.view.state.doc.resolve(editor.view.posAtDOM(t, 0)).before(1); } catch { return; }
    if (outlineCtx.collapsed.has(pos)) outlineCtx.collapsed.delete(pos); else outlineCtx.collapsed.add(pos);
    editor.view.dispatch(editor.state.tr.setMeta(okey, Date.now()).setMeta('addToHistory', false));
  }, true);
  rightDrag(); smartWordSelect(); clickAndType();
  $('#findMenu')?.insertAdjacentHTML('beforeend', '<div class="menu-sep"></div><button data-cmd="replaceFonts">Αντικατάσταση γραμματοσειράς…</button><button data-cmd="spikePaste">Επικόλληση Spike (Ctrl+Shift+F3)</button><button data-cmd="expandAllHeadings">Ανάπτυξη όλων των επικεφαλίδων</button><button data-cmd="collapseAllHeadings">Σύμπτυξη όλων των επικεφαλίδων</button><button data-cmd="editingOptions">Επιλογές επεξεργασίας…</button>');
  // καλώς ήρθατε ξανά
  window.addEventListener('doc-opened', () => { if (opt('welcome')) setTimeout(welcomeBack, 400); });
  window.addEventListener('beforeunload', rememberPos);
  editor.on('selectionUpdate', (() => { let t = null; return () => { clearTimeout(t); t = setTimeout(rememberPos, 1500); }; })());
  Object.assign(commands, {
    toggleOvertype: () => setOvertype(!opts.overtype), altX, spikeCut, spikePaste: () => spikePaste(), repeat: repeatLast, undoList: showUndoList,
    replaceFonts, editingOptions, expandAllHeadings: () => { outlineCtx.collapsed.clear(); editor.view.dispatch(editor.state.tr.setMeta(okey, Date.now()).setMeta('addToHistory', false)); },
    collapseAllHeadings: () => { editor.state.doc.forEach((n, pos) => { if (n.type.name === 'heading') outlineCtx.collapsed.add(pos); }); editor.view.dispatch(editor.state.tr.setMeta(okey, Date.now()).setMeta('addToHistory', false)); },
  });
}
