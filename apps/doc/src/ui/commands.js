import { pageOfPos as pageOfPosRef } from '../editor/references.js';
// Βασικές εντολές της κορδέλας και κεντρικός χειριστής κλικ.
import { $, $$, SIZES, ch, commands, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, gotoPos, selectTab, toast, toggleMenu, wordAtCursor } from '../app/ui.js';
import { checkForUpdates, setUpdateSettings } from '../core/updates.js';
import { addComment } from '../editor/comments.js';
import { changeCase } from '../editor/formatting.js';
import { layoutPageBreaks, setColumns } from '../editor/layout.js';
import { search } from '../editor/search.js';
import { listChanges, resolveChanges, trackRowChange, markNewRows } from '../editor/track-changes.js';
import { closeBackstage, newDoc, openBackstage, openDoc, refreshUser, save, updateUI } from './file.js';
import { closeFind, openFind, runFind } from './find.js';
import { colors, currentSize, pageCount, refreshToolbar, tg, useColor } from './home.js';
import { applyTheme, editHeaderFooter, pageDims, setZoom } from './page.js';
import { renderComments, renderNav } from './panes.js';
import * as P from '../core/platform.js';

/* ================= Commands ================= */
const inList = () => editor.isActive('listItem') || editor.isActive('taskItem');
export async function insertLink() {
  const prev = editor.getAttributes('link').href || '';
  const targets = [];
  editor.state.doc.descendants((n) => { if (n.type.name === 'bookmark') targets.push('#bm-' + n.attrs.name); });
  const r = await dialog('Σύνδεσμος', `<label>Διεύθυνση (URL ή σελιδοδείκτης)</label><input type="url" id="linkUrl" list="linkTargets" value="${escHtml(prev)}" placeholder="https://…"><datalist id="linkTargets">${targets.map((t) => `<option value="${escHtml(t)}">`).join('')}</datalist>
    <p class="muted small">Για μετάβαση σε σύνδεσμο μέσα στο έγγραφο: Ctrl + κλικ.</p>`, [
    ...(prev ? [{ label: 'Αφαίρεση', value: 'remove', danger: true }] : []), { label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true },
  ]);
  const url = ($('#linkUrl')?.value || '').trim();
  if (r === 'remove') return ch().extendMarkRange('link').unsetLink().run();
  if (r !== 'ok' || !url) return;
  const href = /^(https?:|mailto:|tel:|#)/i.test(url) ? url : 'https://' + url;
  if (editor.state.selection.empty && !editor.isActive('link')) ch().insertContent({ type: 'text', text: url, marks: [{ type: 'link', attrs: { href } }] }).run();
  else ch().extendMarkRange('link').setLink({ href }).run();
}
export async function newComment() {
  if (editor.state.selection.empty) {
    // επιλέγει τη λέξη στο σημείο του κέρσορα
    const w = wordAtCursor();
    if (!w) return toast('Επίλεξε πρώτα το κείμενο που θέλεις να σχολιάσεις.');
    editor.commands.setTextSelection(w);
  }
  const r = await dialog('Νέο σχόλιο', '<textarea id="cText" placeholder="Γράψε το σχόλιό σου…"></textarea>', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Δημοσίευση', value: 'ok', primary: true }]);
  const text = ($('#cText')?.value || '').trim();
  if (r !== 'ok' || !text) return;
  const id = addComment(editor, text, store.get('user', 'Χρήστης'));
  state.activeComment = id; state.commentsClosedByUser = false;
  $('#commentsPane').hidden = false; renderComments();
}
async function insertFootnote() {
  const r = await dialog('Υποσημείωση', '<textarea id="fnText" placeholder="Κείμενο υποσημείωσης…"></textarea>', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Εισαγωγή', value: 'ok', primary: true }]);
  const text = ($('#fnText')?.value || '').trim();
  if (r === 'ok' && text) ch().insertContent({ type: 'footnote', attrs: { text } }).run();
}
function showWordCount() {
  const cc = editor.storage.characterCount;
  const text = editor.getText();
  let paras = 0; editor.state.doc.descendants((n) => { if (n.isTextblock && n.textContent.trim()) paras++; });
  dialog('Μέτρηση λέξεων', `<div class="stats">
    <span>Σελίδες</span><b>${pageCount()}</b>
    <span>Λέξεις</span><b>${cc.words().toLocaleString('el-GR')}</b>
    <span>Χαρακτήρες (χωρίς κενά)</span><b>${text.replace(/\s/g, '').length.toLocaleString('el-GR')}</b>
    <span>Χαρακτήρες (με κενά)</span><b>${cc.characters().toLocaleString('el-GR')}</b>
    <span>Παράγραφοι</span><b>${paras.toLocaleString('el-GR')}</b></div>`, [{ label: 'Κλείσιμο', value: 'ok', primary: true }]);
}
async function pasteFromClipboard() {
  try {
    if (navigator.clipboard.read) {
      const items = await navigator.clipboard.read();
      for (const it of items) {
        if (it.types.includes('text/html')) { ch().insertContent(await (await it.getType('text/html')).text()).run(); return; }
        const img = it.types.find((t) => t.startsWith('image/'));
        if (img) {
          const blob = await it.getType(img);
          const url = await new Promise((r) => { const fr = new FileReader(); fr.onload = () => r(fr.result); fr.readAsDataURL(blob); });
          ch().setImage({ src: url }).run(); return;
        }
      }
    }
    ch().insertContent(await navigator.clipboard.readText()).run();
  } catch { toast('Χρησιμοποίησε Ctrl+V για επικόλληση.'); }
}
export function setFontSize(pt) { if (pt && pt >= 1 && pt <= 400) ch().setFontSize(pt + 'pt').run(); }
// Πινέλο μορφοποίησης
const PARA_KEYS = ['textAlign', 'lineHeight', 'indent', 'indentRight', 'firstLine', 'spaceBefore', 'spaceAfter', 'shading', 'lineRule', 'contextual', 'pBorder', 'dir'];
export function copyFormat() {
  const marks = editor.state.selection.$from.marks().filter((m) => !['link', 'comment', 'insertion', 'deletion'].includes(m.type.name));
  const para = editor.state.selection.$from.parent;
  return { marks: marks.map((m) => ({ type: m.type.name, attrs: m.attrs })), para: Object.fromEntries(PARA_KEYS.filter((k) => k in para.attrs).map((k) => [k, para.attrs[k]])), paraType: para.type.name };
}
export function pasteFormat(p, wholePara = false) {
  let c = editor.chain().focus();
  if (!editor.state.selection.empty || !wholePara) { c = c.unsetAllMarks(); for (const m of p.marks) c = c.setMark(m.type, m.attrs); }
  for (const t of ['paragraph', 'heading']) c = c.updateAttributes(t, p.para);
  c.run();
}
export function togglePainter(sticky = false) {
  if (state.painter) { state.painter = null; document.body.classList.remove('painter-on'); refreshToolbar(); return; }
  state.painter = { ...copyFormat(), sticky };
  document.body.classList.add('painter-on');
  refreshToolbar();
  toast('Επίλεξε το κείμενο όπου θέλεις να εφαρμοστεί η μορφοποίηση.');
}
function moveToChange(dir) {
  const list = listChanges(editor.state.doc);
  if (!list.length) return toast('Δεν υπάρχουν αλλαγές.');
  const pos = editor.state.selection.from;
  const target = dir > 0 ? (list.find((c) => c.from > pos) || list[0]) : ([...list].reverse().find((c) => c.to < pos) || list[list.length - 1]);
  editor.chain().focus().setTextSelection({ from: target.from, to: target.to }).run();
  gotoPos(target.from); editor.commands.setTextSelection({ from: target.from, to: target.to });
}
function resolveAtCursor(accept) {
  const { from, to, empty } = editor.state.selection;
  let range = { from, to };
  if (empty) {
    const c = listChanges(editor.state.doc).find((x) => x.from <= from && x.to >= from);
    if (!c) return moveToChange(1);
    range = c;
  }
  resolveChanges(editor, accept, range);
  moveToChange(1);
}
async function winCall(fn) { const { getCurrentWindow } = await import('@tauri-apps/api/window'); getCurrentWindow()[fn](); }
const ff = $('#fontFamily');
const fsz = $('#fontSize');

/** Συνδέει τα στοιχεία της διεπαφής (καλείται μία φορά στην εκκίνηση). */
export function init() {
  editor.view.dom.addEventListener('mouseup', () => {
    if (!state.painter) return;
    setTimeout(() => {
      if (editor.state.selection.empty) return;
      const p = state.painter;
      pasteFormat(p);
      if (!p.sticky) { state.painter = null; document.body.classList.remove('painter-on'); refreshToolbar(); }
    }, 0);
  });
  Object.assign(commands, {
    save: () => save(), saveAs: () => save(true), new: () => newDoc(), open: openDoc,
    undo: () => ch().undo().run(), redo: () => ch().redo().run(),
    cut: () => { editor.commands.focus(); document.execCommand('cut'); },
    copy: () => { editor.commands.focus(); document.execCommand('copy'); },
    paste: pasteFromClipboard, painter: () => togglePainter(false),
    bold: () => ch().toggleBold().run(), italic: () => ch().toggleItalic().run(),
    underline: () => ch().toggleUnderline().run(), strike: () => ch().toggleStrike().run(),
    subscript: () => ch().unsetSuperscript().toggleSubscript().run(), superscript: () => ch().unsetSubscript().toggleSuperscript().run(),
    applyColor: () => useColor('color', colors.color), applyHighlight: () => useColor('hl', colors.hl),
    colorMenu: () => toggleMenu('#colorMenu'), hlMenu: () => toggleMenu('#hlMenu'),
    caseMenu: () => toggleMenu('#caseMenu'), spacingMenu: () => toggleMenu('#spacingMenu'), columnsMenu: () => toggleMenu('#columnsMenu'),
    clearFormat: () => ch().unsetAllMarks().clearNodes().run(),
    growFont: () => { const c = currentSize(); setFontSize(SIZES.find((s) => s > c) || c + 10); },
    shrinkFont: () => { const c = currentSize(); setFontSize([...SIZES].reverse().find((s) => s < c) || Math.max(1, c - 1)); },
    bulletList: () => ch().toggleBulletList().run(), orderedList: () => ch().toggleOrderedList().run(), taskList: () => ch().toggleTaskList().run(),
    indent: () => (inList() ? ch().sinkListItem(editor.isActive('taskItem') ? 'taskItem' : 'listItem').run() : ch().changeIndent(1).run()),
    outdent: () => (inList() ? ch().liftListItem(editor.isActive('taskItem') ? 'taskItem' : 'listItem').run() : ch().changeIndent(-1).run()),
    alignLeft: () => ch().setTextAlign('left').run(), alignCenter: () => ch().setTextAlign('center').run(),
    alignRight: () => ch().setTextAlign('right').run(), alignJustify: () => ch().setTextAlign('justify').run(),
    blockquote: () => ch().toggleBlockquote().run(),
    showMarks: () => { document.body.classList.toggle('show-marks'); $('[data-cmd="showMarks"]').classList.toggle('on'); },
    pageBreak: () => { ch().setPageBreak().run(); layoutPageBreaks(editor); },
    hr: () => ch().setHorizontalRule().run(),
    image: async () => { const src = await P.pickImage(); if (src) ch().setImage({ src }).run(); },
    link: insertLink, addComment: newComment, footnote: insertFootnote,
    toc: () => ch().insertContent({ type: 'toc' }).run(),
    header: () => editHeaderFooter('header', { pageNumber: curPage() }), footer: () => editHeaderFooter('footer', { pageNumber: curPage() }), pageNumbers: () => editHeaderFooter('footer', { pageNumber: curPage() }),
    date: () => ch().insertContent(new Date().toLocaleDateString('el-GR', { day: 'numeric', month: 'long', year: 'numeric' })).run(),
    tableMenu: () => toggleMenu('#tablePicker'), symbolMenu: () => toggleMenu('#symbolMenu'),
    addRowBefore: () => rowsTracked(() => ch().addRowBefore().run()), addRowAfter: () => rowsTracked(() => ch().addRowAfter().run()),
    addColumnBefore: () => ch().addColumnBefore().run(), addColumnAfter: () => ch().addColumnAfter().run(),
    deleteSelection: () => ch().deleteSelection().run(),
    deleteRow: () => (editor.storage.trackChanges.enabled ? trackRowChange(editor, 'del') : ch().deleteRow().run()), deleteColumn: () => ch().deleteColumn().run(), toggleHeaderRow: () => ch().toggleHeaderRow().run(),
    mergeCells: () => ch().mergeCells().run(), splitCell: () => ch().splitCell().run(), deleteTable: () => ch().deleteTable().run(),
    find: () => openFind(false), replace: () => openFind(true), closeFind,
    findNext: () => { search.next(editor, 1); runFind(); }, findPrev: () => { search.next(editor, -1); runFind(); },
    replaceOne: () => { search.replaceCurrent(editor, $('#replaceInput').value); runFind(); },
    replaceAll: () => { const n = search.replaceAll(editor, $('#replaceInput').value); runFind(); toast(n ? `Έγιναν ${n} αντικαταστάσεις.` : 'Δεν βρέθηκε τίποτα.'); },
    spell: () => {
      const v = !store.get('spell', true); store.set('spell', v);
      editor.view.dom.setAttribute('spellcheck', String(v));
      toast(v ? 'Ο ορθογραφικός έλεγχος ενεργοποιήθηκε.' : 'Ο ορθογραφικός έλεγχος απενεργοποιήθηκε.');
    },
    wordCount: showWordCount,
    toggleComments: () => { const p = $('#commentsPane'); p.hidden = !p.hidden; state.commentsClosedByUser = p.hidden; if (!p.hidden) renderComments(); },
    trackToggle: () => {
      const s = editor.storage.trackChanges; s.enabled = !s.enabled; s.author = store.get('user', 'Χρήστης');
      $('#stTrack').hidden = !s.enabled; refreshToolbar();
      toast(s.enabled ? 'Η παρακολούθηση αλλαγών ενεργοποιήθηκε. Οι προσθήκες και οι διαγραφές σου θα σημειώνονται.' : 'Η παρακολούθηση αλλαγών απενεργοποιήθηκε.');
    },
    acceptChange: () => resolveAtCursor(true), rejectChange: () => resolveAtCursor(false),
    acceptAll: () => { const n = resolveChanges(editor, true); toast(n ? 'Έγινε αποδοχή όλων των αλλαγών.' : 'Δεν υπάρχουν αλλαγές.'); },
    rejectAll: () => { const n = resolveChanges(editor, false); toast(n ? 'Έγινε απόρριψη όλων των αλλαγών.' : 'Δεν υπάρχουν αλλαγές.'); },
    nextChange: () => moveToChange(1), prevChange: () => moveToChange(-1),
    navPane: () => { const p = $('#navPane'); p.hidden = !p.hidden; if (!p.hidden) renderNav(); },
    zoomIn: () => setZoom(state.zoom + 10), zoomOut: () => setZoom(state.zoom - 10), zoom100: () => setZoom(100),
    zoomWidth: () => setZoom(Math.floor((($('#canvas').clientWidth - 60) / pageDims().w) * 10) * 10),
    focus: () => { document.body.classList.toggle('focus-mode'); if (document.body.classList.contains('focus-mode')) toast('Λειτουργία εστίασης. Πάτησε Esc για έξοδο.'); },
    theme: () => { store.set('appTheme', document.documentElement.classList.contains('dark') ? 'light' : 'black'); state.pageMode = 'auto'; applyTheme(); },
    switchModes: () => { state.pageMode = document.documentElement.classList.contains('page-dark') ? 'light' : 'dark'; applyTheme(); },
    closeBackstage,
    checkUpdates: () => checkForUpdates(updateUI, true).then(() => openBackstage('settings')),
    winMin: () => winCall('minimize'), winMax: () => winCall('toggleMaximize'), winClose: () => winCall('close'),
  });
  document.addEventListener('click', (e) => {
    const b = e.target.closest('[data-cmd]');
    if (b && commands[b.dataset.cmd]) { e.preventDefault(); commands[b.dataset.cmd](); return; }
    const bs = e.target.closest('[data-bs]'); if (bs) { openBackstage(bs.dataset.bs); return; }
    const tpl = e.target.closest('[data-tpl]'); if (tpl) { newDoc(tpl.dataset.tpl); return; }
    const s = e.target.closest('[data-sym]'); if (s) { ch().insertContent(s.dataset.sym).run(); return; }
    const cs = e.target.closest('[data-case]'); if (cs) { changeCase(editor, cs.dataset.case); closeMenus(); return; }
    const lh = e.target.closest('[data-lh]'); if (lh) { ch().setLineHeight(lh.dataset.lh).run(); closeMenus(); return; }
    const sp = e.target.closest('[data-sp]'); if (sp) { const [k, v] = sp.dataset.sp.split(':'); ch().setParagraphSpacing({ [k === 'before' ? 'spaceBefore' : 'spaceAfter']: +v }).run(); closeMenus(); return; }
    const col = e.target.closest('[data-columns]:not(.columns-block)'); if (col && col.closest('#columnsMenu')) { setColumns(editor, +col.dataset.columns); closeMenus(); return; }
    const cell = e.target.closest('#tablePicker span');
    if (cell) { ch().insertTable({ rows: +cell.dataset.r, cols: +cell.dataset.c, withHeaderRow: false }).run(); $('#tablePicker').classList.remove('open'); return; }
    const cm = e.target.closest('.ProseMirror .comment-mark');
    if (cm) { state.activeComment = cm.dataset.commentId; $('#commentsPane').hidden = false; renderComments(); }
    if (!e.target.closest('.dropdown')) closeMenus();
  });
  // να μη χάνεται η επιλογή όταν πατάς κουμπιά της κορδέλας
  $$('.ribbon .btn, .quick .qbtn, .style-card, .menu button').forEach((b) => b.addEventListener('mousedown', (e) => e.preventDefault()));
  tg.addEventListener('mouseover', (e) => {
    const c = e.target.closest('span'); if (!c) return;
    const R = +c.dataset.r; const C = +c.dataset.c;
    tg.querySelectorAll('span').forEach((s) => s.classList.toggle('hl', +s.dataset.r <= R && +s.dataset.c <= C));
    $('#tablePicker .tp-label').textContent = `Πίνακας ${C} × ${R}`;
  });
  $$('.tab').forEach((t) => t.addEventListener('click', () => (t.dataset.tab === 'file' ? openBackstage('home') : selectTab(t.dataset.tab))));
  ff.addEventListener('change', () => { const v = ff.value.trim(); if (v) ch().setFontFamily(v).run(); });
  ff.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); ff.dispatchEvent(new Event('change')); } });
  fsz.addEventListener('change', () => setFontSize(parseFloat(fsz.value.replace(',', '.'))));
  fsz.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); fsz.dispatchEvent(new Event('change')); } });
  $('#zoomRange').addEventListener('input', (e) => setZoom(+e.target.value));
  $('#canvas').addEventListener('wheel', (e) => { if (e.ctrlKey) { e.preventDefault(); setZoom(state.zoom + (e.deltaY < 0 ? 10 : -10)); } }, { passive: false });
  $('#updFreq').addEventListener('change', (e) => setUpdateSettings({ freq: e.target.value }));
  $('#updAuto').addEventListener('change', (e) => setUpdateSettings({ auto: e.target.checked }));
  $('#autoSave').addEventListener('change', (e) => { store.set('autoSave', e.target.checked); $('#autoSaveTop').checked = e.target.checked; });
  $('#spellSetting').addEventListener('change', (e) => { store.set('spell', e.target.checked); editor.view.dom.setAttribute('spellcheck', String(e.target.checked)); });
  $('#userName').addEventListener('change', (e) => { const v = e.target.value.trim() || 'Χρήστης'; store.set('user', v); editor.storage.trackChanges.author = v; refreshUser(); });
}
function curPage() { try { return pageOfPosRef(editor, editor.state.selection.from); } catch { return 1; } }
function rowsTracked(fn) { if (!editor.storage.trackChanges.enabled) return fn(); const before = new Set(); editor.state.doc.descendants((n) => { if (n.type.name === 'tableRow') before.add(n); return n.type.name !== 'paragraph'; }); const r = fn(); markNewRows(editor, before); return r; }
