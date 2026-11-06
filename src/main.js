import { Editor } from '@tiptap/core';
import StarterKit from '@tiptap/starter-kit';
import { TextStyleKit } from '@tiptap/extension-text-style';
import TextAlign from '@tiptap/extension-text-align';
import Highlight from '@tiptap/extension-highlight';
import Image from '@tiptap/extension-image';
import { TableKit } from '@tiptap/extension-table';
import { TaskList, TaskItem } from '@tiptap/extension-list';
import Subscript from '@tiptap/extension-subscript';
import Superscript from '@tiptap/extension-superscript';
import { CharacterCount, Placeholder } from '@tiptap/extensions';
import { PaginationPlus } from 'tiptap-pagination-plus';
import { createIcons, AlignCenter, AlignJustify, AlignLeft, AlignRight, ArrowLeft, ArrowUpDown, Baseline, BetweenHorizontalEnd, BetweenHorizontalStart, BetweenVerticalEnd, BetweenVerticalStart, Bold, Calendar, CheckCheck, ChevronDown, ChevronUp, ClipboardPaste, Columns2, Columns3, Copy, FileDown, FilePenLine, FilePlus, FolderOpen, Hash, Highlighter, House, Image as ImageIco, IndentDecrease, IndentIncrease, Info, Italic, Link, List, ListChecks, ListOrdered, ListTree, Maximize2, MessageSquarePlus, MessagesSquare, Minus, Moon, MoveHorizontal, Omega, Paintbrush, PanelBottom, PanelLeft, PanelTop, Pilcrow, Printer, Quote, Redo2, RefreshCw, RemoveFormatting, Replace, Rows3, Ruler, Save, Scissors, Search, SeparatorHorizontal, Settings, SpellCheck, Strikethrough, Subscript as SubIco, Superscript as SupIco, Table, TableCellsMerge, TableCellsSplit, Trash2, Underline, Undo2, X, XCircle, ZoomIn, ZoomOut, Sun, FileText, Check, Pipette } from 'lucide';

import './style.css';
import { Search as SearchExt, search } from './extensions.js';
import {
  Insertion, Deletion, TrackChanges, resolveChanges, listChanges, Comment, listComments, addComment, updateComment,
  Footnote, Columns, setColumns, TableOfContents, PageBreak, layoutPageBreaks, ParagraphFormat, changeCase,
} from './features.js';
import * as P from './platform.js';
import { getUpdateSettings, setUpdateSettings, checkForUpdates, scheduleUpdates, hasPendingUpdate, installPending } from './updates.js';

const ICONS = { AlignCenter, AlignJustify, AlignLeft, AlignRight, ArrowLeft, ArrowUpDown, Baseline, BetweenHorizontalEnd, BetweenHorizontalStart, BetweenVerticalEnd, BetweenVerticalStart, Bold, Calendar, CheckCheck, ChevronDown, ChevronUp, ClipboardPaste, Columns2, Columns3, Copy, FileDown, FilePenLine, FilePlus, FolderOpen, Hash, Highlighter, House, Image: ImageIco, IndentDecrease, IndentIncrease, Info, Italic, Link, List, ListChecks, ListOrdered, ListTree, Maximize2, MessageSquarePlus, MessagesSquare, Minus, Moon, MoveHorizontal, Omega, Paintbrush, PanelBottom, PanelLeft, PanelTop, Pilcrow, Printer, Quote, Redo2, RefreshCw, RemoveFormatting, Replace, Rows3, Ruler, Save, Scissors, Search, SeparatorHorizontal, Settings, SpellCheck, Strikethrough, Subscript: SubIco, Superscript: SupIco, Table, TableCellsMerge, TableCellsSplit, Trash2, Underline, Undo2, X, XCircle, ZoomIn, ZoomOut, Sun, FileText, Check, Pipette };
const icons = () => createIcons({ icons: ICONS });

const $ = (s) => document.querySelector(s);
const $$ = (s) => Array.from(document.querySelectorAll(s));
const escHtml = (s) => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const store = {
  get(k, d) { try { const v = localStorage.getItem('grafida.' + k); return v == null ? d : JSON.parse(v); } catch { return d; } },
  set(k, v) { try { localStorage.setItem('grafida.' + k, JSON.stringify(v)); } catch {} },
};

/* ================= State ================= */
const defaultPage = () => ({ size: 'A4', orientation: 'portrait', margins: 'normal', header: { left: '', right: '' }, footer: { left: '', right: '' } });
const state = { path: null, name: 'Χωρίς τίτλο', dirty: false, zoom: 100, page: defaultPage(), painter: null, activeComment: null };
// px στα 96dpi και twips
const PAGE_SIZES = { A4: [794, 1123, 11906, 16838], Letter: [816, 1056, 12240, 15840], Legal: [816, 1344, 12240, 20160], A5: [559, 794, 8391, 11906], A3: [1123, 1587, 16838, 23811] };
const MARGINS = { normal: 96, narrow: 48, moderate: 72, wide: 192 };
const FONTS = ['Calibri', 'Arial', 'Times New Roman', 'Cambria', 'Georgia', 'Segoe UI', 'Verdana', 'Tahoma', 'Trebuchet MS', 'Garamond', 'Book Antiqua', 'Palatino Linotype', 'Century Gothic', 'Courier New', 'Consolas', 'Comic Sans MS', 'Impact', 'Candara', 'Constantia', 'Corbel', 'Aptos'];
const SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
const SYMBOLS = '€£¥©®™°±×÷≠≈≤≥∞√∑∏∫πΩαβγδλμσφ→←↑↓↔⇒⇔•·…–—«»“”‘’§¶†‡‰½¼¾¹²³✓✗★☆♥♦♣♠☎✉☺';
const PALETTE = ['#000000', '#434343', '#666666', '#999999', '#b7b7b7', '#d9d9d9', '#efefef', '#ffffff',
  '#dc2626', '#ea580c', '#d97706', '#16a34a', '#0891b2', '#2563eb', '#7c3aed', '#db2777',
  '#fecaca', '#fed7aa', '#fde68a', '#bbf7d0', '#a5f3fc', '#bfdbfe', '#ddd6fe', '#fbcfe8',
  '#7f1d1d', '#7c2d12', '#78350f', '#14532d', '#164e63', '#1e3a8a', '#4c1d95', '#831843'];
const HL_PALETTE = ['#fde047', '#86efac', '#67e8f9', '#f9a8d4', '#c4b5fd', '#fdba74', '#93c5fd', '#d9d9d9'];

/* ================= Editor ================= */
const editor = new Editor({
  element: $('#editor'),
  extensions: [
    StarterKit.configure({ link: { openOnClick: false, autolink: true, HTMLAttributes: { rel: 'noopener', target: null } } }),
    TextStyleKit.configure({ lineHeight: false }),
    TextAlign.configure({ types: ['heading', 'paragraph'] }),
    Highlight.configure({ multicolor: true }),
    Image.configure({ allowBase64: true, inline: false }),
    TableKit.configure({ table: { resizable: true } }),
    TaskList, TaskItem.configure({ nested: true }),
    Subscript, Superscript,
    CharacterCount,
    Placeholder.configure({ placeholder: 'Ξεκίνα να γράφεις…' }),
    PaginationPlus.configure({
      pageWidth: 794, pageHeight: 1123, pageGap: 28, pageGapBorderSize: 0, pageGapBorderColor: 'transparent',
      pageBreakBackground: 'var(--bg)', marginTop: 48, marginBottom: 48, marginLeft: 96, marginRight: 96,
      contentMarginTop: 30, contentMarginBottom: 30, headerLeft: '', headerRight: '', footerLeft: '', footerRight: '',
      onHeaderClick: () => editHeaderFooter('header'), onFooterClick: () => editHeaderFooter('footer'),
    }),
    PageBreak, ParagraphFormat, SearchExt,
    Insertion, Deletion, TrackChanges, Comment, Footnote, Columns, TableOfContents,
  ],
  content: '<p></p>',
  autofocus: true,
  editorProps: { attributes: { spellcheck: String(store.get('spell', true)), lang: 'el' } },
  onUpdate: () => { setDirty(true); refreshStatus(); refreshSides(); layoutPageBreaks(editor); },
  onSelectionUpdate: () => { refreshToolbar(); highlightActiveComment(); },
  onTransaction: ({ transaction }) => { refreshToolbar(); if (transaction.getMeta('pageBreakLayout')) refreshStatus(); },
});
editor.storage.trackChanges.author = store.get('user', 'Χρήστης');

/* ================= Toast / dialog ================= */
function toast(msg, actions = null, isErr = false) {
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

function dialog(title, bodyHtml, buttons, onOpen) {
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

function setDirty(v) {
  state.dirty = v; window.__dirty = v;
  $('#saveState').textContent = v ? '• Μη αποθηκευμένο' : (state.path ? '✓ Αποθηκεύτηκε' : '');
  P.setWindowTitle(`${v ? '• ' : ''}${state.name} — Γραφίδα`);
}
function setDocName(name, path) {
  state.name = name; state.path = path || null;
  $('#docName').textContent = name;
  setDirty(state.dirty);
}

/* ================= Toolbar setup ================= */
const fl = $('#fontList'); FONTS.forEach((f) => fl.insertAdjacentHTML('beforeend', `<option value="${f}">`));
const sl = $('#sizeList'); SIZES.forEach((s) => sl.insertAdjacentHTML('beforeend', `<option value="${s}">`));
const sym = $('#symbolMenu'); [...SYMBOLS].forEach((c) => sym.insertAdjacentHTML('beforeend', `<button data-sym="${c}">${c}</button>`));
const tg = $('#tablePicker .grid'); for (let r = 1; r <= 8; r++) for (let c = 1; c <= 10; c++) tg.insertAdjacentHTML('beforeend', `<span data-r="${r}" data-c="${c}"></span>`);
function buildPalette(el, colors, kind) {
  el.innerHTML = (kind === 'hl' ? '<button class="pal-none" data-pal-none>Χωρίς χρώμα</button>' : '<button class="pal-none" data-pal-none>Αυτόματο</button>')
    + colors.map((c) => `<button style="background:${c}" data-pal="${c}" title="${c}"></button>`).join('')
    + `<label class="pal-more"><i data-lucide="pipette"></i> Περισσότερα χρώματα… <input type="color" hidden></label>`;
}
buildPalette($('#colorMenu'), PALETTE, 'color');
buildPalette($('#hlMenu'), HL_PALETTE, 'hl');
const colors = { color: '#dc2626', hl: '#fde047' };
function useColor(kind, c) {
  if (c) colors[kind] = c;
  $(kind === 'hl' ? '#hlSwatch' : '#colorSwatch').style.background = c || 'transparent';
  if (kind === 'hl') (c ? ch().setHighlight({ color: c }) : ch().unsetHighlight()).run();
  else (c ? ch().setColor(c) : ch().unsetColor()).run();
  $$('.menu.open').forEach((x) => x.classList.remove('open'));
}
$$('.palette').forEach((p) => {
  p.addEventListener('click', (e) => {
    const b = e.target.closest('[data-pal]'); if (b) return useColor(p.dataset.target, b.dataset.pal);
    if (e.target.closest('[data-pal-none]')) return useColor(p.dataset.target, null);
  });
  p.querySelector('input[type=color]').addEventListener('change', (e) => useColor(p.dataset.target, e.target.value));
});

const currentSize = () => {
  const fs = editor.getAttributes('textStyle').fontSize;
  return fs ? parseFloat(fs) * (/px/.test(fs) ? 0.75 : 1) : 11;
};
const inTable = () => editor.isActive('table');

function refreshToolbar() {
  const on = (cmd, v) => $$(`.btn[data-cmd="${cmd}"]`).forEach((b) => b.classList.toggle('on', !!v));
  ['bold', 'italic', 'underline', 'strike', 'subscript', 'superscript', 'bulletList', 'orderedList', 'taskList', 'blockquote'].forEach((m) => on(m, editor.isActive(m)));
  const al = ['left', 'center', 'right', 'justify'].find((a) => editor.isActive({ textAlign: a })) || 'left';
  on('alignLeft', al === 'left'); on('alignCenter', al === 'center'); on('alignRight', al === 'right'); on('alignJustify', al === 'justify');
  on('trackToggle', editor.storage.trackChanges.enabled);
  on('painter', !!state.painter);
  const ts = editor.getAttributes('textStyle');
  if (document.activeElement !== $('#fontFamily')) $('#fontFamily').value = (ts.fontFamily || 'Calibri').split(',')[0].replace(/["']/g, '');
  if (document.activeElement !== $('#fontSize')) $('#fontSize').value = String(Math.round(currentSize() * 2) / 2);
  const styleNow = editor.isActive('heading', { level: 1 }) ? 'h1' : editor.isActive('heading', { level: 2 }) ? 'h2'
    : editor.isActive('heading', { level: 3 }) ? 'h3' : editor.isActive('codeBlock') ? 'code'
      : editor.getAttributes('paragraph').titleStyle ? 'title' : 'p';
  $$('.style-card').forEach((c) => c.classList.toggle('on', c.dataset.style === styleNow));
  // καρτέλα πίνακα
  const t = inTable();
  $('#tableTab').hidden = !t;
  if (!t && $('#tableTab').classList.contains('active')) selectTab('home');
}

function pageCount() { return Math.max(1, editor.view.dom.querySelector('[data-rm-pagination]')?.children.length || 1); }
let lastTotal = 0;
function refreshStatus() {
  const words = editor.storage.characterCount.words();
  $('#stWords').textContent = `${words.toLocaleString('el-GR')} ${words === 1 ? 'λέξη' : 'λέξεις'}`;
  requestAnimationFrame(() => {
    const total = pageCount();
    const stride = (pageDims().h + 28) * (state.zoom / 100);
    const canvas = $('#canvas');
    const cur = Math.min(total, Math.max(1, Math.floor((canvas.scrollTop + canvas.clientHeight / 3) / stride) + 1));
    $('#stPages').textContent = `Σελίδα ${cur} από ${total}`;
    if (total !== lastTotal) { lastTotal = total; if (/\{total\}/.test(JSON.stringify([state.page.header, state.page.footer]))) applyHeaderFooter(); }
  });
}
$('#canvas').addEventListener('scroll', refreshStatus, { passive: true });

/* ================= Page setup ================= */
function pageDims() {
  const [w, h, wTw, hTw] = PAGE_SIZES[state.page.size] || PAGE_SIZES.A4;
  const land = state.page.orientation === 'landscape';
  return { w: land ? h : w, h: land ? w : h, wTw, hTw, land, m: MARGINS[state.page.margins] || 96 };
}
const hfHtml = (t) => escHtml(t).replace(/\{total\}/g, String(pageCount())).replace(/&#123;|\{page\}/g, '{page}');
function applyHeaderFooter() {
  const { header: h, footer: f } = state.page;
  editor.chain().updateHeaderContent(hfHtml(h.left), hfHtml(h.right)).updateFooterContent(hfHtml(f.left), hfHtml(f.right)).run();
}
function applyPage() {
  const d = pageDims();
  const half = Math.round(d.m / 2);
  const cm = Math.max(6, d.m - half - 16);
  editor.chain().updatePageWidth(d.w).updatePageHeight(d.h).updateMargins({ top: half, bottom: half, left: d.m, right: d.m })
    .updateContentMargins({ top: cm, bottom: cm }).run();
  applyHeaderFooter();
  $('#pageSize').value = state.page.size; $('#orientation').value = state.page.orientation; $('#margins').value = state.page.margins;
  // εκτύπωση: μέγεθος σελίδας, περιθώρια και κεφαλίδες/υποσέλιδα σε κάθε σελίδα
  let ps = document.getElementById('printPageStyle');
  if (!ps) { ps = document.createElement('style'); ps.id = 'printPageStyle'; document.head.appendChild(ps); }
  const mm = (d.m / 96) * 25.4;
  const css = (t) => '"' + String(t || '').replace(/\\/g, '\\\\').replace(/"/g, '\\"').split(/(\{page\}|\{total\})/).map((p) => (p === '{page}' ? '" counter(page) "' : p === '{total}' ? '" counter(pages) "' : p)).join('') + '"';
  const box = (pos, t) => (t ? `@${pos} { content: ${css(t)}; font: 9pt Calibri, sans-serif; color: #777; }` : '');
  const { header: h, footer: f } = state.page;
  ps.textContent = `@media print { @page { size: ${d.w * 0.2646}mm ${d.h * 0.2646}mm; margin: ${mm}mm;
    ${box('top-left', h.left)} ${box('top-right', h.right)} ${box('bottom-left', f.left)} ${box('bottom-right', f.right)} } }`;
  drawRuler();
  setTimeout(() => { setZoom(state.zoom); layoutPageBreaks(editor); refreshStatus(); }, 50);
}

function drawRuler() {
  const cv = $('#ruler');
  const d = pageDims();
  const z = state.zoom / 100;
  const W = Math.round(d.w * z);
  const dpr = window.devicePixelRatio || 1;
  cv.width = W * dpr; cv.height = 22 * dpr; cv.style.width = W + 'px'; cv.style.height = '22px';
  const g = cv.getContext('2d');
  g.scale(dpr, dpr);
  const dark = document.documentElement.classList.contains('dark');
  g.fillStyle = dark ? '#2a2838' : '#e9e7f3'; g.fillRect(0, 0, W, 22);
  g.fillStyle = dark ? '#33304a' : '#ffffff'; g.fillRect(d.m * z, 0, (d.w - 2 * d.m) * z, 22);
  g.fillStyle = dark ? '#a19db9' : '#6e6b86'; g.strokeStyle = g.fillStyle;
  g.font = '9px "Segoe UI", sans-serif'; g.textAlign = 'center';
  const pxPerCm = (96 / 2.54) * z;
  for (let i = 0; i * pxPerCm / 4 <= W; i++) {
    const x = Math.round(i * pxPerCm / 4) + 0.5;
    const cmFromMargin = (i / 4) - (d.m / (96 / 2.54));
    if (i % 4 === 0) {
      const n = Math.round(Math.abs(cmFromMargin));
      if (n) g.fillText(String(n), x, 14); else { g.beginPath(); g.moveTo(x, 6); g.lineTo(x, 16); g.stroke(); }
    } else { g.beginPath(); const h = i % 2 ? 3 : 6; g.moveTo(x, 11 - h / 2); g.lineTo(x, 11 + h / 2); g.stroke(); }
  }
  // σημάδια περιθωρίων
  g.fillStyle = dark ? '#a48bff' : '#5b45e0';
  for (const x of [d.m * z, (d.w - d.m) * z]) { g.beginPath(); g.moveTo(x - 5, 22); g.lineTo(x + 5, 22); g.lineTo(x, 16); g.fill(); }
}

function setZoom(z) {
  state.zoom = Math.max(50, Math.min(200, Math.round(z / 10) * 10));
  const zm = $('#zoomer');
  zm.style.transform = `scale(${state.zoom / 100})`;
  const h = $('#page').offsetHeight;
  zm.style.height = (h * state.zoom) / 100 + 'px';
  zm.style.width = (pageDims().w * state.zoom) / 100 + 'px';
  zm.style.transformOrigin = 'top left';
  $('#zoomRange').value = state.zoom; $('#stZoom').textContent = state.zoom + '%';
  drawRuler();
}
new ResizeObserver(() => { setZoom(state.zoom); refreshStatus(); }).observe($('#page'));

function setTheme(dark) {
  document.documentElement.classList.toggle('dark', dark);
  store.set('dark', dark);
  $$('[data-cmd="theme"]').forEach((b) => {
    const old = b.querySelector('svg, i'); const i = document.createElement('i'); i.setAttribute('data-lucide', dark ? 'sun' : 'moon'); old?.replaceWith(i);
    const label = b.querySelector('span'); if (label) label.textContent = dark ? 'Φωτεινό θέμα' : 'Σκούρο θέμα';
  });
  icons();
  drawRuler();
}

/* ================= Side panes ================= */
function refreshSides() {
  if (!$('#navPane').hidden) renderNav();
  if (!$('#commentsPane').hidden) renderComments();
  else if (listComments(editor.state.doc).length && !state.commentsClosedByUser) { $('#commentsPane').hidden = false; renderComments(); }
}
function renderNav() {
  const items = [];
  editor.state.doc.descendants((n, pos) => { if (n.type.name === 'heading' && n.attrs.level <= 3 && n.textContent.trim()) items.push({ level: n.attrs.level, text: n.textContent, pos }); });
  const box = $('#navList');
  box.innerHTML = items.length ? '' : '<div class="empty">Οι επικεφαλίδες του εγγράφου θα εμφανίζονται εδώ. Χρησιμοποίησε τα στυλ «Επικεφαλίδα 1–3».</div>';
  for (const it of items) {
    const a = document.createElement('a');
    a.className = 'l' + it.level; a.textContent = it.text;
    a.onclick = () => gotoPos(it.pos + 1);
    box.appendChild(a);
  }
}
function gotoPos(p) {
  editor.chain().focus().setTextSelection(p).run();
  const dom = editor.view.domAtPos(p);
  (dom.node.nodeType === 1 ? dom.node : dom.node.parentElement)?.scrollIntoView({ block: 'center', behavior: 'smooth' });
}
const fmtDate = (d) => { try { return d ? new Date(d).toLocaleString('el-GR', { day: 'numeric', month: 'short', hour: '2-digit', minute: '2-digit' }) : ''; } catch { return ''; } };
function renderComments() {
  const list = listComments(editor.state.doc);
  const box = $('#commentList');
  if (box.contains(document.activeElement) && document.activeElement.tagName === 'TEXTAREA') return; // μην χαλάς την πληκτρολόγηση
  box.innerHTML = list.length ? '' : '<div class="empty">Δεν υπάρχουν σχόλια. Επίλεξε κείμενο και πάτησε «Νέο σχόλιο».</div>';
  for (const c of list) {
    const card = document.createElement('div');
    card.className = 'ccard' + (c.id === state.activeComment ? ' active' : '');
    card.innerHTML = `<div class="ch"><div class="av"></div><div><div class="who"></div><div class="when"></div></div></div>
      <div class="quote"></div><textarea rows="2" placeholder="Γράψε σχόλιο…"></textarea>
      <div class="cact"><button class="btn sm" title="Επίλυση / διαγραφή"><i data-lucide="check"></i></button></div>`;
    card.querySelector('.av').textContent = (c.author || '?').trim()[0]?.toUpperCase() || '?';
    card.querySelector('.who').textContent = c.author || 'Χρήστης';
    card.querySelector('.when').textContent = fmtDate(c.date);
    card.querySelector('.quote').textContent = editor.state.doc.textBetween(c.from, c.to, ' ');
    const ta = card.querySelector('textarea');
    ta.value = c.text;
    ta.addEventListener('change', () => updateComment(editor, c.id, { text: ta.value }));
    card.querySelector('.cact button').onclick = (e) => { e.stopPropagation(); updateComment(editor, c.id, null); renderComments(); };
    card.onclick = (e) => { if (e.target === ta) return; state.activeComment = c.id; gotoPos(c.from); renderComments(); };
    box.appendChild(card);
  }
  icons();
}
function highlightActiveComment() {
  const m = editor.state.selection.$from.marks().find((x) => x.type.name === 'comment');
  const id = m?.attrs.id || null;
  $$('.ProseMirror .comment-mark.active').forEach((e) => e.classList.remove('active'));
  if (id) {
    $$(`.ProseMirror .comment-mark[data-comment-id="${CSS.escape(id)}"]`).forEach((e) => e.classList.add('active'));
    if (id !== state.activeComment) { state.activeComment = id; if ($('#commentsPane').hidden) $('#commentsPane').hidden = false; renderComments(); }
  }
}

/* ================= File operations ================= */
function mdToHtml(md) {
  const esc = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;');
  const inline = (s) => esc(s).replace(/\*\*(.+?)\*\*/g, '<strong>$1</strong>').replace(/\*(.+?)\*/g, '<em>$1</em>')
    .replace(/`(.+?)`/g, '<code>$1</code>').replace(/\[(.+?)\]\((.+?)\)/g, '<a href="$2">$1</a>');
  const out = []; let list = null;
  for (const line of md.split(/\r?\n/)) {
    const h = line.match(/^(#{1,6})\s+(.*)/); const li = line.match(/^\s*[-*+]\s+(.*)/); const ol = line.match(/^\s*\d+[.)]\s+(.*)/);
    if ((li && list !== 'ul') || (ol && list !== 'ol') || (!li && !ol && list)) { if (list) out.push(`</${list}>`); list = null; }
    if (h) out.push(`<h${h[1].length}>${inline(h[2])}</h${h[1].length}>`);
    else if (li || ol) { if (!list) { list = li ? 'ul' : 'ol'; out.push(`<${list}>`); } out.push(`<li><p>${inline((li || ol)[1])}</p></li>`); }
    else if (/^\s*(---|\*\*\*)\s*$/.test(line)) out.push('<hr>');
    else if (/^>\s?/.test(line)) out.push(`<blockquote><p>${inline(line.replace(/^>\s?/, ''))}</p></blockquote>`);
    else if (line.trim()) out.push(`<p>${inline(line)}</p>`);
  }
  if (list) out.push(`</${list}>`);
  return out.join('');
}

function jsonToMd(doc) {
  const inl = (nodes = []) => nodes.map((n) => {
    if (n.type === 'hardBreak') return '  \n';
    if (n.type === 'footnote') return `[^${n.attrs.text}]`;
    if ((n.marks || []).some((m) => m.type === 'deletion')) return '';
    let t = n.text || '';
    for (const m of n.marks || []) {
      if (m.type === 'bold') t = `**${t}**`; else if (m.type === 'italic') t = `*${t}*`;
      else if (m.type === 'code') t = `\`${t}\``; else if (m.type === 'link') t = `[${t}](${m.attrs.href})`;
    }
    return t;
  }).join('');
  const blk = (n, depth = 0) => {
    switch (n.type) {
      case 'heading': return '#'.repeat(n.attrs.level) + ' ' + inl(n.content);
      case 'paragraph': return inl(n.content);
      case 'bulletList': case 'orderedList': case 'taskList':
        return (n.content || []).map((li, i) => (li.content || []).map((c, j) => (j === 0 ? '  '.repeat(depth) + (n.type === 'orderedList' ? `${i + 1}. ` : n.type === 'taskList' ? (li.attrs?.checked ? '- [x] ' : '- [ ] ') : '- ') + blk(c, depth + 1) : blk(c, depth + 1))).join('\n')).join('\n');
      case 'blockquote': return (n.content || []).map((c) => '> ' + blk(c)).join('\n');
      case 'codeBlock': return '```\n' + inl(n.content) + '\n```';
      case 'horizontalRule': case 'pageBreak': return '---';
      case 'columns': return (n.content || []).map((c) => blk(c)).join('\n\n');
      case 'table': return (n.content || []).map((r, ri) => '| ' + (r.content || []).map((c) => (c.content || []).map((x) => blk(x)).join(' ')).join(' | ') + ' |' + (ri === 0 ? '\n|' + (r.content || []).map(() => ' --- |').join('') : '')).join('\n');
      case 'image': return `![](${n.attrs.src.startsWith('data:') ? '' : n.attrs.src})`;
      default: return '';
    }
  };
  return (doc.content || []).map((n) => blk(n)).join('\n\n') + '\n';
}

function setDocContent(html) {
  const tc = editor.storage.trackChanges.enabled;
  editor.storage.trackChanges.enabled = false;
  editor.commands.setContent(html || '<p></p>', { emitUpdate: false });
  editor.storage.trackChanges.enabled = tc;
  state.commentsClosedByUser = false;
  refreshSides();
}

async function loadFile(f) {
  const ext = f.name.split('.').pop().toLowerCase();
  try {
    state.page = defaultPage();
    if (['docx', 'docm', 'dotx', 'dotm'].includes(ext)) {
      const { docxToHtml } = await import('./docx-import.js');
      const { html, page } = await docxToHtml(f.data);
      setDocContent(html);
      if (page) {
        state.page.orientation = page.landscape || page.w > page.h ? 'landscape' : 'portrait';
        const short = Math.min(page.w, page.h); const long = Math.max(page.w, page.h);
        state.page.size = Math.abs(short - 12240) < 100 ? (long > 18000 ? 'Legal' : 'Letter') : Math.abs(short - 8391) < 100 ? 'A5' : Math.abs(short - 16838) < 150 ? 'A3' : 'A4';
        const m = page.margin;
        state.page.margins = m <= 800 ? 'narrow' : m <= 1100 ? 'moderate' : m >= 2500 ? 'wide' : 'normal';
        if (page.header) state.page.header = page.header;
        if (page.footer) state.page.footer = page.footer;
      }
      if (ext === 'docm' || ext === 'dotm') toast('Το αρχείο περιέχει μακροεντολές. Για την ασφάλειά σου, οι μακροεντολές δεν εκτελούνται.');
    } else if (ext === 'doc' || ext === 'dot') {
      const { docToHtml } = await import('./doc-import.js');
      setDocContent(docToHtml(f.data));
      toast('Το παλιό αρχείο .doc άνοιξε μόνο με το κείμενό του. Αποθήκευσέ το ως .docx για να κρατάει όλη τη μορφοποίηση από εδώ και πέρα.');
    } else {
      const text = new TextDecoder('utf-8').decode(f.data);
      let html;
      if (ext === 'html' || ext === 'htm') {
        const d = new DOMParser().parseFromString(text, 'text/html');
        d.querySelectorAll('script,style,iframe,object,embed').forEach((n) => n.remove());
        html = d.body.innerHTML;
      } else if (ext === 'md') html = mdToHtml(text);
      else html = text.split(/\r?\n/).map((l) => `<p>${l.replace(/&/g, '&amp;').replace(/</g, '&lt;')}</p>`).join('');
      setDocContent(html);
    }
    // .doc → αποθήκευση ως .docx
    const name = /\.(doc|dot|dotx|dotm)$/i.test(f.name) ? f.name.replace(/\.[^.]+$/, '.docx') : f.name;
    const keepPath = /\.(doc|dot|dotx|dotm)$/i.test(f.name) ? null : f.path;
    applyPage();
    setDocName(name, keepPath);
    setDirty(false);
    addRecent(f);
    refreshStatus();
    editor.commands.focus('start');
    $('#canvas').scrollTop = 0;
    closeBackstage();
  } catch (e) {
    console.error(e);
    toast(escHtml(e.message || 'Δεν ήταν δυνατό το άνοιγμα του αρχείου.'), null, true);
  }
}

function pageForExport() {
  const d = pageDims();
  return { wTw: d.wTw, hTw: d.hTw, landscape: d.land, marginTw: d.m * 15, contentWidthPx: d.w - 2 * d.m, header: state.page.header, footer: state.page.footer };
}

async function serialize(name) {
  const ext = name.split('.').pop().toLowerCase();
  if (ext === 'txt') return new TextEncoder().encode(editor.getText({ blockSeparator: '\n' }));
  if (ext === 'md') return new TextEncoder().encode(jsonToMd(editor.getJSON()));
  if (ext === 'html' || ext === 'htm') {
    const title = escHtml(name.replace(/\.[^.]+$/, ''));
    return new TextEncoder().encode(`<!DOCTYPE html>\n<html lang="el"><head><meta charset="utf-8"><title>${title}</title><style>body{font-family:Calibri,Arial,sans-serif;font-size:11pt;max-width:800px;margin:40px auto;line-height:1.4}table{border-collapse:collapse}td,th{border:1px solid #999;padding:4px 8px}img{max-width:100%}ins{color:#0f7b3f}del{color:#c62828}.comment-mark{background:#fff3c4}</style></head><body>${editor.getHTML()}</body></html>`);
  }
  const { htmlDocToDocx } = await import('./docx-export.js');
  const blob = await htmlDocToDocx(editor.getJSON(), pageForExport());
  return new Uint8Array(await blob.arrayBuffer());
}

const SAVE_FILTERS = [{ name: 'Έγγραφο Word (.docx)', extensions: ['docx'] }, { name: 'Κείμενο (.txt)', extensions: ['txt'] }, { name: 'Ιστοσελίδα (.html)', extensions: ['html'] }, { name: 'Markdown (.md)', extensions: ['md'] }];
async function save(as = false) {
  let name = state.path ? P.baseName(state.path) : state.name;
  if (state.name === 'Χωρίς τίτλο') name = 'Έγγραφο.docx';
  if (!/\.(docx|txt|html?|md)$/i.test(name)) name = name.replace(/\.[^.]*$/, '') + '.docx';
  try {
    let path = as || !state.path ? null : state.path;
    if (!path && P.isDesktop) {
      path = await (await import('@tauri-apps/plugin-dialog')).save({ defaultPath: name, filters: SAVE_FILTERS });
      if (!path) return false;
      if (!/\.(docx|txt|html?|md)$/i.test(path)) path += '.docx';
    }
    const target = path ? P.baseName(path) : name;
    const bytes = await serialize(target);
    const saved = await P.saveFile(bytes, { path, suggestedName: target });
    if (!saved) return false;
    setDocName(P.baseName(saved), P.isDesktop ? saved : null);
    setDirty(false);
    store.set('draft', null);
    if (P.isDesktop) addRecent({ name: P.baseName(saved), path: saved });
    return true;
  } catch (e) {
    console.error(e);
    toast('Η αποθήκευση απέτυχε: ' + escHtml(e.message || e), null, true);
    return false;
  }
}

async function confirmDiscard() {
  if (!state.dirty) return true;
  const r = await dialog('Μη αποθηκευμένες αλλαγές', `<p>Θέλεις να αποθηκεύσεις τις αλλαγές στο «${escHtml(state.name)}»;</p>`, [
    { label: 'Άκυρο', value: 'cancel' }, { label: 'Χωρίς αποθήκευση', value: 'discard' }, { label: 'Αποθήκευση', value: 'save', primary: true },
  ]);
  if (r === 'save') return save();
  return r === 'discard';
}

const TEMPLATES = {
  letter: () => `<p style="text-align:right">${new Date().toLocaleDateString('el-GR', { day: 'numeric', month: 'long', year: 'numeric' })}</p><p><strong>Προς:</strong> Όνομα παραλήπτη<br>Διεύθυνση</p><p><strong>Θέμα:</strong> </p><p>Αγαπητέ/ή κύριε/κυρία,</p><p>Γράψε εδώ το κείμενο της επιστολής σου.</p><p>Με εκτίμηση,</p><p>Το όνομά σου</p>`,
  report: () => `<p class="doc-title-style">Τίτλος αναφοράς</p><p>Υπότιτλος · ${new Date().toLocaleDateString('el-GR')}</p><div data-toc></div><h1>Εισαγωγή</h1><p>Περίγραψε τον σκοπό της αναφοράς.</p><h1>Ευρήματα</h1><h2>Πρώτο εύρημα</h2><p>Κείμενο…</p><h2>Δεύτερο εύρημα</h2><p>Κείμενο…</p><h1>Συμπεράσματα</h1><p>Κείμενο…</p>`,
  cv: () => `<p class="doc-title-style">Ονοματεπώνυμο</p><p>Email · Τηλέφωνο · Πόλη</p><h1>Προφίλ</h1><p>Σύντομη περιγραφή του εαυτού σου.</p><h1>Εμπειρία</h1><h3>Θέση — Εταιρεία (2022–σήμερα)</h3><ul><li><p>Βασικό επίτευγμα</p></li></ul><h1>Σπουδές</h1><h3>Πτυχίο — Ίδρυμα (Έτος)</h3><h1>Δεξιότητες</h1><ul><li><p>Δεξιότητα</p></li></ul>`,
};
async function newDoc(tpl) {
  if (!(await confirmDiscard())) return;
  state.page = defaultPage();
  if (tpl === 'report') state.page.footer = { left: '', right: 'Σελίδα {page} από {total}' };
  setDocContent(tpl ? TEMPLATES[tpl]() : '<p></p>');
  applyPage(); setDocName('Χωρίς τίτλο', null); setDirty(false); closeBackstage(); editor.commands.focus('start');
}

async function openDoc() {
  if (!(await confirmDiscard())) return;
  const f = await P.openFile();
  if (f) loadFile(f);
}

function addRecent(f) {
  if (!f.path) return;
  const list = store.get('recent', []).filter((r) => r.path !== f.path);
  list.unshift({ name: f.name, path: f.path, at: Date.now() });
  store.set('recent', list.slice(0, 12));
}

function renderRecent() {
  const ul = $('#recentList');
  const list = store.get('recent', []);
  ul.innerHTML = list.length ? '' : `<li class="empty">${P.isDesktop ? 'Δεν υπάρχουν πρόσφατα αρχεία.' : 'Τα πρόσφατα αρχεία εμφανίζονται στην εφαρμογή Windows.'}</li>`;
  for (const r of list) {
    const li = document.createElement('li');
    li.innerHTML = `<i data-lucide="file-text"></i><span></span><small></small>`;
    li.querySelector('span').textContent = r.name;
    li.querySelector('small').textContent = r.path.replace(/[\\/][^\\/]+$/, '');
    li.onclick = async () => {
      if (!(await confirmDiscard())) return;
      try { loadFile(await P.readPath(r.path)); } catch { toast('Το αρχείο δεν βρέθηκε.', null, true); store.set('recent', list.filter((x) => x.path !== r.path)); renderRecent(); }
    };
    ul.appendChild(li);
  }
  icons();
}

function openBackstage(page = 'home') {
  $('#backstage').hidden = false;
  $$('.bs-page').forEach((p) => (p.hidden = p.dataset.bsPage !== page));
  $$('.bs-nav [data-bs]').forEach((b) => b.classList.toggle('on', b.dataset.bs === page));
  if (page === 'home') {
    const h = new Date().getHours();
    $('#greeting').textContent = h < 12 ? 'Καλημέρα' : h < 18 ? 'Καλό απόγευμα' : 'Καλησπέρα';
    renderRecent();
  }
  if (page === 'settings') {
    const s = getUpdateSettings();
    $('#updFreq').value = s.freq; $('#updAuto').checked = s.auto;
    $('#updLast').textContent = s.last ? new Date(s.last).toLocaleString('el-GR') : 'Δεν έχει γίνει ακόμη';
    $('#autoSave').checked = store.get('autoSave', true);
    $('#spellSetting').checked = store.get('spell', true);
    $('#userName').value = store.get('user', 'Χρήστης');
  }
}
function closeBackstage() { $('#backstage').hidden = true; }

/* ================= Header / footer ================= */
async function editHeaderFooter(kind = 'header', focusPageNumber = false) {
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

/* ================= Find ================= */
function openFind(replace = false) {
  const fb = $('#findbar');
  fb.hidden = false;
  fb.querySelector('.replace-part').hidden = !replace;
  const { from, to } = editor.state.selection;
  if (to > from && to - from < 100) $('#findInput').value = editor.state.doc.textBetween(from, to);
  $('#findInput').focus(); $('#findInput').select();
  runFind();
}
function runFind() {
  search.set(editor, $('#findInput').value, $('#findCase').checked);
  const n = editor.storage.search.results.length;
  $('#findCount').textContent = $('#findInput').value ? (n ? `${editor.storage.search.index + 1} από ${n}` : 'Κανένα') : '';
}
function closeFind() { $('#findbar').hidden = true; search.set(editor, ''); editor.commands.focus(); }
$('#findInput').addEventListener('input', runFind);
$('#findCase').addEventListener('change', runFind);
$('#findInput').addEventListener('keydown', (e) => {
  if (e.key === 'Enter') { e.preventDefault(); search.next(editor, e.shiftKey ? -1 : 1); runFind(); }
  if (e.key === 'Escape') closeFind();
});
$('#replaceInput').addEventListener('keydown', (e) => { if (e.key === 'Escape') closeFind(); });

/* ================= Commands ================= */
const ch = () => editor.chain().focus();
const inList = () => editor.isActive('listItem') || editor.isActive('taskItem');

async function insertLink() {
  const prev = editor.getAttributes('link').href || '';
  const r = await dialog('Σύνδεσμος', `<label>Διεύθυνση (URL)</label><input type="url" id="linkUrl" value="${escHtml(prev)}" placeholder="https://…">`, [
    ...(prev ? [{ label: 'Αφαίρεση', value: 'remove', danger: true }] : []), { label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true },
  ]);
  const url = ($('#linkUrl')?.value || '').trim();
  if (r === 'remove') return ch().extendMarkRange('link').unsetLink().run();
  if (r !== 'ok' || !url) return;
  const href = /^(https?:|mailto:|tel:|#)/i.test(url) ? url : 'https://' + url;
  if (editor.state.selection.empty && !editor.isActive('link')) ch().insertContent({ type: 'text', text: url, marks: [{ type: 'link', attrs: { href } }] }).run();
  else ch().extendMarkRange('link').setLink({ href }).run();
}

async function newComment() {
  if (editor.state.selection.empty) {
    // επιλέγει τη λέξη στο σημείο του κέρσορα
    const $p = editor.state.selection.$from;
    const text = $p.parent.textContent; const off = $p.parentOffset;
    const a = text.slice(0, off).match(/[\p{L}\p{N}]*$/u)[0].length; const b = text.slice(off).match(/^[\p{L}\p{N}]*/u)[0].length;
    if (!a && !b) return toast('Επίλεξε πρώτα το κείμενο που θέλεις να σχολιάσεις.');
    editor.commands.setTextSelection({ from: $p.pos - a, to: $p.pos + b });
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

function setFontSize(pt) { if (pt && pt >= 1 && pt <= 400) ch().setFontSize(pt + 'pt').run(); }

// Πινέλο μορφοποίησης
function togglePainter() {
  if (state.painter) { state.painter = null; document.body.classList.remove('painter-on'); refreshToolbar(); return; }
  const marks = editor.state.selection.$from.marks().filter((m) => !['link', 'comment', 'insertion', 'deletion'].includes(m.type.name));
  const para = editor.state.selection.$from.parent;
  state.painter = { marks: marks.map((m) => ({ type: m.type.name, attrs: m.attrs })), textAlign: para.attrs.textAlign, lineHeight: para.attrs.lineHeight };
  document.body.classList.add('painter-on');
  refreshToolbar();
  toast('Επίλεξε το κείμενο όπου θέλεις να εφαρμοστεί η μορφοποίηση.');
}
editor.view.dom.addEventListener('mouseup', () => {
  if (!state.painter) return;
  setTimeout(() => {
    if (editor.state.selection.empty) return;
    const p = state.painter;
    let c = editor.chain().focus().unsetAllMarks();
    for (const m of p.marks) c = c.setMark(m.type, m.attrs);
    if (p.textAlign) c = c.setTextAlign(p.textAlign);
    c.run();
    state.painter = null; document.body.classList.remove('painter-on'); refreshToolbar();
  }, 0);
});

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

const commands = {
  save: () => save(), saveAs: () => save(true), new: () => newDoc(), open: openDoc,
  print: () => { closeBackstage(); setTimeout(() => window.print(), 150); },
  undo: () => ch().undo().run(), redo: () => ch().redo().run(),
  cut: () => { editor.commands.focus(); document.execCommand('cut'); },
  copy: () => { editor.commands.focus(); document.execCommand('copy'); },
  paste: pasteFromClipboard, painter: togglePainter,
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
  header: () => editHeaderFooter('header'), footer: () => editHeaderFooter('footer'), pageNumbers: () => editHeaderFooter('footer', true),
  date: () => ch().insertContent(new Date().toLocaleDateString('el-GR', { day: 'numeric', month: 'long', year: 'numeric' })).run(),
  tableMenu: () => toggleMenu('#tablePicker'), symbolMenu: () => toggleMenu('#symbolMenu'),
  addRowBefore: () => ch().addRowBefore().run(), addRowAfter: () => ch().addRowAfter().run(),
  addColumnBefore: () => ch().addColumnBefore().run(), addColumnAfter: () => ch().addColumnAfter().run(),
  deleteRow: () => ch().deleteRow().run(), deleteColumn: () => ch().deleteColumn().run(), toggleHeaderRow: () => ch().toggleHeaderRow().run(),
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
  rulerToggle: () => { const r = $('#rulerWrap'); r.hidden = !r.hidden; store.set('ruler', !r.hidden); },
  zoomIn: () => setZoom(state.zoom + 10), zoomOut: () => setZoom(state.zoom - 10), zoom100: () => setZoom(100),
  zoomWidth: () => setZoom(Math.floor((($('#canvas').clientWidth - 60) / pageDims().w) * 10) * 10),
  focus: () => { document.body.classList.toggle('focus-mode'); if (document.body.classList.contains('focus-mode')) toast('Λειτουργία εστίασης. Πάτησε Esc για έξοδο.'); },
  theme: () => setTheme(!document.documentElement.classList.contains('dark')),
  closeBackstage,
  checkUpdates: () => checkForUpdates(updateUI, true).then(() => openBackstage('settings')),
  winMin: () => winCall('minimize'), winMax: () => winCall('toggleMaximize'), winClose: () => winCall('close'),
};
async function winCall(fn) { const { getCurrentWindow } = await import('@tauri-apps/api/window'); getCurrentWindow()[fn](); }

function toggleMenu(sel) {
  const m = $(sel); const open = !m.classList.contains('open');
  $$('.menu.open').forEach((x) => x.classList.remove('open'));
  m.classList.toggle('open', open);
}

document.addEventListener('click', (e) => {
  const b = e.target.closest('[data-cmd]');
  if (b && commands[b.dataset.cmd]) { e.preventDefault(); commands[b.dataset.cmd](); return; }
  const bs = e.target.closest('[data-bs]'); if (bs) { openBackstage(bs.dataset.bs); return; }
  const tpl = e.target.closest('[data-tpl]'); if (tpl) { newDoc(tpl.dataset.tpl); return; }
  const s = e.target.closest('[data-sym]'); if (s) { ch().insertContent(s.dataset.sym).run(); return; }
  const cs = e.target.closest('[data-case]'); if (cs) { changeCase(editor, cs.dataset.case); $$('.menu.open').forEach((x) => x.classList.remove('open')); return; }
  const lh = e.target.closest('[data-lh]'); if (lh) { ch().setLineHeight(lh.dataset.lh).run(); $$('.menu.open').forEach((x) => x.classList.remove('open')); return; }
  const sp = e.target.closest('[data-sp]'); if (sp) { const [k, v] = sp.dataset.sp.split(':'); ch().setParagraphSpacing({ [k === 'before' ? 'spaceBefore' : 'spaceAfter']: +v }).run(); $$('.menu.open').forEach((x) => x.classList.remove('open')); return; }
  const col = e.target.closest('[data-columns]:not(.columns-block)'); if (col && col.closest('#columnsMenu')) { setColumns(editor, +col.dataset.columns); $$('.menu.open').forEach((x) => x.classList.remove('open')); return; }
  const cell = e.target.closest('#tablePicker span');
  if (cell) { ch().insertTable({ rows: +cell.dataset.r, cols: +cell.dataset.c, withHeaderRow: false }).run(); $('#tablePicker').classList.remove('open'); return; }
  const cm = e.target.closest('.ProseMirror .comment-mark');
  if (cm) { state.activeComment = cm.dataset.commentId; $('#commentsPane').hidden = false; renderComments(); }
  if (!e.target.closest('.dropdown')) $$('.menu.open').forEach((x) => x.classList.remove('open'));
});
// να μη χάνεται η επιλογή όταν πατάς κουμπιά της κορδέλας
$$('.ribbon .btn, .quick .qbtn, .style-card, .menu button').forEach((b) => b.addEventListener('mousedown', (e) => e.preventDefault()));

tg.addEventListener('mouseover', (e) => {
  const c = e.target.closest('span'); if (!c) return;
  const R = +c.dataset.r; const C = +c.dataset.c;
  tg.querySelectorAll('span').forEach((s) => s.classList.toggle('hl', +s.dataset.r <= R && +s.dataset.c <= C));
  $('#tablePicker .tp-label').textContent = `Πίνακας ${C} × ${R}`;
});

function selectTab(name) {
  $$('.tab').forEach((x) => x.classList.toggle('active', x.dataset.tab === name));
  $$('.panel').forEach((p) => p.classList.toggle('active', p.dataset.panel === name));
}
$$('.tab').forEach((t) => t.addEventListener('click', () => (t.dataset.tab === 'file' ? openBackstage('home') : selectTab(t.dataset.tab))));

$$('.style-card').forEach((c) => c.addEventListener('click', () => {
  const s = c.dataset.style;
  if (s === 'p') ch().setParagraph().updateAttributes('paragraph', { titleStyle: false }).run();
  else if (s === 'title') ch().setParagraph().updateAttributes('paragraph', { titleStyle: true }).run();
  else if (s === 'code') ch().toggleCodeBlock().run();
  else ch().toggleHeading({ level: +s.slice(1) }).run();
}));

const ff = $('#fontFamily');
ff.addEventListener('change', () => { const v = ff.value.trim(); if (v) ch().setFontFamily(v).run(); });
ff.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); ff.dispatchEvent(new Event('change')); } });
const fsz = $('#fontSize');
fsz.addEventListener('change', () => setFontSize(parseFloat(fsz.value.replace(',', '.'))));
fsz.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); fsz.dispatchEvent(new Event('change')); } });
$('#pageSize').addEventListener('change', (e) => { state.page.size = e.target.value; applyPage(); setDirty(true); });
$('#orientation').addEventListener('change', (e) => { state.page.orientation = e.target.value; applyPage(); setDirty(true); });
$('#margins').addEventListener('change', (e) => { state.page.margins = e.target.value; applyPage(); setDirty(true); });
$('#markupView').addEventListener('change', (e) => document.body.classList.toggle('markup-final', e.target.value === 'final'));
$('#zoomRange').addEventListener('input', (e) => setZoom(+e.target.value));
$('#canvas').addEventListener('wheel', (e) => { if (e.ctrlKey) { e.preventDefault(); setZoom(state.zoom + (e.deltaY < 0 ? 10 : -10)); } }, { passive: false });
$('#updFreq').addEventListener('change', (e) => setUpdateSettings({ freq: e.target.value }));
$('#updAuto').addEventListener('change', (e) => setUpdateSettings({ auto: e.target.checked }));
$('#autoSave').addEventListener('change', (e) => store.set('autoSave', e.target.checked));
$('#spellSetting').addEventListener('change', (e) => { store.set('spell', e.target.checked); editor.view.dom.setAttribute('spellcheck', String(e.target.checked)); });
$('#userName').addEventListener('change', (e) => { const v = e.target.value.trim() || 'Χρήστης'; store.set('user', v); editor.storage.trackChanges.author = v; });

/* ================= Keyboard ================= */
document.addEventListener('keydown', (e) => {
  const mod = e.ctrlKey || e.metaKey;
  if (e.key === 'Escape') {
    if ($('#dlg').open) return;
    if (state.painter) return togglePainter();
    if (!$('#backstage').hidden) return closeBackstage();
    if (!$('#findbar').hidden) return closeFind();
    if (document.body.classList.contains('focus-mode')) return commands.focus();
  }
  if (!mod) { if (e.key === 'F12') { e.preventDefault(); save(true); } if (e.key === 'F7') { e.preventDefault(); commands.spell(); } return; }
  const k = e.key.toLowerCase();
  if (e.altKey && k === 'm') { e.preventDefault(); return newComment(); }
  if (e.shiftKey && k === 'e') { e.preventDefault(); return commands.trackToggle(); }
  if (e.shiftKey && (e.key === '>' || e.key === '.')) { e.preventDefault(); return commands.growFont(); }
  if (e.shiftKey && (e.key === '<' || e.key === ',')) { e.preventDefault(); return commands.shrinkFont(); }
  if (e.shiftKey && (e.key === '+' || e.code === 'Equal')) { e.preventDefault(); return commands.superscript(); }
  const map = {
    s: () => (e.shiftKey ? save(true) : save()), o: openDoc, n: () => newDoc(), p: commands.print,
    f: () => openFind(false), h: () => openFind(true), k: insertLink,
    l: commands.alignLeft, e: commands.alignCenter, r: commands.alignRight, j: commands.alignJustify,
    y: commands.redo, '=': commands.subscript, '0': commands.zoom100,
  };
  if (map[k] && !(e.shiftKey && k !== 's')) { e.preventDefault(); map[k](); }
}, true);

/* ================= Drag & drop ================= */
document.addEventListener('dragover', (e) => { if (e.dataTransfer?.types.includes('Files')) e.preventDefault(); });
document.addEventListener('drop', async (e) => {
  const f = e.dataTransfer?.files?.[0];
  if (!f || f.type.startsWith('image/')) return;
  if (!/\.(docx|docm|dotx|dotm|doc|txt|html?|md)$/i.test(f.name)) return;
  e.preventDefault();
  if (!(await confirmDiscard())) return;
  loadFile({ name: f.name, path: null, data: await f.arrayBuffer() });
});

/* ================= Updates UI ================= */
const updateUI = {
  notify: toast,
  status: (text, onClick) => { const el = $('#stUpdate'); el.hidden = !text; el.textContent = text; el.onclick = onClick || null; },
  isDirty: () => state.dirty,
  confirm: (m) => P.confirmBox(m),
};

/* ================= Autosave & draft recovery ================= */
setInterval(() => {
  if (!state.dirty) return;
  try { store.set('draft', { html: editor.getHTML(), name: state.name, path: state.path, page: state.page, at: Date.now() }); } catch {}
}, 5000);
setInterval(() => { if (state.dirty && state.path && P.isDesktop && store.get('autoSave', true)) save(); }, 30000);

if (import.meta.env.DEV || import.meta.env.VITE_SELFTEST) window.__grafida = { editor, serialize, loadFile, state, applyPage, commands };

/* ================= Startup ================= */
(async function start() {
  icons();
  if (P.isDesktop) $('#winctl').hidden = false;
  else $$('[data-tauri-drag-region]').forEach((el) => el.removeAttribute('data-tauri-drag-region'));
  $('#rulerWrap').hidden = !store.get('ruler', true);
  setTheme(store.get('dark', window.matchMedia?.('(prefers-color-scheme: dark)').matches || false));
  applyPage(); setZoom(100); refreshToolbar(); refreshStatus();
  $('#appVersion').textContent = await P.appVersion().catch(() => '—');

  const f = await P.startupFile().catch(() => null);
  if (f) await loadFile(f);
  else {
    const d = store.get('draft', null);
    if (d?.html && d.html !== '<p></p>') {
      toast(`Βρέθηκε μη αποθηκευμένο έγγραφο «${escHtml(d.name)}» (${new Date(d.at).toLocaleString('el-GR')}).`, [
        { label: 'Επαναφορά', primary: true, run: () => { setDocContent(d.html); state.page = { ...defaultPage(), ...(d.page || {}) }; applyPage(); setDocName(d.name, d.path); setDirty(true); refreshStatus(); } },
        { label: 'Απόρριψη', run: () => store.set('draft', null) },
      ]);
    }
  }
  setDocName(state.name, state.path); setDirty(state.dirty);

  P.onOpenFileRequest(async (file) => { if (await confirmDiscard()) loadFile(file); });
  P.onCloseRequested(async () => {
    if (!(await confirmDiscard())) return false;
    store.set('draft', null);
    if (hasPendingUpdate()) { try { await installPending(false); } catch (e) { console.warn(e); } }
    return true;
  });
  scheduleUpdates(updateUI);
})();
