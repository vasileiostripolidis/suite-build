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

import './style.css';
import { icons } from './icons.js';
import {
  CharFormat, ParagraphExtra, Equation, TextBox, ColumnBreak, Bookmark, Citation, Bibliography, TableOfFigures, imageExtension,
  diffWords, chartSvg, SHAPES, shapeSvg, svgToDataUrl, collectSources, bibEntry,
  IndexEntry, IndexList, AuthoritiesList, DocField, MergeField, AutoCorrect, citeCfg, fieldCtx, mergeCtx, acCfg, smartArtSvg, SMARTART, pageOfPos, citationText,
} from './features2.js';
import { Extension } from '@tiptap/core';
import { DOMSerializer } from '@tiptap/pm/model';
import { Search as SearchExt, search } from './extensions.js';
import {
  Insertion, Deletion, TrackChanges, resolveChanges, listChanges, Comment, listComments, addComment, updateComment,
  Footnote, Columns, setColumns, TableOfContents, PageBreak, layoutPageBreaks, ParagraphFormat, changeCase,
} from './features.js';
import * as P from './platform.js';
import { getUpdateSettings, setUpdateSettings, checkForUpdates, scheduleUpdates, hasPendingUpdate, installPending } from './updates.js';


const $ = (s) => document.querySelector(s);
const $$ = (s) => Array.from(document.querySelectorAll(s));
const escHtml = (s) => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const store = {
  get(k, d) { try { const v = localStorage.getItem('grafida.' + k); return v == null ? d : JSON.parse(v); } catch { return d; } },
  set(k, v) { try { localStorage.setItem('grafida.' + k, JSON.stringify(v)); } catch {} },
};

/* ================= State ================= */
let defaultPage = () => ({ size: 'A4', orientation: 'portrait', margins: 'normal', custom: null, header: { left: '', right: '' }, footer: { left: '', right: '' },
  design: { theme: 'grafida', wm: '', pageColor: '', pageBorder: '', bodyFont: store.get('defaultFont', 'Calibri') === 'Calibri' ? '' : store.get('defaultFont', ''), headFont: '', lineNumbers: false, hyphen: false, styleSet: '', citeStyle: 'apa', bodySize: +store.get('defaultSize', 11) || 11 },
  props: { title: '', subject: '', author: '', keywords: '', description: '' } });
const state = { path: null, name: 'Χωρίς τίτλο', dirty: false, zoom: 100, page: defaultPage(), painter: null, activeComment: null };
// px στα 96dpi και twips
const PAGE_SIZES = { A4: [794, 1123, 11906, 16838], Letter: [816, 1056, 12240, 15840], Legal: [816, 1344, 12240, 20160], A5: [559, 794, 8391, 11906], A3: [1123, 1587, 16838, 23811], B5: [665, 945, 9978, 14173], Executive: [696, 1008, 10440, 15120] };
const MARGINS = { normal: 96, narrow: 48, moderate: 72, wide: 192 };
const FONTS = ['Calibri', 'Arial', 'Times New Roman', 'Cambria', 'Georgia', 'Segoe UI', 'Verdana', 'Tahoma', 'Trebuchet MS', 'Garamond', 'Book Antiqua', 'Palatino Linotype', 'Century Gothic', 'Courier New', 'Consolas', 'Comic Sans MS', 'Impact', 'Candara', 'Constantia', 'Corbel', 'Aptos'];
const SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
const SYMBOLS = '€£¥©®™°±×÷≠≈≤≥∞√∑∏∫πΩαβγδλμσφ→←↑↓↔⇒⇔•·…–—«»“”‘’§¶†‡‰½¼¾¹²³✓✗★☆♥♦♣♠☎✉☺';
const PALETTE = ['#000000', '#434343', '#666666', '#999999', '#b7b7b7', '#d9d9d9', '#efefef', '#ffffff',
  '#dc2626', '#ea580c', '#d97706', '#16a34a', '#0891b2', '#2563eb', '#7c3aed', '#db2777',
  '#fecaca', '#fed7aa', '#fde68a', '#bbf7d0', '#a5f3fc', '#bfdbfe', '#ddd6fe', '#fbcfe8',
  '#7f1d1d', '#7c2d12', '#78350f', '#14532d', '#164e63', '#1e3a8a', '#4c1d95', '#831843'];
const HL_PALETTE = ['#fde047', '#86efac', '#67e8f9', '#f9a8d4', '#93c5fd', '#fdba74', '#93c5fd', '#d9d9d9'];

/* ================= Editor ================= */
// Στυλ πίνακα και σκίαση κελιών
const TableExtra = Extension.create({
  name: 'tableExtra',
  addGlobalAttributes() {
    return [
      { types: ['table'], attributes: { tstyle: { default: null, parseHTML: (el) => el.getAttribute('data-tstyle'), renderHTML: (a) => (a.tstyle ? { 'data-tstyle': a.tstyle } : {}) } } },
      { types: ['tableCell', 'tableHeader'], attributes: { background: { default: null, parseHTML: (el) => el.getAttribute('data-bg') || el.style.backgroundColor || null, renderHTML: (a) => (a.background ? { 'data-bg': a.background, style: `background-color:${a.background}` } : {}) } } },
    ];
  },
});
const editor = new Editor({
  element: $('#editor'),
  extensions: [
    StarterKit.configure({ link: { openOnClick: false, autolink: true, HTMLAttributes: { rel: 'noopener', target: null } } }),
    TextStyleKit.configure({ lineHeight: false }),
    TextAlign.configure({ types: ['heading', 'paragraph'] }),
    Highlight.configure({ multicolor: true }),
    imageExtension(Image),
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
    CharFormat, ParagraphExtra, Equation, TextBox, ColumnBreak, Bookmark, Citation, Bibliography, TableOfFigures, TableExtra,
    IndexEntry, IndexList, AuthoritiesList, DocField, MergeField, AutoCorrect,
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
$('#sizeMenu').innerHTML = SIZES.map((x) => `<button data-size="${x}">${String(x).replace('.', ',')}</button>`).join('');
const sym = $('#symbolMenu'); [...SYMBOLS].forEach((c) => sym.insertAdjacentHTML('beforeend', `<button data-sym="${c}">${c}</button>`));
const tg = $('#tablePicker .grid'); for (let r = 1; r <= 8; r++) for (let c = 1; c <= 10; c++) tg.insertAdjacentHTML('beforeend', `<span data-r="${r}" data-c="${c}"></span>`);
function buildPalette(el, colors, kind) {
  el.innerHTML = (kind === 'hl' ? '<button class="pal-none" data-pal-none>Χωρίς χρώμα</button>' : '<button class="pal-none" data-pal-none>Αυτόματο</button>')
    + colors.map((c) => `<button style="background:${c}" data-pal="${c}" title="${c}"></button>`).join('')
    + `<label class="pal-more"><i data-lucide="pipette"></i> Περισσότερα χρώματα… <input type="color" hidden></label>`;
}
buildPalette($('#colorMenu'), PALETTE, 'color');
buildPalette($('#hlMenu'), HL_PALETTE, 'hl');
const LIGHT_PALETTE = ['#f3f4f6', '#e5e7eb', '#fee2e2', '#ffedd5', '#fef3c7', '#dcfce7', '#cffafe', '#dbeafe', '#dbeafe', '#fce7f3', '#fff7ed', '#f0fdf4', '#ecfeff', '#eef2ff', '#fdf4ff', '#fafaf9'];
buildPalette($('#shadeMenu'), [...LIGHT_PALETTE, ...PALETTE.slice(8, 24)], 'shade');
buildPalette($('#pageColorMenu'), [...LIGHT_PALETTE, ...PALETTE.slice(16, 24)], 'page');
buildPalette($('#cellShadeMenu'), [...LIGHT_PALETTE, ...PALETTE.slice(8, 24)], 'cell');
const colors = { color: '#dc2626', hl: '#fde047', shade: '#dbeafe' };
function useColor(kind, c) {
  if (c) colors[kind] = c;
  const sw = { hl: '#hlSwatch', color: '#colorSwatch', shade: '#shSwatch' }[kind];
  if (sw && c) $(sw).style.background = c;
  if (kind === 'hl') (c ? ch().setHighlight({ color: c }) : ch().unsetHighlight()).run();
  else if (kind === 'color') (c ? ch().setColor(c) : ch().unsetColor()).run();
  else if (kind === 'shade') ch().setParagraphSpacing({ shading: c || null }).run();
  else if (kind === 'page') { state.page.design.pageColor = c || ''; applyDesign(); setDirty(true); }
  else if (kind === 'cell') ch().setCellAttribute('background', c || null).run();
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
  const pa = editor.getAttributes('paragraph');
  const styleNow = editor.isActive('heading') ? 'h' + editor.getAttributes('heading').level : editor.isActive('codeBlock') ? 'code'
    : pa.titleStyle ? 'title' : pa.pstyle ? pa.pstyle : 'p';
  $$('.style-card').forEach((c) => c.classList.toggle('on', c.dataset.style === styleNow));
  // αριθμητικά πεδία παραγράφου (Διάταξη)
  const blk = editor.isActive('heading') ? editor.getAttributes('heading') : pa;
  const setNum = (id, v) => { const el = $(id); if (el && document.activeElement !== el) el.value = v; };
  setNum('#indLeft', (((blk.indent || 0) * 36) / 28.35).toFixed(1).replace(/\.0$/, ''));
  setNum('#indRight', (((blk.indentRight || 0)) / 28.35).toFixed(1).replace(/\.0$/, ''));
  setNum('#spBefore', blk.spaceBefore ?? 0);
  setNum('#spAfter', blk.spaceAfter ?? 8);
  // εικόνα
  const sel = editor.state.selection;
  const isImg = sel.node?.type.name === 'image';
  $('#pictureTab').hidden = !isImg;
  if (!isImg && $('#pictureTab').classList.contains('active')) selectTab('home');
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
  const m = state.page.margins === 'custom' && state.page.custom ? state.page.custom : MARGINS[state.page.margins] || 96;
  return { w: land ? h : w, h: land ? w : h, wTw, hTw, land, m: typeof m === 'number' ? m : 96 };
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
  applyDesign();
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
  g.fillStyle = dark ? '#6ea8ff' : '#1f6feb';
  for (const x of [d.m * z, (d.w - d.m) * z]) { g.beginPath(); g.moveTo(x - 5, 22); g.lineTo(x + 5, 22); g.lineTo(x, 16); g.fill(); }
}

function setZoom(z) {
  state.zoom = Math.max(30, Math.min(300, Math.round(z / 10) * 10));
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
        if (page.pageColor) state.page.design.pageColor = page.pageColor;
        if (page.pageBorder) state.page.design.pageBorder = page.pageBorder;
        if (page.lineNumbers) state.page.design.lineNumbers = true;
        if (page.props) state.page.props = { ...state.page.props, ...page.props };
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
  return { wTw: d.wTw, hTw: d.hTw, landscape: d.land, marginTw: d.m * 15, contentWidthPx: d.w - 2 * d.m, header: state.page.header, footer: state.page.footer, design: state.page.design, theme: THEMES[state.page.design?.theme] || THEMES.grafida, props: state.page.props, fieldValues: fieldCtx.values() };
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

function positionMenu(m) {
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
function toggleMenu(sel) {
  const m = $(sel); const open = !m.classList.contains('open');
  $$('.menu.open').forEach((x) => x.classList.remove('open'));
  m.classList.toggle('open', open);
  if (open) positionMenu(m);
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



const ff = $('#fontFamily');
ff.addEventListener('change', () => { const v = ff.value.trim(); if (v) ch().setFontFamily(v).run(); });
ff.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); ff.dispatchEvent(new Event('change')); } });
const fsz = $('#fontSize');
fsz.addEventListener('change', () => setFontSize(parseFloat(fsz.value.replace(',', '.'))));
fsz.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); fsz.dispatchEvent(new Event('change')); } });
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

/* =====================================================================
   Περισσότερες λειτουργίες: στυλ, γραμματοσειρές, διάλογοι, σχεδίαση,
   εισαγωγή, αναφορές, αναθεώρηση, προβολή
   ===================================================================== */
const closeMenus = () => $$('.menu.open').forEach((x) => x.classList.remove('open'));
const ico = (n) => n;
const cmToPt = (cm) => cm * 28.3465;
const ptToCm = (pt) => pt / 28.3465;

/* ---------- Συλλογή στυλ ---------- */
const STYLES = [
  { id: 'p', name: 'Κανονικό', css: 'font-size:13px' },
  { id: 'nospacing', name: 'Χωρίς διάστιχο', css: 'font-size:13px' },
  { id: 'h1', name: 'Επικεφαλίδα 1', css: 'font-size:14px;font-weight:650;color:var(--accent-ink)' },
  { id: 'h2', name: 'Επικεφαλίδα 2', css: 'font-size:13px;font-weight:650;color:var(--accent-ink)' },
  { id: 'title', name: 'Τίτλος', css: 'font-size:17px;font-weight:300' },
  { id: 'subtitle', name: 'Υπότιτλος', css: 'font-size:12.5px;color:var(--muted)' },
  { id: 'h3', name: 'Επικεφαλίδα 3', css: 'font-size:12.5px;font-weight:600' },
  { id: 'h4', name: 'Επικεφαλίδα 4', css: 'font-size:12px;font-weight:600;font-style:italic' },
  { id: 'quote', name: 'Απόσπασμα', css: 'font-size:12.5px;font-style:italic' },
  { id: 'intense', name: 'Έντονο απόσπασμα', css: 'font-size:12.5px;font-style:italic;color:var(--accent-ink)' },
  { id: 'listpara', name: 'Παράγραφος λίστας', css: 'font-size:12.5px' },
  { id: 'code', name: 'Κώδικας', css: 'font-family:Consolas,monospace;font-size:12px' },
];
$('#stylesGallery').innerHTML = STYLES.map((x) => `<button class="style-card" data-style="${x.id}"><b style="${x.css}">${x.name}</b></button>`).join('');
function applyStyle(id) {
  const c = ch();
  if (id === 'code') return c.toggleCodeBlock().run();
  if (/^h\d$/.test(id)) return c.setHeading({ level: +id[1] }).run();
  c.setParagraph().updateAttributes('paragraph', { titleStyle: id === 'title', pstyle: ['p', 'title'].includes(id) ? null : id }).run();
}
$('#stylesGallery').addEventListener('click', (e) => { const b = e.target.closest('[data-style]'); if (b) applyStyle(b.dataset.style); });
commands.stylesUp = () => { $('#stylesGallery').scrollTop -= 76; };
commands.stylesDown = () => { $('#stylesGallery').scrollTop += 76; };

/* ---------- Γραμματοσειρές του συστήματος ---------- */
let allFonts = [...FONTS];
async function loadFonts() {
  try {
    if (P.isDesktop) {
      const { invoke } = await import('@tauri-apps/api/core');
      const list = await invoke('list_fonts');
      if (list?.length) allFonts = list;
    } else {
      const cv = document.createElement('canvas').getContext('2d');
      const w = (f) => { cv.font = `16px ${f}`; return cv.measureText('ΑαBbΩω0123456789').width; };
      const base = w('monospace');
      const cands = [...FONTS, 'Arial Black', 'Bahnschrift', 'Cascadia Code', 'Ebrima', 'Franklin Gothic Medium', 'Gabriola', 'Gadugi', 'Lucida Console', 'Lucida Sans Unicode', 'Malgun Gothic', 'Microsoft Sans Serif', 'MS Gothic', 'Nirmala UI', 'Segoe Print', 'Segoe Script', 'Sitka Text', 'Sylfaen', 'Symbol', 'Webdings', 'Wingdings', 'Yu Gothic', 'DejaVu Sans', 'DejaVu Serif', 'Liberation Serif', 'Liberation Sans', 'Noto Sans', 'Noto Serif', 'Ubuntu', 'Carlito', 'Caladea'];
      allFonts = cands.filter((f) => w(`"${f}", monospace`) !== base).sort((a, b) => a.localeCompare(b));
    }
  } catch (e) { console.warn(e); }
  $('#defaultFontList').innerHTML = allFonts.map((f) => `<option value="${escHtml(f)}">`).join('');
}
function renderFontMenu(filter = '') {
  const q = filter.trim().toLowerCase();
  const recent = store.get('recentFonts', []);
  const d = state.page.design;
  const btn = (f) => `<button data-font="${escHtml(f)}" style="font-family:'${escHtml(f).replace(/'/g, '')}', sans-serif">${escHtml(f)}</button>`;
  let html = '';
  if (!q) {
    html += `<div class="menu-h">Γραμματοσειρές θέματος</div>${btn(d.headFont || 'Calibri Light')}${btn(d.bodyFont || 'Calibri')}`;
    if (recent.length) html += `<div class="menu-h">Γραμματοσειρές που χρησιμοποιήθηκαν πρόσφατα</div>${recent.map(btn).join('')}`;
  }
  const list = q ? allFonts.filter((f) => f.toLowerCase().includes(q)) : allFonts;
  html += `<div class="menu-h">Όλες οι γραμματοσειρές (${list.length})</div>${list.map(btn).join('') || '<div class="muted small" style="padding:8px">Δεν βρέθηκε</div>'}`;
  $('#fontList').innerHTML = html;
}
function applyFont(f) {
  if (!f) return;
  ch().setFontFamily(f).run();
  store.set('recentFonts', [f, ...store.get('recentFonts', []).filter((x) => x !== f)].slice(0, 6));
  closeMenus();
}
const ffi = $('#fontFamily');
const openFontMenu = (q = '') => { renderFontMenu(q); closeMenus(); $('#fontMenu').classList.add('open'); positionMenu($('#fontMenu')); $('#fontSearch').value = q; };
ffi.addEventListener('focus', () => { ffi.select(); openFontMenu(); });
ffi.addEventListener('input', () => { renderFontMenu(ffi.value); if (!$('#fontMenu').classList.contains('open')) openFontMenu(ffi.value); $('#fontSearch').value = ffi.value; });
$('#fontSearch').addEventListener('input', (e) => renderFontMenu(e.target.value));
$('#fontSearch').addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); const f = $('#fontList [data-font]:not([data-theme-font])'); const q = e.target.value.trim(); applyFont(allFonts.find((x) => x.toLowerCase() === q.toLowerCase()) || f?.dataset.font || q); } if (e.key === 'Escape') { closeMenus(); editor.commands.focus(); } });
$('#fontSearch').addEventListener('mousedown', (e) => e.stopPropagation());
ffi.addEventListener('keydown', (e) => {
  if (e.key === 'Enter') { e.preventDefault(); const first = $('#fontMenu [data-font]'); const exact = allFonts.find((f) => f.toLowerCase() === ffi.value.trim().toLowerCase()); applyFont(exact || ffi.value.trim() || first?.dataset.font); }
  if (e.key === 'Escape') { closeMenus(); editor.commands.focus(); }
});
$('#fontMenu').addEventListener('mousedown', (e) => { if (e.target.id !== 'fontSearch') e.preventDefault(); });
$('#fontMenu').addEventListener('click', (e) => { const b = e.target.closest('[data-font]'); if (b) applyFont(b.dataset.font); });
commands.fontMenu = () => { if ($('#fontMenu').classList.contains('open')) return closeMenus(); openFontMenu(); setTimeout(() => $('#fontSearch').focus(), 30); };
commands.sizeMenu = () => toggleMenu('#sizeMenu');
$('#sizeMenu').addEventListener('click', (e) => { const b = e.target.closest('[data-size]'); if (b) { setFontSize(+b.dataset.size); closeMenus(); } });
$('#fontSize').addEventListener('focus', (e) => e.target.select());

/* ---------- Μενού κορδέλας ---------- */
Object.assign(commands, {
  ulMenu: () => toggleMenu('#ulMenu'), fxMenu: () => toggleMenu('#fxMenu'), bulletMenu: () => toggleMenu('#bulletMenu'),
  numberMenu: () => toggleMenu('#numberMenu'), shadeMenu: () => toggleMenu('#shadeMenu'), borderMenu: () => toggleMenu('#borderMenu'),
  coverMenu: () => toggleMenu('#coverMenu'), shapesMenu: () => toggleMenu('#shapesMenu'), iconsMenu: () => toggleMenu('#iconsMenu'),
  textBoxMenu: () => toggleMenu('#textBoxMenu'), wordArtMenu: () => toggleMenu('#wordArtMenu'), equationMenu: () => toggleMenu('#equationMenu'),
  themeFontsMenu: () => toggleMenu('#themeFontsMenu'), paraSpacingMenu: () => toggleMenu('#paraSpacingMenu'), watermarkMenu: () => toggleMenu('#watermarkMenu'),
  pageColorMenu: () => toggleMenu('#pageColorMenu'), pageBorderMenu: () => toggleMenu('#pageBorderMenu'), marginsMenu: () => toggleMenu('#marginsMenu'),
  orientMenu: () => toggleMenu('#orientMenu'), sizeMenuPage: () => toggleMenu('#sizeMenuPage'), breaksMenu: () => toggleMenu('#breaksMenu'),
  langMenu: () => toggleMenu('#langMenu'), modeMenu: () => toggleMenu('#modeMenu'), cellShadeMenu: () => toggleMenu('#cellShadeMenu'),
  applyShading: () => useColor('shade', colors.shade),
  langMenuStatus: () => { selectTab('review'); setTimeout(() => toggleMenu('#langMenu'), 0); },
});

const handlers = {
  ul: (v) => { if (v === 'solid') ch().setMark('textStyle', { underlineStyle: null }).setUnderline().run(); else ch().unsetUnderline().setMark('textStyle', { underlineStyle: v }).run(); },
  fx: (v) => ch().setMark('textStyle', { textEffect: v || null }).run(),
  bullet: (v) => {
    if (v === 'none') { if (editor.isActive('bulletList')) ch().toggleBulletList().run(); return; }
    if (!editor.isActive('bulletList')) ch().toggleBulletList().run();
    ch().updateAttributes('bulletList', { listStyle: v === 'disc' ? null : v }).run();
  },
  number: (v) => {
    if (v === 'none') { if (editor.isActive('orderedList')) ch().toggleOrderedList().run(); return; }
    if (!editor.isActive('orderedList')) ch().toggleOrderedList().run();
    ch().updateAttributes('orderedList', { numStyle: v === '1' ? null : v }).run();
  },
  border: (v) => ch().setParagraphSpacing({ border: v || null }).run(),
  cover: (v) => insertCover(v),
  textbox: (v) => {
    const [style, align] = v.startsWith('sidebar') ? ['accent', v.split('-')[1]] : [v, 'full'];
    const { empty } = editor.state.selection;
    if (!empty) ch().wrapIn('textBox', { style, align }).run();
    else ch().insertContent({ type: 'textBox', attrs: { style, align }, content: [{ type: 'paragraph', content: [{ type: 'text', text: 'Γράψε εδώ το κείμενο του πλαισίου.' }] }] }).run();
  },
  wordart: async (v) => {
    const r = await dialog('Καλλιτεχνικό κείμενο', '<label>Κείμενο</label><input type="text" id="waText" value="Το κείμενό σου εδώ">', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Εισαγωγή', value: 'ok', primary: true }]);
    const t = $('#waText')?.value.trim();
    if (r !== 'ok' || !t) return;
    ch().insertContent({ type: 'paragraph', attrs: { textAlign: 'center' }, content: [{ type: 'text', text: t, marks: [{ type: 'textStyle', attrs: { fontSize: '36pt', fontFamily: 'Georgia', textEffect: v } }, { type: 'bold' }] }] }).run();
  },
  eq: (v) => ch().insertContent({ type: 'equation', attrs: { latex: v } }).run(),
  tfont: (v) => { const [b, h] = v.split('|'); state.page.design.bodyFont = b; state.page.design.headFont = h; applyDesign(); setDirty(true); },
  pspace: (v) => { state.page.design.pspace = v; applyDesign(); setDirty(true); },
  wm: async (v) => {
    if (v === 'custom') {
      const r = await dialog('Προσαρμοσμένο υδατογράφημα', `<label>Κείμενο</label><input type="text" id="wmText" value="${escHtml(state.page.design.wm || 'ΕΜΠΙΣΤΕΥΤΙΚΟ')}">`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
      if (r !== 'ok') return; v = $('#wmText').value.trim();
    }
    state.page.design.wm = v; applyDesign(); setDirty(true);
  },
  pborder: (v) => { state.page.design.pageBorder = v; applyDesign(); setDirty(true); },
  margins: (v) => { state.page.margins = v; applyPage(); setDirty(true); },
  orient: (v) => { state.page.orientation = v; applyPage(); setDirty(true); },
  psize: (v) => { state.page.size = v; applyPage(); setDirty(true); },
  mode: (v) => setMode(v),
  lang: (v) => { state.lang = v; editor.view.dom.setAttribute('lang', v); $('#stLang').textContent = { el: 'Ελληνικά', en: 'English', de: 'Deutsch', fr: 'Français', es: 'Español', it: 'Italiano' }[v]; toast('Η γλώσσα επιμέλειας άλλαξε. Ο ορθογραφικός έλεγχος χρησιμοποιεί τα λεξικά των Windows.'); },
  frameSet: (v) => ch().updateAttributes('image', { frame: v || null }).run(),
  imgSize: (v) => {
    const d = pageDims(); const w = Math.round(((d.w - 2 * d.m) * +v) / 100);
    const n = editor.state.selection.node; if (!n) return;
    const ratio = n.attrs.height && n.attrs.width ? n.attrs.height / n.attrs.width : null;
    ch().updateAttributes('image', { width: w, height: ratio ? Math.round(w * ratio) : null }).run();
  },
  export: (v) => exportAs(v),
  shape: (v) => insertSvgImage(shapeSvg(v, colors.shapeColor || '#c7d2fe'), 200),
  icon: (v) => insertIcon(v),
  tstyle: (v) => ch().updateAttributes('table', { tstyle: v === 'grid' ? null : v }).run(),
};
document.addEventListener('click', (e) => {
  const el = e.target.closest('[data-ul],[data-fx],[data-bullet],[data-number],[data-border],[data-cover],[data-textbox],[data-wordart],[data-eq],[data-tfont],[data-pspace],[data-wm],[data-pborder],[data-margins],[data-orient],[data-psize],[data-mode],[data-lang],[data-frame-set],[data-img-size],[data-export],[data-shape],[data-icon],[data-tstyle]');
  if (!el || el.closest('.ProseMirror')) return;
  for (const [k, fn] of Object.entries(handlers)) {
    const attr = 'data-' + k.replace(/[A-Z]/g, (m) => '-' + m.toLowerCase());
    if (el.hasAttribute(attr)) { e.preventDefault(); closeMenus(); fn(el.getAttribute(attr)); return; }
  }
});
$$('.menu button, .btn[data-frame-set], .btn[data-img-size], .tstyle').forEach((b) => b.addEventListener('mousedown', (e) => e.preventDefault()));

/* ---------- Σχήματα, εικονίδια, γραφήματα ---------- */
$('#shapesMenu').innerHTML = Object.keys(SHAPES).map((k) => `<button data-shape="${k}" title="${k}">${shapeSvg(k, '#c7d2fe')}</button>`).join('')
  + `<label class="pal-more" style="grid-column:1/-1">Χρώμα γεμίσματος <input type="color" id="shapeColor" value="#c7d2fe"></label>`;
$('#shapeColor').addEventListener('input', (e) => { colors.shapeColor = e.target.value; });
const INSERT_ICONS = [ico('heart'), ico('star'), ico('check'), ico('phone'), ico('mail'), ico('house'), ico('map-pin'), ico('user'), ico('users'), ico('calendar'),
  ico('clock-3'), ico('lightbulb'), ico('flag'), ico('bell'), ico('camera'), ico('music'), ico('cloud'), ico('sun'), ico('zap'), ico('award'), ico('gift'),
  ico('thumbs-up'), ico('shopping-cart'), ico('briefcase'), ico('book'), ico('car'), ico('plane'), ico('leaf'), ico('coffee'), ico('rocket'), ico('target'),
  ico('trending-up'), ico('dollar-sign'), ico('euro'), ico('settings-2'), ico('smile'), ico('circle-dot')];
const pascal = (n) => n.split('-').map((p) => p[0].toUpperCase() + p.slice(1)).join('');
$('#iconsMenu').innerHTML = INSERT_ICONS.map((n) => `<button data-icon="${n}" title="${n}"><i data-lucide="${n}"></i></button>`).join('');
async function insertIcon(name) {
  const { ICONS } = await import('./icons.js');
  const node = ICONS[pascal(name)];
  if (!node) return;
  const inner = node.map(([tag, attrs]) => `<${tag} ${Object.entries(attrs).map(([k, v]) => `${k}="${v}"`).join(' ')}/>`).join('');
  insertSvgImage(`<svg xmlns="http://www.w3.org/2000/svg" width="96" height="96" viewBox="0 0 24 24" fill="none" stroke="${colors.color || '#1f6feb'}" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">${inner}</svg>`, 96);
}
function insertSvgImage(svg, width) { ch().setImage({ src: svgToDataUrl(svg), width }).run(); }
commands.chart = async () => {
  const r = await dialog('Εισαγωγή γραφήματος', `
    <div class="grid2"><div><label>Τύπος</label><select id="chType"><option value="bar">Στήλες</option><option value="line">Γραμμή</option><option value="pie">Πίτα</option></select></div>
    <div><label>Τίτλος</label><input type="text" id="chTitle" value="Πωλήσεις ανά τρίμηνο"></div></div>
    <label>Δεδομένα (μία γραμμή ανά τιμή: Ετικέτα ; Τιμή)</label>
    <textarea id="chData" style="height:120px">Α' τρίμηνο;120\nΒ' τρίμηνο;180\nΓ' τρίμηνο;150\nΔ' τρίμηνο;220</textarea>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Εισαγωγή', value: 'ok', primary: true }]);
  if (r !== 'ok') return;
  const rows = $('#chData').value.split('\n').map((l) => l.split(/[;\t]/)).filter((x) => x.length >= 2 && !isNaN(parseFloat(x[1].replace(',', '.'))));
  if (!rows.length) return toast('Δεν βρέθηκαν δεδομένα.', null, true);
  insertSvgImage(chartSvg($('#chType').value, rows.map((x) => x[0].trim()), rows.map((x) => parseFloat(x[1].replace(',', '.'))), $('#chTitle').value), 560);
};

/* ---------- Διάλογος γραμματοσειράς ---------- */
commands.fontDialog = async () => {
  const ts = editor.getAttributes('textStyle');
  const cur = { font: (ts.fontFamily || 'Calibri').split(',')[0].replace(/["']/g, ''), size: currentSize(), bold: editor.isActive('bold'), italic: editor.isActive('italic') };
  const ulNow = ts.underlineStyle || (editor.isActive('underline') ? 'solid' : '');
  const chk = (id, label, on) => `<label><input type="checkbox" id="${id}" ${on ? 'checked' : ''}> ${label}</label>`;
  const r = await dialog('Γραμματοσειρά', `
    <div class="grid3">
      <div><label>Γραμματοσειρά</label><input type="text" id="fdFont" list="defaultFontList" value="${escHtml(cur.font)}"></div>
      <div><label>Στυλ</label><select id="fdStyle"><option value="0">Κανονικά</option><option value="1">Πλάγια</option><option value="2">Έντονα</option><option value="3">Έντονα πλάγια</option></select></div>
      <div><label>Μέγεθος</label><input type="number" id="fdSize" min="1" max="400" step="0.5" value="${cur.size}"></div>
      <div><label>Χρώμα</label><input type="color" id="fdColor" value="${ts.color && ts.color.startsWith('#') ? ts.color.slice(0, 7) : '#000000'}" style="width:100%;height:32px"></div>
      <div><label>Υπογράμμιση</label><select id="fdUl"><option value="">(καμία)</option><option value="solid">Μονή</option><option value="double">Διπλή</option><option value="thick">Παχιά</option><option value="dotted">Διάστικτη</option><option value="dashed">Διακεκομμένη</option><option value="wavy">Κυματιστή</option></select></div>
      <div><label>Απόσταση χαρακτήρων (pt)</label><input type="number" id="fdSpacing" step="0.5" value="${parseFloat(ts.letterSpacing) || 0}"></div>
    </div>
    <label>Εφέ</label>
    <div class="checks2">
      ${chk('fdStrike', 'Διακριτή διαγραφή', editor.isActive('strike'))}${chk('fdDStrike', 'Διπλή διακριτή διαγραφή', ts.doubleStrike)}
      ${chk('fdSup', 'Εκθέτης', editor.isActive('superscript'))}${chk('fdSub', 'Δείκτης', editor.isActive('subscript'))}
      ${chk('fdSmall', 'Μικρά κεφαλαία', ts.fontVariant === 'small-caps')}${chk('fdCaps', 'Όλα κεφαλαία', ts.textTransform === 'uppercase')}
      ${chk('fdHidden', 'Κρυφό', ts.hidden)}
    </div>
    <label>Προεπισκόπηση</label><div class="preview" id="fdPrev">Γραφίδα · AaBbΓγΔδ</div>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => {
    d.querySelector('#fdStyle').value = String((cur.italic ? 1 : 0) + (cur.bold ? 2 : 0));
    d.querySelector('#fdUl').value = ulNow;
    const upd = () => {
      const p = d.querySelector('#fdPrev'); const st = +d.querySelector('#fdStyle').value;
      p.style.fontFamily = d.querySelector('#fdFont').value; p.style.fontSize = Math.min(40, +d.querySelector('#fdSize').value * 1.33) + 'px';
      p.style.fontWeight = st & 2 ? 700 : 400; p.style.fontStyle = st & 1 ? 'italic' : 'normal'; p.style.color = d.querySelector('#fdColor').value;
      p.style.letterSpacing = d.querySelector('#fdSpacing').value + 'pt'; p.style.fontVariant = d.querySelector('#fdSmall').checked ? 'small-caps' : 'normal';
      p.style.textTransform = d.querySelector('#fdCaps').checked ? 'uppercase' : 'none';
      const ul = d.querySelector('#fdUl').value; const dec = [];
      if (ul) dec.push('underline'); if (d.querySelector('#fdStrike').checked || d.querySelector('#fdDStrike').checked) dec.push('line-through');
      p.style.textDecorationLine = dec.join(' ') || 'none'; p.style.textDecorationStyle = d.querySelector('#fdDStrike').checked ? 'double' : (ul === 'thick' ? 'solid' : ul || 'solid');
    };
    d.querySelectorAll('input,select').forEach((i) => i.addEventListener('input', upd)); upd();
  });
  if (r !== 'ok') return;
  const st = +$('#fdStyle').value; const ul = $('#fdUl').value;
  let c = ch().setFontFamily($('#fdFont').value.trim() || 'Calibri').setFontSize(+$('#fdSize').value + 'pt').setColor($('#fdColor').value);
  c = st & 2 ? c.setBold() : c.unsetBold(); c = st & 1 ? c.setItalic() : c.unsetItalic();
  c = ul === 'solid' ? c.setUnderline() : c.unsetUnderline();
  c = $('#fdStrike').checked && !$('#fdDStrike').checked ? c.setStrike() : c.unsetStrike();
  c = $('#fdSup').checked ? c.setSuperscript() : c.unsetSuperscript(); c = $('#fdSub').checked ? c.setSubscript() : c.unsetSubscript();
  const sp = +$('#fdSpacing').value;
  c.setMark('textStyle', {
    underlineStyle: ul && ul !== 'solid' ? ul : null, doubleStrike: $('#fdDStrike').checked || null, fontVariant: $('#fdSmall').checked ? 'small-caps' : null,
    textTransform: $('#fdCaps').checked ? 'uppercase' : null, hidden: $('#fdHidden').checked || null, letterSpacing: sp ? sp + 'pt' : null,
  }).run();
};

/* ---------- Διάλογος παραγράφου ---------- */
commands.paragraphDialog = async () => {
  const a = editor.isActive('heading') ? editor.getAttributes('heading') : editor.getAttributes('paragraph');
  const special = a.firstLine > 0 ? 'first' : a.firstLine < 0 ? 'hanging' : '';
  const r = await dialog('Παράγραφος', `
    <div class="grid2">
      <div><label>Στοίχιση</label><select id="pdAlign"><option value="left">Αριστερά</option><option value="center">Στο κέντρο</option><option value="right">Δεξιά</option><option value="justify">Πλήρης</option></select></div>
      <div></div>
      <div><label>Εσοχή αριστερά (cm)</label><input type="number" id="pdLeft" step="0.1" min="0" value="${ptToCm((a.indent || 0) * 36).toFixed(2)}"></div>
      <div><label>Εσοχή δεξιά (cm)</label><input type="number" id="pdRight" step="0.1" min="0" value="${ptToCm(a.indentRight || 0).toFixed(2)}"></div>
      <div><label>Ειδική</label><select id="pdSpecial"><option value="">(καμία)</option><option value="first">Πρώτη γραμμή</option><option value="hanging">Προεξοχή</option></select></div>
      <div><label>Κατά (cm)</label><input type="number" id="pdBy" step="0.1" min="0" value="${ptToCm(Math.abs(a.firstLine || 0)).toFixed(2)}"></div>
      <div><label>Διάστημα πριν (pt)</label><input type="number" id="pdBefore" step="1" min="0" value="${a.spaceBefore ?? 0}"></div>
      <div><label>Διάστημα μετά (pt)</label><input type="number" id="pdAfter" step="1" min="0" value="${a.spaceAfter ?? 8}"></div>
      <div><label>Διάστιχο</label><select id="pdLh"><option value="1">Μονό</option><option value="1.15">1,15</option><option value="1.5">1,5 γραμμές</option><option value="2">Διπλό</option><option value="2.5">2,5</option><option value="3">Τριπλό</option></select></div>
      <div></div>
    </div>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => {
    d.querySelector('#pdAlign').value = a.textAlign || 'left'; d.querySelector('#pdSpecial').value = special; d.querySelector('#pdLh').value = a.lineHeight || '1.15';
  });
  if (r !== 'ok') return;
  const by = cmToPt(+$('#pdBy').value); const sp = $('#pdSpecial').value;
  ch().setTextAlign($('#pdAlign').value).setParagraphSpacing({
    indent: cmToPt(+$('#pdLeft').value) / 36, indentRight: cmToPt(+$('#pdRight').value) || null,
    firstLine: sp === 'first' ? by : sp === 'hanging' ? -by : null, spaceBefore: +$('#pdBefore').value, spaceAfter: +$('#pdAfter').value, lineHeight: $('#pdLh').value,
  }).run();
};
for (const [id, fn] of [['#indLeft', (v) => ({ indent: cmToPt(v) / 36 })], ['#indRight', (v) => ({ indentRight: cmToPt(v) || null })], ['#spBefore', (v) => ({ spaceBefore: v })], ['#spAfter', (v) => ({ spaceAfter: v })]]) {
  $(id).addEventListener('change', (e) => { const v = parseFloat(String(e.target.value).replace(',', '.')) || 0; ch().setParagraphSpacing(fn(v)).run(); });
}

/* ---------- Κεντρική: λοιπές εντολές ---------- */
Object.assign(commands, {
  pastePlain: async () => { try { const t = await navigator.clipboard.readText(); ch().insertContent(t.split(/\r?\n/).map((l) => ({ type: 'paragraph', content: l ? [{ type: 'text', text: l }] : [] }))).run(); } catch { toast('Χρησιμοποίησε Ctrl+Shift+V.'); } },
  selectAll: () => ch().selectAll().run(),
  sort: async () => {
    const { state: st } = editor; const { $from, $to } = st.selection;
    const depth = Math.max(0, Math.min($from.depth, $to.depth) - 1); const parent = $from.node(depth);
    if (!parent) return;
    const start = $from.index(depth); const end = Math.min($to.index(depth), parent.childCount - 1);
    if (end <= start) return toast('Επίλεξε τις παραγράφους που θέλεις να ταξινομήσεις.');
    const r = await dialog('Ταξινόμηση κειμένου', `<label>Σειρά</label><select id="srtDir"><option value="asc">Αύξουσα (Α → Ω, 0 → 9)</option><option value="desc">Φθίνουσα (Ω → Α, 9 → 0)</option></select>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
    if (r !== 'ok') return;
    const kids = []; for (let i = start; i <= end; i++) kids.push(parent.child(i));
    const dir = $('#srtDir').value === 'desc' ? -1 : 1;
    kids.sort((x, y) => dir * x.textContent.localeCompare(y.textContent, 'el', { numeric: true, sensitivity: 'base' }));
    const from = $from.posAtIndex(start, depth); const to = $to.posAtIndex(end + 1, depth);
    editor.view.dispatch(st.tr.replaceWith(from, to, kids));
  },
  readAloud: () => {
    const synth = window.speechSynthesis;
    if (!synth) return toast('Η ανάγνωση φωναχτά δεν υποστηρίζεται σε αυτό το σύστημα.', null, true);
    if (synth.speaking) { synth.cancel(); return toast('Η ανάγνωση σταμάτησε.'); }
    const { from, to, empty } = editor.state.selection;
    const text = empty ? editor.state.doc.textBetween(from, editor.state.doc.content.size, '\n') : editor.state.doc.textBetween(from, to, '\n');
    if (!text.trim()) return toast('Δεν υπάρχει κείμενο για ανάγνωση.');
    const u = new SpeechSynthesisUtterance(text.slice(0, 30000));
    const lang = state.lang === 'en' ? 'en' : state.lang || 'el';
    u.lang = lang === 'el' ? 'el-GR' : lang;
    const v = synth.getVoices().find((x) => x.lang?.toLowerCase().startsWith(lang));
    if (v) u.voice = v; else if (lang === 'el') toast('Δεν βρέθηκε ελληνική φωνή. Μπορείς να την προσθέσεις από τις Ρυθμίσεις των Windows → Ώρα & γλώσσα → Ομιλία.');
    synth.speak(u);
    toast('Ανάγνωση… Πάτησε ξανά «Ανάγνωση φωναχτά» για διακοπή.');
  },
});

/* ---------- Εισαγωγή ---------- */
function insertCover(kind) {
  const today = new Date().toLocaleDateString('el-GR', { day: 'numeric', month: 'long', year: 'numeric' });
  const user = escHtml(store.get('user', 'Χρήστης'));
  const html = {
    classic: `<p style="margin-top:160pt" class="doc-title-style">Τίτλος εγγράφου</p><p data-pstyle="subtitle" class="ps-subtitle">Υπότιτλος εγγράφου</p><p data-border="top" class="pb-top" style="margin-top:220pt">${user}</p><p>${today}</p>`,
    modern: `<div data-textbox data-box-style="accent"><p style="margin-top:40pt"><span style="font-size:40pt"><strong>Τίτλος εγγράφου</strong></span></p><p><span style="font-size:16pt">Υπότιτλος ή σύντομη περιγραφή</span></p><p style="margin-top:20pt">${user} · ${today}</p></div>`,
    bold: `<p style="text-align:center;margin-top:180pt"><span style="font-size:48pt;font-family:Georgia" data-effect="gradient"><strong>ΤΙΤΛΟΣ</strong></span></p><p style="text-align:center"><span style="font-size:16pt;letter-spacing:4pt">ΥΠΟΤΙΤΛΟΣ ΕΓΓΡΑΦΟΥ</span></p><p style="text-align:center;margin-top:200pt">${user}<br>${today}</p>`,
  }[kind];
  editor.chain().focus().insertContentAt(0, html + '<div class="page-break"></div>').run();
  $('#canvas').scrollTop = 0; layoutPageBreaks(editor);
}
Object.assign(commands, {
  blankPage: () => { ch().insertContent([{ type: 'pageBreak' }, { type: 'paragraph' }, { type: 'pageBreak' }]).run(); layoutPageBreaks(editor); },
  tableDialog: async () => {
    closeMenus();
    const r = await dialog('Εισαγωγή πίνακα', `<div class="grid2"><div><label>Αριθμός στηλών</label><input type="number" id="tdCols" min="1" max="30" value="3"></div><div><label>Αριθμός γραμμών</label><input type="number" id="tdRows" min="1" max="200" value="3"></div></div>
      <div class="checks2"><label><input type="checkbox" id="tdHead" checked> Γραμμή κεφαλίδων</label></div>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
    if (r === 'ok') ch().insertTable({ rows: Math.max(1, +$('#tdRows').value), cols: Math.max(1, +$('#tdCols').value), withHeaderRow: $('#tdHead').checked }).run();
  },
  textToTable: () => {
    closeMenus();
    const { from, to, empty } = editor.state.selection;
    if (empty) return toast('Επίλεξε πρώτα τις γραμμές κειμένου (χωρισμένες με Tab, ; ή ,).');
    const lines = editor.state.doc.textBetween(from, to, '\n').split('\n').filter((l) => l.trim());
    const sep = lines.some((l) => l.includes('\t')) ? '\t' : lines.some((l) => l.includes(';')) ? ';' : ',';
    const rows = lines.map((l) => l.split(sep).map((c) => c.trim()));
    const cols = Math.max(...rows.map((r) => r.length));
    const html = '<table><tbody>' + rows.map((r) => '<tr>' + Array.from({ length: cols }, (_, i) => `<td><p>${escHtml(r[i] || '')}</p></td>`).join('') + '</tr>').join('') + '</tbody></table>';
    ch().deleteSelection().insertContent(html).run();
  },
  bookmark: async () => {
    const r = await dialog('Σελιδοδείκτης', '<label>Όνομα σελιδοδείκτη (χωρίς κενά)</label><input type="text" id="bmName">', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Προσθήκη', value: 'ok', primary: true }]);
    const n = ($('#bmName')?.value || '').trim().replace(/\s+/g, '_');
    if (r === 'ok' && n) { ch().insertContent({ type: 'bookmark', attrs: { name: n } }).run(); toast(`Ο σελιδοδείκτης «${escHtml(n)}» προστέθηκε. Μπορείς να βάλεις σύνδεσμο προς αυτόν με «#bm-${escHtml(n)}».`); }
  },
  dropCap: () => { const on = editor.getAttributes('paragraph').dropCap; ch().updateAttributes('paragraph', { dropCap: !on }).run(); },
  signature: async () => {
    const r = await dialog('Γραμμή υπογραφής', `<label>Ονοματεπώνυμο</label><input type="text" id="sgName" value="${escHtml(store.get('user', ''))}"><label>Τίτλος / ιδιότητα</label><input type="text" id="sgTitle">`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
    if (r !== 'ok') return;
    ch().insertContent(`<p style="margin-top:30pt">✕ ________________________________</p><p style="margin-bottom:0"><strong>${escHtml($('#sgName').value)}</strong></p><p>${escHtml($('#sgTitle').value)}</p>`).run();
  },
  dateTime: async () => {
    const d = new Date();
    const fmts = [d.toLocaleDateString('el-GR'), d.toLocaleDateString('el-GR', { day: 'numeric', month: 'long', year: 'numeric' }), d.toLocaleDateString('el-GR', { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' }),
      d.toLocaleDateString('el-GR', { month: 'long', year: 'numeric' }), d.toLocaleString('el-GR'), d.toLocaleTimeString('el-GR', { hour: '2-digit', minute: '2-digit' }), d.toISOString().slice(0, 10)];
    const r = await dialog('Ημερομηνία & ώρα', `<label>Διαθέσιμες μορφές</label><select id="dtFmt" size="7" style="height:auto">${fmts.map((f, i) => `<option value="${i}" ${i === 1 ? 'selected' : ''}>${escHtml(f)}</option>`).join('')}</select>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
    if (r === 'ok') ch().insertContent(fmts[+$('#dtFmt').value]).run();
  },
  columnBreak: () => ch().insertContent({ type: 'columnBreak' }).run(),
  lineBreak: () => ch().setHardBreak().run(),
  equation: () => editEquation(),
});
async function editEquation(pos = null, latex = '') {
  closeMenus();
  const r = await dialog(pos == null ? 'Νέα εξίσωση' : 'Επεξεργασία εξίσωσης', `
    <label>Εξίσωση (σε μορφή LaTeX)</label><textarea id="eqTex" style="height:70px;font-family:Consolas,monospace">${escHtml(latex || 'x = \\frac{-b \\pm \\sqrt{b^2-4ac}}{2a}')}</textarea>
    <div class="chips">${[['x^{2}', 'x²'], ['x_{i}', 'xᵢ'], ['\\frac{a}{b}', 'α/β'], ['\\sqrt{x}', '√'], ['\\sum_{i=1}^{n}', '∑'], ['\\int_{a}^{b}', '∫'], ['\\pi', 'π'], ['\\alpha', 'α'], ['\\beta', 'β'], ['\\infty', '∞'], ['\\leq', '≤'], ['\\geq', '≥'], ['\\neq', '≠'], ['\\pm', '±'], ['\\cdot', '·'], ['\\rightarrow', '→']]
    .map(([t, l]) => `<button type="button" class="pill sm" data-tex="${escHtml(t)}">${l}</button>`).join('')}</div>
    <label>Προεπισκόπηση</label><div class="preview" id="eqPrev"></div>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: pos == null ? 'Εισαγωγή' : 'Ενημέρωση', value: 'ok', primary: true }], async (d) => {
    const temml = (await import('temml')).default;
    const ta = d.querySelector('#eqTex');
    const upd = () => { try { d.querySelector('#eqPrev').innerHTML = temml.renderToString(ta.value, { displayMode: true, throwOnError: false }); } catch { d.querySelector('#eqPrev').textContent = '…'; } };
    ta.addEventListener('input', upd); upd();
    d.querySelectorAll('[data-tex]').forEach((b) => b.addEventListener('click', () => { const s = ta.selectionStart; ta.value = ta.value.slice(0, s) + b.dataset.tex + ta.value.slice(ta.selectionEnd); ta.focus(); upd(); }));
  });
  const tex = ($('#eqTex')?.value || '').trim();
  if (r !== 'ok' || !tex) return;
  if (pos == null) ch().insertContent({ type: 'equation', attrs: { latex: tex } }).run();
  else editor.chain().focus().command(({ tr }) => { tr.setNodeMarkup(pos, undefined, { latex: tex }); return true; }).run();
}
editor.on('editEquation', ({ pos, latex }) => editEquation(pos, latex));

/* ---------- Σχεδίαση εγγράφου ---------- */
const THEMES = {
  grafida: { name: 'Γραφίδα', h1: '#1e3a8a', h2: '#1d4ed8', h3: '#374151', accent: '#1f6feb', sw: ['#1e3a8a', '#1f6feb', '#93c5fd', '#f59e0b'] },
  office: { name: 'Κλασικό', h1: '#2f5496', h2: '#2f5496', h3: '#1f3763', accent: '#4472c4', sw: ['#2f5496', '#4472c4', '#ed7d31', '#a5a5a5'] },
  forest: { name: 'Δάσος', h1: '#166534', h2: '#15803d', h3: '#14532d', accent: '#16a34a', sw: ['#14532d', '#16a34a', '#84cc16', '#a16207'] },
  ocean: { name: 'Ωκεανός', h1: '#0e7490', h2: '#0891b2', h3: '#155e75', accent: '#06b6d4', sw: ['#164e63', '#0891b2', '#22d3ee', '#0ea5e9'] },
  sunset: { name: 'Ηλιοβασίλεμα', h1: '#c2410c', h2: '#ea580c', h3: '#9a3412', accent: '#f97316', sw: ['#9a3412', '#ea580c', '#fbbf24', '#e11d48'] },
  rose: { name: 'Τριαντάφυλλο', h1: '#be185d', h2: '#db2777', h3: '#9d174d', accent: '#ec4899', sw: ['#9d174d', '#db2777', '#f9a8d4', '#7c3aed'] },
  mono: { name: 'Μονόχρωμο', h1: '#111827', h2: '#374151', h3: '#4b5563', accent: '#374151', sw: ['#111827', '#4b5563', '#9ca3af', '#e5e7eb'] },
};

function applyDesign() {
  const d = state.page.design || (state.page.design = defaultPage().design);
  const t = THEMES[d.theme] || THEMES.grafida;
  const el = editor.view.dom;
  el.style.setProperty('--h1', t.h1); el.style.setProperty('--h2', t.h2); el.style.setProperty('--h3', t.h3); el.style.setProperty('--doc-accent', t.accent);
  if (d.bodyFont) el.style.setProperty('--doc-font', `"${d.bodyFont}", Calibri, sans-serif`); else el.style.removeProperty('--doc-font');
  if (d.headFont) el.style.setProperty('--doc-head-font', `"${d.headFont}", "Calibri Light", sans-serif`); else el.style.removeProperty('--doc-head-font');
  el.style.fontSize = (d.bodySize || 11) + 'pt';
  const [after, lh] = (d.pspace || '8|1.15').split('|');
  el.style.setProperty('--p-after', after + 'pt'); el.style.setProperty('--p-lh', lh);
  $$('.theme-card').forEach((c) => c.classList.toggle('on', c.dataset.themeId === d.theme));
  document.body.classList.toggle('line-numbers', !!d.lineNumbers);
  document.body.classList.toggle('hyphenate', !!d.hyphen);
  // φόντο ανά σελίδα: χρώμα, περίγραμμα, υδατογράφημα
  const pd = pageDims(); const stride = pd.h + 28;
  el.style.backgroundColor = d.pageColor || '';
  if (d.wm || d.pageBorder) {
    const bc = { thin: ['#555', 1, ''], thick: ['#333', 4, ''], double: ['#444', 1, 'double'], dashed: ['#666', 1.5, '6 4'], accent: [t.accent, 3, ''] }[d.pageBorder];
    let svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${pd.w}" height="${stride}">`;
    if (bc) {
      const inset = 24;
      svg += `<rect x="${inset}" y="${inset}" width="${pd.w - 2 * inset}" height="${pd.h - 2 * inset}" fill="none" stroke="${bc[0]}" stroke-width="${bc[1]}" ${bc[2] && bc[2] !== 'double' ? `stroke-dasharray="${bc[2]}"` : ''}/>`;
      if (bc[2] === 'double') svg += `<rect x="${inset + 4}" y="${inset + 4}" width="${pd.w - 2 * inset - 8}" height="${pd.h - 2 * inset - 8}" fill="none" stroke="${bc[0]}" stroke-width="1"/>`;
    }
    if (d.wm) svg += `<text x="${pd.w / 2}" y="${pd.h / 2}" transform="rotate(-40 ${pd.w / 2} ${pd.h / 2})" text-anchor="middle" dominant-baseline="middle" font-family="Calibri, sans-serif" font-weight="600" font-size="${Math.min(110, (pd.w * 1.2) / Math.max(4, d.wm.length))}" fill="rgba(140,140,150,.22)">${escHtml(d.wm)}</text>`;
    svg += '</svg>';
    el.style.backgroundImage = `url("${svgToDataUrl(svg)}")`;
    el.classList.add('has-page-bg');
  } else { el.style.backgroundImage = ''; el.classList.remove('has-page-bg'); }
  $('#wmPrint').innerHTML = d.wm ? `<span>${escHtml(d.wm)}</span>` : '';
  $$('[data-cmd="lineNumbers"]').forEach((b) => b.classList.toggle('on', !!d.lineNumbers));
  $$('[data-cmd="hyphenation"]').forEach((b) => b.classList.toggle('on', !!d.hyphen));
}
Object.assign(commands, {
  lineNumbers: () => { state.page.design.lineNumbers = !state.page.design.lineNumbers; applyDesign(); setDirty(true); },
  hyphenation: () => { state.page.design.hyphen = !state.page.design.hyphen; applyDesign(); setDirty(true); },
  pageSetupDialog: async () => {
    closeMenus();
    const cur = ptToCm(pageDims().m * 0.75);
    const r = await dialog('Διαμόρφωση σελίδας', `<div class="grid2">
      <div><label>Περιθώρια (cm, όλες οι πλευρές)</label><input type="number" id="psM" step="0.1" min="0.5" max="8" value="${cur.toFixed(2)}"></div>
      <div><label>Προσανατολισμός</label><select id="psO"><option value="portrait">Κατακόρυφος</option><option value="landscape">Οριζόντιος</option></select></div>
      <div><label>Μέγεθος χαρτιού</label><select id="psS">${Object.keys(PAGE_SIZES).map((k) => `<option>${k}</option>`).join('')}</select></div></div>`,
    [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => { d.querySelector('#psO').value = state.page.orientation; d.querySelector('#psS').value = state.page.size; });
    if (r !== 'ok') return;
    state.page.margins = 'custom'; state.page.custom = Math.round((cmToPt(+$('#psM').value) / 0.75)); state.page.orientation = $('#psO').value; state.page.size = $('#psS').value;
    applyPage(); setDirty(true);
  },
});

/* ---------- Εικόνα ---------- */
Object.assign(commands, {
  imgAlignLeft: () => ch().updateAttributes('image', { align: null }).run(),
  imgAlignCenter: () => ch().updateAttributes('image', { align: 'center' }).run(),
  imgAlignRight: () => ch().updateAttributes('image', { align: 'right' }).run(),
  imgReset: () => ch().updateAttributes('image', { width: null, height: null }).run(),
  imgAlt: async () => {
    const n = editor.state.selection.node; if (!n) return;
    const r = await dialog('Εναλλακτικό κείμενο', `<p class="muted small">Περίγραψε την εικόνα για άτομα με προβλήματα όρασης.</p><textarea id="altT">${escHtml(n.attrs.alt || '')}</textarea>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
    if (r === 'ok') ch().updateAttributes('image', { alt: $('#altT').value.trim() || null }).run();
  },
  imgReplace: async () => { const src = await P.pickImage(); if (src) ch().updateAttributes('image', { src }).run(); },
});

/* ---------- Αναφορές ---------- */
Object.assign(commands, {
  updateToc: () => { editor.view.dispatch(editor.state.tr.setMeta('tocRefresh', true)); toast('Ο πίνακας περιεχομένων ενημερώθηκε.'); },
  addTextLevel: async () => {
    const r = await dialog('Προσθήκη κειμένου στον πίνακα περιεχομένων', `<select id="atl"><option value="0">Να μην εμφανίζεται στον πίνακα</option><option value="1">Επίπεδο 1</option><option value="2">Επίπεδο 2</option><option value="3">Επίπεδο 3</option></select>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
    if (r !== 'ok') return; const l = +$('#atl').value;
    if (l) ch().setHeading({ level: l }).run(); else ch().setParagraph().run();
  },
  endnote: async () => {
    const r = await dialog('Σημείωση τέλους', '<textarea id="fnText" placeholder="Κείμενο σημείωσης…"></textarea>', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Εισαγωγή', value: 'ok', primary: true }]);
    const text = ($('#fnText')?.value || '').trim();
    if (r === 'ok' && text) ch().insertContent({ type: 'footnote', attrs: { text } }).run();
  },
  nextFootnote: () => {
    const pos = editor.state.selection.from; let target = null; let first = null;
    editor.state.doc.descendants((n, p) => { if (n.type.name === 'footnote') { if (first == null) first = p; if (target == null && p > pos) target = p; } });
    const t = target ?? first; if (t == null) return toast('Δεν υπάρχουν υποσημειώσεις.');
    gotoPos(t + 1);
  },
  citation: async () => {
    const sources = collectSources(editor.state.doc);
    const r = await dialog('Εισαγωγή παραπομπής', `
      ${sources.length ? `<label>Υπάρχουσα πηγή</label><select id="ciSrc"><option value="">— Νέα πηγή —</option>${sources.map((s, i) => `<option value="${i}">${escHtml(bibEntry(s))}</option>`).join('')}</select>` : ''}
      <div class="grid2"><div><label>Συγγραφέας</label><input type="text" id="ciA" placeholder="π.χ. Παπαδόπουλος, Γ."></div><div><label>Έτος</label><input type="text" id="ciY" placeholder="2024"></div></div>
      <label>Τίτλος</label><input type="text" id="ciT"><label>Εκδότης / περιοδικό / ιστότοπος</label><input type="text" id="ciP">`,
    [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Εισαγωγή', value: 'ok', primary: true }]);
    if (r !== 'ok') return;
    const sel = $('#ciSrc')?.value;
    const attrs = sel ? sources[+sel] : { author: $('#ciA').value.trim(), year: $('#ciY').value.trim(), title: $('#ciT').value.trim(), publisher: $('#ciP').value.trim() };
    if (!attrs.author && !attrs.title) return;
    ch().insertContent({ type: 'citation', attrs }).run();
  },
  manageSources: () => {
    const s = collectSources(editor.state.doc);
    dialog('Πηγές του εγγράφου', s.length ? `<table class="src"><tr><th>Συγγραφέας</th><th>Έτος</th><th>Τίτλος</th><th>Εκδότης</th></tr>${s.map((x) => `<tr><td>${escHtml(x.author)}</td><td>${escHtml(x.year)}</td><td>${escHtml(x.title)}</td><td>${escHtml(x.publisher)}</td></tr>`).join('')}</table>` : '<p class="muted">Δεν υπάρχουν πηγές ακόμα. Χρησιμοποίησε «Εισαγωγή παραπομπής».</p>', [{ label: 'Κλείσιμο', value: 'ok', primary: true }]);
  },
  bibliography: () => ch().insertContent({ type: 'bibliography' }).run(),
  tableOfFigures: () => ch().insertContent({ type: 'tableOfFigures' }).run(),
  caption: async () => {
    const isImg = editor.state.selection.node?.type.name === 'image';
    const r = await dialog('Λεζάντα', `<div class="grid2"><div><label>Ετικέτα</label><select id="cpK"><option value="figure">Εικόνα</option><option value="table">Πίνακας</option><option value="equation">Εξίσωση</option></select></div><div></div></div>
      <label>Κείμενο λεζάντας</label><input type="text" id="cpT" placeholder="π.χ. Διάγραμμα πωλήσεων">`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => { d.querySelector('#cpK').value = inTable() ? 'table' : 'figure'; });
    if (r !== 'ok') return;
    const { $to } = editor.state.selection;
    let pos = isImg ? editor.state.selection.to : $to.after(1);
    if (inTable()) { for (let dd = $to.depth; dd > 0; dd--) if ($to.node(dd).type.name === 'table') { pos = $to.after(dd); break; } }
    editor.chain().focus().insertContentAt(pos, { type: 'paragraph', attrs: { caption: $('#cpK').value }, content: $('#cpT').value.trim() ? [{ type: 'text', text: $('#cpT').value.trim() }] : [] }).run();
  },
});

/* ---------- Αναθεώρηση ---------- */
function commentList() { return listComments(editor.state.doc); }
Object.assign(commands, {
  deleteComment: () => {
    const m = editor.state.selection.$from.marks().find((x) => x.type.name === 'comment');
    const id = m?.attrs.id || state.activeComment;
    if (!id) return toast('Τοποθέτησε τον κέρσορα σε σχολιασμένο κείμενο.');
    updateComment(editor, id, null); state.activeComment = null; renderComments();
  },
  nextComment: () => { const l = commentList(); if (!l.length) return toast('Δεν υπάρχουν σχόλια.'); const p = editor.state.selection.to; const c = l.find((x) => x.from > p) || l[0]; state.activeComment = c.id; $('#commentsPane').hidden = false; gotoPos(c.from); renderComments(); },
  prevComment: () => { const l = commentList(); if (!l.length) return toast('Δεν υπάρχουν σχόλια.'); const p = editor.state.selection.from; const c = [...l].reverse().find((x) => x.to < p) || l[l.length - 1]; state.activeComment = c.id; $('#commentsPane').hidden = false; gotoPos(c.from); renderComments(); },
  accessibility: () => {
    const issues = [];
    let lastLevel = 0; let imgs = 0;
    editor.state.doc.descendants((n, pos) => {
      if (n.type.name === 'image') { imgs++; if (!n.attrs.alt) issues.push({ pos, text: `Η εικόνα ${imgs} δεν έχει εναλλακτικό κείμενο.` }); }
      if (n.type.name === 'heading') {
        if (!n.textContent.trim()) issues.push({ pos, text: 'Κενή επικεφαλίδα.' });
        if (n.attrs.level > lastLevel + 1) issues.push({ pos, text: `Παράλειψη επιπέδου επικεφαλίδας (από ${lastLevel || '—'} σε ${n.attrs.level}).` });
        lastLevel = n.attrs.level;
      }
      if (n.type.name === 'table') { const first = n.firstChild; if (first && !first.firstChild?.type.name.includes('Header')) issues.push({ pos, text: 'Πίνακας χωρίς γραμμή κεφαλίδων.' }); }
      if (n.isText && n.marks.some((m) => m.type.name === 'link') && /^(εδώ|here|πατήστε εδώ|click here)$/i.test(n.text.trim())) issues.push({ pos, text: `Σύνδεσμος με μη περιγραφικό κείμενο: «${n.text}».` });
    });
    dialog('Έλεγχος προσβασιμότητας', `<div class="issues">${issues.length ? issues.map((i, k) => `<div class="issue" data-goto="${i.pos}">${k + 1}. ${escHtml(i.text)}</div>`).join('') : '<div class="issue ok">✓ Δεν βρέθηκαν προβλήματα προσβασιμότητας.</div>'}</div>`, [{ label: 'Κλείσιμο', value: 'ok', primary: true }],
      (d) => d.querySelectorAll('[data-goto]').forEach((x) => x.addEventListener('click', () => { d.close(); gotoPos(+x.dataset.goto + 1); })));
  },
  compare: async () => {
    const r = await dialog('Σύγκριση εγγράφων', '<p>Διάλεξε την <b>αναθεωρημένη</b> έκδοση. Οι διαφορές από το τρέχον έγγραφο θα εμφανιστούν ως παρακολουθούμενες αλλαγές σε νέο έγγραφο.</p>', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Επιλογή αρχείου…', value: 'ok', primary: true }]);
    if (r !== 'ok') return;
    const f = await P.openFile(); if (!f) return;
    let html;
    const ext = f.name.split('.').pop().toLowerCase();
    if (['docx', 'docm', 'dotx'].includes(ext)) html = (await (await import('./docx-import.js')).docxToHtml(f.data)).html;
    else if (ext === 'doc') html = (await import('./doc-import.js')).docToHtml(f.data);
    else html = new TextDecoder().decode(f.data).split(/\r?\n/).map((l) => `<p>${escHtml(l)}</p>`).join('');
    const tmp = document.createElement('div'); tmp.innerHTML = html;
    const paras = (root) => [...root.querySelectorAll('p,h1,h2,h3,h4,h5,h6,li')].filter((e) => !e.querySelector('p')).map((e) => e.textContent);
    const A = editor.getText({ blockSeparator: '\n' }); const B = paras(tmp).join('\n');
    const parts = diffWords(A, B);
    const author = escHtml(P.baseName(f.name));
    const out = [];
    let line = '';
    for (const part of parts) {
      const segs = part.s.split('\n');
      segs.forEach((seg, i) => {
        if (i > 0) { out.push(`<p>${line}</p>`); line = ''; }
        if (!seg) return;
        const t = escHtml(seg);
        line += part.t === 'eq' ? t : part.t === 'ins' ? `<ins data-track data-author="${author}">${t}</ins>` : `<del data-track data-author="Αρχικό">${t}</del>`;
      });
    }
    if (line) out.push(`<p>${line}</p>`);
    if (!(await confirmDiscard())) return;
    setDocContent(out.join('')); setDocName('Σύγκριση.docx', null); setDirty(true);
    const n = listChanges(editor.state.doc).length;
    toast(`Η σύγκριση ολοκληρώθηκε: ${n} αλλαγές. Χρησιμοποίησε «Αποδοχή» / «Απόρριψη» για να τις επεξεργαστείς.`);
    selectTab('review');
  },
  protect: () => setMode(editor.isEditable ? 'view' : 'edit'),
});
function setMode(m) {
  state.mode = m;
  editor.setEditable(m !== 'view');
  const tc = editor.storage.trackChanges;
  if (m === 'review' && !tc.enabled) commands.trackToggle();
  if (m === 'edit' && tc.enabled) commands.trackToggle();
  document.body.classList.toggle('readonly', m === 'view');
  $('#modeLabel').textContent = { edit: 'Επεξεργασία', review: 'Αναθεώρηση', view: 'Προβολή' }[m];
  $('#stProtect').hidden = m !== 'view';
  $$('[data-cmd="protect"]').forEach((b) => b.classList.toggle('on', m === 'view'));
  const pl = $('#protectBtn span'); if (pl) pl.textContent = m === 'view' ? 'Κατάργηση περιορισμού' : 'Περιορισμός επεξεργασίας';
}

/* ---------- Προβολή ---------- */
function setView(v) {
  document.body.classList.toggle('web-layout', v === 'web');
  document.body.classList.toggle('read-mode', v === 'read');
  $$('[data-view]').forEach((b) => b.classList.toggle('on', b.dataset.view === (v === 'read' ? 'print' : v)));
  if (v === 'read') toast('Λειτουργία ανάγνωσης. Πάτησε Esc για επιστροφή.');
  setTimeout(() => { setZoom(state.zoom); refreshStatus(); }, 50);
}
Object.assign(commands, {
  readMode: () => setView(document.body.classList.contains('read-mode') ? 'print' : 'read'),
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
$('#chkRuler').addEventListener('change', (e) => { $('#rulerWrap').hidden = !e.target.checked; store.set('ruler', e.target.checked); });
$('#chkGrid').addEventListener('change', (e) => document.body.classList.toggle('gridlines', e.target.checked));
$('#chkNav').addEventListener('change', (e) => { $('#navPane').hidden = !e.target.checked; if (e.target.checked) renderNav(); });
$('#navSearch').addEventListener('keydown', (e) => { if (e.key === 'Enter') { $('#findInput').value = e.target.value; openFind(false); } });

/* ---------- Πίνακας: στυλ ---------- */
const TSTYLES = { grid: ['#fff', '#fff', '#fff', '#fff'], plain: ['transparent', 'transparent', 'transparent', 'transparent'], header: ['#1f6feb', '#fff', '#fff', '#fff'], banded: ['#1f6feb', '#dbeafe', '#fff', '#dbeafe'], minimal: ['#e5e7eb', '#fff', '#fff', '#fff'], dark: ['#1f2937', '#f3f4f6', '#fff', '#f3f4f6'] };
$('#tableStyles').innerHTML = Object.entries(TSTYLES).map(([k, c]) => `<button class="tstyle" data-tstyle="${k}" title="${k}">${c.map((x) => `<i style="background:${x};${k === 'grid' ? 'outline:1px solid #9ca3af' : ''}"></i>`).join('')}</button>`).join('');

/* ---------- Αρχείο: πληροφορίες, εξαγωγή, κλείσιμο ---------- */
function renderInfo() {
  const p = state.page.props || (state.page.props = defaultPage().props);
  const cc = editor.storage.characterCount;
  const field = (k, label) => `<span>${label}</span><input data-prop="${k}" value="${escHtml(p[k] || '')}">`;
  $('#infoGrid').innerHTML = field('title', 'Τίτλος') + field('subject', 'Θέμα') + field('author', 'Συντάκτης') + field('keywords', 'Λέξεις-κλειδιά') + field('description', 'Σχόλια')
    + `<span>Σελίδες</span><b>${pageCount()}</b><span>Λέξεις</span><b>${cc.words().toLocaleString('el-GR')}</b><span>Χαρακτήρες</span><b>${cc.characters().toLocaleString('el-GR')}</b>`
    + `<span>Τοποθεσία</span><b>${escHtml(state.path || '(δεν έχει αποθηκευτεί)')}</b>`;
  $$('#infoGrid [data-prop]').forEach((i) => i.addEventListener('change', () => { p[i.dataset.prop] = i.value; setDirty(true); }));
}
async function exportAs(ext) {
  if (ext === 'pdf') { closeBackstage(); return setTimeout(() => window.print(), 150); }
  const base = state.name.replace(/\.[^.]+$/, '') || 'Έγγραφο';
  const name = `${base}.${ext}`;
  const bytes = await serialize(name);
  let path = null;
  if (P.isDesktop) {
    path = await (await import('@tauri-apps/plugin-dialog')).save({ defaultPath: name, filters: SAVE_FILTERS.filter((f) => f.extensions.includes(ext)) });
    if (!path) return;
  }
  const saved = await P.saveFile(bytes, { path, suggestedName: name });
  if (saved) toast(`Η εξαγωγή ολοκληρώθηκε: ${escHtml(P.baseName(saved))}`);
}
commands.closeDoc = () => newDoc();

/* ---------- Γραμμή τίτλου ---------- */
$('#autoSaveTop').checked = store.get('autoSave', true);
$('#autoSaveTop').addEventListener('change', (e) => { store.set('autoSave', e.target.checked); if (e.target.checked && !state.path && P.isDesktop) save(); });
function refreshUser() { const u = store.get('user', 'Χρήστης'); $('#userAvatar').textContent = (u.trim()[0] || 'Χ').toUpperCase(); $('#userAvatar').title = u; }
refreshUser();
$('#userName').addEventListener('change', refreshUser);

/* ---------- Ctrl+κλικ σε σύνδεσμο ---------- */
editor.view.dom.addEventListener('click', (e) => {
  const a = e.target.closest('a[href]');
  if (!a || !(e.ctrlKey || e.metaKey)) return;
  e.preventDefault();
  const href = a.getAttribute('href');
  if (href.startsWith('#')) document.getElementById(href.slice(1))?.scrollIntoView({ block: 'center', behavior: 'smooth' });
  else window.open(href, '_blank', 'noopener');
});

/* ---------- Επιπλέον συντομεύσεις ---------- */
document.addEventListener('keydown', (e) => {
  const mod = e.ctrlKey || e.metaKey;
  if (e.key === 'Escape' && document.body.classList.contains('read-mode')) return setView('print');
  if (!mod) return;
  const k = e.key.toLowerCase();
  if (e.altKey && ['1', '2', '3'].includes(e.key)) { e.preventDefault(); return applyStyle('h' + e.key); }
  if (e.shiftKey && k === 'n') { e.preventDefault(); e.stopPropagation(); return applyStyle('p'); }
  if (e.shiftKey && k === 'v') { e.preventDefault(); e.stopPropagation(); return commands.pastePlain(); }
  if (!e.shiftKey && !e.altKey && k === 'd') { e.preventDefault(); return commands.fontDialog(); }
  if (k === ' ' && !e.shiftKey) { e.preventDefault(); return ch().unsetAllMarks().run(); }
  if (e.shiftKey && (k === '8' || e.key === '*')) { e.preventDefault(); return commands.showMarks(); }
}, true);

loadFonts();

/* =====================================================================
   v1.2: Claude, υπαγόρευση, χάρακες, SmartArt, γρήγορα τμήματα, θέματα,
   αναφορές, στοιχεία αλληλογραφίας, αναθεώρηση, προβολή, επιλογές
   ===================================================================== */
Object.assign(commands, {
  quickPartsMenu: () => { renderQuickParts(); toggleMenu('#quickPartsMenu'); },
  docThemesMenu: () => toggleMenu('#docThemesMenu'), colorsMenu: () => toggleMenu('#colorsMenu'),
  tocMenu: () => toggleMenu('#tocMenu'), fnNavMenu: () => toggleMenu('#fnNavMenu'), bibMenu: () => toggleMenu('#bibMenu'),
  citationMenu: () => { renderCitationMenu(); toggleMenu('#citationMenu'); },
  mergeStartMenu: () => toggleMenu('#mergeStartMenu'), recipientsMenu: () => toggleMenu('#recipientsMenu'),
  mergeFieldMenu: () => { renderMergeFieldMenu(); toggleMenu('#mergeFieldMenu'); }, finishMenu: () => toggleMenu('#finishMenu'),
  translateMenu: () => toggleMenu('#translateMenu'), markupMenu: () => toggleMenu('#markupMenu'), compareMenu: () => toggleMenu('#compareMenu'),
  immersiveMenu: () => toggleMenu('#immersiveMenu'),
});

/* ---------- Κατακόρυφος χάρακας ---------- */
function drawVRuler() {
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
const _setZoom = setZoom;
setZoom = function (z) { _setZoom(z); drawVRuler(); };
editor.on('update', () => { clearTimeout(drawVRuler.t); drawVRuler.t = setTimeout(drawVRuler, 300); });
$('#chkRuler').addEventListener('change', (e) => { $('#vrulerWrap').hidden = !e.target.checked; });
$('#vrulerWrap').hidden = !store.get('ruler', true);

/* ---------- Υπαγόρευση ---------- */
commands.dictate = async () => {
  editor.commands.focus();
  if (P.isDesktop) {
    try { const { invoke } = await import('@tauri-apps/api/core'); await invoke('start_dictation'); toast('Μίλησε τώρα· το κείμενο γράφεται στο σημείο του κέρσορα. (Συντόμευση: Win+H)'); return; }
    catch (e) { toast(escHtml(String(e)), null, true); return; }
  }
  const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
  if (!SR) return toast('Η υπαγόρευση δεν υποστηρίζεται εδώ. Στα Windows πάτησε Win+H.');
  if (state.recog) { state.recog.stop(); state.recog = null; return; }
  const r = new SR(); r.lang = state.lang === 'en' ? 'en-US' : 'el-GR'; r.continuous = true; r.interimResults = false;
  r.onresult = (ev) => { for (let i = ev.resultIndex; i < ev.results.length; i++) if (ev.results[i].isFinal) ch().insertContent(ev.results[i][0].transcript + ' ').run(); };
  r.onend = () => { state.recog = null; $$('[data-cmd="dictate"]').forEach((b) => b.classList.remove('on')); };
  r.start(); state.recog = r; $$('[data-cmd="dictate"]').forEach((b) => b.classList.add('on'));
  toast('Ακούω… Πάτησε ξανά «Υπαγόρευση» για διακοπή.');
};

/* ---------- Claude ---------- */
const claude = { history: [] };
function claudeKey() { return store.get('claudeKey', ''); }
function refreshClaudePane() { $('#claudeSetup').hidden = !!claudeKey(); $('#claudeChat').style.display = claudeKey() ? '' : 'none'; }
commands.claudePane = () => { const p = $('#claudePane'); p.hidden = !p.hidden; refreshClaudePane(); if (!p.hidden) setTimeout(() => $('#claudePrompt').focus(), 50); };
commands.saveClaudeKey = () => { const k = $('#claudeKeyQuick').value.trim(); if (!k) return; store.set('claudeKey', k); $('#claudeKey').value = k; refreshClaudePane(); toast('Το κλειδί αποθηκεύτηκε.'); };
commands.claudeOnSelection = () => { $('#miniBar').hidden = true; $('#claudePane').hidden = false; refreshClaudePane(); $('#claudeScope').value = 'selection'; $('#claudePrompt').focus(); };
function addMsg(cls, text) {
  const d = document.createElement('div'); d.className = 'cmsg ' + cls; d.textContent = text;
  $('#claudeMsgs').appendChild(d); $('#claudeMsgs').scrollTop = 1e9; return d;
}
async function callClaude(system, messages, maxTokens = 8000) {
  const key = claudeKey();
  if (!key) { $('#claudePane').hidden = false; refreshClaudePane(); throw new Error('Πρόσθεσε πρώτα το κλειδί API του Claude.'); }
  const res = await fetch('https://api.anthropic.com/v1/messages', {
    method: 'POST',
    headers: { 'content-type': 'application/json', 'x-api-key': key, 'anthropic-version': '2023-06-01', 'anthropic-dangerous-direct-browser-access': 'true' },
    body: JSON.stringify({ model: store.get('claudeModel', 'claude-sonnet-5-5'), max_tokens: maxTokens, system, messages }),
  });
  const data = await res.json().catch(() => ({}));
  if (!res.ok) {
    const m = data?.error?.message || res.statusText;
    if (res.status === 401) throw new Error('Το κλειδί API δεν είναι έγκυρο. Έλεγξέ το στις Επιλογές → Claude.');
    if (res.status === 429) throw new Error('Πολλά αιτήματα ή εξαντλήθηκε το όριο. Δοκίμασε σε λίγο.');
    throw new Error(`Σφάλμα από το Claude (${res.status}): ${m}`);
  }
  return (data.content || []).filter((c) => c.type === 'text').map((c) => c.text).join('');
}
const CLAUDE_SYSTEM = `Είσαι ο βοηθός γραφής μέσα στη «Γραφίδα», έναν επεξεργαστή κειμένου. Απαντάς στα ελληνικά (εκτός αν ζητηθεί άλλη γλώσσα).
Λαμβάνεις το αίτημα του χρήστη, το επιλεγμένο κείμενο (αν υπάρχει) ως HTML και ολόκληρο το έγγραφο ως HTML.
Απάντησε ΜΟΝΟ με ένα αντικείμενο JSON, χωρίς τίποτα άλλο, με τη μορφή:
{"reply": "σύντομη εξήγηση προς τον χρήστη", "action": "none" | "replace_selection" | "replace_document" | "insert_at_cursor", "html": "νέο περιεχόμενο σε HTML ή κενό"}
Κανόνες για το html: χρησιμοποίησε μόνο <p>, <h1>-<h4>, <strong>, <em>, <u>, <s>, <ul>, <ol>, <li>, <blockquote>, <table>, <tr>, <td>, <th>, <a>, <br>, <span style="color:..;font-size:..pt">, <mark>. Κράτα την υπάρχουσα μορφοποίηση όσο γίνεται.
- Αν ο χρήστης ζητά αλλαγή στο επιλεγμένο κείμενο → action "replace_selection" με το νέο HTML μόνο του επιλεγμένου τμήματος.
- Αν ζητά αλλαγή σε όλο το έγγραφο → "replace_document" με ολόκληρο το νέο έγγραφο.
- Αν ζητά να γράψεις νέο κείμενο → "insert_at_cursor".
- Αν απλώς ρωτά κάτι → "none" και απάντηση στο reply.`;
async function claudeSend(promptText) {
  const prompt = (promptText ?? $('#claudePrompt').value).trim();
  if (!prompt) return;
  $('#claudePrompt').value = '';
  addMsg('me', prompt);
  const thinking = addMsg('bot thinking', 'Σκέφτομαι…');
  const { from, to, empty } = editor.state.selection;
  let scope = $('#claudeScope').value;
  if (scope === 'auto') scope = empty ? 'document' : 'selection';
  const selHtml = !empty ? (() => { const div = document.createElement('div'); div.appendChild(DOMSerializer.fromSchema(editor.schema).serializeFragment(editor.state.doc.slice(from, to).content)); return div.innerHTML; })() : '';
  const docHtml = editor.getHTML();
  const user = `Αίτημα: ${prompt}\n\nΕμβέλεια: ${scope === 'selection' ? 'μόνο το επιλεγμένο κείμενο' : 'ολόκληρο το έγγραφο'}\n\nΕπιλεγμένο κείμενο:\n${selHtml || '(καμία επιλογή)'}\n\nΈγγραφο (HTML):\n${docHtml.slice(0, 120000)}`;
  const msgs = [...claude.history.slice(-6), { role: 'user', content: user }];
  $('#claudeSendBtn').disabled = true;
  try {
    const out = await callClaude(CLAUDE_SYSTEM, msgs);
    thinking.remove();
    let obj;
    try { obj = JSON.parse(out.slice(out.indexOf('{'), out.lastIndexOf('}') + 1)); } catch { obj = { reply: out, action: 'none' }; }
    const m = addMsg('bot', obj.reply || 'Έγινε.');
    claude.history.push({ role: 'user', content: prompt }, { role: 'assistant', content: obj.reply || '' });
    if (obj.html && obj.action && obj.action !== 'none') {
      const tc = editor.storage.trackChanges; const wasTc = tc.enabled;
      if (store.get('claudeTrack', false)) tc.enabled = true;
      if (obj.action === 'replace_selection' && !empty) editor.chain().focus().insertContentAt({ from, to }, obj.html).run();
      else if (obj.action === 'replace_document') { if (store.get('claudeTrack', false)) editor.chain().focus().selectAll().insertContent(obj.html).run(); else editor.chain().focus().selectAll().insertContent(obj.html).run(); }
      else editor.chain().focus().insertContent(obj.html).run();
      tc.enabled = wasTc;
      const a = document.createElement('span'); a.className = 'applied'; a.textContent = '✓ Εφαρμόστηκε στο έγγραφο (Ctrl+Z για αναίρεση)'; m.appendChild(a);
      layoutPageBreaks(editor);
    }
  } catch (e) { thinking.remove(); addMsg('err', e.message || String(e)); }
  finally { $('#claudeSendBtn').disabled = false; }
}
commands.claudeSend = () => claudeSend();
$('#claudePrompt').addEventListener('keydown', (e) => { if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); claudeSend(); } });
$$('.claude-chips [data-ai]').forEach((b) => b.addEventListener('click', () => claudeSend(b.dataset.ai)));
commands.claudeTest = async () => { try { await callClaude('Απάντησε μόνο με: ΟΚ', [{ role: 'user', content: 'Δοκιμή' }], 20); toast('✓ Η σύνδεση με το Claude λειτουργεί.'); } catch (e) { toast(escHtml(e.message), null, true); } };

/* ---------- Μίνι γραμμή εργαλείων ---------- */
function placeMiniBar() {
  const bar = $('#miniBar');
  const { from, to, empty } = editor.state.selection;
  if (empty || !store.get('miniBar', true) || editor.state.selection.node || !editor.isEditable) { bar.hidden = true; return; }
  const a = editor.view.coordsAtPos(from); const b = editor.view.coordsAtPos(to);
  bar.hidden = false;
  const x = Math.min(window.innerWidth - bar.offsetWidth - 8, Math.max(8, (a.left + b.left) / 2 - bar.offsetWidth / 2));
  const y = Math.max(60, Math.min(a.top, b.top) - bar.offsetHeight - 10);
  bar.style.left = x + 'px'; bar.style.top = y + 'px';
}
editor.view.dom.addEventListener('mouseup', () => setTimeout(placeMiniBar, 10));
document.addEventListener('keyup', (e) => { if (e.shiftKey && e.key.startsWith('Arrow')) placeMiniBar(); });
editor.on('selectionUpdate', () => { if (editor.state.selection.empty) $('#miniBar').hidden = true; });
$('#canvas').addEventListener('scroll', () => { $('#miniBar').hidden = true; }, { passive: true });
$('#miniBar').addEventListener('mousedown', (e) => e.preventDefault());

/* ---------- SmartArt ---------- */
commands.smartArt = (existing = null) => smartArtDialog(existing);
async function smartArtDialog(existing) {
  let data = existing ? JSON.parse(existing) : { kind: 'process', items: ['Σχέδιο', 'Υλοποίηση', 'Έλεγχος', 'Βελτίωση'], color: '#1f6feb' };
  const r = await dialog('Επιλογή γραφικού SmartArt', `
    <div class="sa-grid">${Object.entries(SMARTART).map(([k, n]) => `<button type="button" data-sa="${k}" class="${k === data.kind ? 'on' : ''}">${smartArtSvg(k, ['Α', 'Β', 'Γ'], '#1f6feb').replace(/width="\d+" height="\d+"/, '')}${n}</button>`).join('')}</div>
    <div class="grid2"><div><label>Κείμενο (μία γραμμή ανά στοιχείο)</label><textarea id="saItems" style="height:130px">${escHtml(data.items.join('\n'))}</textarea></div>
    <div><label>Χρώμα</label><input type="color" id="saColor" value="${data.color}" style="width:100%;height:32px"><label>Προεπισκόπηση</label><div class="preview" id="saPrev" style="height:110px;padding:6px"></div></div></div>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: existing ? 'Ενημέρωση' : 'Εισαγωγή', value: 'ok', primary: true }], (d) => {
    const upd = () => { d.querySelector('#saPrev').innerHTML = smartArtSvg(data.kind, d.querySelector('#saItems').value.split('\n'), d.querySelector('#saColor').value).replace(/width="\d+" height="\d+"/, 'style="max-width:100%;max-height:100%"'); };
    d.querySelectorAll('[data-sa]').forEach((b) => b.addEventListener('click', () => { data.kind = b.dataset.sa; d.querySelectorAll('[data-sa]').forEach((x) => x.classList.toggle('on', x === b)); upd(); }));
    d.querySelector('#saItems').addEventListener('input', upd); d.querySelector('#saColor').addEventListener('input', upd); upd();
  });
  if (r !== 'ok') return;
  data = { kind: data.kind, items: $('#saItems').value.split('\n').filter((x) => x.trim()), color: $('#saColor').value };
  const svg = smartArtSvg(data.kind, data.items, data.color);
  const w = Math.min(+svg.match(/width="(\d+)"/)[1], pageDims().w - 2 * pageDims().m);
  if (existing) ch().updateAttributes('image', { src: svgToDataUrl(svg), smartart: JSON.stringify(data), width: w, height: null }).run();
  else ch().setImage({ src: svgToDataUrl(svg), width: w }).updateAttributes('image', { smartart: JSON.stringify(data), alt: data.items.join(', ') }).run();
}
editor.view.dom.addEventListener('dblclick', (e) => { const img = e.target.closest('img[data-smartart]'); if (img) smartArtDialog(img.getAttribute('data-smartart')); });

/* ---------- Γρήγορα τμήματα ---------- */
fieldCtx.values = () => ({
  date: new Date().toLocaleDateString('el-GR', { day: 'numeric', month: 'long', year: 'numeric' }),
  time: new Date().toLocaleTimeString('el-GR', { hour: '2-digit', minute: '2-digit' }),
  filename: state.name, numpages: pageCount(), numwords: editor.storage.characterCount?.words() ?? 0,
  author: state.page.props?.author || store.get('user', ''), title: state.page.props?.title || state.name.replace(/\.[^.]+$/, ''),
  subject: state.page.props?.subject || '', user: store.get('user', ''),
});
const FIELD_NAMES = { date: 'Ημερομηνία', time: 'Ώρα', filename: 'Όνομα αρχείου', numpages: 'Αριθμός σελίδων', numwords: 'Αριθμός λέξεων', author: 'Συντάκτης', title: 'Τίτλος', subject: 'Θέμα', user: 'Όνομα χρήστη' };
function renderQuickParts() {
  const saved = store.get('quickParts', []);
  $('#quickPartsMenu').innerHTML = `<div class="menu-h">Αυτόματο κείμενο</div>${saved.length ? saved.map((q, i) => `<button data-qp="${i}"><b>${escHtml(q.name)}</b><small>${escHtml(q.preview)}</small></button>`).join('') : '<div class="muted small" style="padding:4px 10px">Δεν έχεις αποθηκεύσει τμήματα ακόμα.</div>'}
    <div class="menu-h">Ιδιότητα εγγράφου</div>${['title', 'author', 'subject'].map((k) => `<button data-field-ins="${k}">${FIELD_NAMES[k]}</button>`).join('')}
    <div class="menu-h">Πεδίο</div>${['date', 'time', 'filename', 'numpages', 'numwords', 'user'].map((k) => `<button data-field-ins="${k}">${FIELD_NAMES[k]}</button>`).join('')}
    <div class="menu-sep"></div><button data-cmd="saveQuickPart">Αποθήκευση επιλογής στη συλλογή γρήγορων τμημάτων…</button>
    ${saved.length ? '<button data-cmd="manageQuickParts">Διαγραφή γρήγορων τμημάτων…</button>' : ''}`;
}
$('#quickPartsMenu').addEventListener('click', (e) => {
  const q = e.target.closest('[data-qp]'); const f = e.target.closest('[data-field-ins]');
  if (q) { closeMenus(); ch().insertContent(store.get('quickParts', [])[+q.dataset.qp].html).run(); }
  if (f) { closeMenus(); ch().insertContent({ type: 'docField', attrs: { kind: f.dataset.fieldIns } }).run(); }
});
commands.saveQuickPart = async () => {
  closeMenus();
  const { from, to, empty } = editor.state.selection;
  if (empty) return toast('Επίλεξε πρώτα το κείμενο που θέλεις να αποθηκεύσεις.');
  const r = await dialog('Νέο γρήγορο τμήμα', '<label>Όνομα</label><input type="text" id="qpName">', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  const name = $('#qpName')?.value.trim(); if (r !== 'ok' || !name) return;
  const slice = editor.state.doc.slice(from, to);
  const div = document.createElement('div');
  div.appendChild(DOMSerializer.fromSchema(editor.schema).serializeFragment(slice.content));
  store.set('quickParts', [...store.get('quickParts', []), { name, html: div.innerHTML, preview: editor.state.doc.textBetween(from, to, ' ').slice(0, 60) }]);
  toast(`Το «${escHtml(name)}» αποθηκεύτηκε στα Γρήγορα τμήματα.`);
};
commands.manageQuickParts = async () => {
  closeMenus();
  const saved = store.get('quickParts', []);
  const r = await dialog('Γρήγορα τμήματα', `<div class="checks2">${saved.map((q, i) => `<label><input type="checkbox" data-del="${i}"> ${escHtml(q.name)}</label>`).join('')}</div>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Διαγραφή επιλεγμένων', value: 'ok', danger: true }]);
  if (r !== 'ok') return;
  const del = new Set($$('[data-del]:checked').map((x) => +x.dataset.del));
  store.set('quickParts', saved.filter((_, i) => !del.has(i)));
};

/* ---------- Σχεδίαση: θέματα, χρώματα, σύνολα στυλ ---------- */
const DOC_THEMES = {
  grafida: { name: 'Γραφίδα', colors: 'grafida', body: 'Calibri', head: 'Calibri Light', set: '' },
  office: { name: 'Κλασικό γραφείο', colors: 'office', body: 'Calibri', head: 'Calibri Light', set: '' },
  facet: { name: 'Όψη', colors: 'forest', body: 'Trebuchet MS', head: 'Trebuchet MS', set: 'lined' },
  ion: { name: 'Ιόν', colors: 'ocean', body: 'Century Gothic', head: 'Century Gothic', set: 'caps' },
  retro: { name: 'Αναδρομή', colors: 'sunset', body: 'Georgia', head: 'Georgia', set: 'elegant' },
  slice: { name: 'Τομή', colors: 'rose', body: 'Segoe UI', head: 'Segoe UI Semibold', set: 'shaded' },
  mono: { name: 'Λιτό', colors: 'mono', body: 'Arial', head: 'Arial', set: 'centered' },
  paper: { name: 'Χαρτί', colors: 'office', body: 'Cambria', head: 'Cambria', set: 'elegant' },
  modern: { name: 'Σύγχρονο', colors: 'grafida', body: 'Aptos', head: 'Aptos Display', set: 'basic' },
};
$('#docThemesMenu').innerHTML = Object.entries(DOC_THEMES).map(([k, t]) => {
  const c = THEMES[t.colors];
  return `<button class="dt-card" data-doc-theme="${k}"><b style="font-family:'${t.head}';color:${c.h1}">Αα</b><span style="font-family:'${t.body}'">Κείμενο</span><div class="tsw">${c.sw.map((x) => `<i style="background:${x}"></i>`).join('')}</div><span class="dt-name">${t.name}</span></button>`;
}).join('');
$('#colorsMenu').innerHTML = '<div class="menu-h">Χρώματα θέματος</div>' + Object.entries(THEMES).map(([k, t]) => `<button data-theme-colors="${k}"><span class="tsw">${t.sw.map((x) => `<i style="background:${x}"></i>`).join('')}</span>${t.name}</button>`).join('');
const STYLE_SETS = { '': 'Προεπιλογή', basic: 'Βασικό', lined: 'Με γραμμή', shaded: 'Σκίαση', caps: 'Κεφαλαία', elegant: 'Κομψό', centered: 'Κεντραρισμένο' };
$('#styleSetsGallery').innerHTML = Object.entries(STYLE_SETS).map(([k, n]) => `<button class="theme-card style-set ss-card-${k || 'default'}" data-style-set="${k}" title="${n}"><span class="ss-prev"><b>Τίτλος</b>Επικεφαλίδα 1<br>Κείμενο κείμενο κείμενο</span><small>${n}</small></button>`).join('');
document.addEventListener('click', (e) => {
  const dt = e.target.closest('[data-doc-theme]'); const tc = e.target.closest('[data-theme-colors]'); const ss = e.target.closest('[data-style-set]');
  const d = state.page.design;
  if (dt) { const t = DOC_THEMES[dt.dataset.docTheme]; Object.assign(d, { theme: t.colors, bodyFont: t.body, headFont: t.head, styleSet: t.set }); closeMenus(); applyDesign(); setDirty(true); }
  if (tc) { d.theme = tc.dataset.themeColors; closeMenus(); applyDesign(); setDirty(true); }
  if (ss) { d.styleSet = ss.dataset.styleSet; applyDesign(); setDirty(true); }
});
const _applyDesign = applyDesign;
applyDesign = function () {
  _applyDesign();
  const d = state.page.design; const el = editor.view.dom;
  el.className = el.className.replace(/\bss-\w+\b/g, '').trim();
  if (d.styleSet) el.classList.add('ss-' + d.styleSet);
  $$('[data-style-set]').forEach((b) => b.classList.toggle('on', (b.dataset.styleSet || '') === (d.styleSet || '')));
  citeCfg.style = d.citeStyle || 'apa'; $('#citeStyle').value = citeCfg.style;
  setTimeout(drawVRuler, 60);
};
commands.setDefaultDesign = () => { store.set('defaultDesign', { ...state.page.design, wm: '' }); toast('Η τρέχουσα σχεδίαση ορίστηκε ως προεπιλογή για τα νέα έγγραφα.'); };

/* ---------- Αναφορές ---------- */
Object.assign(commands, {
  tocSimple: () => ch().insertContent({ type: 'toc', attrs: { maxLevel: 2 } }).run(),
  removeToc: () => { const tr = editor.state.tr; const del = []; editor.state.doc.descendants((n, p) => { if (n.type.name === 'toc') del.push([p, p + n.nodeSize]); }); del.reverse().forEach(([a, b]) => tr.delete(a, b)); editor.view.dispatch(tr); },
  prevFootnote: () => {
    const pos = editor.state.selection.from; let t = null; let last = null;
    editor.state.doc.descendants((n, p) => { if (n.type.name === 'footnote') { if (p < pos - 1) t = p; last = p; } });
    if ((t ?? last) == null) return toast('Δεν υπάρχουν υποσημειώσεις.'); gotoPos((t ?? last) + 1);
  },
  showNotes: () => { const f = editor.view.dom.querySelector('.footnotes'); if (f) f.scrollIntoView({ behavior: 'smooth', block: 'center' }); else toast('Δεν υπάρχουν υποσημειώσεις.'); },
  crossRef: async () => {
    const targets = [];
    editor.state.doc.descendants((n, pos) => {
      if (n.type.name === 'heading') targets.push({ kind: 'Επικεφαλίδα', text: n.textContent, pos });
      if (n.type.name === 'bookmark') targets.push({ kind: 'Σελιδοδείκτης', text: n.attrs.name, pos, bm: n.attrs.name });
      if (n.type.name === 'paragraph' && n.attrs.caption) targets.push({ kind: 'Λεζάντα', text: n.textContent, pos });
    });
    if (!targets.length) return toast('Δεν υπάρχουν επικεφαλίδες, σελιδοδείκτες ή λεζάντες για παραπομπή.');
    const r = await dialog('Παραπομπή', `<label>Παραπομπή σε</label><select id="xrT" size="8" style="height:auto">${targets.map((t, i) => `<option value="${i}" ${i ? '' : 'selected'}>${t.kind}: ${escHtml(t.text.slice(0, 70))}</option>`).join('')}</select>
      <label>Εισαγωγή αναφοράς σε</label><select id="xrM"><option value="text">Κείμενο</option><option value="page">Αριθμό σελίδας</option><option value="both">Κείμενο και σελίδα</option></select>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Εισαγωγή', value: 'ok', primary: true }]);
    if (r !== 'ok') return;
    const t = targets[+$('#xrT').value]; const mode = $('#xrM').value;
    let name = t.bm;
    if (!name) { name = 'ref_' + Math.random().toString(36).slice(2, 7); editor.chain().insertContentAt(t.pos + 1, { type: 'bookmark', attrs: { name } }).run(); }
    const page = pageOfPos(editor, t.pos);
    const label = mode === 'page' ? String(page) : mode === 'both' ? `${t.text} (σελ. ${page})` : t.text;
    ch().insertContent({ type: 'text', text: label, marks: [{ type: 'link', attrs: { href: '#bm-' + name } }] }).run();
  },
  markEntry: async () => {
    const { from, to, empty } = editor.state.selection;
    const sel = empty ? '' : editor.state.doc.textBetween(from, to, ' ');
    const r = await dialog('Σήμανση καταχώρισης ευρετηρίου', `<label>Κύρια καταχώριση</label><input type="text" id="ixT" value="${escHtml(sel)}"><div class="checks2"><label><input type="checkbox" id="ixAll"> Σήμανση όλων των εμφανίσεων</label></div>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Σήμανση', value: 'ok', primary: true }]);
    const term = $('#ixT')?.value.trim(); if (r !== 'ok' || !term) return;
    if ($('#ixAll').checked) {
      const pos = []; editor.state.doc.descendants((n, p) => { if (n.isText) { let i = n.text.indexOf(term); while (i >= 0) { pos.push(p + i + term.length); i = n.text.indexOf(term, i + 1); } } });
      const tr = editor.state.tr; pos.reverse().forEach((p) => tr.insert(p, editor.schema.nodes.indexEntry.create({ term }))); editor.view.dispatch(tr);
      toast(`Σημάνθηκαν ${pos.length} εμφανίσεις.`);
    } else editor.chain().focus().insertContentAt(to, { type: 'indexEntry', attrs: { term } }).run();
  },
  insertIndex: () => ch().insertContent({ type: 'indexList' }).run(),
  markAuthority: async () => {
    const { from, to, empty } = editor.state.selection;
    const r = await dialog('Σήμανση πηγής', `<label>Πηγή (π.χ. ν. 4624/2019, απόφαση ΣτΕ 123/2020)</label><input type="text" id="taT" value="${escHtml(empty ? '' : editor.state.doc.textBetween(from, to, ' '))}">`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Σήμανση', value: 'ok', primary: true }]);
    const term = $('#taT')?.value.trim(); if (r === 'ok' && term) editor.chain().focus().insertContentAt(to, { type: 'indexEntry', attrs: { term, kind: 'authority' } }).run();
  },
  insertAuthorities: () => ch().insertContent({ type: 'authoritiesList' }).run(),
});
function renderCitationMenu() {
  const s = collectSources(editor.state.doc).filter((x) => !x.placeholder);
  $('#citationMenu').innerHTML = (s.length ? '<div class="menu-h">Πηγές του εγγράφου</div>' + s.map((x, i) => `<button data-cite-src="${i}"><b>${escHtml(x.author || '—')}</b><small>${escHtml([x.title, x.year].filter(Boolean).join(', '))}</small></button>`).join('') + '<div class="menu-sep"></div>' : '')
    + '<button data-cmd="citation"><b>Προσθήκη νέας πηγής…</b></button><button data-cmd="citePlaceholder"><b>Προσθήκη κράτησης θέσης…</b><small>Βάλε την πηγή αργότερα</small></button>';
  $$('#citationMenu [data-cite-src]').forEach((b) => b.addEventListener('click', () => { closeMenus(); ch().insertContent({ type: 'citation', attrs: s[+b.dataset.citeSrc] }).run(); }));
}
commands.citePlaceholder = async () => {
  closeMenus();
  const r = await dialog('Κράτηση θέσης', '<label>Όνομα κράτησης θέσης</label><input type="text" id="phN" value="Πηγή1">', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  const n = $('#phN')?.value.trim(); if (r === 'ok' && n) ch().insertContent({ type: 'citation', attrs: { placeholder: n } }).run();
};
$('#citeStyle').addEventListener('change', (e) => { state.page.design.citeStyle = e.target.value; citeCfg.style = e.target.value; editor.emit('citeStyle'); setDirty(true); });
document.addEventListener('click', (e) => { const b = e.target.closest('[data-bib]'); if (b) { closeMenus(); ch().insertContent({ type: 'bibliography', attrs: { title: b.dataset.bib } }).run(); } });

/* ---------- Στοιχεία αλληλογραφίας ---------- */
const merge = { type: 'letters', fields: ['Τίτλος', 'Όνομα', 'Επώνυμο', 'Εταιρεία', 'Διεύθυνση', 'Πόλη', 'ΤΚ', 'Email'], rows: [], idx: 0, preview: false };
function mergeInfo() {
  $('#recInfo').textContent = merge.rows.length ? `Παραλήπτης ${merge.idx + 1} από ${merge.rows.length}` : 'Χωρίς παραλήπτες';
  $('#recNum').value = merge.rows.length ? merge.idx + 1 : '';
  mergeCtx.preview = merge.preview; mergeCtx.record = merge.rows[merge.idx] || null;
  document.body.classList.toggle('merge-preview', merge.preview);
  $$('[data-cmd="previewResults"]').forEach((b) => b.classList.toggle('on', merge.preview));
  editor.emit('mergePreview');
}
function parseCsv(text) {
  text = text.replace(/^﻿/, '');
  const delim = (text.split('\n')[0].match(/;/g) || []).length > (text.split('\n')[0].match(/,/g) || []).length ? ';' : (text.includes('\t') ? '\t' : ',');
  const rows = []; let row = []; let cur = ''; let q = false;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (q) { if (c === '"') { if (text[i + 1] === '"') { cur += '"'; i++; } else q = false; } else cur += c; }
    else if (c === '"') q = true;
    else if (c === delim) { row.push(cur); cur = ''; }
    else if (c === '\n' || c === '\r') { if (c === '\r' && text[i + 1] === '\n') i++; row.push(cur); cur = ''; if (row.some((x) => x.trim())) rows.push(row); row = []; }
    else cur += c;
  }
  row.push(cur); if (row.some((x) => x.trim())) rows.push(row);
  return rows;
}
async function recipientsDialog() {
  const r = await dialog('Λίστα παραληπτών', `<p class="muted small">Συμπλήρωσε τον πίνακα (μία γραμμή ανά παραλήπτη). Πρώτη γραμμή: ονόματα πεδίων, χωρισμένα με ;</p>
    <textarea id="rcpT" style="height:240px;font-family:Consolas,monospace;font-size:12px">${escHtml([merge.fields.join(';'), ...merge.rows.map((x) => merge.fields.map((f) => x[f] ?? '').join(';'))].join('\n'))}</textarea>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r !== 'ok') return;
  setRecipients(parseCsv($('#rcpT').value));
}
function setRecipients(rows) {
  if (!rows.length) return;
  merge.fields = rows[0].map((x) => x.trim()).filter(Boolean);
  merge.rows = rows.slice(1).map((r) => Object.fromEntries(merge.fields.map((f, i) => [f, (r[i] ?? '').trim()])));
  merge.idx = 0; mergeInfo();
  toast(`Φορτώθηκαν ${merge.rows.length} παραλήπτες με πεδία: ${escHtml(merge.fields.join(', '))}.`);
}
function renderMergeFieldMenu() {
  $('#mergeFieldMenu').innerHTML = merge.fields.map((f) => `<button data-mfield="${escHtml(f)}">${escHtml(f)}</button>`).join('');
  $$('#mergeFieldMenu [data-mfield]').forEach((b) => b.addEventListener('click', () => { closeMenus(); ch().insertContent({ type: 'mergeField', attrs: { name: b.dataset.mfield } }).run(); }));
}
const mf = (n) => ({ type: 'mergeField', attrs: { name: n } });
const hasF = (n) => merge.fields.includes(n);
function mergedJson(rec) {
  const json = editor.getJSON();
  const walk = (n) => {
    if (n.type === 'mergeField') return { type: 'text', text: String(rec[n.attrs.name] ?? '') || ' ' };
    if (n.content) n.content = n.content.map(walk).filter((x) => !(x.type === 'text' && !x.text));
    return n;
  };
  return walk(JSON.parse(JSON.stringify(json)));
}
async function buildMerged() {
  if (!merge.rows.length) { toast('Επίλεξε πρώτα παραλήπτες.', null, true); return null; }
  const content = [];
  merge.rows.forEach((rec, i) => { if (i) content.push({ type: 'pageBreak' }); content.push(...(mergedJson(rec).content || [])); });
  return { type: 'doc', content };
}
Object.assign(commands, {
  typeRecipients: () => { closeMenus(); recipientsDialog(); },
  editRecipients: () => recipientsDialog(),
  importRecipients: async () => {
    closeMenus();
    const inp = document.createElement('input'); inp.type = 'file'; inp.accept = '.csv,.txt,.tsv';
    inp.onchange = async () => { const f = inp.files[0]; if (!f) return; let t = new TextDecoder('utf-8').decode(await f.arrayBuffer()); if (t.includes('�')) t = new TextDecoder('windows-1253').decode(await f.arrayBuffer()); setRecipients(parseCsv(t)); };
    inp.click();
  },
  highlightFields: () => { document.body.classList.toggle('hl-fields'); $$('[data-cmd="highlightFields"]').forEach((b) => b.classList.toggle('on', document.body.classList.contains('hl-fields'))); },
  addressBlock: () => {
    const lines = [[hasF('Τίτλος') && 'Τίτλος', hasF('Όνομα') && 'Όνομα', hasF('Επώνυμο') && 'Επώνυμο'].filter(Boolean), [hasF('Εταιρεία') && 'Εταιρεία'].filter(Boolean), [hasF('Διεύθυνση') && 'Διεύθυνση'].filter(Boolean), [hasF('ΤΚ') && 'ΤΚ', hasF('Πόλη') && 'Πόλη'].filter(Boolean)].filter((l) => l.length);
    if (!lines.length) lines.push([merge.fields[0]]);
    const content = []; lines.forEach((l, i) => { l.forEach((f, j) => { if (j) content.push({ type: 'text', text: ' ' }); content.push(mf(f)); }); if (i < lines.length - 1) content.push({ type: 'hardBreak' }); });
    ch().insertContent({ type: 'paragraph', content }).run();
  },
  greetingLine: () => ch().insertContent({ type: 'paragraph', content: [{ type: 'text', text: 'Αγαπητέ/ή ' }, ...(hasF('Τίτλος') ? [mf('Τίτλος'), { type: 'text', text: ' ' }] : []), mf(hasF('Επώνυμο') ? 'Επώνυμο' : merge.fields[0]), { type: 'text', text: ',' }] }).run(),
  previewResults: () => { if (!merge.rows.length) return toast('Επίλεξε πρώτα παραλήπτες.'); merge.preview = !merge.preview; mergeInfo(); },
  recFirst: () => { merge.idx = 0; mergeInfo(); }, recLast: () => { merge.idx = Math.max(0, merge.rows.length - 1); mergeInfo(); },
  recPrev: () => { merge.idx = Math.max(0, merge.idx - 1); mergeInfo(); }, recNext: () => { merge.idx = Math.min(merge.rows.length - 1, merge.idx + 1); mergeInfo(); },
  mergeToDoc: async () => { closeMenus(); const doc = await buildMerged(); if (!doc) return; if (!(await confirmDiscard())) return; editor.commands.setContent(doc); setDocName('Συγχώνευση.docx', null); setDirty(true); merge.preview = false; mergeInfo(); layoutPageBreaks(editor); toast(`Δημιουργήθηκαν ${merge.rows.length} έγγραφα σε ένα αρχείο.`); },
  mergePrint: async () => { closeMenus(); const doc = await buildMerged(); if (!doc) return; const keep = editor.getJSON(); editor.commands.setContent(doc, { emitUpdate: false }); layoutPageBreaks(editor); setTimeout(() => { window.print(); editor.commands.setContent(keep, { emitUpdate: false }); layoutPageBreaks(editor); }, 400); },
  envelopes: () => envelopeDialog(), labels: () => labelsDialog(),
});
$('#recNum').addEventListener('change', (e) => { merge.idx = Math.max(0, Math.min(merge.rows.length - 1, (+e.target.value || 1) - 1)); mergeInfo(); });
document.addEventListener('click', (e) => {
  const b = e.target.closest('[data-merge-type]'); if (!b) return;
  closeMenus(); merge.type = b.dataset.mergeType;
  if (merge.type === 'envelopes') return envelopeDialog();
  if (merge.type === 'labels') return labelsDialog();
  if (merge.type === 'normal') { merge.preview = false; mergeInfo(); return toast('Το έγγραφο επανήλθε σε κανονικό.'); }
  toast('Έναρξη συγχώνευσης: ' + b.textContent + '. Επόμενο βήμα: «Επιλογή παραληπτών».');
});
PAGE_SIZES.DL = [831, 416, 12474, 6237];
async function envelopeDialog() {
  const r = await dialog('Φάκελοι', `<label>Διεύθυνση παράδοσης</label><textarea id="evTo" style="height:80px">${merge.rows.length ? '(θα χρησιμοποιηθούν οι παραλήπτες της λίστας)' : ''}</textarea>
    <label>Διεύθυνση αποστολέα</label><textarea id="evFrom" style="height:70px">${escHtml(store.get('user', ''))}</textarea>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Δημιουργία φακέλου', value: 'ok', primary: true }]);
  if (r !== 'ok' || !(await confirmDiscard())) return;
  const from = $('#evFrom').value.split('\n'); const to = $('#evTo').value;
  const para = (lines, attrs = {}) => ({ type: 'paragraph', attrs, content: lines.flatMap((l, i) => (i ? [{ type: 'hardBreak' }] : []).concat(typeof l === 'string' ? (l ? [{ type: 'text', text: l }] : []) : l)) });
  const one = (toLines) => [para(from), { type: 'paragraph' }, { type: 'paragraph' }, para(toLines, { indent: 9 })];
  let content;
  if (merge.rows.length && to.startsWith('(')) {
    content = []; merge.rows.forEach((rec, i) => { if (i) content.push({ type: 'pageBreak' }); content.push(...one([[merge.fields.slice(0, 3).map((f) => rec[f]).filter(Boolean).join(' ')], ...merge.fields.slice(3, 7).map((f) => rec[f]).filter(Boolean)].map((x) => (Array.isArray(x) ? x[0] : x)))); });
  } else content = one(to.split('\n'));
  state.page = { ...defaultPage(), size: 'DL', orientation: 'portrait', margins: 'narrow' };
  editor.commands.setContent({ type: 'doc', content }); applyPage(); setDocName('Φάκελος.docx', null); setDirty(true);
}
async function labelsDialog() {
  const r = await dialog('Ετικέτες', `<div class="grid2"><div><label>Στήλες</label><input type="number" id="lbC" min="1" max="4" value="3"></div><div><label>Γραμμές ανά σελίδα</label><input type="number" id="lbR" min="1" max="12" value="8"></div></div>
    <label>Κείμενο ετικέτας ${merge.rows.length ? '(κενό = διευθύνσεις από τη λίστα παραληπτών)' : ''}</label><textarea id="lbT" style="height:80px"></textarea>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Δημιουργία ετικετών', value: 'ok', primary: true }]);
  if (r !== 'ok' || !(await confirmDiscard())) return;
  const C = Math.max(1, +$('#lbC').value); const R = Math.max(1, +$('#lbR').value); const txt = $('#lbT').value.trim();
  const items = txt || !merge.rows.length ? Array(C * R).fill(txt || 'Ετικέτα') : merge.rows.map((rec) => merge.fields.slice(0, 7).map((f) => rec[f]).filter(Boolean).join('\n'));
  const rows = []; for (let i = 0; i < items.length; i += C) rows.push(items.slice(i, i + C));
  const cell = (t) => ({ type: 'tableCell', content: [{ type: 'paragraph', content: String(t || '').split('\n').flatMap((l, i) => (i ? [{ type: 'hardBreak' }] : []).concat(l ? [{ type: 'text', text: l }] : [])) }] });
  const table = { type: 'table', attrs: { tstyle: 'plain' }, content: rows.map((r2) => ({ type: 'tableRow', content: Array.from({ length: C }, (_, i) => cell(r2[i])) })) };
  state.page = { ...defaultPage(), margins: 'narrow' };
  editor.commands.setContent({ type: 'doc', content: [table] }); applyPage(); setDocName('Ετικέτες.docx', null); setDirty(true);
}

/* ---------- Αναθεώρηση ---------- */
Object.assign(commands, {
  thesaurus: async () => {
    const { from, to, empty, $from } = editor.state.selection;
    let a = from; let b = to;
    if (empty) { const t = $from.parent.textContent; const off = $from.parentOffset; a = from - t.slice(0, off).match(/[\p{L}\p{N}]*$/u)[0].length; b = from + t.slice(off).match(/^[\p{L}\p{N}]*/u)[0].length; }
    const word = editor.state.doc.textBetween(a, b, ' ').trim();
    if (!word) return toast('Τοποθέτησε τον κέρσορα σε μια λέξη.');
    toast(`Αναζήτηση συνωνύμων για «${escHtml(word)}»…`);
    try {
      const out = await callClaude('Δώσε συνώνυμα. Απάντησε ΜΟΝΟ με JSON πίνακα από έως 12 λέξεις/φράσεις στην ίδια γλώσσα και γραμματικό τύπο με τη λέξη.', [{ role: 'user', content: `Λέξη: «${word}»\nΠρόταση: «${$from.parent.textContent.slice(0, 300)}»` }], 400);
      const list = JSON.parse(out.slice(out.indexOf('['), out.lastIndexOf(']') + 1));
      const r = await dialog(`Θησαυρός: «${word}»`, `<div class="chips">${list.map((w, i) => `<button type="button" class="pill" data-syn="${i}">${escHtml(w)}</button>`).join('')}</div><p class="muted small">Κάνε κλικ σε ένα συνώνυμο για αντικατάσταση.</p>`, [{ label: 'Κλείσιμο', value: 'cancel' }],
        (d) => d.querySelectorAll('[data-syn]').forEach((x) => x.addEventListener('click', () => { d.close(); editor.chain().focus().insertContentAt({ from: a, to: b }, list[+x.dataset.syn]).run(); })));
      return r;
    } catch (e) { toast(escHtml(e.message), null, true); }
  },
  deleteAllComments: async () => {
    if (!listComments(editor.state.doc).length) return toast('Δεν υπάρχουν σχόλια.');
    const r = await dialog('Διαγραφή όλων των σχολίων', '<p>Θέλεις να διαγραφούν όλα τα σχόλια του εγγράφου;</p>', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Διαγραφή', value: 'ok', danger: true }]);
    if (r !== 'ok') return;
    const tr = editor.state.tr; tr.removeMark(0, editor.state.doc.content.size, editor.schema.marks.comment); editor.view.dispatch(tr); renderComments();
  },
  reviewPane: () => { const p = $('#reviewPane'); p.hidden = !p.hidden; if (!p.hidden) renderReviewPane(); },
  combine: () => commands.compare(),
  macros: () => dialog('Μακροεντολές', '<p>Για την ασφάλειά σου, η Γραφίδα δεν εκτελεί μακροεντολές (VBA). Τα αρχεία με μακροεντολές ανοίγουν κανονικά χωρίς τον κώδικά τους.</p><p class="muted">Για αυτοματοποιήσεις μπορείς να χρησιμοποιήσεις τον βοηθό <b>Claude</b> από την Κεντρική.</p>', [{ label: 'OK', value: 'ok', primary: true }]),
  newWindow: async () => {
    if (!P.isDesktop) return window.open(location.href, '_blank');
    try { const { WebviewWindow } = await import('@tauri-apps/api/webviewWindow'); new WebviewWindow('doc-' + Date.now(), { url: 'index.html', title: 'Γραφίδα', width: 1200, height: 820, decorations: false, center: true }); }
    catch (e) { toast(escHtml(String(e)), null, true); }
  },
});
document.addEventListener('click', async (e) => {
  const b = e.target.closest('[data-translate]'); if (!b) return;
  closeMenus();
  let [scope, lang] = b.dataset.translate.split('|');
  if (lang === 'custom') {
    const r = await dialog('Μετάφραση', '<label>Γλώσσα προορισμού</label><input type="text" id="trL" value="Italiano">', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
    if (r !== 'ok') return; lang = $('#trL').value.trim();
  }
  const { from, to, empty } = editor.state.selection;
  if (scope === 'sel' && empty) return toast('Επίλεξε πρώτα το κείμενο.');
  toast('Μετάφραση με το Claude…');
  try {
    const html = scope === 'sel' ? editor.state.doc.textBetween(from, to, '\n') : editor.getHTML();
    const out = await callClaude(`Μετάφρασε στα ${lang}. ${scope === 'sel' ? 'Επέστρεψε μόνο το μεταφρασμένο κείμενο.' : 'Κράτα ακριβώς την HTML δομή και επέστρεψε ΜΟΝΟ το μεταφρασμένο HTML.'}`, [{ role: 'user', content: html }]);
    if (scope === 'sel') editor.chain().focus().insertContentAt({ from, to }, out.trim()).run();
    else { if (!(await confirmDiscard())) return; editor.commands.setContent(out.replace(/^```html?|```$/g, '').trim()); setDocName(state.name.replace(/(\.[^.]+)?$/, ` (${lang})$1`), null); setDirty(true); }
  } catch (err) { toast(escHtml(err.message), null, true); }
});
function renderReviewPane() {
  const ch2 = listChanges(editor.state.doc); const cm = listComments(editor.state.doc);
  const ins = ch2.filter((x) => x.type === 'insertion').length; const del = ch2.length - ins;
  $('#reviewSummary').textContent = `${ch2.length + cm.length} αναθεωρήσεις · ${ins} εισαγωγές · ${del} διαγραφές · ${cm.length} σχόλια`;
  const items = [...ch2.map((c) => ({ ...c, cls: c.type === 'insertion' ? 'ins' : 'del', label: c.type === 'insertion' ? 'Εισαγωγή' : 'Διαγραφή', text: editor.state.doc.textBetween(c.from, c.to, ' ') })),
    ...cm.map((c) => ({ ...c, cls: 'com', label: 'Σχόλιο', text: c.text }))].sort((a, b) => a.from - b.from);
  const box = $('#reviewList'); box.innerHTML = items.length ? '' : '<div class="empty">Δεν υπάρχουν αναθεωρήσεις.</div>';
  for (const it of items) { const d = document.createElement('div'); d.className = 'rv-item ' + it.cls; d.innerHTML = `<b></b> <small></small><div></div>`; d.querySelector('b').textContent = it.label; d.querySelector('small').textContent = `${it.author || ''} ${fmtDate(it.date)}`; d.querySelector('div').textContent = it.text.slice(0, 140); d.onclick = () => gotoPos(it.from); box.appendChild(d); }
}
editor.on('update', () => { if (!$('#reviewPane').hidden) { clearTimeout(renderReviewPane.t); renderReviewPane.t = setTimeout(renderReviewPane, 300); } });
$('#mkComments').addEventListener('change', (e) => document.body.classList.toggle('hide-comments', !e.target.checked));
$('#mkIns').addEventListener('change', (e) => document.body.classList.toggle('markup-final', !e.target.checked));
$('#mkHl').addEventListener('change', (e) => document.body.classList.toggle('hide-field-hl', !e.target.checked));
$('#markupView').addEventListener('change', (e) => { document.body.classList.toggle('markup-final', e.target.value === 'final'); document.body.classList.toggle('markup-simple', e.target.value === 'simple'); });

/* ---------- Προβολή: διάρθρωση, πρόχειρο, συμπαγής ανάγνωση ---------- */
const _setView = setView;
setView = function (v) {
  document.body.classList.toggle('outline-view', v === 'outline');
  document.body.classList.toggle('draft-view', v === 'draft');
  _setView(v === 'outline' || v === 'draft' ? 'none' : v);
  $$('[data-view]').forEach((b) => b.classList.toggle('on', b.dataset.view === v));
};
commands.outlineView = () => setView(document.body.classList.contains('outline-view') ? 'print' : 'outline');
commands.draftView = () => setView(document.body.classList.contains('draft-view') ? 'print' : 'draft');
commands.printLayout = () => setView('print'); commands.webLayout = () => setView('web');
commands.readMode = () => setView(document.body.classList.contains('read-mode') ? 'print' : 'read');
document.addEventListener('click', (e) => {
  const w = e.target.closest('[data-im-width]'); const c = e.target.closest('[data-im-color]'); const sp = e.target.closest('[data-im-space]'); const ln = e.target.closest('[data-im-line]');
  if (!w && !c && !sp && !ln) return;
  closeMenus(); const B = document.body.classList;
  if (w) { B.remove('im-narrow', 'im-medium'); if (w.dataset.imWidth) B.add('im-' + w.dataset.imWidth); }
  if (c) { B.remove('im-sepia', 'im-dark'); if (c.dataset.imColor) B.add('im-' + c.dataset.imColor); }
  if (sp) B.toggle('im-space', !!sp.dataset.imSpace);
  if (ln) B.toggle('im-line', !!ln.dataset.imLine);
});

/* ---------- Επιλογές ---------- */
$('#optNav').addEventListener('click', (e) => {
  const b = e.target.closest('[data-opt]'); if (!b) return;
  $$('#optNav [data-opt]').forEach((x) => x.classList.toggle('on', x === b));
  $$('[data-opt-page]').forEach((p) => (p.hidden = p.dataset.optPage !== b.dataset.opt));
});
const OPTS = {
  userInitials: ['initials', ''], appTheme: ['appTheme', 'system'], optMiniBar: ['miniBar', true], optStartScreen: ['startScreen', false],
  optMarks: ['alwaysMarks', false], optHidden: ['showHidden', true], optPrintBg: ['printBg', true], optPrintHidden: ['printHidden', false],
  acCaps: ['acCaps', true], acQuotes: ['acQuotes', true], acSymbols: ['acSymbols', true], acList: ['acList', 'κλπ = κ.λπ.\nπχ = π.χ.\nαπο = από\nκαι και = και'],
  autoSaveSec: ['autoSaveSec', '30'], defaultFormat: ['defaultFormat', 'docx'], optRecovery: ['recovery', true], defaultFont: ['defaultFont', 'Calibri'],
  defaultSize: ['defaultSize', 11], optUnit: ['unit', 'cm'], optRecentN: ['recentN', 12], optCtrlClick: ['ctrlClick', true],
  claudeKey: ['claudeKey', ''], claudeModel: ['claudeModel', 'claude-sonnet-5-5'], claudeTrack: ['claudeTrack', false], optRemoteImg: ['remoteImg', true],
};
function loadOptions() {
  for (const [id, [k, d]] of Object.entries(OPTS)) { const el = document.getElementById(id); if (!el) continue; const v = store.get(k, d); if (el.type === 'checkbox') el.checked = !!v; else el.value = v; }
}
function applyOptions() {
  const t = store.get('appTheme', 'system');
  setTheme(t === 'dark' || (t === 'system' && window.matchMedia?.('(prefers-color-scheme: dark)').matches));
  document.body.classList.toggle('show-marks', !!store.get('alwaysMarks', false));
  document.body.classList.toggle('hide-hidden', !store.get('showHidden', true));
  document.body.classList.toggle('print-no-bg', !store.get('printBg', true));
  document.body.classList.toggle('print-hidden', !!store.get('printHidden', false));
  acCfg.caps = store.get('acCaps', true); acCfg.quotes = store.get('acQuotes', true); acCfg.symbols = store.get('acSymbols', true);
  acCfg.list = Object.fromEntries(String(store.get('acList', OPTS.acList[1])).split('\n').map((l) => l.split('=').map((x) => x.trim())).filter((x) => x.length === 2 && x[0]));
  acCfg.lang = () => state.lang || 'el';
  const u = store.get('initials', '') || (store.get('user', 'Χ').trim()[0] || 'Χ'); $('#userAvatar').textContent = u.toUpperCase().slice(0, 2);
  refreshClaudePane(); drawRuler(); drawVRuler();
}
for (const [id, [k]] of Object.entries(OPTS)) {
  const el = document.getElementById(id); if (!el) continue;
  el.addEventListener('change', () => { store.set(k, el.type === 'checkbox' ? el.checked : el.value); applyOptions(); });
}
$('#autoSave').addEventListener('change', (e) => { $('#autoSaveTop').checked = e.target.checked; });
commands.clearPrivate = async () => {
  const r = await dialog('Εκκαθάριση', '<p>Να διαγραφούν η λίστα πρόσφατων εγγράφων και τα αντίγραφα ανάκτησης;</p>', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Εκκαθάριση', value: 'ok', danger: true }]);
  if (r === 'ok') { store.set('recent', []); store.set('draft', null); toast('Έγινε εκκαθάριση.'); }
};
const _openBackstage = openBackstage;
openBackstage = function (page) { _openBackstage(page); if (page === 'settings') loadOptions(); if (page === 'info') renderInfo(); };
// προεπιλογές νέων εγγράφων
const _defaultPage = defaultPage;
defaultPage = function () { const p = _defaultPage(); const dd = store.get('defaultDesign', null); if (dd) p.design = { ...p.design, ...dd }; return p; };
// αυτόματη αποθήκευση με επιλεγμένο διάστημα
setInterval(() => {
  const sec = +store.get('autoSaveSec', 30); const now = Date.now();
  if (!state.dirty || !state.path || !P.isDesktop || !store.get('autoSave', true)) return;
  if (now - (state.lastAuto || 0) >= sec * 1000) { state.lastAuto = now; save(); }
}, 5000);
loadOptions(); applyOptions();
if (store.get('startScreen', false)) setTimeout(() => { if (!state.path && !state.dirty) openBackstage('home'); }, 300);

/* ---------- Προσαρμοστική κορδέλα ---------- */
$$('.btn.lbl, .btn.big').forEach((b) => { if (!b.title) { const t = b.querySelector('span')?.textContent.trim(); if (t) b.title = t; } });
function fitRibbon() {
  const rb = $('.ribbon'); const panel = $('.panel.active'); if (!panel) return;
  rb.classList.remove('c1', 'c2', 'c3');
  for (const c of ['c1', 'c2', 'c3']) { if (panel.scrollWidth <= panel.clientWidth + 2) break; rb.classList.add(c); }
}
window.addEventListener('resize', () => { clearTimeout(fitRibbon.t); fitRibbon.t = setTimeout(fitRibbon, 80); });
$$('.tab').forEach((t) => t.addEventListener('click', () => setTimeout(fitRibbon, 0)));
$('.ribbon').addEventListener('wheel', (e) => { const p = $('.panel.active'); if (p && p.scrollWidth > p.clientWidth && Math.abs(e.deltaY) > Math.abs(e.deltaX)) { p.scrollLeft += e.deltaY; e.preventDefault(); } }, { passive: false });
setTimeout(fitRibbon, 100);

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
