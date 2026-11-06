// Κεντρική: γραμματοσειρές, χρώματα, στυλ, διάλογοι γραμματοσειράς/παραγράφου, υπαγόρευση, μίνι γραμμή εργαλείων.
import { $, $$, FONTS, SIZES, ch, cmToPt, commands, debounce, escHtml, ptToCm, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, positionMenu, selectTab, setDirty, toast, toggleMenu } from '../app/ui.js';
import { setFontSize } from './commands.js';
import { applyDesign } from './design.js';
import { applyHeaderFooter, pageDims } from './page.js';
import { applyStyleById, currentStyleId } from './styles.js';
import * as P from '../core/platform.js';

const SYMBOLS = '€£¥©®™°±×÷≠≈≤≥∞√∑∏∫πΩαβγδλμσφ→←↑↓↔⇒⇔•·…–—«»“”‘’§¶†‡‰½¼¾¹²³✓✗★☆♥♦♣♠☎✉☺';
const PALETTE = ['#000000', '#434343', '#666666', '#999999', '#b7b7b7', '#d9d9d9', '#efefef', '#ffffff',
  '#dc2626', '#ea580c', '#d97706', '#16a34a', '#0891b2', '#2563eb', '#7c3aed', '#db2777',
  '#fecaca', '#fed7aa', '#fde68a', '#bbf7d0', '#a5f3fc', '#bfdbfe', '#ddd6fe', '#fbcfe8',
  '#7f1d1d', '#7c2d12', '#78350f', '#14532d', '#164e63', '#1e3a8a', '#4c1d95', '#831843'];
const HL_PALETTE = ['#fde047', '#86efac', '#67e8f9', '#f9a8d4', '#93c5fd', '#fdba74', '#c4b5fd', '#d9d9d9'];
const sym = $('#symbolMenu');
export const tg = $('#tablePicker .grid');
function buildPalette(el, colors, kind) {
  el.innerHTML = (kind === 'hl' ? '<button class="pal-none" data-pal-none>Χωρίς χρώμα</button>' : '<button class="pal-none" data-pal-none>Αυτόματο</button>')
    + colors.map((c) => `<button style="background:${c}" data-pal="${c}" title="${c}"></button>`).join('')
    + `<label class="pal-more"><i data-lucide="pipette"></i> Περισσότερα χρώματα… <input type="color" hidden></label>`;
}
const LIGHT_PALETTE = ['#f3f4f6', '#e5e7eb', '#fee2e2', '#ffedd5', '#fef3c7', '#dcfce7', '#cffafe', '#dbeafe', '#dbeafe', '#fce7f3', '#fff7ed', '#f0fdf4', '#ecfeff', '#eef2ff', '#fdf4ff', '#fafaf9'];
export const colors = { color: '#dc2626', hl: '#fde047', shade: '#dbeafe' };
export function useColor(kind, c) {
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
export const currentSize = () => {
  const fs = editor.getAttributes('textStyle').fontSize;
  return fs ? parseFloat(fs) * (/px/.test(fs) ? 0.75 : 1) : 11;
};
export const inTable = () => editor.isActive('table');
// Ενημέρωση κουμπιών: μία φορά ανά καρέ, με αποθηκευμένες αναφορές στα κουμπιά.
const btnCache = new Map();
const cmdButtons = (cmd) => { let l = btnCache.get(cmd); if (!l) { l = $$(`.btn[data-cmd="${cmd}"]`); btnCache.set(cmd, l); } return l; };
let toolbarQueued = false;
export function refreshToolbar() {
  if (toolbarQueued) return;
  toolbarQueued = true;
  requestAnimationFrame(() => { toolbarQueued = false; updateToolbarNow(); });
}
function updateToolbarNow() {
  const on = (cmd, v) => cmdButtons(cmd).forEach((b) => b.classList.toggle('on', !!v));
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
  const sNow = currentStyleId(); $$('.style-card').forEach((c) => c.classList.toggle('on', c.dataset.style === sNow || (c.dataset.style === styleNow && !ts.cstyle)));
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
export function pageCount() { return Math.max(1, editor.view.dom.querySelector('[data-rm-pagination]')?.children.length || 1); }
let lastTotal = 0;
let pagesQueued = false;
function refreshWords() {
  const words = editor.storage.characterCount.words();
  $('#stWords').textContent = `${words.toLocaleString('el-GR')} ${words === 1 ? 'λέξη' : 'λέξεις'}`;
}
export const refreshWordsSoon = debounce(refreshWords, 250);
export function refreshStatus() { refreshWords(); refreshPages(); }
export function refreshPages() {
  if (pagesQueued) return;
  pagesQueued = true;
  requestAnimationFrame(() => {
    pagesQueued = false;
    const total = pageCount();
    const stride = (pageDims().h + 28) * (state.zoom / 100);
    const canvas = $('#canvas');
    const cur = Math.min(total, Math.max(1, Math.floor((canvas.scrollTop + canvas.clientHeight / 3) / stride) + 1));
    $('#stPages').textContent = `Σελίδα ${cur} από ${total}`;
    if (total !== lastTotal) { lastTotal = total; if (/\{total\}/.test(JSON.stringify([state.page.header, state.page.footer, state.page.setup])) || state.page.setup?.oddEven || state.page.setup?.firstDiff) applyHeaderFooter(); }
  });
}
/* ---------- Συλλογή στυλ ---------- */
export function applyStyle(id) { applyStyleById(id); }
/* ---------- Γραμματοσειρές του συστήματος ---------- */
let allFonts = [...FONTS];
export async function loadFonts() {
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
/* ---------- Μίνι γραμμή εργαλείων ---------- */
function placeMiniBar() {
  const bar = $('#miniBar');
  const { from, to, empty } = editor.state.selection;
  if (empty || !store.get('miniBar', true) || editor.state.selection.node || !editor.isEditable) { bar.hidden = true; return; }
  const ts = editor.getAttributes('textStyle');
  $('#mbFont').value = (ts.fontFamily || state.page.design?.bodyFont || 'Calibri').split(',')[0].replace(/["']/g, '');
  const sz = String(Math.round(currentSize() * 2) / 2); if (![...$('#mbSize').options].some((o) => o.value === sz)) $('#mbSize').add(new Option(sz.replace('.', ','), sz)); $('#mbSize').value = sz;
  const pa = editor.getAttributes('paragraph');
  $('#mbStyle').value = editor.isActive('heading') ? 'h' + editor.getAttributes('heading').level : pa.titleStyle ? 'title' : pa.pstyle && [...$('#mbStyle').options].some((o) => o.value === pa.pstyle) ? pa.pstyle : 'p';
  const a = editor.view.coordsAtPos(from); const b = editor.view.coordsAtPos(to);
  bar.hidden = false;
  const x = Math.min(window.innerWidth - bar.offsetWidth - 8, Math.max(8, (a.left + b.left) / 2 - bar.offsetWidth / 2));
  const y = Math.max(60, Math.min(a.top, b.top) - bar.offsetHeight - 10);
  bar.style.left = x + 'px'; bar.style.top = y + 'px';
}

/** Συνδέει τα στοιχεία της διεπαφής (καλείται μία φορά στην εκκίνηση). */
export function init() {
  /* ================= Toolbar setup ================= */
  $('#sizeMenu').innerHTML = SIZES.map((x) => `<button data-size="${x}">${String(x).replace('.', ',')}</button>`).join('');
     [...SYMBOLS].forEach((c) => sym.insertAdjacentHTML('beforeend', `<button data-sym="${c}">${c}</button>`));
     for (let r = 1; r <= 8; r++) for (let c = 1; c <= 10; c++) tg.insertAdjacentHTML('beforeend', `<span data-r="${r}" data-c="${c}"></span>`);
  buildPalette($('#colorMenu'), PALETTE, 'color');
  buildPalette($('#hlMenu'), HL_PALETTE, 'hl');
  buildPalette($('#shadeMenu'), [...LIGHT_PALETTE, ...PALETTE.slice(8, 24)], 'shade');
  buildPalette($('#pageColorMenu'), [...LIGHT_PALETTE, ...PALETTE.slice(16, 24)], 'page');
  buildPalette($('#cellShadeMenu'), [...LIGHT_PALETTE, ...PALETTE.slice(8, 24)], 'cell');
  $$('.palette').forEach((p) => {
    p.addEventListener('click', (e) => {
      const b = e.target.closest('[data-pal]'); if (b) return useColor(p.dataset.target, b.dataset.pal);
      if (e.target.closest('[data-pal-none]')) return useColor(p.dataset.target, null);
    });
    p.querySelector('input[type=color]').addEventListener('change', (e) => useColor(p.dataset.target, e.target.value));
  });
  $('#canvas').addEventListener('scroll', refreshPages, { passive: true });
  commands.stylesUp = () => { $('#stylesGallery').scrollTop -= 76; };
  commands.stylesDown = () => { $('#stylesGallery').scrollTop += 76; };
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
      <label>Προεπισκόπηση</label><div class="preview" id="fdPrev">DOC · AaBbΓγΔδ</div>`,
    [{ label: 'Ορισμός ως προεπιλογής', value: 'default' }, { label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => {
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
    if (r === 'default') return commands.setDefaultFont($('#fdFont').value.trim() || 'Calibri', +$('#fdSize').value || 11);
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
    const chk = (id, label, on) => `<label class="tg"><input type="checkbox" id="${id}" ${on ? 'checked' : ''}> ${label}</label>`;
    const r = await dialog('Παράγραφος', `
      <div class="tabs-row"><button type="button" class="on" data-pt="1">Εσοχές και διαστήματα</button><button type="button" data-pt="2">Αλλαγές γραμμών και σελίδων</button></div>
      <div data-ptp="1"><div class="grid2">
        <div><label>Στοίχιση</label><select id="pdAlign"><option value="left">Αριστερά</option><option value="center">Στο κέντρο</option><option value="right">Δεξιά</option><option value="justify">Πλήρης</option><option value="distributed">Κατανεμημένη</option></select></div>
        <div><label>Κατεύθυνση</label><select id="pdDir"><option value="">Από αριστερά προς τα δεξιά</option><option value="rtl">Από δεξιά προς τα αριστερά</option></select></div>
        <div><label>Εσοχή αριστερά (cm)</label><input type="number" id="pdLeft" step="0.1" min="0" value="${ptToCm((a.indent || 0) * 36).toFixed(2)}"></div>
        <div><label>Εσοχή δεξιά (cm)</label><input type="number" id="pdRight" step="0.1" min="0" value="${ptToCm(a.indentRight || 0).toFixed(2)}"></div>
        <div><label>Ειδική</label><select id="pdSpecial"><option value="">(καμία)</option><option value="first">Πρώτη γραμμή</option><option value="hanging">Προεξοχή</option></select></div>
        <div><label>Κατά (cm)</label><input type="number" id="pdBy" step="0.1" min="0" value="${ptToCm(Math.abs(a.firstLine || 0)).toFixed(2)}"></div>
        <div><label>Διάστημα πριν (pt)</label><input type="number" id="pdBefore" step="1" min="0" value="${a.spaceBefore ?? 0}"></div>
        <div><label>Διάστημα μετά (pt)</label><input type="number" id="pdAfter" step="1" min="0" value="${a.spaceAfter ?? 8}"></div>
        <div><label>Διάστιχο</label><select id="pdLh"><option value="1">Μονό</option><option value="1.15">1,15</option><option value="1.5">1,5 γραμμές</option><option value="2">Διπλό</option><option value="2.5">2,5</option><option value="3">Τριπλό</option></select></div>
        <div></div>
      </div></div>
      <div data-ptp="2" hidden><label>Σελιδοποίηση</label><div class="checks2">
        ${chk('pdWidow', 'Έλεγχος μεμονωμένων γραμμών', a.noWidow !== true)}${chk('pdKeepNext', 'Διατήρηση με επόμενη', a.keepNext)}
        ${chk('pdKeepLines', 'Διατήρηση γραμμών μαζί', a.keepLines)}${chk('pdBreak', 'Αλλαγή σελίδας πριν', a.pageBreakBefore)}</div>
        <p class="muted small">Ισχύουν στην εκτύπωση, στο PDF και στο .docx.</p>
        <div class="ms-row"><button type="button" class="pill sm" id="pdTabs">Στηλοθέτες…</button></div></div>`,
    [{ label: 'Ορισμός ως προεπιλογής', value: 'default' }, { label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => {
      d.querySelector('#pdAlign').value = a.distributed ? 'distributed' : a.textAlign || 'left'; d.querySelector('#pdSpecial').value = special; d.querySelector('#pdLh').value = a.lineHeight || '1.15'; d.querySelector('#pdDir').value = a.dir || '';
      d.querySelectorAll('[data-pt]').forEach((b) => b.addEventListener('click', () => { d.querySelectorAll('[data-pt]').forEach((x) => x.classList.toggle('on', x === b)); d.querySelectorAll('[data-ptp]').forEach((p) => { p.hidden = p.dataset.ptp !== b.dataset.pt; }); }));
      d.querySelector('#pdTabs').addEventListener('click', () => d.close('tabs'));
    });
    if (r === 'default') return commands.setDefaultParagraph(+$('#pdAfter').value, $('#pdLh').value);
    if (r !== 'ok' && r !== 'tabs') return;
    const by = cmToPt(+$('#pdBy').value); const sp = $('#pdSpecial').value; const al = $('#pdAlign').value;
    ch().setTextAlign(al === 'distributed' ? 'justify' : al).setParagraphSpacing({
      indent: cmToPt(+$('#pdLeft').value) / 36, indentRight: cmToPt(+$('#pdRight').value) || null,
      firstLine: sp === 'first' ? by : sp === 'hanging' ? -by : null, spaceBefore: +$('#pdBefore').value, spaceAfter: +$('#pdAfter').value, lineHeight: $('#pdLh').value,
      distributed: al === 'distributed' || null, dir: $('#pdDir').value || null,
      noWidow: $('#pdWidow').checked ? null : true, keepNext: $('#pdKeepNext').checked || null, keepLines: $('#pdKeepLines').checked || null, pageBreakBefore: $('#pdBreak').checked || null,
    }).run();
    if (r === 'tabs') commands.tabsDialog();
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
  editor.view.dom.addEventListener('mouseup', () => setTimeout(placeMiniBar, 10));
  document.addEventListener('keyup', (e) => { if (e.shiftKey && e.key.startsWith('Arrow')) placeMiniBar(); });
  $('#canvas').addEventListener('scroll', () => { $('#miniBar').hidden = true; }, { passive: true });
  $('#miniBar').addEventListener('mousedown', (e) => { if (!e.target.closest('input, select')) e.preventDefault(); });
  // μίνι γραμμή: γραμματοσειρά, μέγεθος, στυλ
  $('#mbSize').innerHTML = SIZES.map((x) => `<option value="${x}">${String(x).replace('.', ',')}</option>`).join('');
  $('#mbFont').addEventListener('change', (e) => { const f = e.target.value.trim(); if (f) applyFont(f); });
  $('#mbFont').addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); e.target.dispatchEvent(new Event('change')); } });
  $('#mbSize').addEventListener('change', (e) => setFontSize(+e.target.value));
  $('#mbStyle').addEventListener('change', (e) => applyStyle(e.target.value));
}
