// Εισαγωγή: πίνακες, εικόνες, σχήματα, εικονίδια, γραφήματα, εξισώσεις, SmartArt, γρήγορα τμήματα.
import { DOMSerializer } from '@tiptap/pm/model';
import { $, $$, ch, commands, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, toast } from '../app/ui.js';
import { fieldCtx } from '../editor/fields.js';
import { layoutPageBreaks } from '../editor/layout.js';
import { SHAPES, SMARTART, chartSvg, shapeSvg, smartArtSvg, svgToDataUrl } from '../graphics/svg.js';
import { colors, pageCount } from './home.js';
import { pageDims } from './page.js';
import { ICONS } from '../core/icons.js';
import * as P from '../core/platform.js';

const ico = (n) => n;
 // σημάδι για το scripts/gen-icons.mjs
const INSERT_ICONS = [ico('heart'), ico('star'), ico('check'), ico('phone'), ico('mail'), ico('house'), ico('map-pin'), ico('user'), ico('users'), ico('calendar'),
  ico('clock-3'), ico('lightbulb'), ico('flag'), ico('bell'), ico('camera'), ico('music'), ico('cloud'), ico('sun'), ico('zap'), ico('award'), ico('gift'),
  ico('thumbs-up'), ico('shopping-cart'), ico('briefcase'), ico('book'), ico('car'), ico('plane'), ico('leaf'), ico('coffee'), ico('rocket'), ico('target'),
  ico('trending-up'), ico('dollar-sign'), ico('euro'), ico('settings-2'), ico('smile'), ico('circle-dot')];
const pascal = (n) => n.split('-').map((p) => p[0].toUpperCase() + p.slice(1)).join('');
export function insertIcon(name) {
  const node = ICONS[pascal(name)];
  if (!node) return;
  const inner = node.map(([tag, attrs]) => `<${tag} ${Object.entries(attrs).map(([k, v]) => `${k}="${v}"`).join(' ')}/>`).join('');
  insertSvgImage(`<svg xmlns="http://www.w3.org/2000/svg" width="96" height="96" viewBox="0 0 24 24" fill="none" stroke="${colors.color || '#1f6feb'}" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">${inner}</svg>`, 96, { icon: { name, color: colors.color || '#1f6feb', stroke: 2 } });
}
export function insertSvgImage(svg, width, extra = {}) { ch().insertContent({ type: 'image', attrs: { src: svgToDataUrl(svg), width, ...extra } }).run(); }
/* ---------- Εισαγωγή ---------- */
export function insertCover(kind) {
  const today = new Date().toLocaleDateString('el-GR', { day: 'numeric', month: 'long', year: 'numeric' });
  const user = escHtml(store.get('user', 'Χρήστης'));
  const html = {
    classic: `<p style="margin-top:160pt" class="doc-title-style">Τίτλος εγγράφου</p><p data-pstyle="subtitle" class="ps-subtitle">Υπότιτλος εγγράφου</p><p data-border="top" class="pb-top" style="margin-top:220pt">${user}</p><p>${today}</p>`,
    modern: `<div data-textbox data-box-style="accent"><p style="margin-top:40pt"><span style="font-size:40pt"><strong>Τίτλος εγγράφου</strong></span></p><p><span style="font-size:16pt">Υπότιτλος ή σύντομη περιγραφή</span></p><p style="margin-top:20pt">${user} · ${today}</p></div>`,
    bold: `<p style="text-align:center;margin-top:180pt"><span style="font-size:48pt;font-family:Georgia" data-effect="gradient"><strong>ΤΙΤΛΟΣ</strong></span></p><p style="text-align:center"><span style="font-size:16pt;letter-spacing:4pt">ΥΠΟΤΙΤΛΟΣ ΕΓΓΡΑΦΟΥ</span></p><p style="text-align:center;margin-top:200pt">${user}<br>${today}</p>`,
  }[kind];
  if (state.page.design?.cover) { let brk = null; editor.state.doc.forEach((n, off) => { if (brk == null && n.type.name === 'pageBreak') brk = off + n.nodeSize; }); if (brk != null) editor.chain().deleteRange({ from: 0, to: brk }).run(); }
  editor.chain().focus().insertContentAt(0, html + '<div class="page-break"></div>').run();
  state.page.design.cover = true;
  $('#canvas').scrollTop = 0; layoutPageBreaks(editor);
}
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
/* ---------- Πίνακας: στυλ ---------- */
const TSTYLES = { grid: ['#fff', '#fff', '#fff', '#fff'], plain: ['transparent', 'transparent', 'transparent', 'transparent'], header: ['#1f6feb', '#fff', '#fff', '#fff'], banded: ['#1f6feb', '#dbeafe', '#fff', '#dbeafe'], minimal: ['#e5e7eb', '#fff', '#fff', '#fff'], dark: ['#1f2937', '#f3f4f6', '#fff', '#f3f4f6'] };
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
  const w = Math.min(+svg.match(/width="(\d+)"/)[1], pageDims().w - pageDims().ml - pageDims().mr);
  if (existing) ch().updateAttributes('image', { src: svgToDataUrl(svg), smartart: JSON.stringify(data), width: w, height: null }).run();
  else ch().insertContent({ type: 'image', attrs: { src: svgToDataUrl(svg), width: w, smartart: JSON.stringify(data), alt: data.items.join(', ') } }).run();
}
const FIELD_NAMES = { date: 'Ημερομηνία', time: 'Ώρα', filename: 'Όνομα αρχείου', numpages: 'Αριθμός σελίδων', numwords: 'Αριθμός λέξεων', author: 'Συντάκτης', title: 'Τίτλος', subject: 'Θέμα', user: 'Όνομα χρήστη' };
export function renderQuickParts() {
  const saved = store.get('quickParts', []).map((q) => ({ gallery: 'quick', ...q }));
  const item = (q) => `<button data-qp="${saved.indexOf(q)}"><b>${escHtml(q.name)}</b><small>${escHtml(q.preview || '')}</small></button>`;
  const quick = saved.filter((q) => q.gallery === 'quick'); const auto = saved.filter((q) => q.gallery === 'autotext');
  const PROPS = [['Title', 'Τίτλος'], ['Author', 'Συντάκτης'], ['Subject', 'Θέμα'], ['Keywords', 'Λέξεις-κλειδιά'], ['Comments', 'Σχόλια'], ['Category', 'Κατηγορία'], ['Company', 'Εταιρεία'], ['Manager', 'Διευθυντής'], ['Status', 'Κατάσταση']];
  $('#quickPartsMenu').innerHTML = `${quick.length ? '<div class="menu-h">Γρήγορα τμήματα</div>' + quick.map(item).join('') : ''}
    <div class="menu-h">Αυτόματο κείμενο</div>${auto.length ? auto.map(item).join('') : '<div class="muted small" style="padding:4px 10px">Γράψε το όνομα μιας καταχώρησης και πάτησε F3.</div>'}<button data-cmd="saveAutoText">Αποθήκευση επιλογής στη συλλογή Αυτόματου κειμένου…</button>
    <div class="menu-h">Ιδιότητα εγγράφου (επεξεργάσιμη με διπλό κλικ)</div><div class="qp-props">${PROPS.map(([k, l]) => `<button data-field-code="DOCPROPERTY ${k} \\* MERGEFORMAT">${l}</button>`).join('')}</div>
    <div class="menu-sep"></div><button data-cmd="fieldDialog"><i data-lucide="braces"></i> Πεδίο…</button><button data-cmd="barcode"><i data-lucide="qr-code"></i> Γραμμωτός κώδικας…</button><button data-cmd="buildingBlocks"><i data-lucide="library"></i> Οργανωτής δομικών στοιχείων…</button>
    <button data-cmd="saveToGallery"><i data-lucide="save"></i> Αποθήκευση επιλογής στη συλλογή γρήγορων τμημάτων…</button>`;
}

/** Συνδέει τα στοιχεία της διεπαφής (καλείται μία φορά στην εκκίνηση). */
export function init() {
  /* ---------- Σχήματα, εικονίδια, γραφήματα ---------- */
  $('#shapesMenu').innerHTML = Object.keys(SHAPES).map((k) => `<button data-shape="${k}" title="${k}">${shapeSvg(k, '#c7d2fe')}</button>`).join('')
    + `<label class="pal-more" style="grid-column:1/-1">Χρώμα γεμίσματος <input type="color" id="shapeColor" value="#c7d2fe"></label>`;
  $('#shapeColor').addEventListener('input', (e) => { colors.shapeColor = e.target.value; });
  $('#iconsMenu').innerHTML = INSERT_ICONS.map((n) => `<button data-icon="${n}" title="${n}"><i data-lucide="${n}"></i></button>`).join('');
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
  editor.on('editEquation', ({ pos, latex }) => editEquation(pos, latex));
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
  $('#tableStyles').innerHTML = Object.entries(TSTYLES).map(([k, c]) => `<button class="tstyle" data-tstyle="${k}" title="${k}">${c.map((x) => `<i style="background:${x};${k === 'grid' ? 'outline:1px solid #9ca3af' : ''}"></i>`).join('')}</button>`).join('');
  /* ---------- SmartArt ---------- */
  commands.smartArt = (existing = null) => smartArtDialog(existing);
  editor.view.dom.addEventListener('dblclick', (e) => { const img = e.target.closest('img[data-smartart]'); if (img) smartArtDialog(img.getAttribute('data-smartart')); });
  /* ---------- Γρήγορα τμήματα ---------- */
  fieldCtx.values = () => ({
    date: new Date().toLocaleDateString('el-GR', { day: 'numeric', month: 'long', year: 'numeric' }),
    time: new Date().toLocaleTimeString('el-GR', { hour: '2-digit', minute: '2-digit' }),
    filename: state.name, numpages: pageCount(), numwords: editor.storage.characterCount?.words() ?? 0,
    author: state.page.props?.author || store.get('user', ''), title: state.page.props?.title || state.name.replace(/\.[^.]+$/, ''),
    subject: state.page.props?.subject || '', user: store.get('user', ''),
  });
  $('#quickPartsMenu').addEventListener('click', (e) => {
    const q = e.target.closest('[data-qp]'); const f = e.target.closest('[data-field-ins]'); const fc = e.target.closest('[data-field-code]');
    if (q) { closeMenus(); commands.insertBlock(store.get('quickParts', [])[+q.dataset.qp]); }
    if (f) { closeMenus(); ch().insertContent({ type: 'docField', attrs: { kind: f.dataset.fieldIns } }).run(); }
    if (fc) { closeMenus(); commands.insertField(fc.dataset.fieldCode.replace(/\\\\/g, '\\')); }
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
}
