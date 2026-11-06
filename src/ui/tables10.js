// Εργαλεία πίνακα (καρτέλα «Διάταξη πίνακα»): επιλογή κελιού/γραμμής/στήλης/πίνακα, γραμμές πλέγματος, διαίρεση πίνακα
// (Ctrl+Shift+Enter), ίση κατανομή, ακριβές ύψος/πλάτος, στοίχιση σε 9 θέσεις, περιθώρια κελιών, ταξινόμηση, μετατροπή σε κείμενο,
// μετακίνηση γραμμών (Alt+Shift+↑/↓), κουμπιά εισαγωγής στην αιώρηση, εισαγωγή/διαγραφή κελιών με μετατόπιση, αυτόματη
// προσαρμογή, κατεύθυνση κειμένου, Ιδιότητες πίνακα, επανάληψη κεφαλίδων, τύποι, περιγράμματα & πινέλο περιγραμμάτων,
// νέο στυλ πίνακα, λαβή μετακίνησης πίνακα.
import { CellSelection, TableMap, selectedRect } from '@tiptap/pm/tables';
import { TextSelection } from '@tiptap/pm/state';
import { $, $$, ch, commands, escHtml, state } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, selectTab, toast, toggleMenu } from '../app/ui.js';
import { icons } from '../core/icons.js';

const PT = 72 / 96;
function tableAt(pos = editor.state.selection.from) {
  const $p = editor.state.doc.resolve(pos);
  for (let d = $p.depth; d > 0; d--) if ($p.node(d).type.name === 'table') return { node: $p.node(d), pos: $p.before(d), start: $p.start(d), depth: d, $p };
  return null;
}
const need = () => { const t = tableAt(); if (!t) toast('Τοποθέτησε τον κέρσορα μέσα σε πίνακα.'); return t; };
function rectNow() { try { return selectedRect(editor.state); } catch { return null; } }
function cellsInSel(fn) {
  const t = need(); if (!t) return;
  const rect = rectNow(); if (!rect) return;
  const tr = editor.state.tr; const seen = new Set();
  for (let r = rect.top; r < rect.bottom; r++) for (let c = rect.left; c < rect.right; c++) {
    const off = rect.map.map[r * rect.map.width + c]; if (seen.has(off)) continue; seen.add(off);
    const pos = rect.tableStart + off; const node = tr.doc.nodeAt(pos); if (node) fn(tr, pos, node, r, c, rect);
  }
  editor.view.dispatch(tr);
}
function setTableAttrs(patch) { const t = need(); if (!t) return; editor.chain().focus().command(({ tr }) => { tr.setNodeMarkup(t.pos, undefined, { ...t.node.attrs, ...patch }); return true; }).run(); }

/* ---------- Επιλογή ---------- */
function select(kind) {
  closeMenus(); const t = need(); if (!t) return;
  const map = TableMap.get(t.node); const rect = rectNow(); const doc = editor.state.doc;
  const cellPos = (r, c) => t.start + map.map[r * map.width + c];
  let a; let b;
  if (kind === 'cell') { a = b = cellPos(rect.top, rect.left); }
  else if (kind === 'row') { a = cellPos(rect.top, 0); b = cellPos(rect.bottom - 1, map.width - 1); }
  else if (kind === 'col') { a = cellPos(0, rect.left); b = cellPos(map.height - 1, rect.right - 1); }
  else { a = cellPos(0, 0); b = cellPos(map.height - 1, map.width - 1); }
  editor.view.dispatch(editor.state.tr.setSelection(CellSelection.create(doc, a, b)));
  editor.view.focus();
}

/* ---------- Διαίρεση πίνακα ---------- */
function splitTable() {
  const t = need(); if (!t) return;
  const $p = t.$p; const rowIdx = $p.index(t.depth); if (rowIdx === 0) { // πριν από τον πίνακα: κενή παράγραφος
    editor.chain().focus().insertContentAt(t.pos, { type: 'paragraph' }).run(); return;
  }
  const rows = []; t.node.forEach((r) => rows.push(r));
  const A = editor.schema.nodes.table.create(t.node.attrs, rows.slice(0, rowIdx)); const B = editor.schema.nodes.table.create(t.node.attrs, rows.slice(rowIdx));
  const tr = editor.state.tr.replaceWith(t.pos, t.pos + t.node.nodeSize, [A, editor.schema.nodes.paragraph.create(), B]);
  tr.setSelection(TextSelection.create(tr.doc, t.pos + A.nodeSize + 1));
  editor.view.dispatch(tr); editor.view.focus();
}

/* ---------- Κατανομή / μεγέθη ---------- */
function distributeCols() {
  const t = need(); if (!t) return;
  const map = TableMap.get(t.node); const dom = editor.view.nodeDOM(t.pos); const table = dom?.querySelector?.('table') || dom;
  const total = table?.getBoundingClientRect ? table.getBoundingClientRect().width / (state.zoom / 100) : 600; const w = Math.floor(total / map.width);
  const tr = editor.state.tr; const done = new Set();
  map.map.forEach((off) => { if (done.has(off)) return; done.add(off); const pos = t.start + off; const n = tr.doc.nodeAt(pos); tr.setNodeMarkup(pos, undefined, { ...n.attrs, colwidth: Array(n.attrs.colspan || 1).fill(w) }); });
  editor.view.dispatch(tr);
}
function distributeRows() {
  const t = need(); if (!t) return;
  const dom = editor.view.nodeDOM(t.pos); const rows = [...(dom?.querySelectorAll?.('tr') || [])]; const max = Math.max(...rows.map((r) => r.getBoundingClientRect().height / (state.zoom / 100)), 20);
  const tr = editor.state.tr; let p = t.pos + 1; t.node.forEach((row) => { tr.setNodeMarkup(p, undefined, { ...row.attrs, rheight: Math.round(max * PT), hrule: 'atLeast' }); p += row.nodeSize; });
  editor.view.dispatch(tr);
}
function setRowHeight(pt, rule = 'atLeast') { cellsInSel(() => {}); const t = need(); if (!t) return; const rect = rectNow(); const tr = editor.state.tr; let p = t.pos + 1; let i = 0; t.node.forEach((row) => { if (i >= rect.top && i < rect.bottom) tr.setNodeMarkup(p, undefined, { ...row.attrs, rheight: pt || null, hrule: pt ? rule : null }); p += row.nodeSize; i++; }); editor.view.dispatch(tr); }
function setColWidth(px) { cellsInSel((tr, pos, n) => tr.setNodeMarkup(pos, undefined, { ...n.attrs, colwidth: px ? Array(n.attrs.colspan || 1).fill(Math.round(px / (n.attrs.colspan || 1))) : null })); }

/* ---------- Στοίχιση κελιών ---------- */
function alignCell(v, h) {
  cellsInSel((tr, pos, n) => {
    tr.setNodeMarkup(pos, undefined, { ...n.attrs, valign: v === 'top' ? null : v });
    n.forEach((child, off) => { if (child.isTextblock) tr.setNodeMarkup(pos + 1 + off, undefined, { ...child.attrs, textAlign: h === 'left' ? null : h }); });
  });
}
async function cellMargins() {
  closeMenus(); const t = need(); if (!t) return; const cp = t.node.attrs.cellPad || { t: 0, b: 0, l: 5.4, r: 5.4 };
  const r = await dialog('Επιλογές πίνακα', `<label>Προεπιλεγμένα περιθώρια κελιών (pt)</label><div class="grid2"><div><label>Επάνω</label><input type="number" id="cmT" step="0.5" value="${cp.t}"></div><div><label>Αριστερά</label><input type="number" id="cmL" step="0.5" value="${cp.l}"></div><div><label>Κάτω</label><input type="number" id="cmB" step="0.5" value="${cp.b}"></div><div><label>Δεξιά</label><input type="number" id="cmR" step="0.5" value="${cp.r}"></div></div><label class="tg"><input type="checkbox" id="cmAuto" ${t.node.attrs.tlayout === 'auto' ? 'checked' : ''}> Αυτόματη αλλαγή μεγέθους για προσαρμογή στο περιεχόμενο</label>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r === 'ok') setTableAttrs({ cellPad: { t: +$('#cmT').value || 0, b: +$('#cmB').value || 0, l: +$('#cmL').value || 0, r: +$('#cmR').value || 0 }, tlayout: $('#cmAuto').checked ? 'auto' : t.node.attrs.tlayout === 'auto' ? null : t.node.attrs.tlayout });
}

/* ---------- Ταξινόμηση / μετατροπή ---------- */
async function sortTable() {
  closeMenus(); const t = need(); if (!t) return;
  const rows = []; t.node.forEach((r) => rows.push(r)); const head = rows[0];
  const cols = []; head.forEach((c, _, i) => cols.push(c.textContent.trim() || `Στήλη ${cols.length + 1}`));
  const r = await dialog('Ταξινόμηση', `<label class="tg"><input type="checkbox" id="stHead" ${head.firstChild?.type.name === 'tableHeader' ? 'checked' : ''}> Η λίστα έχει γραμμή κεφαλίδων</label>${[1, 2, 3].map((k) => `<div class="grid3"><div><label>${k === 1 ? 'Ταξινόμηση κατά' : 'Στη συνέχεια κατά'}</label><select id="stC${k}">${k > 1 ? '<option value="">(καμία)</option>' : ''}${cols.map((c, i) => `<option value="${i}">${escHtml(c)}</option>`).join('')}</select></div><div><label>Τύπος</label><select id="stT${k}"><option value="text">Κείμενο</option><option value="num">Αριθμός</option><option value="date">Ημερομηνία</option></select></div><div><label>Σειρά</label><select id="stO${k}"><option value="1">Αύξουσα</option><option value="-1">Φθίνουσα</option></select></div></div>`).join('')}`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r !== 'ok') return;
  const keys = [1, 2, 3].map((k) => ({ c: $(`#stC${k}`).value, t: $(`#stT${k}`).value, o: +$(`#stO${k}`).value })).filter((k) => k.c !== '');
  const hasHead = $('#stHead').checked; const body = rows.slice(hasHead ? 1 : 0);
  const val = (row, k) => { const cell = row.maybeChild(+k.c); const s = (cell?.textContent || '').trim(); if (k.t === 'num') { const n = parseFloat(s.replace(/\./g, '').replace(',', '.')); return isNaN(n) ? -Infinity : n; } if (k.t === 'date') { const m = s.match(/(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})/); return m ? new Date(+m[3] < 100 ? 2000 + +m[3] : +m[3], +m[2] - 1, +m[1]).getTime() : Date.parse(s) || 0; } return s; };
  body.sort((a, b) => { for (const k of keys) { const x = val(a, k); const y = val(b, k); const c = typeof x === 'string' ? x.localeCompare(y, 'el', { numeric: true }) : x - y; if (c) return c * k.o; } return 0; });
  const newT = editor.schema.nodes.table.create(t.node.attrs, hasHead ? [rows[0], ...body] : body);
  editor.view.dispatch(editor.state.tr.replaceWith(t.pos, t.pos + t.node.nodeSize, newT));
}
async function tableToText() {
  closeMenus(); const t = need(); if (!t) return;
  const r = await dialog('Μετατροπή πίνακα σε κείμενο', '<label>Διαχωρισμός κειμένου με</label><div class="ms-row"><label class="tg"><input type="radio" name="ttS" value="para"> Σημάδια παραγράφων</label><label class="tg"><input type="radio" name="ttS" value="tab" checked> Στηλοθέτες</label><label class="tg"><input type="radio" name="ttS" value=";"> Ερωτηματικά</label><label class="tg"><input type="radio" name="ttS" value="other"> Άλλο: <input type="text" id="ttO" maxlength="3" value="-" style="width:40px"></label></div>', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r !== 'ok') return; const sep = document.querySelector('input[name="ttS"]:checked').value;
  const S = sep === 'tab' ? '\t' : sep === 'other' ? $('#ttO').value : sep;
  const paras = []; t.node.forEach((row) => { const cells = []; row.forEach((c) => cells.push(c.textContent)); if (sep === 'para') cells.forEach((x) => paras.push(x)); else paras.push(cells.join(S)); });
  const nodes = paras.map((x) => editor.schema.nodes.paragraph.create(null, x ? editor.schema.text(x) : null));
  editor.view.dispatch(editor.state.tr.replaceWith(t.pos, t.pos + t.node.nodeSize, nodes));
}

/* ---------- Μετακίνηση γραμμών ---------- */
function moveRow(dir) {
  const t = tableAt(); if (!t) return false;
  const rows = []; t.node.forEach((r) => rows.push(r)); const i = t.$p.index(t.depth); const j = i + dir; if (j < 0 || j >= rows.length) return true;
  [rows[i], rows[j]] = [rows[j], rows[i]];
  const off = editor.state.selection.from - t.$p.start(t.depth + 1);
  const newT = editor.schema.nodes.table.create(t.node.attrs, rows); const tr = editor.state.tr.replaceWith(t.pos, t.pos + t.node.nodeSize, newT);
  let p = t.pos + 1; for (let k = 0; k < j; k++) p += rows[k].nodeSize; tr.setSelection(TextSelection.near(tr.doc.resolve(p + 1 + Math.max(0, off))));
  editor.view.dispatch(tr); return true;
}

/* ---------- Εισαγωγή / διαγραφή κελιών ---------- */
async function insertCells() {
  closeMenus(); if (!need()) return;
  const r = await dialog('Εισαγωγή κελιών', '<label class="tg"><input type="radio" name="ic" value="right" checked> Μετατόπιση κελιών δεξιά</label><br><label class="tg"><input type="radio" name="ic" value="down"> Μετατόπιση κελιών κάτω</label><br><label class="tg"><input type="radio" name="ic" value="row"> Εισαγωγή ολόκληρης γραμμής</label><br><label class="tg"><input type="radio" name="ic" value="col"> Εισαγωγή ολόκληρης στήλης</label>', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r !== 'ok') return; const v = document.querySelector('input[name="ic"]:checked').value;
  if (v === 'row' || v === 'down') return editor.chain().focus().addRowBefore().run();
  if (v === 'col') return editor.chain().focus().addColumnBefore().run();
  const $p = editor.state.selection.$from; let d = $p.depth; while (d > 0 && !/^table(Cell|Header)$/.test($p.node(d).type.name)) d--;
  const cell = editor.schema.nodes.tableCell.createAndFill(); editor.view.dispatch(editor.state.tr.insert($p.before(d), cell));
}
async function deleteCells() {
  closeMenus(); if (!need()) return;
  const r = await dialog('Διαγραφή κελιών', '<label class="tg"><input type="radio" name="dc" value="left" checked> Μετατόπιση κελιών αριστερά</label><br><label class="tg"><input type="radio" name="dc" value="up"> Μετατόπιση κελιών επάνω</label><br><label class="tg"><input type="radio" name="dc" value="row"> Διαγραφή ολόκληρης γραμμής</label><br><label class="tg"><input type="radio" name="dc" value="col"> Διαγραφή ολόκληρης στήλης</label>', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r !== 'ok') return; const v = document.querySelector('input[name="dc"]:checked').value;
  if (v === 'row' || v === 'up') return editor.chain().focus().deleteRow().run();
  if (v === 'col') return editor.chain().focus().deleteColumn().run();
  const $p = editor.state.selection.$from; let d = $p.depth; while (d > 0 && !/^table(Cell|Header)$/.test($p.node(d).type.name)) d--;
  const row = $p.node(d - 1); if (row.childCount <= 1) return editor.chain().focus().deleteRow().run();
  const tr = editor.state.tr.delete($p.before(d), $p.after(d)); tr.insert(tr.mapping.map($p.end(d - 1)), editor.schema.nodes.tableCell.createAndFill()); editor.view.dispatch(tr);
}

/* ---------- Αυτόματη προσαρμογή / κατεύθυνση ---------- */
function autoFit(kind) {
  closeMenus(); const t = need(); if (!t) return;
  const tr = editor.state.tr;
  if (kind !== 'fixed') { const map = TableMap.get(t.node); new Set(map.map).forEach((off) => { const pos = t.start + off; const n = tr.doc.nodeAt(pos); tr.setNodeMarkup(pos, undefined, { ...n.attrs, colwidth: null }); }); }
  tr.setNodeMarkup(t.pos, undefined, { ...tr.doc.nodeAt(t.pos).attrs, tlayout: kind === 'contents' ? 'auto' : kind === 'window' ? 'window' : 'fixed', twidth: kind === 'window' ? 100 : null });
  editor.view.dispatch(tr);
}
function textDirection() { const DIR = [null, 'vertical-rl', 'vertical-lr']; cellsInSel((tr, pos, n) => tr.setNodeMarkup(pos, undefined, { ...n.attrs, textDir: DIR[(DIR.indexOf(n.attrs.textDir) + 1) % 3] })); }

/* ---------- Ιδιότητες πίνακα ---------- */
async function tableProps(tab = 'table') {
  closeMenus(); const t = need(); if (!t) return;
  const a = t.node.attrs; const rect = rectNow(); let rowNode = null; let i = 0; t.node.forEach((r) => { if (i++ === rect.top) rowNode = r; });
  const cell = editor.state.doc.nodeAt(rect.tableStart + rect.map.map[rect.top * rect.map.width + rect.left]);
  const T = (k, l) => `<button type="button" data-tp="${k}" class="${k === tab ? 'on' : ''}">${l}</button>`;
  const r = await dialog('Ιδιότητες πίνακα', `<div class="tabs-row">${T('table', 'Πίνακας')}${T('row', 'Γραμμή')}${T('col', 'Στήλη')}${T('cell', 'Κελί')}${T('alt', 'Εναλλακτικό κείμενο')}</div>
    <div data-tpp="table" ${tab === 'table' ? '' : 'hidden'}><div class="grid2"><div><label class="tg"><input type="checkbox" id="tpW" ${a.twidth ? 'checked' : ''}> Προτιμώμενο πλάτος (%)</label><input type="number" id="tpWv" min="10" max="100" value="${a.twidth || 100}"></div><div><label>Στοίχιση</label><select id="tpAl"><option value="">Αριστερά</option><option value="center">Στο κέντρο</option><option value="right">Δεξιά</option></select></div>
      <div><label>Εσοχή από αριστερά (pt)</label><input type="number" id="tpInd" value="${a.tindent || 0}"></div><div><label>Αναδίπλωση κειμένου</label><select id="tpWrap"><option value="">Καμία</option><option value="around">Γύρω</option></select></div></div>
      <div class="ms-row"><button type="button" class="pill sm" id="tpBorders">Περιγράμματα και σκίαση…</button><button type="button" class="pill sm" id="tpOpts">Επιλογές…</button></div></div>
    <div data-tpp="row" hidden><label>Γραμμή ${rect.top + 1}</label><div class="grid2"><div><label class="tg"><input type="checkbox" id="tpRH" ${rowNode?.attrs.rheight ? 'checked' : ''}> Καθορισμός ύψους (pt)</label><input type="number" id="tpRHv" value="${rowNode?.attrs.rheight || 14}"></div><div><label>Το ύψος γραμμής είναι</label><select id="tpRule"><option value="atLeast">Τουλάχιστον</option><option value="exact">Ακριβώς</option></select></div></div>
      <label class="tg"><input type="checkbox" id="tpSplit" ${rowNode?.attrs.cantSplit ? '' : 'checked'}> Να επιτρέπεται η αλλαγή γραμμής σε άλλη σελίδα</label><br><label class="tg"><input type="checkbox" id="tpRep" ${rowNode?.attrs.repeat ? 'checked' : ''}> Επανάληψη ως γραμμή κεφαλίδων στην αρχή κάθε σελίδας</label></div>
    <div data-tpp="col" hidden><label>Στήλη ${rect.left + 1}</label><label class="tg"><input type="checkbox" id="tpCW" ${cell?.attrs.colwidth ? 'checked' : ''}> Προτιμώμενο πλάτος (cm)</label><input type="number" id="tpCWv" step="0.1" value="${cell?.attrs.colwidth ? (cell.attrs.colwidth[0] / 37.8).toFixed(2) : 3}"></div>
    <div data-tpp="cell" hidden><label>Κατακόρυφη στοίχιση</label><div class="ms-row"><label class="tg"><input type="radio" name="tpV" value="top" ${!cell?.attrs.valign ? 'checked' : ''}> Επάνω</label><label class="tg"><input type="radio" name="tpV" value="middle" ${cell?.attrs.valign === 'middle' ? 'checked' : ''}> Στο κέντρο</label><label class="tg"><input type="radio" name="tpV" value="bottom" ${cell?.attrs.valign === 'bottom' ? 'checked' : ''}> Κάτω</label></div><label>Κατεύθυνση κειμένου</label><select id="tpDir"><option value="">Οριζόντια</option><option value="vertical-rl">Κατακόρυφα (από πάνω προς τα κάτω)</option><option value="vertical-lr">Κατακόρυφα (από κάτω προς τα πάνω)</option></select></div>
    <div data-tpp="alt" hidden><label>Τίτλος</label><input type="text" id="tpTitle" value="${escHtml(a.ttitle || '')}"><label>Περιγραφή</label><textarea id="tpDesc">${escHtml(a.tdesc || '')}</textarea></div>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => {
    d.querySelectorAll('[data-tp]').forEach((b) => b.addEventListener('click', () => { d.querySelectorAll('[data-tp]').forEach((x) => x.classList.toggle('on', x === b)); d.querySelectorAll('[data-tpp]').forEach((p) => { p.hidden = p.dataset.tpp !== b.dataset.tp; }); }));
    d.querySelector('#tpAl').value = a.talign || ''; d.querySelector('#tpWrap').value = a.twrap || ''; d.querySelector('#tpRule').value = rowNode?.attrs.hrule || 'atLeast'; d.querySelector('#tpDir').value = cell?.attrs.textDir || '';
    d.querySelector('#tpBorders').onclick = () => d.close('borders'); d.querySelector('#tpOpts').onclick = () => d.close('opts');
  });
  if (r === 'borders') return bordersDialog(); if (r === 'opts') return cellMargins();
  if (r !== 'ok') return;
  const tr = editor.state.tr;
  tr.setNodeMarkup(t.pos, undefined, { ...a, twidth: $('#tpW').checked ? +$('#tpWv').value || 100 : null, talign: $('#tpAl').value || null, tindent: +$('#tpInd').value || null, twrap: $('#tpWrap').value || null, ttitle: $('#tpTitle').value.trim() || null, tdesc: $('#tpDesc').value.trim() || null });
  let p = t.pos + 1; i = 0; t.node.forEach((row) => { if (i >= rect.top && i < rect.bottom) tr.setNodeMarkup(p, undefined, { ...row.attrs, rheight: $('#tpRH').checked ? +$('#tpRHv').value || null : null, hrule: $('#tpRule').value, cantSplit: !$('#tpSplit').checked, repeat: $('#tpRep').checked }); p += row.nodeSize; i++; });
  editor.view.dispatch(tr);
  const v = document.querySelector('input[name="tpV"]:checked')?.value; const dir = $('#tpDir').value || null; const cw = $('#tpCW').checked ? Math.round(+$('#tpCWv').value * 37.8) : null;
  cellsInSel((tr2, pos, n) => tr2.setNodeMarkup(pos, undefined, { ...n.attrs, valign: v === 'top' ? null : v, textDir: dir, ...(cw ? { colwidth: Array(n.attrs.colspan || 1).fill(cw) } : {}) }));
}

/* ---------- Περιγράμματα ---------- */
const pen = { style: 'solid', width: 1, color: '#000000' };
const penCss = () => `${pen.width}px ${pen.style} ${pen.color}`;
function applyBorders(kind) {
  closeMenus(); const t = need(); if (!t) return;
  const rect = rectNow(); const L = penCss();
  cellsInSel((tr, pos, n, r, c) => {
    const b = { ...(n.attrs.cborders || {}) };
    const top = r === rect.top; const bottom = r === rect.bottom - 1; const left = c === rect.left; const right = c === rect.right - 1;
    const set = (k, v) => { b[k] = v; };
    switch (kind) {
      case 'all': ['t', 'b', 'l', 'r'].forEach((k) => set(k, L)); break;
      case 'none': ['t', 'b', 'l', 'r'].forEach((k) => set(k, 'none')); break;
      case 'outside': if (top) set('t', L); if (bottom) set('b', L); if (left) set('l', L); if (right) set('r', L); break;
      case 'inside': if (!top) set('t', L); if (!bottom) set('b', L); if (!left) set('l', L); if (!right) set('r', L); break;
      case 'top': if (top) set('t', L); break; case 'bottom': if (bottom) set('b', L); break; case 'left': if (left) set('l', L); break; case 'right': if (right) set('r', L); break;
      case 'insideH': if (!top) set('t', L); if (!bottom) set('b', L); break; case 'insideV': if (!left) set('l', L); if (!right) set('r', L); break;
      default: break;
    }
    tr.setNodeMarkup(pos, undefined, { ...n.attrs, cborders: Object.keys(b).length ? b : null });
  });
}
async function bordersDialog() {
  closeMenus(); const t = need(); if (!t) return;
  const r = await dialog('Περιγράμματα και σκίαση', `<div class="grid2"><div><label>Στυλ</label><select id="bdS"><option value="solid">───── Συνεχής</option><option value="dashed">- - - Διακεκομμένη</option><option value="dotted">····· Διάστικτη</option><option value="double">═════ Διπλή</option></select></div><div><label>Χρώμα</label><input type="color" id="bdC" value="${pen.color}" style="width:100%;height:32px"></div><div><label>Πάχος (px)</label><select id="bdW">${[0.5, 1, 1.5, 2, 3, 4.5, 6].map((w) => `<option ${w === pen.width ? 'selected' : ''}>${w}</option>`).join('')}</select></div><div><label>Σκίαση κελιών</label><input type="color" id="bdShade" value="#ffffff" style="width:100%;height:32px"></div></div>
    <label>Ρύθμιση</label><div class="ms-row">${[['none', 'Κανένα'], ['outside', 'Πλαίσιο'], ['all', 'Όλα'], ['inside', 'Εσωτερικά']].map(([k, l], i) => `<label class="tg"><input type="radio" name="bdK" value="${k}" ${i === 2 ? 'checked' : ''}> ${l}</label>`).join('')}</div>
    <label>Εφαρμογή σε</label><select id="bdTo"><option value="sel">Επιλεγμένα κελιά</option><option value="table">Ολόκληρο τον πίνακα</option></select><label class="tg"><input type="checkbox" id="bdShadeOn"> Εφαρμογή σκίασης</label>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => { d.querySelector('#bdS').value = pen.style; });
  if (r !== 'ok') return;
  Object.assign(pen, { style: $('#bdS').value, color: $('#bdC').value, width: +$('#bdW').value });
  const kind = document.querySelector('input[name="bdK"]:checked').value; const shade = $('#bdShadeOn').checked ? $('#bdShade').value : null;
  if ($('#bdTo').value === 'table') select('table');
  applyBorders(kind);
  if (shade) cellsInSel((tr, pos, n) => tr.setNodeMarkup(pos, undefined, { ...n.attrs, background: shade }));
  if ($('#bdTo').value === 'table') setTableAttrs({ tborder: { style: pen.style, width: pen.width, color: pen.color } });
}
let painter = false;
function borderPainter() {
  painter = !painter; document.body.classList.toggle('border-painter', painter); $$('[data-cmd="borderPainter"]').forEach((b) => b.classList.toggle('on', painter));
  if (painter) toast('Πινέλο περιγραμμάτων: κάνε κλικ κοντά σε ένα άκρο κελιού για να εφαρμόσεις την πένα. Esc για τέλος.');
}

/* ---------- Τύπος ---------- */
async function formula() {
  closeMenus(); if (!need()) return;
  const t = tableAt(); const map = TableMap.get(t.node); const rect = rectNow();
  const above = rect.top > 0; const sug = above ? '=SUM(ABOVE)' : '=SUM(LEFT)';
  const r = await dialog('Τύπος', `<label>Τύπος</label><input type="text" id="fmF" value="${sug}" style="font-family:Consolas,monospace"><div class="grid2"><div><label>Μορφή αριθμού</label><select id="fmN"><option value="">(καμία)</option><option>0</option><option>#,##0</option><option>#,##0.00</option><option>#,##0.00 €</option><option>0%</option><option>0.00%</option></select></div><div><label>Επικόλληση συνάρτησης</label><select id="fmP"><option value=""></option>${['ABS', 'AND', 'AVERAGE', 'COUNT', 'DEFINED', 'FALSE', 'IF', 'INT', 'MAX', 'MIN', 'MOD', 'NOT', 'OR', 'PRODUCT', 'ROUND', 'SIGN', 'SUM', 'TRUE'].map((f) => `<option>${f}</option>`).join('')}</select></div></div><p class="muted small">Αναφορές: ABOVE, BELOW, LEFT, RIGHT ή κελιά όπως A1, B2:B5 (στήλες A, B, C… — ο πίνακας έχει ${map.width} στήλες).</p>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => { d.querySelector('#fmP').addEventListener('change', (e) => { if (!e.target.value) return; const i = d.querySelector('#fmF'); i.value += e.target.value + '()'; i.focus(); e.target.value = ''; }); });
  if (r !== 'ok') return; let code = $('#fmF').value.trim(); if (!code.startsWith('=')) code = '=' + code; if ($('#fmN').value) code += ` \\# "${$('#fmN').value}"`;
  commands.insertField(code);
}

/* ---------- Κουμπιά εισαγωγής στην αιώρηση & λαβή πίνακα ---------- */
function hoverInsert() {
  const btn = document.createElement('button'); btn.className = 'tbl-plus'; btn.textContent = '+'; btn.hidden = true; document.body.appendChild(btn);
  const handle = document.createElement('button'); handle.className = 'tbl-handle'; handle.title = 'Σύρε για μετακίνηση του πίνακα · κλικ για επιλογή'; handle.textContent = '✥'; handle.hidden = true; document.body.appendChild(handle);
  let target = null; let hTable = null;
  editor.view.dom.addEventListener('mousemove', (e) => {
    const table = e.target.closest?.('table'); if (!table) return;
    const tr = e.target.closest('tr'); const td = e.target.closest('td,th'); const tb = table.getBoundingClientRect();
    hTable = table; Object.assign(handle.style, { left: tb.left - 18 + 'px', top: tb.top - 18 + 'px' }); handle.hidden = false;
    if (tr && e.clientX - tb.left < 14) { const r = tr.getBoundingClientRect(); const after = e.clientY > r.top + r.height / 2; target = { kind: 'row', after, el: td || tr.firstElementChild }; Object.assign(btn.style, { left: tb.left - 22 + 'px', top: (after ? r.bottom : r.top) - 9 + 'px' }); btn.hidden = false; btn.title = 'Εισαγωγή γραμμής'; return; }
    if (td && e.clientY - tb.top < 10) { const r = td.getBoundingClientRect(); const after = e.clientX > r.left + r.width / 2; target = { kind: 'col', after, el: td }; Object.assign(btn.style, { left: (after ? r.right : r.left) - 9 + 'px', top: tb.top - 22 + 'px' }); btn.hidden = false; btn.title = 'Εισαγωγή στήλης'; return; }
  });
  editor.view.dom.addEventListener('mouseleave', () => { setTimeout(() => { if (!btn.matches(':hover')) btn.hidden = true; if (!handle.matches(':hover')) handle.hidden = true; }, 300); });
  btn.addEventListener('mousedown', (e) => e.preventDefault());
  btn.addEventListener('click', () => {
    if (!target) return; const pos = editor.view.posAtDOM(target.el, 0); editor.chain().focus().setTextSelection(pos).run();
    if (target.kind === 'row') (target.after ? commands.addRowAfter : commands.addRowBefore)(); else (target.after ? commands.addColumnAfter : commands.addColumnBefore)();
    btn.hidden = true;
  });
  // λαβή: κλικ = επιλογή πίνακα, σύρσιμο = μετακίνηση
  let drag = null;
  handle.addEventListener('mousedown', (e) => { if (!hTable) return; e.preventDefault(); drag = { x: e.clientX, y: e.clientY, moved: false, pos: editor.view.posAtDOM(hTable.querySelector('td,th'), 0) }; });
  window.addEventListener('mousemove', (e) => { if (drag && Math.abs(e.clientY - drag.y) + Math.abs(e.clientX - drag.x) > 6) { drag.moved = true; document.body.classList.add('dragging-table'); } });
  window.addEventListener('mouseup', (e) => {
    if (!drag) return; const d = drag; drag = null; document.body.classList.remove('dragging-table');
    const t = tableAt(d.pos); if (!t) return;
    if (!d.moved) { editor.chain().focus().setTextSelection(d.pos).run(); return select('table'); }
    const hit = editor.view.posAtCoords({ left: e.clientX, top: e.clientY }); if (!hit) return;
    const $h = editor.state.doc.resolve(hit.pos); const to = $h.depth ? $h.before(1) : hit.pos; if (to >= t.pos && to <= t.pos + t.node.nodeSize) return;
    const tr = editor.state.tr; const node = t.node;
    if (to > t.pos) { tr.insert(to, node); tr.delete(t.pos, t.pos + node.nodeSize); } else { tr.delete(t.pos, t.pos + node.nodeSize); tr.insert(to, node); }
    editor.view.dispatch(tr);
  });
  // πινέλο περιγραμμάτων
  editor.view.dom.addEventListener('mousedown', (e) => {
    if (!painter) return; const td = e.target.closest('td,th'); if (!td) return; e.preventDefault(); e.stopPropagation();
    const r = td.getBoundingClientRect(); const dx = [e.clientX - r.left, r.right - e.clientX]; const dy = [e.clientY - r.top, r.bottom - e.clientY];
    const side = Math.min(...dx, ...dy) === dx[0] ? 'l' : Math.min(...dx, ...dy) === dx[1] ? 'r' : Math.min(...dx, ...dy) === dy[0] ? 't' : 'b';
    const pos = editor.view.posAtDOM(td, 0); const $p = editor.state.doc.resolve(pos); let d = $p.depth; while (d > 0 && !/^table(Cell|Header)$/.test($p.node(d).type.name)) d--;
    const cellPos = $p.before(d); const n = editor.state.doc.nodeAt(cellPos);
    editor.view.dispatch(editor.state.tr.setNodeMarkup(cellPos, undefined, { ...n.attrs, cborders: { ...(n.attrs.cborders || {}), [side]: e.shiftKey ? 'none' : penCss() } }));
  }, true);
  document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && painter) borderPainter(); });
}

function layoutPanel() {
  const tab = $('#tableTab'); if (!tab || $('#tableLayoutTab')) return;
  tab.textContent = 'Σχεδίαση πίνακα';
  tab.insertAdjacentHTML('afterend', '<button class="tab contextual" data-tab="tablelayout" id="tableLayoutTab" hidden>Διάταξη</button>');
  $('#tableLayoutTab').addEventListener('click', () => { selectTab('tablelayout'); setTimeout(() => commands.fitRibbon?.(), 0); });
  $('[data-panel="table"]').insertAdjacentHTML('afterend', `<div class="panel" data-panel="tablelayout">
    <div class="group"><div class="row"><div class="dropdown"><button class="btn big" data-cmd="tblSelectMenu"><i data-lucide="mouse-pointer-2"></i><span>Επιλογή</span></button><div class="menu list-menu" id="tblSelectMenu"><button data-cmd="selCell">Επιλογή κελιού</button><button data-cmd="selCol">Επιλογή στήλης</button><button data-cmd="selRow">Επιλογή γραμμής</button><button data-cmd="selTable">Επιλογή πίνακα</button></div></div>
      <button class="btn big" data-cmd="tblGridlines"><i data-lucide="grid-3x3"></i><span>Γραμμές πλέγματος</span></button><button class="btn big" data-cmd="tableProps"><i data-lucide="settings-2"></i><span>Ιδιότητες</span></button></div><label>Πίνακας</label></div>
    <div class="group"><div class="row"><button class="btn big" data-cmd="drawTable"><i data-lucide="pencil"></i><span>Σχεδίαση</span></button><button class="btn big" data-cmd="tableEraser"><i data-lucide="eraser"></i><span>Γόμα</span></button></div><label>Σχεδίαση</label></div>
    <div class="group"><div class="row"><div class="dropdown"><button class="btn big" data-cmd="tblDeleteMenu"><i data-lucide="trash-2"></i><span>Διαγραφή</span></button><div class="menu list-menu" id="tblDeleteMenu"><button data-cmd="deleteCells">Διαγραφή κελιών…</button><button data-cmd="deleteColumn">Διαγραφή στηλών</button><button data-cmd="deleteRow">Διαγραφή γραμμών</button><button data-cmd="deleteTable">Διαγραφή πίνακα</button></div></div>
      <button class="btn big" data-cmd="addRowBefore"><i data-lucide="between-horizontal-end"></i><span>Εισαγωγή επάνω</span></button><div class="col"><button class="btn lbl" data-cmd="addRowAfter"><i data-lucide="between-horizontal-start"></i><span>Εισαγωγή κάτω</span></button><button class="btn lbl" data-cmd="addColumnBefore"><i data-lucide="between-vertical-end"></i><span>Εισαγωγή αριστερά</span></button><button class="btn lbl" data-cmd="addColumnAfter"><i data-lucide="between-vertical-start"></i><span>Εισαγωγή δεξιά</span></button></div></div><label>Γραμμές &amp; στήλες <button class="launcher" data-cmd="insertCells" title="Εισαγωγή κελιών"><i data-lucide="square-arrow-out-down-right"></i></button></label></div>
    <div class="group"><div class="row"><div class="col"><button class="btn lbl" data-cmd="mergeCells"><i data-lucide="table-cells-merge"></i><span>Συγχώνευση κελιών</span></button><button class="btn lbl" data-cmd="splitCell"><i data-lucide="table-cells-split"></i><span>Διαίρεση κελιών</span></button><button class="btn lbl" data-cmd="splitTable"><i data-lucide="split"></i><span>Διαίρεση πίνακα</span></button></div></div><label>Συγχώνευση</label></div>
    <div class="group"><div class="row"><div class="dropdown"><button class="btn big" data-cmd="autoFitMenu"><i data-lucide="scaling"></i><span>Αυτόματη προσαρμογή</span></button><div class="menu list-menu" id="autoFitMenu"><button data-cmd="fitContents">Αυτόματη προσαρμογή στα περιεχόμενα</button><button data-cmd="fitWindow">Αυτόματη προσαρμογή στο παράθυρο</button><button data-cmd="fitFixed">Σταθερό πλάτος στήλης</button></div></div>
      <div class="col"><label class="num">Ύψος <input type="number" step="0.1" min="0" id="tblRowH" /> cm</label><label class="num">Πλάτος <input type="number" step="0.1" min="0" id="tblColW" /> cm</label></div>
      <div class="col"><button class="btn lbl" data-cmd="distributeRows"><i data-lucide="rows-3"></i><span>Κατανομή γραμμών</span></button><button class="btn lbl" data-cmd="distributeCols"><i data-lucide="columns-3"></i><span>Κατανομή στηλών</span></button></div></div><label>Μέγεθος κελιού <button class="launcher" data-cmd="tablePropsCell" title="Ιδιότητες"><i data-lucide="square-arrow-out-down-right"></i></button></label></div>
    <div class="group"><div class="row"><div class="align9">${['top|left', 'top|center', 'top|right', 'middle|left', 'middle|center', 'middle|right', 'bottom|left', 'bottom|center', 'bottom|right'].map((x) => `<button class="btn sm" data-al9="${x}" title="${x}"><i class="a9 a9-${x.replace('|', '-')}"></i></button>`).join('')}</div>
      <div class="col"><button class="btn lbl" data-cmd="textDirection"><i data-lucide="arrow-down-up"></i><span>Κατεύθυνση κειμένου</span></button><button class="btn lbl" data-cmd="cellMargins"><i data-lucide="square-dashed"></i><span>Περιθώρια κελιών</span></button></div></div><label>Στοίχιση</label></div>
    <div class="group"><div class="row"><button class="btn big" data-cmd="sortTable"><i data-lucide="arrow-down-a-z"></i><span>Ταξινόμηση</span></button><div class="col"><button class="btn lbl" data-cmd="repeatHeader"><i data-lucide="repeat"></i><span>Επανάληψη γραμμών κεφαλίδων</span></button><button class="btn lbl" data-cmd="tableToText"><i data-lucide="text"></i><span>Μετατροπή σε κείμενο</span></button><button class="btn lbl" data-cmd="tableFormula"><i data-lucide="sigma"></i><span>Τύπος</span></button></div></div><label>Δεδομένα</label></div>
  </div>`);
  // Σχεδίαση πίνακα: περιγράμματα
  $('[data-panel="table"]').insertAdjacentHTML('beforeend', `<div class="group"><div class="row"><div class="col"><select id="penStyle" class="select sm-select"><option value="solid">───── Συνεχής</option><option value="dashed">- - - - Διακεκομμένη</option><option value="dotted">······ Διάστικτη</option><option value="double">═════ Διπλή</option></select><select id="penWidth" class="select sm-select">${[0.5, 1, 1.5, 2, 3, 4.5, 6].map((w) => `<option value="${w}" ${w === 1 ? 'selected' : ''}>${w} px</option>`).join('')}</select><label class="inline-field">Χρώμα πένας <input type="color" id="penColor" value="#000000"></label></div>
    <div class="dropdown"><button class="btn big" data-cmd="tblBordersMenu"><i data-lucide="grid-2x2"></i><span>Περιγράμματα</span></button><div class="menu list-menu" id="tblBordersMenu">${[['bottom', 'Κάτω περίγραμμα'], ['top', 'Επάνω περίγραμμα'], ['left', 'Αριστερό περίγραμμα'], ['right', 'Δεξί περίγραμμα'], ['none', 'Χωρίς περίγραμμα'], ['all', 'Όλα τα περιγράμματα'], ['outside', 'Εξωτερικά περιγράμματα'], ['inside', 'Εσωτερικά περιγράμματα'], ['insideH', 'Εσωτερικό οριζόντιο'], ['insideV', 'Εσωτερικό κατακόρυφο']].map(([k, l]) => `<button data-tblb="${k}">${l}</button>`).join('')}<div class="menu-sep"></div><button data-cmd="tblBordersDialog">Περιγράμματα και σκίαση…</button></div></div>
    <button class="btn big" data-cmd="borderPainter"><i data-lucide="paintbrush"></i><span>Πινέλο περιγραμμάτων</span></button><button class="btn big" data-cmd="newTableStyle"><i data-lucide="table-properties"></i><span>Νέο στυλ πίνακα</span></button></div><label>Περιγράμματα</label></div>`);
  icons();
  // εμφάνιση της καρτέλας μαζί με τη «Σχεδίαση πίνακα»
  new MutationObserver(() => { $('#tableLayoutTab').hidden = tab.hidden; if (tab.hidden && $('#tableLayoutTab').classList.contains('active')) tab.click(); }).observe(tab, { attributes: true, attributeFilter: ['hidden'] });
  ['penStyle', 'penWidth', 'penColor'].forEach((id) => $('#' + id).addEventListener('change', () => { pen.style = $('#penStyle').value; pen.width = +$('#penWidth').value; pen.color = $('#penColor').value; }));
  // ύψος/πλάτος από την κορδέλα
  $('#tblRowH').addEventListener('change', (e) => setRowHeight(Math.round((+e.target.value || 0) * 28.35)));
  $('#tblColW').addEventListener('change', (e) => setColWidth(Math.round((+e.target.value || 0) * 37.8)));
  editor.on('selectionUpdate', () => {
    if (!tableAt() || $('#tableLayoutTab').hidden) return;
    const td = editor.view.domAtPos(editor.state.selection.from).node; const cell = (td.nodeType === 1 ? td : td.parentElement)?.closest?.('td,th');
    if (cell) { const k = state.zoom / 100; $('#tblRowH').value = (cell.parentElement.getBoundingClientRect().height / k / 37.8).toFixed(2); $('#tblColW').value = (cell.getBoundingClientRect().width / k / 37.8).toFixed(2); }
  });
}

export function init() {
  layoutPanel(); hoverInsert();
  document.addEventListener('click', (e) => {
    const a = e.target.closest('[data-al9]'); if (a) { const [v, h] = a.dataset.al9.split('|'); alignCell(v, h); return; }
    const b = e.target.closest('[data-tblb]'); if (b) { applyBorders(b.dataset.tblb); }
  });
  document.addEventListener('keydown', (e) => {
    if (!editor.isFocused) return;
    if (e.ctrlKey && e.shiftKey && e.key === 'Enter' && tableAt()) { e.preventDefault(); e.stopPropagation(); splitTable(); }
    if (e.altKey && e.shiftKey && (e.key === 'ArrowUp' || e.key === 'ArrowDown') && tableAt()) { e.preventDefault(); e.stopImmediatePropagation(); moveRow(e.key === 'ArrowUp' ? -1 : 1); }
  }, true);
  Object.assign(commands, {
    tblSelectMenu: () => toggleMenu('#tblSelectMenu'), tblDeleteMenu: () => toggleMenu('#tblDeleteMenu'), autoFitMenu: () => toggleMenu('#autoFitMenu'), tblBordersMenu: () => toggleMenu('#tblBordersMenu'),
    selCell: () => select('cell'), selRow: () => select('row'), selCol: () => select('col'), selTable: () => select('table'),
    tblGridlines: () => { document.body.classList.toggle('table-gridlines'); $$('[data-cmd="tblGridlines"]').forEach((b) => b.classList.toggle('on', document.body.classList.contains('table-gridlines'))); },
    splitTable, distributeRows, distributeCols, sortTable, tableToText, insertCells, deleteCells, textDirection, cellMargins,
    fitContents: () => autoFit('contents'), fitWindow: () => autoFit('window'), fitFixed: () => autoFit('fixed'),
    tableProps: () => tableProps('table'), tablePropsCell: () => tableProps('cell'),
    repeatHeader: () => { const t = need(); if (!t) return; const tr = editor.state.tr; const first = t.node.firstChild; tr.setNodeMarkup(t.pos + 1, undefined, { ...first.attrs, repeat: !first.attrs.repeat }); editor.view.dispatch(tr); toast(first.attrs.repeat ? 'Η επανάληψη κεφαλίδων καταργήθηκε.' : 'Η πρώτη γραμμή θα επαναλαμβάνεται σε κάθε σελίδα (εκτύπωση και .docx).'); },
    tableFormula: formula, tblBordersDialog: bordersDialog, borderPainter,
    newTableStyle: () => { commands.newStyle?.(); setTimeout(() => { const t = $('#msType'); if (t) { t.value = 'table'; t.dispatchEvent(new Event('input')); t.dispatchEvent(new Event('change')); } }, 60); },
    moveRowUp: () => moveRow(-1), moveRowDown: () => moveRow(1),
  });
}
