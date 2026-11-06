// Εισαγωγή → Γρήγορα τμήματα → Πεδίο… και όλη η διαχείριση πεδίων: υπολογισμός (μηχανή fieldengine), κωδικοί πεδίων
// (Alt+F9/Shift+F9), ενημέρωση (F9), κλείδωμα (Ctrl+F11 / Ctrl+Shift+F11), αποσύνδεση (Ctrl+Shift+F9), μετάβαση (F11/Shift+F11),
// κενό πεδίο (Ctrl+F9), επεξεργάσιμα στοιχεία ιδιοτήτων εγγράφου, γραμμωτοί κώδικες.
import { TableMap } from '@tiptap/pm/tables';
import { $, $$, ch, commands, debounce, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, setDirty, toast } from '../app/ui.js';
import { FIELD_CATALOG, evaluateField, parseField } from '../editor/fieldengine.js';
import { fieldCtx, mergeCtx } from '../editor/fields.js';
import { barcodeSvg } from '../graphics/barcode.js';
import { svgToDataUrl } from '../graphics/svg.js';
import { pageCount } from './home.js';
import { pageDims } from './page.js';
import * as P from '../core/platform.js';

const included = {}; // INCLUDETEXT: διαδρομή → κείμενο (φορτώνεται με F9)

function pageAtFactory() {
  const dom = editor.view.dom; const top = dom.getBoundingClientRect().top;
  const stride = (pageDims().h + 28) * (state.zoom / 100); const total = pageCount();
  return (pos) => { try { const y = editor.view.coordsAtPos(Math.min(pos, editor.state.doc.content.size)).top - top; return Math.min(total, Math.max(1, Math.floor(y / stride) + 1)); } catch { return 1; } };
}
function tableVarsAt(pos) {
  const $p = editor.state.doc.resolve(pos); let tDepth = -1;
  for (let d = $p.depth; d > 0; d--) if ($p.node(d).type.name === 'table') { tDepth = d; break; }
  if (tDepth < 0) return {};
  const table = $p.node(tDepth); const tStart = $p.start(tDepth); const map = TableMap.get(table);
  const cellPos = $p.before(tDepth + 2) - tStart; const rect = map.findCell(cellPos);
  const val = (r, c) => { const off = map.map[r * map.width + c]; const n = table.nodeAt(off); const t = (n?.textContent || '').replace(/\s/g, '').replace(/\./g, '').replace(',', '.'); const v = parseFloat(t); return isNaN(v) ? null : v; };
  const vars = {}; const col = (c) => String.fromCharCode(65 + c);
  for (let r = 0; r < map.height; r++) for (let c = 0; c < map.width; c++) vars[col(c) + (r + 1)] = val(r, c) ?? 0;
  const pick = (cells) => cells.filter((v) => v != null);
  vars.ABOVE = pick(Array.from({ length: rect.top }, (_, r) => val(r, rect.left)));
  vars.BELOW = pick(Array.from({ length: map.height - rect.bottom }, (_, k) => val(rect.bottom + k, rect.left)));
  vars.LEFT = pick(Array.from({ length: rect.left }, (_, c) => val(rect.top, c)));
  vars.RIGHT = pick(Array.from({ length: map.width - rect.right }, (_, k) => val(rect.top, rect.right + k)));
  // περιοχές A1:B3
  return new Proxy(vars, { get: (o, k) => { if (k in o) return o[k]; const m = String(k).match(/^([A-Z])(\d+):([A-Z])(\d+)$/); if (!m) return undefined; const out = []; for (let r = +m[2]; r <= +m[4]; r++) for (let c = m[1].charCodeAt(0); c <= m[3].charCodeAt(0); c++) out.push(o[String.fromCharCode(c) + r] ?? 0); return out; } });
}
function buildCtx() {
  const doc = editor.state.doc; const bookmarks = {}; const footnotes = []; const headings = []; const blocks = [];
  doc.descendants((n, pos) => {
    if (n.type.name === 'bookmark') bookmarks[n.attrs.name] = pos;
    if (n.type.name === 'footnote') footnotes.push(pos);
    if (n.isTextblock) { blocks.push({ n, pos }); if (n.type.name === 'heading') headings.push({ pos, level: n.attrs.level }); }
    return true;
  });
  const props = state.page.props || {}; const stats = state.page.stats || {};
  const custom = Object.fromEntries((state.page.customProps || []).map((c) => [c.name, c.value]));
  const user = store.get('user', '');
  const styleName = (b) => (b.n.type.name === 'heading' ? 'h' + b.n.attrs.level : b.n.attrs.pstyle || 'p');
  const STY = { 'heading 1': 'h1', 'heading 2': 'h2', 'heading 3': 'h3', 'heading 4': 'h4', 'επικεφαλίδα 1': 'h1', 'επικεφαλίδα 2': 'h2', 'επικεφαλίδα 3': 'h3', 'επικεφαλίδα 4': 'h4', title: 'title', 'τίτλος': 'title', normal: 'p', 'κανονικό': 'p' };
  return {
    props: { ...props, created: stats.created, modified: stats.modified, lastModifiedBy: stats.lastSavedBy }, custom,
    created: stats.created, saved: stats.modified, printed: stats.printed, editMinutes: stats.editMinutes, revision: stats.revision,
    user, initials: store.get('initials', ''), address: store.get('userAddress', ''), vars: state.page.docVars || {},
    filename: state.name, path: state.path, filesize: state.fileSize || 0, template: props.template,
    title: (state.name || '').replace(/\.[^.]+$/, ''),
    numpages: pageCount(), numwords: editor.storage.characterCount?.words() ?? 0, numchars: editor.storage.characterCount?.characters() ?? 0,
    seq: {}, pageAt: pageAtFactory(), included,
    bookmarkPos: (name) => bookmarks[name] ?? null,
    listNumberAt: (name) => { const p = bookmarks[name]; if (p == null) return null; const $p = doc.resolve(p); for (let d = $p.depth; d > 0; d--) { if ($p.node(d).type.name === 'listItem' && $p.node(d - 1).type.name === 'orderedList') return String(($p.node(d - 1).attrs.start || 1) + $p.index(d - 1)); if ($p.node(d).type.name === 'heading') { let n = 0; const lvl = $p.node(d).attrs.level; doc.forEach((x, off) => { if (off <= $p.before(d) && x.type.name === 'heading' && x.attrs.level === lvl) n++; }); return String(n); } } return null; },
    bookmarkText: (name) => { const p = bookmarks[name]; if (p == null) return null; const $p = doc.resolve(p); return $p.parent.textBetween($p.parentOffset, $p.parent.content.size, ' ').trim(); },
    footnoteAt: (p) => footnotes.filter((f) => f <= p).length || 1,
    headingCount: (p, lvl) => headings.filter((h) => h.pos < p && h.level <= lvl).length,
    styleRef: (name, p, fromBottom) => {
      const want = STY[String(name || '').toLowerCase()] || Object.entries(state.page.styles || {}).find(([, s]) => s.name?.toLowerCase() === String(name).toLowerCase())?.[0] || name;
      const before = blocks.filter((b) => b.pos < p && styleName(b) === want);
      const hit = fromBottom ? before[0] : before[before.length - 1];
      return hit ? hit.n.textContent : null;
    },
    tableVars: tableVarsAt,
    record: mergeCtx.preview ? mergeCtx.record : null, mergeRec: 1, mergeSeq: 1,
    barcode: (type, data, f) => { const svg = barcodeSvg(type, data, { height: +(f.sw['\\h'] || 0) / 20 || 50, text: !!f.sw['\\t'] || type !== 'QR' }); return svg ? { html: `<img src="${svgToDataUrl(svg)}" alt="${escHtml(data)}" style="vertical-align:middle">`, text: data } : data; },
  };
}
let lastSig = '';
export function computeFields(force = false) {
  const fields = []; editor.state.doc.descendants((n, pos) => { if (n.type.name === 'docField') fields.push({ n, pos }); return true; });
  if (!fields.length) { if (fieldCtx.results.size) { fieldCtx.results.clear(); } return; }
  const ctx = buildCtx(); const res = new Map();
  for (const { n, pos } of fields) {
    ctx.pos = pos;
    if (n.attrs.locked) { res.set(pos, n.attrs.result ?? ''); continue; }
    try { res.set(pos, evaluateField(fieldCtx.codeOf(n), ctx)); } catch (e) { res.set(pos, 'Σφάλμα! ' + (e.message || '')); }
  }
  const sig = JSON.stringify([...res]);
  fieldCtx.results = res;
  if (force || sig !== lastSig) { lastSig = sig; editor.view.dispatch(editor.state.tr.setMeta('fieldsRefresh', true).setMeta('addToHistory', false)); }
}
const computeSoon = debounce(() => computeFields(), 350);

/** Γράφει τα τρέχοντα αποτελέσματα στα attrs (πριν από αποθήκευση/εξαγωγή). */
export function syncFieldResults() {
  computeFields();
  const tr = editor.state.tr; let changed = false;
  editor.state.doc.descendants((n, pos) => {
    if (n.type.name !== 'docField' || n.attrs.locked) return true;
    const v = fieldCtx.results.get(pos); const text = v && typeof v === 'object' ? v.text ?? '' : String(v ?? '');
    if (n.attrs.result !== text) { tr.setNodeMarkup(pos, undefined, { ...n.attrs, result: text }); changed = true; }
    return true;
  });
  if (changed) editor.view.dispatch(tr.setMeta('addToHistory', false));
}

/* ---------- επιλογή πεδίων ---------- */
function fieldsInSelection() {
  const { from, to, empty } = editor.state.selection; const out = [];
  const sel = editor.state.selection;
  if (sel.node?.type.name === 'docField') return [{ n: sel.node, pos: from }];
  if (empty) { const after = editor.state.doc.nodeAt(from); if (after?.type.name === 'docField') return [{ n: after, pos: from }]; const $p = editor.state.selection.$from; const before = $p.nodeBefore; if (before?.type.name === 'docField') return [{ n: before, pos: from - before.nodeSize }]; return []; }
  editor.state.doc.nodesBetween(from, to, (n, pos) => { if (n.type.name === 'docField') out.push({ n, pos }); });
  return out;
}
function allFields() { const out = []; editor.state.doc.descendants((n, pos) => { if (n.type.name === 'docField') out.push({ n, pos }); return true; }); return out; }

async function updateFields() {
  let list = fieldsInSelection(); if (!list.length && editor.state.selection.empty) return toast('Τοποθέτησε τον κέρσορα σε πεδίο ή επίλεξε κείμενο με πεδία (Ctrl+A για όλα).');
  if (!list.length) list = allFields();
  // INCLUDETEXT: φόρτωση αρχείων (μόνο εφαρμογή υπολογιστή)
  for (const { n } of list) {
    const f = parseField(fieldCtx.codeOf(n));
    if (f.name === 'INCLUDETEXT' && f.args[0]) {
      try { const r = await P.readPath(f.args[0]); const txt = r?.data ? new TextDecoder().decode(r.data) : null; if (txt != null) included[f.args[0]] = /\.(docx?|odt|rtf)$/i.test(f.args[0]) ? '[Υποστηρίζονται μόνο αρχεία κειμένου]' : txt.slice(0, 20000); } catch { included[f.args[0]] = 'Σφάλμα! Δεν βρέθηκε το αρχείο.'; }
    }
    if (f.name === 'FILLIN' || f.name === 'ASK') {
      const r = await dialog(f.name === 'ASK' ? 'Ερώτηση' : 'Συμπλήρωση', `<label>${escHtml(f.args[f.name === 'ASK' ? 1 : 0] || 'Πληκτρολόγησε κείμενο:')}</label><input type="text" id="fillIn" value="${escHtml(f.sw['\\d'] || '')}">`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
      if (r === 'ok') { /* αποθηκεύεται ως DOCVARIABLE με το όνομα του σελιδοδείκτη (ASK) */ const vars = state.page.docVars || (state.page.docVars = {}); if (f.name === 'ASK') vars[f.args[0]] = $('#fillIn').value; }
    }
  }
  if (list.some(({ n }) => n.attrs.locked)) toast('Τα κλειδωμένα πεδία δεν ενημερώνονται (Ctrl+Shift+F11 για ξεκλείδωμα).');
  computeFields(true); syncFieldResults();
}
function setLocked(v) {
  const list = fieldsInSelection(); if (!list.length) return toast('Δεν υπάρχει πεδίο στην επιλογή.');
  computeFields();
  const tr = editor.state.tr;
  for (const { n, pos } of list) { const r = fieldCtx.results.get(pos); tr.setNodeMarkup(pos, undefined, { ...n.attrs, locked: v, result: r && typeof r === 'object' ? r.text : String(r ?? n.attrs.result ?? '') }); }
  editor.view.dispatch(tr); toast(v ? 'Το πεδίο κλειδώθηκε.' : 'Το πεδίο ξεκλειδώθηκε.');
}
function unlinkFields() {
  const list = fieldsInSelection(); if (!list.length) return toast('Δεν υπάρχει πεδίο στην επιλογή.');
  computeFields();
  const tr = editor.state.tr;
  for (const { n, pos } of [...list].reverse()) {
    const r = n.attrs.locked ? n.attrs.result : fieldCtx.results.get(pos);
    if (r && typeof r === 'object' && /<img/.test(r.html)) { const src = r.html.match(/src="([^"]+)"/)?.[1]; tr.replaceWith(pos, pos + n.nodeSize, editor.schema.nodes.image.create({ src })); continue; }
    const text = r && typeof r === 'object' ? r.text : String(r ?? '');
    tr.replaceWith(pos, pos + n.nodeSize, text ? editor.schema.text(text, editor.state.doc.resolve(pos).marks()) : []);
  }
  editor.view.dispatch(tr);
}
function toggleCodesAll() { fieldCtx.showCodes = !fieldCtx.showCodes; fieldCtx.codeAt.clear(); editor.view.dispatch(editor.state.tr.setMeta('fieldsRefresh', true).setMeta('addToHistory', false)); }
function toggleCodeHere() {
  const list = fieldsInSelection(); if (!list.length) return toggleCodesAll();
  for (const { pos } of list) { if (fieldCtx.codeAt.has(pos)) fieldCtx.codeAt.delete(pos); else fieldCtx.codeAt.add(pos); }
  editor.view.dispatch(editor.state.tr.setMeta('fieldsRefresh', true).setMeta('addToHistory', false));
}
function gotoField(dir) {
  const { from } = editor.state.selection; const list = allFields();
  const hit = dir > 0 ? list.find((f) => f.pos > from) || list[0] : [...list].reverse().find((f) => f.pos < from - 1) || list[list.length - 1];
  if (!hit) return toast('Δεν υπάρχουν πεδία στο έγγραφο.');
  editor.chain().focus().setNodeSelection(hit.pos).scrollIntoView().run();
}

/* ---------- Διάλογος «Πεδίο» ---------- */
const OPTS = {
  DATE: [['\\@', 'Μορφή ημερομηνίας', ['d/M/yyyy', 'dd/MM/yyyy', 'd MMMM yyyy', 'dddd, d MMMM yyyy', 'MMMM yyyy', 'yyyy-MM-dd', 'd/M/yy', 'HH:mm', 'h:mm am/pm']]],
  TIME: [['\\@', 'Μορφή ώρας', ['HH:mm', 'HH:mm:ss', 'h:mm am/pm']]],
  NUM: [['\\*', 'Μορφή', ['', 'Arabic', 'roman', 'ROMAN', 'alphabetic', 'ALPHABETIC', 'CardText', 'OrdText', 'Ordinal']], ['\\#', 'Μορφή αριθμού', ['', '0', '#,##0', '#,##0.00', '0%', '€ #,##0.00']]],
  TEXT: [['\\*', 'Μορφή', ['', 'Upper', 'Lower', 'Caps', 'FirstCap']]],
};
const OPT_FOR = (n) => (['DATE', 'CREATEDATE', 'SAVEDATE', 'PRINTDATE'].includes(n) ? OPTS.DATE : n === 'TIME' ? OPTS.TIME : ['PAGE', 'NUMPAGES', 'NUMWORDS', 'NUMCHARS', 'SEQ', 'SECTION', 'SECTIONPAGES', 'REVNUM', 'EDITTIME', 'FILESIZE', 'PAGEREF', '='].includes(n) ? OPTS.NUM : OPTS.TEXT);
const ARG_HINT = { DOCPROPERTY: ['Ιδιότητα', ['Title', 'Subject', 'Author', 'Keywords', 'Comments', 'Category', 'Company', 'Manager', 'Status', 'Pages', 'Words', 'Characters']], SEQ: ['Αναγνωριστικό', ['Εικόνα', 'Πίνακας', 'Εξίσωση']], REF: ['Σελιδοδείκτης', 'bm'], PAGEREF: ['Σελιδοδείκτης', 'bm'], NOTEREF: ['Σελιδοδείκτης', 'bm'], GOTOBUTTON: ['Σελιδοδείκτης και κείμενο', 'bm'], STYLEREF: ['Όνομα στυλ', ['Heading 1', 'Heading 2', 'Heading 3', 'Title']], DOCVARIABLE: ['Όνομα μεταβλητής'], INCLUDETEXT: ['Διαδρομή αρχείου'], INCLUDEPICTURE: ['Διαδρομή ή διεύθυνση (URL) εικόνας'], HYPERLINK: ['Διεύθυνση'], QUOTE: ['Κείμενο'], SYMBOL: ['Κωδικός χαρακτήρα (π.χ. 169 ή 0x2665)'], MACROBUTTON: ['Όνομα και κείμενο (δεν εκτελείται)'], USERNAME: ['Νέο όνομα (προαιρετικό)'], USERINITIALS: ['Νέα αρχικά (προαιρετικό)'], USERADDRESS: ['Νέα διεύθυνση (προαιρετικό)'], DISPLAYBARCODE: ['Δεδομένα και τύπος (π.χ. "12345" CODE128)'], '=': ['Τύπος (π.χ. SUM(ABOVE) ή 2*3)'], IF: ['Συνθήκη (π.χ. 5 > 3 "Ναι" "Όχι")'], COMPARE: ['Σύγκριση (π.χ. 5 >= 3)'], EQ: ['Διακόπτες (π.χ. \\f(1,2))'], MERGEFIELD: ['Όνομα πεδίου'], ASK: ['Σελιδοδείκτης και ερώτηση'], FILLIN: ['Ερώτηση'] };
export async function fieldDialog(existing = null) {
  closeMenus();
  const all = Object.entries(FIELD_CATALOG).flatMap(([cat, o]) => Object.entries(o).map(([k, d]) => ({ cat, k, d })));
  const bms = []; editor.state.doc.descendants((n) => { if (n.type.name === 'bookmark') bms.push(n.attrs.name); return true; });
  const init = existing ? parseField(existing) : { name: 'DATE' };
  const r = await dialog(existing ? 'Επεξεργασία πεδίου' : 'Πεδίο', `
    <div class="fd-grid"><div><label>Κατηγορίες</label><select id="fdCat" size="9"><option value="">(Όλες)</option>${Object.keys(FIELD_CATALOG).map((c) => `<option>${escHtml(c)}</option>`).join('')}</select>
      <label>Ονόματα πεδίων</label><select id="fdName" size="12"></select></div>
    <div><p class="muted small" id="fdDesc"></p><div id="fdArgs"></div><div id="fdOpts"></div>
      <label class="tg"><input type="checkbox" id="fdKeep" checked> Διατήρηση μορφοποίησης κατά τις ενημερώσεις (\\* MERGEFORMAT)</label>
      <label>Κωδικός πεδίου</label><input type="text" id="fdCode" style="font-family:Consolas,monospace">
      <p class="muted small">Για ένθετο πεδίο γράψε τον εσωτερικό κωδικό σε άγκιστρα, π.χ. <code>IF { PAGE } = 1 "Πρώτη" "Άλλη"</code>.</p>
      <label>Προεπισκόπηση</label><div class="preview" id="fdPrev" style="min-height:40px"></div></div></div>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => {
    const cat = d.querySelector('#fdCat'); const nm = d.querySelector('#fdName'); const code = d.querySelector('#fdCode');
    const fill = () => { nm.innerHTML = all.filter((x) => !cat.value || x.cat === cat.value).map((x) => `<option value="${x.k}">${x.k}</option>`).join(''); };
    const prev = () => { try { const ctx = buildCtx(); ctx.pos = editor.state.selection.from; const v = evaluateField(code.value, ctx); d.querySelector('#fdPrev').innerHTML = typeof v === 'object' ? v.html : escHtml(v); } catch (e) { d.querySelector('#fdPrev').textContent = 'Σφάλμα: ' + e.message; } };
    const build = () => {
      const k = nm.value; const parts = [k === '=' ? '=' : k];
      const a = d.querySelector('#fdArg')?.value.trim(); if (a) parts.push(k === '=' || /^(IF|COMPARE|EQ|QUOTE|DISPLAYBARCODE|MACROBUTTON|GOTOBUTTON|ASK)$/.test(k) || !/\s/.test(a) ? a : `"${a}"`);
      d.querySelectorAll('[data-sw]').forEach((s) => { if (s.value) parts.push(s.dataset.sw + ' ' + (s.dataset.sw === '\\*' ? s.value : `"${s.value}"`)); });
      if (d.querySelector('#fdKeep').checked) parts.push('\\* MERGEFORMAT');
      code.value = parts.join(' '); prev();
    };
    const pick = () => {
      const k = nm.value; const item = all.find((x) => x.k === k); d.querySelector('#fdDesc').textContent = item?.d || '';
      const hint = ARG_HINT[k];
      d.querySelector('#fdArgs').innerHTML = hint ? `<label>${hint[0]}</label>${hint[1] === 'bm' ? `<select id="fdArg">${bms.map((b) => `<option>${escHtml(b)}</option>`).join('') || '<option value="">(δεν υπάρχουν σελιδοδείκτες)</option>'}</select>` : Array.isArray(hint[1]) ? `<input type="text" id="fdArg" list="fdArgList"><datalist id="fdArgList">${hint[1].map((x) => `<option value="${escHtml(x)}">`).join('')}</datalist>` : '<input type="text" id="fdArg">'}` : '';
      d.querySelector('#fdOpts').innerHTML = OPT_FOR(k).map(([sw, label, list]) => `<label>${label}</label><select data-sw="${sw}">${list.map((x) => `<option value="${escHtml(x)}">${escHtml(x || '(καμία)')}</option>`).join('')}</select>`).join('');
      d.querySelectorAll('#fdArgs input, #fdArgs select, [data-sw]').forEach((x) => x.addEventListener('input', build));
      build();
    };
    cat.addEventListener('change', () => { fill(); nm.selectedIndex = 0; pick(); });
    nm.addEventListener('change', pick); code.addEventListener('input', prev);
    fill(); nm.value = init.name || 'DATE'; if (!nm.value) nm.selectedIndex = 0; pick();
    if (existing) { code.value = existing; prev(); }
  });
  const code = $('#fdCode')?.value.trim();
  if (r !== 'ok' || !code) return null;
  return code;
}
async function insertField(codeArg) {
  const code = codeArg || await fieldDialog(); if (!code) return;
  ch().insertContent({ type: 'docField', attrs: { kind: parseField(code).name.toLowerCase().replace(/[^a-z]/g, '') || 'field', code } }).run();
  computeFields(true);
}
async function editFieldAt(pos) {
  const n = editor.state.doc.nodeAt(pos); if (n?.type.name !== 'docField') return;
  const f = parseField(fieldCtx.codeOf(n));
  // επεξεργάσιμα στοιχεία ιδιοτήτων εγγράφου: διπλό κλικ αλλάζει την ίδια την ιδιότητα
  const PROP = { TITLE: 'title', SUBJECT: 'subject', AUTHOR: 'author', KEYWORDS: 'keywords', COMMENTS: 'description' };
  const pk = PROP[f.name] || (f.name === 'DOCPROPERTY' ? { title: 'title', subject: 'subject', author: 'author', keywords: 'keywords', comments: 'description', category: 'category', company: 'company', manager: 'manager', status: 'status' }[(f.args[0] || '').toLowerCase()] : null);
  if (pk && !n.attrs.locked) {
    const props = state.page.props || (state.page.props = {});
    const r = await dialog('Ιδιότητα εγγράφου', `<label>${escHtml(f.args[0] || f.name)}</label><input type="text" id="dpVal" value="${escHtml(props[pk] || '')}"><p class="muted small">Η αλλαγή ενημερώνει όλα τα σημεία του εγγράφου και τις Ιδιότητες του αρχείου.</p>`, [{ label: 'Κωδικός πεδίου…', value: 'code' }, { label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
    if (r === 'ok') { props[pk] = $('#dpVal').value; setDirty(true); computeFields(true); return; }
    if (r !== 'code') return;
  }
  if (f.name === 'GOTOBUTTON' && f.args[0]) { const t = buildCtx().bookmarkPos(f.args[0]); if (t != null) { editor.chain().focus().setTextSelection(t).scrollIntoView().run(); return; } }
  if (f.name === 'HYPERLINK' && f.args[0]) { P.openUrl(f.args[0]); return; }
  const code = await fieldDialog(fieldCtx.codeOf(n)); if (!code) return;
  editor.chain().focus().command(({ tr }) => { tr.setNodeMarkup(pos, undefined, { ...n.attrs, code, kind: f.name.toLowerCase() || n.attrs.kind }); return true; }).run();
  computeFields(true);
}
async function emptyField() {
  const r = await dialog('Νέο πεδίο (Ctrl+F9)', '<label>Κωδικός πεδίου</label><input type="text" id="efCode" style="font-family:Consolas,monospace" placeholder="π.χ. PAGE ή = 2*3 ή DATE \\@ &quot;d/M/yyyy&quot;">', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  const c = $('#efCode')?.value.trim(); if (r === 'ok' && c) insertField(c);
}

/* ---------- Γραμμωτός κώδικας ---------- */
async function barcodeDialog() {
  closeMenus();
  const r = await dialog('Γραμμωτός κώδικας', `<div class="grid2"><div><label>Τύπος</label><select id="bcType"><option>QR</option><option>CODE128</option><option>CODE39</option><option>EAN13</option><option>EAN8</option><option>UPCA</option><option>ITF14</option></select></div><div><label>Ύψος (pt)</label><input type="number" id="bcH" value="40" min="10"></div></div>
    <label>Δεδομένα</label><input type="text" id="bcData" value="https://"><label class="tg"><input type="checkbox" id="bcField"> Εισαγωγή ως πεδίο DISPLAYBARCODE (ενημερώνεται με F9)</label><label>Προεπισκόπηση</label><div class="preview" id="bcPrev"></div>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Εισαγωγή', value: 'ok', primary: true }], (d) => {
    const prev = () => { const svg = barcodeSvg(d.querySelector('#bcType').value, d.querySelector('#bcData').value, { height: +d.querySelector('#bcH').value * 1.33 }); d.querySelector('#bcPrev').innerHTML = svg || '<span class="muted">Μη έγκυρα δεδομένα</span>'; };
    d.querySelectorAll('input,select').forEach((x) => x.addEventListener('input', prev)); prev();
  });
  if (r !== 'ok') return;
  const type = $('#bcType').value; const data = $('#bcData').value;
  if ($('#bcField').checked) return insertField(`DISPLAYBARCODE "${data.replace(/"/g, '')}" ${type} \\h ${Math.round(+$('#bcH').value * 20)}`);
  const svg = barcodeSvg(type, data, { height: +$('#bcH').value * 1.33 }); if (!svg) return toast('Μη έγκυρα δεδομένα για αυτόν τον τύπο.');
  ch().setImage({ src: svgToDataUrl(svg), alt: `${type}: ${data}` }).run();
}

export function init() {
  editor.on('update', computeSoon);
  editor.on('mergePreview', () => computeFields(true));
  editor.on('create', () => setTimeout(() => computeFields(true), 500));
  setTimeout(() => computeFields(true), 800);
  $('#canvas')?.addEventListener('scroll', debounce(() => { if (fieldCtx.results.size) computeFields(); }, 600), { passive: true });
  editor.view.dom.addEventListener('dblclick', (e) => {
    const el = e.target.closest('.doc-field'); if (!el) return;
    e.preventDefault(); const pos = editor.view.posAtDOM(el, 0); editFieldAt(pos);
  });
  document.addEventListener('keydown', (e) => {
    if (!editor.isFocused && !e.target.closest?.('.ProseMirror')) return;
    if (e.key === 'F9') {
      e.preventDefault(); e.stopPropagation();
      if (e.altKey && !e.shiftKey) return toggleCodesAll();
      if (e.ctrlKey && e.shiftKey) return unlinkFields();
      if (e.ctrlKey) return emptyField();
      if (e.shiftKey) return toggleCodeHere();
      return updateFields();
    }
    if (e.key === 'F11') {
      e.preventDefault(); e.stopPropagation();
      if (e.ctrlKey && e.shiftKey) return setLocked(false);
      if (e.ctrlKey) return setLocked(true);
      return gotoField(e.shiftKey ? -1 : 1);
    }
  }, true);
  Object.assign(commands, {
    fieldDialog: () => insertField(), insertField, editField: () => { const f = fieldsInSelection()[0]; if (f) editFieldAt(f.pos); },
    updateFields, toggleFieldCodes: toggleCodesAll, toggleFieldCode: toggleCodeHere, lockFields: () => setLocked(true), unlockFields: () => setLocked(false),
    unlinkFields, nextField: () => gotoField(1), prevField: () => gotoField(-1), emptyField, barcode: barcodeDialog, syncFields: syncFieldResults,
    docPropertyMenu: () => {},
  });
  void $$;
}
