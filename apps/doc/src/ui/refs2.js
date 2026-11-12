// Αναφορές (συμπληρώματα): προσαρμοσμένος/χειροκίνητος πίνακας περιεχομένων, υποσημειώσεις & σημειώσεις τέλους (μορφή, έναρξη,
// σύμβολα, μετατροπή, διαχωριστικό, στυλ, μετάβαση με διπλό κλικ), πηγές με τύπους και όλα τα πεδία (κύρια/τρέχουσα λίστα),
// επεξεργασία παραπομπής (σελίδες, απόκρυψη, πολλές πηγές, στατικό κείμενο), λεζάντες (νέες ετικέτες, θέση, μορφή, κεφάλαιο,
// AutoCaption), ευρετήριο (μορφή, υποκαταχωρίσεις, Βλέπε, εύρος, έντονοι/πλάγιοι αριθμοί, concordance), παράθυρο Αναζήτησης.
import { $, $$, ch, commands, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, setDirty, toast } from '../app/ui.js';
import { icons } from '../core/icons.js';
import { CAPTION_LABEL, bibEntry, citationText, citeCfg, collectSources, indexCfg, noteCfg, noteState, resolveSource } from '../editor/references.js';
import { allStyles } from './styles.js';
import { pageDims } from './page.js';
import * as P from '../core/platform.js';

const notes = () => state.page.notes || (state.page.notes = {});
const sources = () => state.page.sources || (state.page.sources = []);
const refresh = () => editor.view.dispatch(editor.state.tr.setMeta('tocRefresh', true).setMeta('addToHistory', false));

/* =================== Πίνακας περιεχομένων =================== */
function findToc() { let hit = null; editor.state.doc.descendants((n, pos) => { if (!hit && n.type.name === 'toc') hit = { n, pos }; return !hit; }); return hit; }
async function customToc() {
  closeMenus();
  const t = findToc(); const c = { min: 1, max: t?.n.attrs.maxLevel || 3, leader: 'dots', pages: true, right: true, links: true, outline: true, tc: false, styles: {}, title: 'Πίνακας περιεχομένων', format: '', ...(t?.n.attrs.cfg || {}) };
  const st = Object.entries(allStyles()).filter(([, s]) => s.type !== 'character' && s.type !== 'table' && s.type !== 'list');
  const r = await dialog('Πίνακας περιεχομένων', `<div class="grid2"><div><label class="tg"><input type="checkbox" id="tcPages" ${c.pages ? 'checked' : ''}> Εμφάνιση αριθμών σελίδων</label><label class="tg"><input type="checkbox" id="tcRight" ${c.right ? 'checked' : ''}> Δεξιά στοίχιση αριθμών σελίδων</label><label class="tg"><input type="checkbox" id="tcLinks" ${c.links ? 'checked' : ''}> Χρήση υπερ-συνδέσεων αντί για αριθμούς σελίδων (κλικ για μετάβαση)</label></div>
    <div><label>Οδηγός στηλοθέτη</label><select id="tcLead"><option value="dots">.......</option><option value="dashes">-------</option><option value="line">_______</option><option value="none">(κανένας)</option></select>
    <label>Μορφές</label><select id="tcFmt"><option value="">Από πρότυπο</option><option value="classic">Κλασική</option><option value="distinctive">Ξεχωριστή</option><option value="fancy">Φανταχτερή</option><option value="modern">Μοντέρνα</option><option value="formal">Επίσημη</option><option value="simple">Απλή</option></select></div>
    <div><label>Εμφάνιση επιπέδων</label><div class="ms-row"><input type="number" id="tcMin" min="1" max="9" value="${c.min}" style="width:60px"> έως <input type="number" id="tcMax" min="1" max="9" value="${c.max}" style="width:60px"></div></div>
    <div><label>Τίτλος</label><input type="text" id="tcTitle" value="${escHtml(c.title)}"></div></div>
    <details><summary>Επιλογές… (δόμηση από στυλ, επίπεδα διάρθρωσης, πεδία καταχώρισης)</summary>
      <label class="tg"><input type="checkbox" id="tcOutline" ${c.outline !== false ? 'checked' : ''}> Επικεφαλίδες / επίπεδα διάρθρωσης</label> <label class="tg"><input type="checkbox" id="tcTC" ${c.tc ? 'checked' : ''}> Πεδία καταχώρισης πίνακα (TC)</label>
      <div class="toc-styles">${st.map(([id, s]) => `<label>${escHtml(s.name)}</label><input type="number" min="0" max="9" data-tcs="${id}" value="${c.styles?.[id] || ''}" placeholder="—">`).join('')}</div></details>
    <label>Προεπισκόπηση</label><div class="preview toc-prev" id="tcPrev" style="display:block;text-align:left;font-size:12px"></div>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => {
    d.querySelector('#tcLead').value = c.leader; d.querySelector('#tcFmt').value = c.format || '';
    const prev = () => { const pages = d.querySelector('#tcPages').checked; const lead = d.querySelector('#tcLead').value; const right = d.querySelector('#tcRight').checked;
      d.querySelector('#tcPrev').innerHTML = [1, 2, 3].filter((l) => l >= +d.querySelector('#tcMin').value && l <= +d.querySelector('#tcMax').value).map((l) => `<div class="tp tp-${lead}${right ? '' : ' tp-noright'}" style="padding-left:${(l - 1) * 14}px"><span>Επικεφαλίδα ${l}</span>${pages ? `<i></i><span>${l * 2 - 1}</span>` : ''}</div>`).join(''); };
    d.querySelectorAll('input,select').forEach((x) => x.addEventListener('input', prev)); prev();
  });
  if (r !== 'ok') return;
  const styles = {}; $$('[data-tcs]').forEach((i) => { if (+i.value > 0) styles[i.dataset.tcs] = +i.value; });
  const cfg = { min: Math.max(1, +$('#tcMin').value || 1), max: Math.min(9, +$('#tcMax').value || 3), leader: $('#tcLead').value, pages: $('#tcPages').checked, right: $('#tcRight').checked, links: $('#tcLinks').checked, outline: $('#tcOutline').checked, tc: $('#tcTC').checked, styles, title: $('#tcTitle').value.trim(), format: $('#tcFmt').value };
  if (t) editor.chain().focus().command(({ tr }) => { tr.setNodeMarkup(t.pos, undefined, { ...t.n.attrs, maxLevel: cfg.max, cfg }); return true; }).run();
  else ch().insertContent({ type: 'toc', attrs: { maxLevel: cfg.max, cfg } }).run();
}
function manualToc() {
  closeMenus();
  const d = pageDims(); const right = Math.round(((d.w - d.ml - d.mr) * 72) / 96);
  const tabs = JSON.stringify([{ pos: right, type: 'right', leader: 'dots' }]).replace(/"/g, '&quot;');
  const row = (l, t, p) => `<p data-tabs="${tabs}" style="margin-left:${(l - 1) * 14}pt;margin-bottom:2pt">${t}\t${p}</p>`;
  const html = `<p class="toc-manual-title"><span style="font-size:16pt;color:var(--h1)">Πίνακας περιεχομένων</span></p>${row(1, 'Πληκτρολογήστε τον τίτλο του κεφαλαίου (επίπεδο 1)', 1)}${row(2, 'Πληκτρολογήστε τον τίτλο του κεφαλαίου (επίπεδο 2)', 2)}${row(3, 'Πληκτρολογήστε τον τίτλο του κεφαλαίου (επίπεδο 3)', 3)}${row(1, 'Πληκτρολογήστε τον τίτλο του κεφαλαίου (επίπεδο 1)', 4)}<p></p>`;
  editor.chain().focus().insertContent(html, { parseOptions: { preserveWhitespace: true } }).run();
}
async function markTc() {
  closeMenus();
  const { from, to, empty } = editor.state.selection;
  const r = await dialog('Σήμανση καταχώρισης πίνακα περιεχομένων (TC)', `<label>Καταχώριση</label><input type="text" id="tcE" value="${escHtml(empty ? '' : editor.state.doc.textBetween(from, to, ' '))}"><label>Επίπεδο</label><input type="number" id="tcL" min="1" max="9" value="1">`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Σήμανση', value: 'ok', primary: true }]);
  const term = $('#tcE')?.value.trim(); if (r !== 'ok' || !term) return;
  editor.chain().focus().insertContentAt(to, { type: 'indexEntry', attrs: { term, kind: 'tc', level: +$('#tcL').value || 1 } }).run();
  toast('Η καταχώριση σημάνθηκε· ενεργοποίησε «Πεδία καταχώρισης (TC)» στον προσαρμοσμένο πίνακα περιεχομένων.');
}

/* =================== Υποσημειώσεις & σημειώσεις τέλους =================== */
const NUMFMTS = [['decimal', '1, 2, 3, …'], ['lower-alpha', 'a, b, c, …'], ['upper-alpha', 'A, B, C, …'], ['lower-roman', 'i, ii, iii, …'], ['upper-roman', 'I, II, III, …'], ['symbol', '*, †, ‡, §, …']];
export function applyNotesCss() {
  const c = noteCfg(); let el = document.getElementById('notesCss'); if (!el) { el = document.createElement('style'); el.id = 'notesCss'; document.head.appendChild(el); }
  const cs = (f) => (f === 'symbol' ? 'note-sym' : f);
  const capKeys = Object.keys({ ...CAPTION_LABEL });
  const capFmt = state.page.captionFmt || {};
  const capCss = capKeys.map((k) => {
    const f = capFmt[k] || {}; const name = CAPTION_LABEL[k] || k; const chap = f.chapter ? `counter(chap) "${(f.sep || '-').replace(/"/g, '')}" ` : '';
    return `.ProseMirror p.caption-${k} { counter-increment: cap-${k}; } .ProseMirror p.caption-${k}::before { content: ${f.noLabel ? '' : `"${name.replace(/"/g, '\\"')} " `}${chap}counter(cap-${k}, ${f.fmt || 'decimal'}) ": "; font-weight: 600; }`;
  }).join('\n');
  const chapReset = capKeys.filter((k) => capFmt[k]?.chapter).map((k) => 'cap-' + k).join(' ');
  el.textContent = `@counter-style note-sym { system: symbolic; symbols: "*" "†" "‡" "§"; }
.ProseMirror.ProseMirror { counter-reset: fn ${(c.fnStart || 1) - 1} en ${(c.enStart || 1) - 1} chap ${capKeys.map((k) => 'cap-' + k).join(' ')} hn1 ln; }
.ProseMirror.ProseMirror h1 { counter-increment: chap hn1; counter-reset: hn2 ${chapReset}; }
.ProseMirror sup.footnote-ref:not(.endnote-ref):not([data-mark]) { counter-increment: fn; }
.ProseMirror sup.footnote-ref:not(.endnote-ref):not([data-mark])::after { content: counter(fn, ${cs(c.fnFmt || 'decimal')}); }
.ProseMirror sup.endnote-ref:not([data-mark]) { counter-increment: en; }
.ProseMirror sup.endnote-ref:not([data-mark])::after { content: counter(en, ${cs(c.enFmt || 'lower-roman')}); }
.ProseMirror sup.footnote-ref[data-mark]::after { content: attr(data-mark); }
.ProseMirror .footnotes { font-size: ${c.textSize || 9}pt; }
${capCss}`;
}
async function notesDialog() {
  closeMenus();
  const c = noteCfg(); const sel = editor.state.selection.node?.type.name === 'footnote' ? editor.state.selection.node : null;
  const r = await dialog('Υποσημειώσεις και σημειώσεις τέλους', `<div class="grid2"><div><label class="tg"><input type="radio" name="nKind" value="fn" checked> Υποσημειώσεις</label><select id="nFnPos"><option value="page">Κάτω μέρος σελίδας</option><option value="below">Κάτω από το κείμενο</option></select></div>
    <div><label class="tg"><input type="radio" name="nKind" value="en"> Σημειώσεις τέλους</label><select id="nEnPos"><option value="doc">Τέλος εγγράφου</option><option value="section">Τέλος ενότητας</option></select></div></div>
    <button type="button" class="pill sm" id="nConvert">Μετατροπή…</button>
    <div class="grid2"><div><label>Μορφή αριθμών υποσημειώσεων</label><select id="nFnFmt">${NUMFMTS.map(([k, l]) => `<option value="${k}">${l}</option>`).join('')}</select></div><div><label>Μορφή αριθμών σημειώσεων τέλους</label><select id="nEnFmt">${NUMFMTS.map(([k, l]) => `<option value="${k}">${l}</option>`).join('')}</select></div>
      <div><label>Προσαρμοσμένο σημάδι (για νέα σημείωση)</label><div class="ms-row"><input type="text" id="nMark" maxlength="4" style="width:70px"><button type="button" class="pill sm" id="nSym">Σύμβολο…</button></div></div><div></div>
      <div><label>Έναρξη υποσημειώσεων από</label><input type="number" id="nFnStart" min="1" value="${c.fnStart || 1}"></div><div><label>Έναρξη σημειώσεων τέλους από</label><input type="number" id="nEnStart" min="1" value="${c.enStart || 1}"></div>
      <div><label>Αρίθμηση</label><select id="nRestart"><option value="">Συνεχής</option><option value="section">Επανεκκίνηση σε κάθε ενότητα</option><option value="page">Επανεκκίνηση σε κάθε σελίδα</option></select></div>
      <div><label>Διαχωριστικό σημειώσεων</label><select id="nSep"><option value="short">Σύντομη γραμμή</option><option value="full">Γραμμή σε όλο το πλάτος</option><option value="none">Κανένα</option></select></div>
      <div><label>Μέγεθος κειμένου σημειώσεων (pt)</label><input type="number" id="nSize" min="6" max="16" step="0.5" value="${c.textSize || 9}"></div><div><label>Σημείωση συνέχειας</label><input type="text" id="nCont" value="${escHtml(c.contNotice || '')}" placeholder="(συνέχεια στην επόμενη σελίδα)"></div></div>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Εφαρμογή', value: 'apply' }, { label: 'Εισαγωγή', value: 'ok', primary: true }], (d) => {
    d.querySelector('#nFnFmt').value = c.fnFmt || 'decimal'; d.querySelector('#nEnFmt').value = c.enFmt || 'lower-roman'; d.querySelector('#nFnPos').value = c.fnPos || 'page'; d.querySelector('#nEnPos').value = c.enPos || 'doc'; d.querySelector('#nRestart').value = c.restart || ''; d.querySelector('#nSep').value = c.separator || 'short';
    if (sel?.attrs.kind === 'en') d.querySelector('input[name="nKind"][value="en"]').checked = true;
    d.querySelector('#nSym').addEventListener('click', () => { const s = prompt('Σύμβολο σημείωσης (π.χ. *, †, ‡, §, ¶):', '*'); if (s) d.querySelector('#nMark').value = s; });
    d.querySelector('#nConvert').addEventListener('click', () => d.close('convert'));
  });
  if (r === 'cancel' || !r) return;
  if (r === 'convert') return convertNotes();
  Object.assign(notes(), { fnFmt: $('#nFnFmt').value, enFmt: $('#nEnFmt').value, fnStart: Math.max(1, +$('#nFnStart').value || 1), enStart: Math.max(1, +$('#nEnStart').value || 1), fnPos: $('#nFnPos').value, enPos: $('#nEnPos').value, restart: $('#nRestart').value || null, separator: $('#nSep').value, textSize: +$('#nSize').value || 9, contNotice: $('#nCont').value.trim() || null });
  applyNotesCss(); setDirty(true); refresh();
  if (r === 'ok') {
    const kind = document.querySelector('input[name="nKind"]:checked')?.value || 'fn'; const mark = $('#nMark').value.trim() || null;
    const t = await dialog(kind === 'en' ? 'Σημείωση τέλους' : 'Υποσημείωση', '<textarea id="fnText" placeholder="Κείμενο σημείωσης…"></textarea>', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Εισαγωγή', value: 'ok', primary: true }]);
    const text = $('#fnText')?.value.trim(); if (t === 'ok' && text) ch().insertContent({ type: 'footnote', attrs: { text, kind, mark } }).run();
  }
}
async function convertNotes() {
  const r = await dialog('Μετατροπή σημειώσεων', '<label class="tg"><input type="radio" name="cv" value="fn2en" checked> Μετατροπή όλων των υποσημειώσεων σε σημειώσεις τέλους</label><br><label class="tg"><input type="radio" name="cv" value="en2fn"> Μετατροπή όλων των σημειώσεων τέλους σε υποσημειώσεις</label><br><label class="tg"><input type="radio" name="cv" value="swap"> Αντιμετάθεση υποσημειώσεων και σημειώσεων τέλους</label>', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r !== 'ok') return; const v = document.querySelector('input[name="cv"]:checked').value;
  const tr = editor.state.tr; let n = 0;
  editor.state.doc.descendants((node, pos) => { if (node.type.name !== 'footnote') return; const k = node.attrs.kind || 'fn'; const to = v === 'fn2en' ? 'en' : v === 'en2fn' ? 'fn' : (k === 'fn' ? 'en' : 'fn'); if (to !== k) { tr.setNodeMarkup(pos, undefined, { ...node.attrs, kind: to }); n++; } });
  editor.view.dispatch(tr); toast(`Μετατράπηκαν ${n} σημειώσεις.`);
}
async function editNote(pos) {
  const n = editor.state.doc.nodeAt(pos); if (n?.type.name !== 'footnote') return;
  const r = await dialog(n.attrs.kind === 'en' ? 'Σημείωση τέλους' : 'Υποσημείωση', `<textarea id="fnEdit" style="height:110px">${escHtml(n.attrs.text)}</textarea><label>Προσαρμοσμένο σημάδι (κενό = αυτόματη αρίθμηση)</label><input type="text" id="fnMark" maxlength="4" value="${escHtml(n.attrs.mark || '')}">`,
    [{ label: 'Διαγραφή', value: 'del', danger: true }, { label: 'Μετάβαση στη σημείωση', value: 'goto' }, { label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r === 'del') return editor.chain().focus().deleteRange({ from: pos, to: pos + 1 }).run();
  if (r === 'goto') { const el = editor.view.dom.querySelector(`.fn-item[data-fn-pos="${pos}"]`); el?.scrollIntoView({ block: 'center', behavior: 'smooth' }); el?.classList.add('flash'); setTimeout(() => el?.classList.remove('flash'), 1500); return; }
  if (r === 'ok') editor.chain().focus().command(({ tr }) => { tr.setNodeMarkup(pos, undefined, { ...n.attrs, text: $('#fnEdit').value.trim(), mark: $('#fnMark').value.trim() || null }); return true; }).run();
}

/* =================== Πηγές =================== */
const TYPES = { book: 'Βιβλίο', chapter: 'Ενότητα βιβλίου', article: 'Άρθρο σε περιοδικό', journal: 'Άρθρο σε περιοδική έκδοση', conference: 'Πρακτικά συνεδρίου', report: 'Έκθεση', web: 'Ιστότοπος', webdoc: 'Έγγραφο από ιστότοπο', thesis: 'Διατριβή', film: 'Ταινία', patent: 'Δίπλωμα ευρεσιτεχνίας', interview: 'Συνέντευξη', legal: 'Νομική υπόθεση', misc: 'Διάφορα' };
const FIELDS = { author: 'Συγγραφέας', title: 'Τίτλος', year: 'Έτος', city: 'Πόλη', publisher: 'Εκδότης', journal: 'Περιοδικό / έκδοση', volume: 'Τόμος', issue: 'Τεύχος', pagesRange: 'Σελίδες', edition: 'Έκδοση', editor: 'Επιμελητής', url: 'URL', accessed: 'Ημερομηνία πρόσβασης', doi: 'DOI', isbn: 'ISBN', month: 'Μήνας', day: 'Ημέρα', institution: 'Ίδρυμα', conference: 'Συνέδριο', director: 'Σκηνοθέτης', number: 'Αριθμός', country: 'Χώρα', tag: 'Όνομα ετικέτας' };
const BASIC = { book: ['author', 'title', 'year', 'city', 'publisher'], chapter: ['author', 'title', 'year', 'journal', 'editor', 'pagesRange', 'city', 'publisher'], article: ['author', 'title', 'journal', 'year', 'volume', 'issue', 'pagesRange'], journal: ['author', 'title', 'journal', 'year', 'month', 'day', 'pagesRange'], conference: ['author', 'title', 'conference', 'year', 'city', 'publisher', 'pagesRange'], report: ['author', 'title', 'year', 'publisher', 'city', 'number'], web: ['author', 'title', 'journal', 'year', 'month', 'day', 'url', 'accessed'], webdoc: ['author', 'title', 'journal', 'year', 'url', 'accessed'], thesis: ['author', 'title', 'year', 'institution', 'city'], film: ['director', 'title', 'year', 'publisher'], patent: ['author', 'title', 'country', 'number', 'year'], interview: ['author', 'title', 'year', 'month', 'day'], legal: ['title', 'number', 'year', 'institution'], misc: ['author', 'title', 'year', 'publisher'] };
export async function sourceDialog(src = null) {
  const s = { type: 'book', ...(src || {}) };
  const r = await dialog(src ? 'Επεξεργασία πηγής' : 'Δημιουργία πηγής', `<div class="grid2"><div><label>Τύπος πηγής</label><select id="srType">${Object.entries(TYPES).map(([k, l]) => `<option value="${k}" ${k === s.type ? 'selected' : ''}>${l}</option>`).join('')}</select></div><div><label>Γλώσσα</label><select id="srLang"><option value="el">Ελληνικά</option><option value="en">Αγγλικά</option><option value="">Προεπιλογή</option></select></div></div>
    <div id="srFields" class="src-fields"></div><label class="tg"><input type="checkbox" id="srAll"> Εμφάνιση όλων των πεδίων βιβλιογραφίας</label>
    <p class="muted small">Πολλοί συγγραφείς: χώρισέ τους με «;» (π.χ. Παπαδόπουλος, Γ.; Smith, J.).</p><label>Δείγμα</label><div class="preview" id="srPrev" style="display:block;text-align:left;font-size:12px"></div>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => {
    d.querySelector('#srLang').value = s.lang ?? 'el';
    const vals = { ...s };
    const draw = () => {
      const t = d.querySelector('#srType').value; const all = d.querySelector('#srAll').checked;
      const keys = all ? Object.keys(FIELDS) : [...BASIC[t], 'tag'];
      d.querySelector('#srFields').innerHTML = keys.map((k) => `<label>${FIELDS[k]}${BASIC[t].includes(k) ? '' : ' <span class="muted">(προαιρ.)</span>'}</label><input type="text" data-sf="${k}" value="${escHtml(vals[k] || '')}">`).join('');
      d.querySelectorAll('[data-sf]').forEach((i) => i.addEventListener('input', () => { vals[i.dataset.sf] = i.value; prev(); }));
      prev();
    };
    const prev = () => { d.querySelector('#srPrev').textContent = bibEntry({ ...vals, type: d.querySelector('#srType').value }, 1); };
    d.querySelector('#srType').addEventListener('change', draw); d.querySelector('#srAll').addEventListener('change', draw);
    d._vals = vals; draw();
  });
  if (r !== 'ok') return null;
  const vals = $('#dlg')._vals; const out = { ...s, ...vals, type: $('#srType').value, lang: $('#srLang').value };
  for (const k of Object.keys(out)) if (out[k] === '') delete out[k];
  if (!out.author && !out.title) { toast('Συμπλήρωσε τουλάχιστον συγγραφέα ή τίτλο.'); return null; }
  out.id = out.id || out.tag || ((out.author || out.title).split(/[\s,;]/)[0].replace(/[^\p{L}\p{N}]/gu, '').slice(0, 8) + (out.year || '') + Math.random().toString(36).slice(2, 4));
  return out;
}
function upsertSource(src) {
  const list = sources(); const i = list.findIndex((x) => x.id === src.id); if (i >= 0) list[i] = src; else list.push(src);
  const master = store.get('masterSources', []); const j = master.findIndex((x) => x.id === src.id); if (j >= 0) master[j] = src; else master.push(src); store.set('masterSources', master);
  setDirty(true); editor.emit('citeStyle');
}
async function newCitation() {
  closeMenus();
  const src = await sourceDialog(); if (!src) return;
  upsertSource(src);
  ch().insertContent({ type: 'citation', attrs: { srcId: src.id, author: src.author || '', year: src.year || '', title: src.title || '', publisher: src.publisher || '' } }).run();
}
async function manageSources() {
  closeMenus();
  // οι παλιές παραπομπές (χωρίς srcId) μπαίνουν στην τρέχουσα λίστα
  collectSources(editor.state.doc).forEach((a) => { if (!a.srcId && !a.placeholder && (a.author || a.title) && !sources().some((s) => s.author === a.author && s.title === a.title && s.year === a.year)) sources().push({ id: (a.author || a.title).split(/[\s,]/)[0] + (a.year || '') + Math.random().toString(36).slice(2, 4), type: 'book', author: a.author, title: a.title, year: a.year, publisher: a.publisher }); });
  let selM = -1; let selC = -1;
  const cited = () => { const ids = new Set(); editor.state.doc.descendants((n) => { if (n.type.name === 'citation') { if (n.attrs.srcId) ids.add(n.attrs.srcId); (n.attrs.more || []).forEach((m) => ids.add(typeof m === 'string' ? m : m.srcId)); } return true; }); return ids; };
  await dialog('Διαχείριση πηγών', `<div class="ms-row"><input type="text" id="smQ" placeholder="Αναζήτηση" style="flex:1"><select id="smSort"><option value="author">Ταξινόμηση κατά συγγραφέα</option><option value="title">κατά τίτλο</option><option value="year">κατά έτος</option><option value="id">κατά ετικέτα</option></select></div>
    <div class="sm-grid"><div><label>Κύρια λίστα</label><div class="sm-list" id="smMaster"></div></div>
    <div class="sm-mid"><button type="button" class="pill sm" id="smCopyR">Αντιγραφή →</button><button type="button" class="pill sm" id="smCopyL">← Αντιγραφή</button><button type="button" class="pill sm" id="smDel">Διαγραφή</button><button type="button" class="pill sm" id="smEdit">Επεξεργασία…</button><button type="button" class="pill sm" id="smNew">Δημιουργία…</button></div>
    <div><label>Τρέχουσα λίστα <span class="muted small">✓ = αναφέρεται, ? = κράτηση θέσης</span></label><div class="sm-list" id="smCur"></div></div></div>
    <label class="tg"><input type="checkbox" id="smUncited" ${citeCfg.includeUncited ? 'checked' : ''}> Η βιβλιογραφία περιλαμβάνει και πηγές που δεν αναφέρονται</label>
    <label>Προεπισκόπηση (${escHtml(citeCfg.style.toUpperCase())})</label><div class="preview" id="smPrev" style="display:block;text-align:left;font-size:12px"></div>`,
  [{ label: 'Κλείσιμο', value: 'ok', primary: true }], (d) => {
    const draw = () => {
      const q = d.querySelector('#smQ').value.toLowerCase(); const sk = d.querySelector('#smSort').value; const ids = cited();
      const f = (list) => list.map((s, i) => ({ s, i })).filter(({ s }) => !q || JSON.stringify(s).toLowerCase().includes(q)).sort((a, b) => String(a.s[sk] || '').localeCompare(String(b.s[sk] || ''), 'el'));
      d.querySelector('#smMaster').innerHTML = f(store.get('masterSources', [])).map(({ s, i }) => `<div class="sm-row ${i === selM ? 'on' : ''}" data-m="${i}">${escHtml(s.author || '—')}; <i>${escHtml(s.title || '')}</i> (${escHtml(s.year || '')})</div>`).join('') || '<p class="muted small">Κενή</p>';
      d.querySelector('#smCur').innerHTML = f(sources()).map(({ s, i }) => `<div class="sm-row ${i === selC ? 'on' : ''}" data-c="${i}">${ids.has(s.id) ? '✓ ' : ''}${escHtml(s.author || '—')}; <i>${escHtml(s.title || '')}</i> (${escHtml(s.year || '')})</div>`).join('') || '<p class="muted small">Κενή</p>';
      const p = selC >= 0 ? sources()[selC] : selM >= 0 ? store.get('masterSources', [])[selM] : null;
      d.querySelector('#smPrev').textContent = p ? bibEntry(p, 1) : '';
    };
    d.querySelector('#smMaster').addEventListener('click', (e) => { const r = e.target.closest('[data-m]'); if (r) { selM = +r.dataset.m; selC = -1; draw(); } });
    d.querySelector('#smCur').addEventListener('click', (e) => { const r = e.target.closest('[data-c]'); if (r) { selC = +r.dataset.c; selM = -1; draw(); } });
    d.querySelector('#smQ').addEventListener('input', draw); d.querySelector('#smSort').addEventListener('change', draw);
    d.querySelector('#smCopyR').addEventListener('click', () => { const s = store.get('masterSources', [])[selM]; if (s && !sources().some((x) => x.id === s.id)) { sources().push(s); setDirty(true); draw(); } });
    d.querySelector('#smCopyL').addEventListener('click', () => { const s = sources()[selC]; if (!s) return; const m = store.get('masterSources', []); if (!m.some((x) => x.id === s.id)) { m.push(s); store.set('masterSources', m); draw(); } });
    d.querySelector('#smDel').addEventListener('click', () => {
      if (selC >= 0) { const s = sources()[selC]; if (cited().has(s.id)) return toast('Η πηγή αναφέρεται στο έγγραφο· διάγραψε πρώτα τις παραπομπές.'); sources().splice(selC, 1); selC = -1; setDirty(true); }
      else if (selM >= 0) { const m = store.get('masterSources', []); m.splice(selM, 1); store.set('masterSources', m); selM = -1; }
      draw();
    });
    const editSel = async (src) => { const out = await sourceDialog(src); if (out) { upsertSource(out); } setTimeout(() => commands.manageSources(), 50); };
    d.querySelector('#smEdit').addEventListener('click', () => { const s = selC >= 0 ? sources()[selC] : store.get('masterSources', [])[selM]; if (!s) return; d.close('ok'); setTimeout(() => editSel(s), 30); });
    d.querySelector('#smNew').addEventListener('click', () => { d.close('ok'); setTimeout(() => editSel(null), 30); });
    d.querySelector('#smUncited').addEventListener('change', (e) => { citeCfg.includeUncited = e.target.checked; state.page.design.includeUncited = e.target.checked; setDirty(true); editor.emit('citeStyle'); });
    draw();
  });
  editor.emit('citeStyle');
}
async function editCitation(pos) {
  const n = editor.state.doc.nodeAt(pos); if (n?.type.name !== 'citation') return;
  const a = n.attrs; const all = [...sources(), ...collectSources(editor.state.doc).filter((x) => !x.srcId && !x.placeholder)];
  const r = await dialog('Επεξεργασία παραπομπής', `<p class="muted small">${escHtml(citationText(a, 1))}</p><div class="grid2"><div><label>Σελίδες</label><input type="text" id="ecP" value="${escHtml(a.pages || '')}" placeholder="π.χ. 12-15"></div><div></div></div>
    <label>Απόκρυψη</label><div class="ms-row"><label class="tg"><input type="checkbox" id="ecA" ${a.noAuthor ? 'checked' : ''}> Συγγραφέα</label><label class="tg"><input type="checkbox" id="ecY" ${a.noYear ? 'checked' : ''}> Έτους</label><label class="tg"><input type="checkbox" id="ecT" ${a.noTitle ? 'checked' : ''}> Τίτλου</label></div>
    <label>Πρόσθετες πηγές στην ίδια παρένθεση</label><select id="ecMore" multiple size="5" style="width:100%">${sources().filter((s) => s.id !== a.srcId).map((s) => `<option value="${escHtml(s.id)}" ${(a.more || []).includes(s.id) ? 'selected' : ''}>${escHtml(bibEntry(s, 0)).slice(0, 110)}</option>`).join('')}</select><p class="muted small">Ctrl+κλικ για πολλές επιλογές. ${all.length > sources().length ? 'Οι παλιές πηγές εμφανίζονται εδώ αφού ανοίξεις τη Διαχείριση πηγών.' : ''}</p>`,
  [{ label: 'Μετατροπή σε στατικό κείμενο', value: 'static' }, { label: 'Επεξεργασία πηγής…', value: 'src' }, { label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r === 'static') { const t = editor.view.nodeDOM(pos)?.textContent || citationText(a, 1); editor.chain().focus().insertContentAt({ from: pos, to: pos + 1 }, t).run(); return; }
  if (r === 'src') { const s = resolveSource(a); const out = await sourceDialog(a.srcId ? s : { ...s, id: null }); if (out) { upsertSource(out); editor.chain().command(({ tr }) => { tr.setNodeMarkup(pos, undefined, { ...a, srcId: out.id, author: out.author || '', year: out.year || '', title: out.title || '', publisher: out.publisher || '', placeholder: '' }); return true; }).run(); } return; }
  if (r !== 'ok') return;
  const more = [...$('#ecMore').selectedOptions].map((o) => o.value);
  editor.chain().focus().command(({ tr }) => { tr.setNodeMarkup(pos, undefined, { ...a, pages: $('#ecP').value.trim(), noAuthor: $('#ecA').checked, noYear: $('#ecY').checked, noTitle: $('#ecT').checked, more: more.length ? more : null }); return true; }).run();
}

/* =================== Λεζάντες =================== */
function labels() { Object.assign(CAPTION_LABEL, state.page.captionLabels || {}); return CAPTION_LABEL; }
async function captionDialog() {
  closeMenus(); labels();
  const fmt = state.page.captionFmt || (state.page.captionFmt = {});
  const isImg = editor.state.selection.node?.type.name === 'image'; const inTbl = editor.isActive('table');
  const def = inTbl ? 'table' : 'figure'; const ac = store.get('autoCaption', {});
  const r = await dialog('Λεζάντα', `<label>Λεζάντα</label><div class="ms-row"><b id="cpPrevLbl"></b><input type="text" id="cpT" placeholder="κείμενο λεζάντας" style="flex:1"></div>
    <div class="grid2"><div><label>Ετικέτα</label><select id="cpK">${Object.entries(CAPTION_LABEL).map(([k, v]) => `<option value="${escHtml(k)}">${escHtml(v)}</option>`).join('')}</select></div><div><label>Θέση</label><select id="cpPos"><option value="below">Κάτω από το επιλεγμένο στοιχείο</option><option value="above">Πάνω από το επιλεγμένο στοιχείο</option></select></div></div>
    <label class="tg"><input type="checkbox" id="cpNoLbl"> Εξαίρεση ετικέτας από τη λεζάντα</label>
    <div class="ms-row"><button type="button" class="pill sm" id="cpNew">Νέα ετικέτα…</button><button type="button" class="pill sm" id="cpDelL">Διαγραφή ετικέτας</button><button type="button" class="pill sm" id="cpNum">Αρίθμηση…</button><button type="button" class="pill sm" id="cpAuto">Αυτόματη λεζάντα…</button></div>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => {
    const K = d.querySelector('#cpK'); K.value = def;
    const upd = () => { d.querySelector('#cpPrevLbl').textContent = d.querySelector('#cpNoLbl').checked ? '1:' : `${CAPTION_LABEL[K.value] || K.value} 1:`; };
    K.addEventListener('change', () => { d.querySelector('#cpNoLbl').checked = !!fmt[K.value]?.noLabel; upd(); }); d.querySelector('#cpNoLbl').addEventListener('change', upd); d.querySelector('#cpNoLbl').checked = !!fmt[def]?.noLabel; upd();
    d.querySelector('#cpNew').addEventListener('click', () => { const nm = prompt('Νέα ετικέτα (π.χ. Διάγραμμα, Χάρτης):'); if (!nm?.trim()) return; const key = 'c' + Date.now().toString(36); state.page.captionLabels = { ...(state.page.captionLabels || {}), [key]: nm.trim() }; labels(); K.insertAdjacentHTML('beforeend', `<option value="${key}">${escHtml(nm.trim())}</option>`); K.value = key; upd(); applyNotesCss(); setDirty(true); });
    d.querySelector('#cpDelL').addEventListener('click', () => { if (['figure', 'table', 'equation'].includes(K.value)) return toast('Οι ενσωματωμένες ετικέτες δεν διαγράφονται.'); const L = { ...(state.page.captionLabels || {}) }; delete L[K.value]; delete CAPTION_LABEL[K.value]; state.page.captionLabels = L; K.querySelector(`option[value="${K.value}"]`)?.remove(); upd(); });
    d.querySelector('#cpNum').addEventListener('click', async () => {
      const k = K.value; const f = fmt[k] || {};
      const fmtSel = prompt('Μορφή αρίθμησης: decimal (1,2,3), lower-alpha (a,b,c), upper-alpha (A,B,C), lower-roman (i,ii), upper-roman (I,II)', f.fmt || 'decimal'); if (fmtSel == null) return;
      const chap = confirm('Να περιλαμβάνεται ο αριθμός κεφαλαίου (Επικεφαλίδα 1); π.χ. «Εικόνα 2-1»'); const sep = chap ? (prompt('Διαχωριστικό (-, ., :, —):', f.sep || '-') || '-') : f.sep;
      fmt[k] = { ...f, fmt: ['decimal', 'lower-alpha', 'upper-alpha', 'lower-roman', 'upper-roman'].includes(fmtSel.trim()) ? fmtSel.trim() : 'decimal', chapter: chap, sep }; applyNotesCss(); setDirty(true);
    });
    d.querySelector('#cpAuto').addEventListener('click', async () => {
      const img = confirm('Αυτόματη λεζάντα κατά την εισαγωγή ΕΙΚΟΝΑΣ;'); const tbl = confirm('Αυτόματη λεζάντα κατά την εισαγωγή ΠΙΝΑΚΑ;');
      store.set('autoCaption', { image: img, table: tbl, imgLabel: 'figure', tblLabel: 'table', pos: d.querySelector('#cpPos').value });
      toast(img || tbl ? 'Η αυτόματη λεζάντα ενεργοποιήθηκε.' : 'Η αυτόματη λεζάντα απενεργοποιήθηκε.');
    });
    d.querySelector('#cpPos').value = ac.pos || 'below';
  });
  if (r !== 'ok') return;
  const k = $('#cpK').value; fmt[k] = { ...(fmt[k] || {}), noLabel: $('#cpNoLbl').checked }; applyNotesCss();
  insertCaptionAt(k, $('#cpT').value.trim(), $('#cpPos').value, isImg);
}
function insertCaptionAt(kind, text, where = 'below', isImg = editor.state.selection.node?.type.name === 'image') {
  const sel = editor.state.selection; const { $from, $to } = sel;
  let pos;
  if (isImg) pos = where === 'above' ? sel.from : sel.to;
  else { pos = where === 'above' ? $from.before(1) : $to.after(1); for (let dd = $to.depth; dd > 0; dd--) if ($to.node(dd).type.name === 'table') { pos = where === 'above' ? $to.before(dd) : $to.after(dd); break; } }
  editor.chain().focus().insertContentAt(pos, { type: 'paragraph', attrs: { caption: kind }, content: text ? [{ type: 'text', text }] : [] }).run();
}
function initAutoCaption() {
  let counts = null; let busy = false;
  const count = () => { let i = 0; let t = 0; editor.state.doc.descendants((n) => { if (n.type.name === 'image') i++; if (n.type.name === 'table') t++; return true; }); return { i, t }; };
  editor.on('update', () => {
    if (busy) return; const ac = store.get('autoCaption', {}); const c = count();
    if (counts && (ac.image || ac.table)) {
      const sel = editor.state.selection;
      if (ac.image && c.i > counts.i && sel.node?.type.name === 'image') { busy = true; insertCaptionAt(ac.imgLabel || 'figure', '', ac.pos || 'below', true); busy = false; }
      else if (ac.table && c.t > counts.t && editor.isActive('table')) { busy = true; const keep = editor.state.selection.from; insertCaptionAt(ac.tblLabel || 'table', '', ac.pos === 'below' ? 'below' : 'above', false); editor.commands.setTextSelection(Math.min(keep + (ac.pos === 'below' ? 0 : 2), editor.state.doc.content.size - 1)); busy = false; }
    }
    counts = count();
  });
}
async function tableOfFiguresDialog() {
  closeMenus(); labels();
  const r = await dialog('Πίνακας εικόνων', `<label>Ετικέτα λεζάντας</label><select id="tfL">${Object.entries(CAPTION_LABEL).map(([k, v]) => `<option value="${escHtml(k)}">${escHtml(v)}</option>`).join('')}</select><label>Τίτλος</label><input type="text" id="tfT" value="Πίνακας εικόνων">`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => { d.querySelector('#tfL').addEventListener('change', (e) => { d.querySelector('#tfT').value = 'Πίνακας ' + ({ figure: 'εικόνων', table: 'πινάκων', equation: 'εξισώσεων' }[e.target.value] || (CAPTION_LABEL[e.target.value] || '').toLowerCase()); }); });
  if (r === 'ok') ch().insertContent({ type: 'tableOfFigures', attrs: { label: $('#tfL').value, title: $('#tfT').value.trim() || 'Πίνακας εικόνων' } }).run();
}

/* =================== Ευρετήριο =================== */
async function markEntry() {
  closeMenus();
  const { from, to, empty } = editor.state.selection; const sel = empty ? '' : editor.state.doc.textBetween(from, to, ' ');
  const bms = []; editor.state.doc.descendants((n) => { if (n.type.name === 'bookmark') bms.push(n.attrs.name); return true; });
  const r = await dialog('Σήμανση καταχώρισης ευρετηρίου', `<div class="grid2"><div><label>Κύρια καταχώριση</label><input type="text" id="ixT" value="${escHtml(sel)}"></div><div><label>Υποκαταχώριση</label><input type="text" id="ixS"></div></div>
    <label>Επιλογές</label><label class="tg"><input type="radio" name="ixO" value="page" checked> Τρέχουσα σελίδα</label><label class="tg"><input type="radio" name="ixO" value="see"> Παραπομπή: <i>Βλέπε</i> <input type="text" id="ixSee" style="width:180px"></label><label class="tg"><input type="radio" name="ixO" value="range"> Εύρος σελίδων ως τον σελιδοδείκτη <select id="ixBm">${bms.map((b) => `<option>${escHtml(b)}</option>`).join('') || '<option value="">(κανένας)</option>'}</select></label>
    <label>Μορφή αριθμού σελίδας</label><div class="ms-row"><label class="tg"><input type="checkbox" id="ixB"> Έντονα</label><label class="tg"><input type="checkbox" id="ixI"> Πλάγια</label></div>
    <div class="ms-row"><label class="tg"><input type="checkbox" id="ixAll"> Σήμανση όλων των εμφανίσεων</label><label class="tg" style="margin-left:auto">Ευρετήριο (τύπος) <input type="text" id="ixType" maxlength="1" style="width:36px" placeholder="—" title="Ένα γράμμα (π.χ. Π για πρόσωπα). Κενό = κύριο ευρετήριο"></label></div>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Σήμανση', value: 'ok', primary: true }]);
  const term = $('#ixT')?.value.trim(); if (r !== 'ok' || !term) return;
  const opt = document.querySelector('input[name="ixO"]:checked').value;
  const attrs = { term, sub: $('#ixS').value.trim() || null, see: opt === 'see' ? ($('#ixSee').value.trim() || null) : null, bm: opt === 'range' ? ($('#ixBm').value || null) : null, bold: $('#ixB').checked, italic: $('#ixI').checked, ixType: ($('#ixType').value.trim().slice(0, 1) || null) };
  if ($('#ixAll').checked) markAll(sel || term, attrs); else editor.chain().focus().insertContentAt(to, { type: 'indexEntry', attrs }).run();
}
function markAll(word, attrs) {
  const pos = []; const lw = word.toLocaleLowerCase('el');
  editor.state.doc.descendants((n, p) => { if (n.isText) { const t = n.text.toLocaleLowerCase('el'); let i = t.indexOf(lw); while (i >= 0) { const before = t[i - 1]; const after = t[i + lw.length]; if (!/\p{L}/u.test(before || '') && !/\p{L}/u.test(after || '')) pos.push(p + i + lw.length); i = t.indexOf(lw, i + 1); } } });
  const tr = editor.state.tr; pos.reverse().forEach((p) => tr.insert(p, editor.schema.nodes.indexEntry.create(attrs))); editor.view.dispatch(tr);
  return pos.length;
}
async function autoMark() {
  closeMenus();
  const f = await P.openFile(); if (!f) return;
  let rows = [];
  try {
    const ext = f.name.split('.').pop().toLowerCase(); let text = '';
    if (ext === 'docx') { const { docxToHtml } = await import('../io/docx-import.js'); const { html } = await docxToHtml(f.data); const dd = new DOMParser().parseFromString(html, 'text/html'); const trs = [...dd.querySelectorAll('tr')]; rows = trs.length ? trs.map((tr) => [...tr.querySelectorAll('td,th')].map((c) => c.textContent.trim())) : [...dd.querySelectorAll('p')].map((p) => p.textContent.split('\t').map((x) => x.trim())); }
    else { text = new TextDecoder().decode(f.data); rows = text.split(/\r?\n/).map((l) => l.split(/\t|;/).map((x) => x.trim())); }
  } catch (e) { return toast('Δεν διαβάστηκε το αρχείο αντιστοιχίας: ' + escHtml(e.message || ''), null, true); }
  let n = 0;
  for (const [word, entry] of rows.filter((r) => r[0])) { const [main, sub] = (entry || word).split(':'); n += markAll(word, { term: main.trim(), sub: sub?.trim() || null }); }
  toast(`Σημάνθηκαν αυτόματα ${n} καταχωρίσεις από ${rows.length} γραμμές.`);
}
async function indexDialog() {
  closeMenus();
  const c = { type: 'indent', cols: 2, right: false, leader: 'dots', headings: true, ...(state.page.indexCfg || {}) };
  const r = await dialog('Ευρετήριο', `<div class="grid2"><div><label>Τύπος</label><select id="idT"><option value="indent">Με εσοχές</option><option value="runin">Συνεχές</option></select></div><div><label>Στήλες</label><input type="number" id="idC" min="1" max="4" value="${c.cols}"></div>
    <div><label class="tg"><input type="checkbox" id="idR" ${c.right ? 'checked' : ''}> Δεξιά στοίχιση αριθμών σελίδων</label></div><div><label>Οδηγός στηλοθέτη</label><select id="idL"><option value="dots">.......</option><option value="dashes">-------</option><option value="line">_______</option><option value="none">(κανένας)</option></select></div>
    <div><label class="tg"><input type="checkbox" id="idH" ${c.headings ? 'checked' : ''}> Γράμματα-επικεφαλίδες (Α, Β, Γ…)</label></div><div><label>Γλώσσα ταξινόμησης</label><select id="idLang"><option value="el">Ελληνικά</option><option value="en">Αγγλικά</option></select></div></div>
    <div class="grid2"><div><label>Ευρετήριο τύπου (γράμμα \\f)</label><input type="text" id="idF" maxlength="1" list="idFList" placeholder="κύριο ευρετήριο"><datalist id="idFList">${[...new Set((() => { const o = []; editor.state.doc.descendants((n) => { if (n.type.name === 'indexEntry' && n.attrs.ixType) o.push(n.attrs.ixType); }); return o; })())].map((x) => `<option value="${escHtml(x)}">`).join('')}</datalist></div><div><label>Τίτλος</label><input type="text" id="idTitle" placeholder="Ευρετήριο"></div></div>
    <div class="ms-row"><button type="button" class="pill sm" id="idMark">Σήμανση καταχώρισης…</button><button type="button" class="pill sm" id="idAuto">Αυτόματη σήμανση (αρχείο αντιστοιχίας)…</button></div>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => {
    d.querySelector('#idT').value = c.type; d.querySelector('#idL').value = c.leader; d.querySelector('#idLang').value = c.lang || 'el';
    d.querySelector('#idMark').addEventListener('click', () => { d.close('mark'); }); d.querySelector('#idAuto').addEventListener('click', () => { d.close('auto'); });
  });
  if (r === 'mark') return markEntry(); if (r === 'auto') return autoMark();
  if (r !== 'ok') return;
  state.page.indexCfg = { type: $('#idT').value, cols: Math.max(1, +$('#idC').value || 2), right: $('#idR').checked, leader: $('#idL').value, headings: $('#idH').checked, lang: $('#idLang').value };
  setDirty(true);
  const filter = $('#idF').value.trim().slice(0, 1) || null; const title = $('#idTitle').value.trim();
  let at = null; editor.state.doc.descendants((n, pos) => { if (at == null && n.type.name === 'indexList' && (n.attrs.filter || null) === filter) at = pos; return at == null; });
  if (at == null) ch().insertContent({ type: 'indexList', attrs: { filter, ...(title ? { title } : filter ? { title: `Ευρετήριο ${filter}` } : {}) } }).run();
  else { const n = editor.state.doc.nodeAt(at); editor.view.dispatch(editor.state.tr.setNodeMarkup(at, undefined, { ...n.attrs, ...(title ? { title } : {}) })); refresh(); }
}

/* =================== Αναζήτηση (Wikipedia) =================== */
async function searchPane(term) {
  let p = $('#searchPane');
  if (!p) {
    p = document.createElement('aside'); p.id = 'searchPane'; p.className = 'side search-pane'; p.hidden = true;
    p.innerHTML = '<div class="side-h">Αναζήτηση <button class="btn sm" data-sx="close"><i data-lucide="x"></i></button></div><div class="ms-row" style="padding:0 12px 8px"><input type="text" id="sxQ" style="flex:1" placeholder="Όρος αναζήτησης"><select id="sxLang"><option value="el">el</option><option value="en">en</option></select></div><div class="sx-body" id="sxBody"></div>';
    $('.workspace').appendChild(p); icons();
    p.addEventListener('click', (e) => { const b = e.target.closest('[data-sx]'); if (!b) return; if (b.dataset.sx === 'close') p.hidden = true; if (b.dataset.sx === 'open') P.openUrl(b.dataset.url); if (b.dataset.sx === 'cite') { const d = JSON.parse(b.dataset.src); const src = { id: 'wiki' + Date.now().toString(36), type: 'web', author: 'Wikipedia', title: d.title, journal: 'Wikipedia', year: new Date().getFullYear().toString(), url: d.url, accessed: new Date().toLocaleDateString('el-GR') }; upsertSource(src); ch().insertContent({ type: 'citation', attrs: { srcId: src.id, author: src.author, title: src.title, year: src.year } }).run(); } });
    p.querySelector('#sxQ').addEventListener('keydown', (e) => { if (e.key === 'Enter') run(); });
  }
  const run = async () => {
    const q = $('#sxQ').value.trim(); if (!q) return; const lang = $('#sxLang').value; $('#sxBody').innerHTML = '<p class="muted small" style="padding:0 12px">Αναζήτηση…</p>';
    try {
      const s = await (await fetch(`https://${lang}.wikipedia.org/w/api.php?action=query&list=search&srsearch=${encodeURIComponent(q)}&format=json&origin=*&srlimit=6`)).json();
      const hits = s.query?.search || [];
      let html = '';
      if (hits[0]) {
        const sum = await (await fetch(`https://${lang}.wikipedia.org/api/rest_v1/page/summary/${encodeURIComponent(hits[0].title)}`)).json().catch(() => null);
        if (sum?.extract) { const url = sum.content_urls?.desktop?.page || `https://${lang}.wikipedia.org/wiki/${encodeURIComponent(hits[0].title)}`; html += `<div class="dz-card"><b>${escHtml(sum.title)}</b><p>${escHtml(sum.extract)}</p><div class="ms-row"><button class="pill sm" data-sx="open" data-url="${escHtml(url)}">Άνοιγμα</button><button class="pill sm" data-sx="cite" data-src='${escHtml(JSON.stringify({ title: sum.title, url }))}'>Παραπομπή</button></div></div>`; }
      }
      html += hits.slice(1).map((h) => `<div class="dz-card"><b>${escHtml(h.title)}</b><p>${h.snippet.replace(/<(?!\/?span)[^>]+>/g, '')}…</p><button class="pill sm" data-sx="open" data-url="https://${lang}.wikipedia.org/wiki/${encodeURIComponent(h.title)}">Άνοιγμα</button></div>`).join('');
      $('#sxBody').innerHTML = html || '<p class="muted small" style="padding:0 12px">Δεν βρέθηκαν αποτελέσματα.</p>';
    } catch { $('#sxBody').innerHTML = '<p class="muted small" style="padding:0 12px">Δεν ήταν δυνατή η αναζήτηση (χρειάζεται σύνδεση στο διαδίκτυο).</p>'; }
  };
  p.hidden = false;
  const { from, to, empty } = editor.state.selection; $('#sxQ').value = term || (empty ? '' : editor.state.doc.textBetween(from, to, ' ').slice(0, 80));
  if ($('#sxQ').value) run();
}

export function init() {
  noteState.get = () => state.page.notes || {};
  citeCfg.sources = () => state.page.sources || [];
  indexCfg.get = () => state.page.indexCfg || {};
  const syncDoc = () => { citeCfg.includeUncited = !!state.page.design?.includeUncited; labels(); applyNotesCss(); const cs2 = $('#citeStyle'); if (cs2 && state.page.design?.citeStyle) { cs2.value = state.page.design.citeStyle; citeCfg.style = state.page.design.citeStyle; } editor.emit('citeStyle'); };
  syncDoc(); editor.on('create', syncDoc);
  // επιλογές στο μενού Πίνακα περιεχομένων
  $('#tocMenu')?.insertAdjacentHTML('beforeend', '<div class="menu-sep"></div><button data-cmd="manualToc"><b>Χειροκίνητος πίνακας</b><small>Συμπληρώνεις μόνος σου τους τίτλους</small></button><button data-cmd="customToc">Προσαρμοσμένος πίνακας περιεχομένων…</button><button data-cmd="markTc">Σήμανση καταχώρισης (TC)…</button>');
  const cs = $('#citeStyle'); if (cs) cs.innerHTML = [['apa', 'APA 7η'], ['apa6', 'APA 6η'], ['mla9', 'MLA 9η'], ['mla8', 'MLA 8η'], ['chicago', 'Chicago'], ['turabian', 'Turabian'], ['harvard', 'Harvard'], ['ieee', 'IEEE'], ['iso690', 'ISO 690 (πρώτο στοιχείο)'], ['iso690num', 'ISO 690 (αριθμητικό)'], ['gb7714', 'GB7714'], ['gost-name', 'GOST (όνομα)'], ['gost-title', 'GOST (τίτλος)'], ['sist02', 'SIST02']].map(([k, l]) => `<option value="${k}">${l}</option>`).join('');
  if (cs) cs.value = state.page.design?.citeStyle || 'apa';
  // διπλό κλικ: παραπομπή → επεξεργασία, αριθμός σημείωσης → μετάβαση/επεξεργασία, σημείωση στη λίστα → πίσω στην παραπομπή
  editor.view.dom.addEventListener('dblclick', (e) => {
    const c = e.target.closest('.citation'); if (c) { e.preventDefault(); return editCitation(editor.view.posAtDOM(c, 0)); }
    const f = e.target.closest('sup.footnote-ref'); if (f) { e.preventDefault(); return editNote(editor.view.posAtDOM(f, 0)); }
  });
  editor.view.dom.addEventListener('click', (e) => {
    const pg = e.target.closest('.pg-fn-item'); if (pg) { e.stopPropagation(); e.preventDefault(); const pos = +pg.dataset.fnPos; editor.chain().focus().setNodeSelection(pos).scrollIntoView().run(); if (e.detail === 2) editNote(pos); return; }
    if (e.target.closest('.pg-fns')) { e.stopPropagation(); return; }
  }, true);
  editor.view.dom.addEventListener('click', (e) => {
    const it = e.target.closest('.fn-item'); if (!it) return;
    const pos = +it.dataset.fnPos; editor.chain().focus().setNodeSelection(pos).scrollIntoView().run();
    if (e.detail === 2) editNote(pos);
  });
  initAutoCaption();
  Object.assign(commands, {
    refsSync: syncDoc, customToc, manualToc, markTc, notesDialog, convertNotes, citation: newCitation, manageSources, editCitation: () => { const s = editor.state.selection; if (s.node?.type.name === 'citation') editCitation(s.from); },
    caption: captionDialog, tableOfFigures: tableOfFiguresDialog, markEntry, insertIndex: indexDialog, autoMarkIndex: autoMark, searchPane: () => searchPane(),
    endnote: async () => { const t = await dialog('Σημείωση τέλους', '<textarea id="fnText" placeholder="Κείμενο σημείωσης…"></textarea>', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Εισαγωγή', value: 'ok', primary: true }]); const text = $('#fnText')?.value.trim(); if (t === 'ok' && text) ch().insertContent({ type: 'footnote', attrs: { text, kind: 'en' } }).run(); },
  });
  void $$;
}
