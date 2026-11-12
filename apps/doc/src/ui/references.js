// Αναφορές: πίνακας περιεχομένων, υποσημειώσεις, παραπομπές, λεζάντες, ευρετήριο.
import { TOA_CATS, authorities, toaCfg } from '../editor/references.js';
import { xslStore, xslStyleName, resetXslCache } from '../editor/xslstyles.js';
import * as P from '../core/platform.js';
import { $, $$, ch, commands, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, gotoPos, setDirty, toast } from '../app/ui.js';
import { bibEntry, citeCfg, collectSources, pageOfPos } from '../editor/references.js';
import { inTable } from './home.js';

export function renderCitationMenu() {
  const cur = state.page.sources || [];
  const legacy = collectSources(editor.state.doc).filter((x) => !x.placeholder && !x.srcId && !cur.some((c) => c.author === x.author && c.title === x.title && c.year === x.year));
  const s = [...cur.map((x) => ({ ...x, _src: true })), ...legacy];
  $('#citationMenu').innerHTML = (s.length ? '<div class="menu-h">Πηγές του εγγράφου</div>' + s.map((x, i) => `<button data-cite-src="${i}"><b>${escHtml(x.author || '—')}</b><small>${escHtml([x.title, x.year].filter(Boolean).join(', '))}</small></button>`).join('') + '<div class="menu-sep"></div>' : '')
    + '<button data-cmd="citation"><b>Προσθήκη νέας πηγής…</b></button><button data-cmd="citePlaceholder"><b>Προσθήκη κράτησης θέσης…</b><small>Βάλε την πηγή αργότερα</small></button><button data-cmd="searchPane"><b>Αναζήτηση βιβλιοθηκών…</b><small>Wikipedia</small></button>';
  $$('#citationMenu [data-cite-src]').forEach((b) => b.addEventListener('click', () => {
    closeMenus(); const x = s[+b.dataset.citeSrc];
    ch().insertContent({ type: 'citation', attrs: x._src ? { srcId: x.id, author: x.author || '', year: x.year || '', title: x.title || '', publisher: x.publisher || '' } : x }).run();
  }));
}

/** Συνδέει τα στοιχεία της διεπαφής (καλείται μία φορά στην εκκίνηση). */
export function init() {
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
    markAuthority: () => markAuthorityDialog(), insertAuthorities: () => authoritiesDialog(), toaCategories: () => toaCategories(),
  });
  commands.citePlaceholder = async () => {
    closeMenus();
    const r = await dialog('Κράτηση θέσης', '<label>Όνομα κράτησης θέσης</label><input type="text" id="phN" value="Πηγή1">', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
    const n = $('#phN')?.value.trim(); if (r === 'ok' && n) ch().insertContent({ type: 'citation', attrs: { placeholder: n } }).run();
  };
  $('#citeStyle').addEventListener('change', async (e) => {
    const v = e.target.value;
    if (v === '__addxsl') { e.target.value = citeCfg.style; return addXslStyle(); }
    if (v === '__managexsl') { e.target.value = citeCfg.style; return manageXslStyles(); }
    state.page.design.citeStyle = v; citeCfg.style = v; editor.emit('citeStyle'); setDirty(true);
  });
  fillXslOptions();
  document.addEventListener('click', (e) => { const b = e.target.closest('[data-bib]'); if (b) { closeMenus(); ch().insertContent({ type: 'bibliography', attrs: { title: b.dataset.bib } }).run(); } });
}

/* =================== Πίνακας πηγών δικαίου =================== */
const CITE_RE = /(?:(?<![\p{L}\p{N}])(?:ν\.|Ν\.|π\.δ\.|Π\.Δ\.|ΑΠ|ΣτΕ|ΕλΣυν|ΜΠρ\w*|ΠΠρ\w*|ΕφΑθ|ΕφΘεσ|ΑΕΔ|Ολ\s?ΑΠ|άρθρ(?:ο|α)|αρ\.|ΚΥΑ|Υ\.Α\.|Οδηγία|Κανονισμ(?:ός|ού)|ΔΕΕ|ΕΔΔΑ|v\.|U\.S\.C\.|§)\s*[\w./()-]*\d[\w./()-]*)/u;
function catsList() { return state.page.toaCats?.length ? state.page.toaCats : TOA_CATS; }
async function toaCategories() {
  const cur = [...catsList()];
  const r = await dialog('Επεξεργασία κατηγοριών', `<p class="muted small">Οι κατηγορίες 1–16 του πίνακα πηγών. Άλλαξε το όνομα όπου χρειάζεται.</p><div class="grid2">${cur.map((c, i) => `<div><label>${i + 1}</label><input type="text" data-tc="${i}" value="${escHtml(c)}"></div>`).join('')}</div>`, [{ label: 'Επαναφορά', value: 'reset' }, { label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r === 'reset') state.page.toaCats = null;
  else if (r === 'ok') state.page.toaCats = [...document.querySelectorAll('[data-tc]')].map((i) => i.value.trim() || TOA_CATS[+i.dataset.tc]);
  else return;
  setDirty(true); editor.view.dispatch(editor.state.tr.setMeta('tocRefresh', true));
}
function findNextCitation(from) {
  let found = null;
  editor.state.doc.descendants((n, pos) => { if (found || !n.isText) return !found; const t = n.text; const re = new RegExp(CITE_RE.source, 'gu'); let m; while ((m = re.exec(t))) { const a = pos + m.index; if (a >= from) { found = { from: a, to: a + m[0].length }; break; } } return !found; });
  return found;
}
async function markAuthorityDialog() {
  closeMenus();
  const { from, to, empty } = editor.state.selection; let sel = empty ? '' : editor.state.doc.textBetween(from, to, ' ');
  const known = authorities(editor.state.doc, editor);
  const r = await dialog('Σήμανση παραπομπής', `<label>Επιλεγμένο κείμενο</label><textarea id="taSel" rows="2">${escHtml(sel)}</textarea>
    <div class="grid2"><div><label>Κατηγορία</label><select id="taCat">${catsList().map((c, i) => `<option value="${i + 1}">${escHtml(c)}</option>`).join('')}</select></div><div><label>Σύντομη παραπομπή</label><input type="text" id="taShort" value="${escHtml(sel)}" list="taShorts"><datalist id="taShorts">${known.map((k) => `<option value="${escHtml(k.short || k.term)}">`).join('')}</datalist></div></div>
    <label>Πλήρης παραπομπή</label><input type="text" id="taLong" value="${escHtml(sel)}">
    <div class="ms-row"><button type="button" class="pill sm" id="taNext">Επόμενη παραπομπή</button><button type="button" class="pill sm" id="taCats">Κατηγορίες…</button></div>
    <p class="muted small">«Σήμανση όλων» σημαίνει κάθε εμφάνιση της σύντομης και της πλήρους παραπομπής.</p>`,
  [{ label: 'Κλείσιμο', value: 'cancel' }, { label: 'Σήμανση όλων', value: 'all' }, { label: 'Σήμανση', value: 'ok', primary: true }], (d) => {
    d.querySelector('#taShort').addEventListener('input', (e) => { const k = known.find((x) => (x.short || x.term) === e.target.value); if (k) { d.querySelector('#taLong').value = k.term; d.querySelector('#taCat').value = k.cat; } });
    d.querySelector('#taNext').onclick = () => { const f = findNextCitation(editor.state.selection.to); if (!f) return toast('Δεν βρέθηκε άλλη παραπομπή.'); editor.chain().setTextSelection(f).scrollIntoView().run(); const t = editor.state.doc.textBetween(f.from, f.to, ' '); d.querySelector('#taSel').value = t; d.querySelector('#taShort').value = t; d.querySelector('#taLong').value = t; };
    d.querySelector('#taCats').onclick = () => { d.close('cancel'); setTimeout(toaCategories, 50); };
  });
  if (r !== 'ok' && r !== 'all') return;
  const long = $('#taLong').value.trim(); const short = $('#taShort').value.trim() || long; const cat = $('#taCat').value; if (!long) return;
  const at = editor.state.selection.to;
  if (r === 'ok') { const first = !authorities(editor.state.doc, editor).some((k) => k.term === long); editor.chain().focus().insertContentAt(at, { type: 'indexEntry', attrs: { kind: 'authority', term: first ? long : '', short, cat } }).run(); return; }
  // σήμανση όλων: η πρώτη εμφάνιση παίρνει την πλήρη παραπομπή, οι επόμενες τη σύντομη
  const words = [...new Set([long, short])]; const hits = [];
  editor.state.doc.descendants((n, pos) => { if (!n.isText) return; for (const w of words) { let i = n.text.indexOf(w); while (i >= 0) { hits.push(pos + i + w.length); i = n.text.indexOf(w, i + 1); } } });
  const already = new Set(); editor.state.doc.descendants((n, pos) => { if (n.type.name === 'indexEntry' && n.attrs.kind === 'authority') already.add(pos); });
  const uniq = [...new Set(hits)].filter((p) => !already.has(p)).sort((a, b) => a - b); const tr = editor.state.tr; let firstDone = authorities(editor.state.doc, editor).some((k) => k.term === long);
  const ins = uniq.map((p) => { const a = { kind: 'authority', term: firstDone ? '' : long, short, cat }; firstDone = true; return [p, a]; });
  for (const [p, a] of ins.reverse()) tr.insert(p, editor.schema.nodes.indexEntry.create(a));
  editor.view.dispatch(tr); toast(`Σημάνθηκαν ${uniq.length} εμφανίσεις.`);
}
async function authoritiesDialog() {
  closeMenus();
  const r = await dialog('Πίνακας πηγών', `<div class="grid2"><div><label>Κατηγορία</label><select id="toaCat"><option value="">Όλες</option>${catsList().map((c, i) => `<option value="${i + 1}">${escHtml(c)}</option>`).join('')}</select></div>
    <div><label>Οδηγός στηλοθέτη</label><select id="toaLead"><option value="dots">.......</option><option value="dashes">-------</option><option value="line">_______</option><option value="none">(κανένας)</option></select></div></div>
    <label class="tg"><input type="checkbox" id="toaPassim" checked> Χρήση «passim» (5 ή περισσότερες σελίδες)</label>
    <div class="ms-row"><button type="button" class="pill sm" id="toaMark">Σήμανση παραπομπής…</button><button type="button" class="pill sm" id="toaCats">Κατηγορίες…</button></div>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => { d.querySelector('#toaMark').onclick = () => d.close('mark'); d.querySelector('#toaCats').onclick = () => d.close('cats'); });
  if (r === 'mark') return markAuthorityDialog(); if (r === 'cats') return toaCategories(); if (r !== 'ok') return;
  ch().insertContent({ type: 'authoritiesList', attrs: { cat: $('#toaCat').value || null, passim: $('#toaPassim').checked, leader: $('#toaLead').value } }).run();
}

toaCfg.cats = () => catsList();

/* =================== Στυλ βιβλιογραφίας XSL (όπως στο Word) =================== */
xslStore.list = () => store.get('xslStyles', []);
xslStore.lcid = () => (document.documentElement.lang === 'en' ? 1033 : 1032);
let xslT = null; xslStore.onReady = () => { clearTimeout(xslT); xslT = setTimeout(() => editor.emit('citeStyle'), 20); };
function fillXslOptions() {
  const sel = $('#citeStyle'); if (!sel) return;
  sel.querySelectorAll('option[data-xsl], option[value^="__"], optgroup[data-xsl]').forEach((o) => o.remove());
  const list = xslStore.list();
  if (list.length) { const g = document.createElement('optgroup'); g.label = 'Στυλ XSL'; g.dataset.xsl = '1'; for (const st of list) { const o = document.createElement('option'); o.value = 'xsl:' + st.id; o.textContent = st.name; o.dataset.xsl = '1'; g.appendChild(o); } sel.appendChild(g); }
  sel.insertAdjacentHTML('beforeend', '<option value="__addxsl">Προσθήκη στυλ (XSL)…</option>' + (list.length ? '<option value="__managexsl">Διαχείριση στυλ XSL…</option>' : ''));
  if (citeCfg.style) sel.value = citeCfg.style;
}
async function addXslStyle() {
  const f = await P.openFile(); if (!f) return;
  const text = new TextDecoder().decode(f.data);
  if (!/<xsl:stylesheet|<xsl:transform/.test(text)) return toast('Το αρχείο δεν είναι στυλ XSL.', null, true);
  const name = (await xslStyleName(text)) || f.name.replace(/\.xslt?$/i, '');
  const id = 'x' + Date.now().toString(36);
  const list = [...xslStore.list().filter((x) => x.name !== name), { id, name, xsl: text }];
  store.set('xslStyles', list); resetXslCache(); fillXslOptions();
  $('#citeStyle').value = 'xsl:' + id; state.page.design.citeStyle = 'xsl:' + id; citeCfg.style = 'xsl:' + id; editor.emit('citeStyle'); setDirty(true);
  toast(`Προστέθηκε το στυλ «${escHtml(name)}».`);
}
async function manageXslStyles() {
  const list = xslStore.list();
  const r = await dialog('Στυλ βιβλιογραφίας XSL', `<p class="muted small">Αρχεία στυλ του Word (.xsl). Αποθηκεύονται σε αυτόν τον υπολογιστή και είναι διαθέσιμα σε όλα τα έγγραφα.</p>${list.map((s) => `<label class="tg"><input type="checkbox" data-xd="${s.id}"> Διαγραφή: ${escHtml(s.name)}</label>`).join('')}`, [{ label: 'Προσθήκη…', value: 'add' }, { label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r === 'add') return addXslStyle(); if (r !== 'ok') return;
  const del = new Set([...document.querySelectorAll('[data-xd]:checked')].map((c) => c.dataset.xd));
  store.set('xslStyles', list.filter((s) => !del.has(s.id))); resetXslCache();
  if (del.has(String(citeCfg.style).slice(4))) { citeCfg.style = 'apa'; state.page.design.citeStyle = 'apa'; setDirty(true); }
  fillXslOptions(); editor.emit('citeStyle');
}
