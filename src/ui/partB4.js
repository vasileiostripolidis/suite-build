// Μέρος Β — Αναφορές, Αναθεώρηση, Προβολή: παραπομπή με πεδία που ενημερώνονται (επικεφαλίδες, σελιδοδείκτες, λεζάντες,
// υποσημειώσεις, σημειώσεις τέλους, αριθμημένα στοιχεία, «πάνω/κάτω»), Μέτρηση λέξεων (γραμμές, πλαίσια/υποσημειώσεις),
// Ανάγνωση φωναχτά με έλεγχο, παράθυρο Μεταφραστή, Εμφάνιση σημάνσεων, Περιορισμός επεξεργασίας με κωδικό και εξαιρέσεις,
// εργαλεία Λειτουργίας ανάγνωσης, Πρόχειρο με περιοχή στυλ, Συμπαγές πρόγραμμα ανάγνωσης (εστίαση 1/3/5 γραμμών, ανάγνωση),
// Ζουμ «Πλάτος κειμένου» / «Πολλές σελίδες», γραμμή κατάστασης (ενότητα, γραμμή/στήλη, Caps Lock) με προσαρμογή.
import { $, $$, ch, commands, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, setDirty, toast } from '../app/ui.js';
import { icons } from '../core/icons.js';
import { pageDims } from './page.js';

/* =================== Παραπομπή =================== */
async function crossRef() {
  closeMenus();
  const TYPES = { num: 'Αριθμημένο στοιχείο', heading: 'Επικεφαλίδα', bm: 'Σελιδοδείκτης', fn: 'Υποσημείωση', en: 'Σημείωση τέλους', fig: 'Εικόνα (λεζάντα)', tbl: 'Πίνακας (λεζάντα)', eq: 'Εξίσωση (λεζάντα)' };
  const collect = (type) => {
    const out = []; let fn = 0; let en = 0; const lists = [];
    editor.state.doc.descendants((n, pos, parent) => {
      if (type === 'heading' && n.type.name === 'heading') out.push({ pos, text: n.textContent });
      if (type === 'bm' && n.type.name === 'bookmark' && !n.attrs.name.startsWith('_')) out.push({ pos, text: n.attrs.name, bm: n.attrs.name });
      if (n.type.name === 'footnote') { if (n.attrs.kind === 'en') { en++; if (type === 'en') out.push({ pos, text: `${en}. ${n.attrs.text || ''}`.slice(0, 80), note: en }); } else { fn++; if (type === 'fn') out.push({ pos, text: `${fn}. ${n.attrs.text || ''}`.slice(0, 80), note: fn }); } }
      if (type === 'num' && n.type.name === 'listItem' && parent?.type.name === 'orderedList') { const idx = lists.filter((x) => x === parent).length; lists.push(parent); out.push({ pos, text: `${(parent.attrs.start || 1) + idx}. ${n.textContent.slice(0, 70)}` }); }
      if (['fig', 'tbl', 'eq'].includes(type) && n.type.name === 'paragraph' && n.attrs.caption) { const lab = { fig: /^(Εικόνα|Σχήμα|Figure)/i, tbl: /^(Πίνακας|Table)/i, eq: /^(Εξίσωση|Equation)/i }[type]; if (lab.test(n.textContent)) out.push({ pos, text: n.textContent }); }
      return true;
    });
    return out;
  };
  const r = await dialog('Παραπομπή', `<div class="grid2"><div><label>Τύπος παραπομπής</label><select id="xrType">${Object.entries(TYPES).map(([k, l]) => `<option value="${k}">${l}</option>`).join('')}</select></div><div><label>Εισαγωγή αναφοράς σε</label><select id="xrMode"></select></div></div>
    <label class="tg"><input type="checkbox" id="xrLink" checked> Εισαγωγή ως υπερσύνδεσης</label> <label class="tg"><input type="checkbox" id="xrAb"> Συμπερίληψη «παραπάνω/παρακάτω»</label>
    <label>Για ποιο στοιχείο:</label><select id="xrItem" size="9" style="width:100%"></select>`,
  [{ label: 'Κλείσιμο', value: 'cancel' }, { label: 'Εισαγωγή', value: 'ok', primary: true }], (d) => {
    const MODES = { num: [['num', 'Αριθμός παραγράφου'], ['text', 'Κείμενο παραγράφου'], ['page', 'Αριθμός σελίδας'], ['ab', 'Παραπάνω/παρακάτω']], heading: [['text', 'Κείμενο επικεφαλίδας'], ['page', 'Αριθμός σελίδας'], ['num', 'Αριθμός επικεφαλίδας'], ['ab', 'Παραπάνω/παρακάτω']], bm: [['text', 'Κείμενο σελιδοδείκτη'], ['page', 'Αριθμός σελίδας'], ['num', 'Αριθμός παραγράφου'], ['ab', 'Παραπάνω/παρακάτω']], fn: [['note', 'Αριθμός υποσημείωσης'], ['page', 'Αριθμός σελίδας'], ['ab', 'Παραπάνω/παρακάτω']], en: [['note', 'Αριθμός σημείωσης τέλους'], ['page', 'Αριθμός σελίδας'], ['ab', 'Παραπάνω/παρακάτω']] };
    const cap = [['full', 'Ολόκληρη λεζάντα'], ['label', 'Μόνο ετικέτα και αριθμός'], ['textOnly', 'Μόνο κείμενο λεζάντας'], ['page', 'Αριθμός σελίδας'], ['ab', 'Παραπάνω/παρακάτω']];
    const fill = () => { const t = d.querySelector('#xrType').value; d.querySelector('#xrMode').innerHTML = (MODES[t] || cap).map(([v, l]) => `<option value="${v}">${l}</option>`).join(''); d._items = collect(t); d.querySelector('#xrItem').innerHTML = d._items.map((x, i) => `<option value="${i}" ${i ? '' : 'selected'}>${escHtml(x.text.slice(0, 90))}</option>`).join(''); };
    d.querySelector('#xrType').addEventListener('change', fill); fill();
  });
  if (r !== 'ok') return; const dl = $('#dlg'); const it = dl._items[+$('#xrItem').value]; if (!it) return toast('Δεν επιλέχθηκε στοιχείο.');
  let name = it.bm;
  if (!name) { name = '_Ref' + Math.random().toString(36).slice(2, 10); const at = it.pos + (editor.state.doc.nodeAt(it.pos)?.isTextblock ? 1 : editor.state.doc.nodeAt(it.pos)?.type.name === 'listItem' ? 2 : 0); editor.view.dispatch(editor.state.tr.insert(at, editor.schema.nodes.bookmark.create({ name }))); }
  const mode = $('#xrMode').value; const ab = $('#xrAb').checked && mode !== 'ab';
  const code = mode === 'page' ? `PAGEREF ${name} \\h${ab ? ' \\p' : ''}` : mode === 'note' ? `NOTEREF ${name} \\h${ab ? ' \\p' : ''}` : mode === 'ab' ? `REF ${name} \\p` : mode === 'num' ? `REF ${name} \\r \\h${ab ? ' \\p' : ''}` : mode === 'label' ? `REF ${name} \\l \\h${ab ? ' \\p' : ''}` : `REF ${name} \\h${ab ? ' \\p' : ''}`;
  ch().insertContent({ type: 'docField', attrs: { kind: 'ref', code } }).run();
  if ($('#xrLink').checked) { const p = editor.state.selection.from; const n = editor.state.doc.nodeAt(p - 1); if (n?.type.name === 'docField') editor.view.dispatch(editor.state.tr.addMark(p - 1, p, editor.schema.marks.link.create({ href: '#bm-' + name }))); }
  commands.updateFields?.();
}

/* =================== Μέτρηση λέξεων =================== */
function lineCount() {
  let n = 0; const seen = new Set();
  for (const p of editor.view.dom.querySelectorAll('p, h1, h2, h3, h4, h5, h6')) { const range = document.createRange(); range.selectNodeContents(p); for (const r of range.getClientRects()) { const k = Math.round(r.top / 4); if (r.width > 1 && !seen.has(k)) { seen.add(k); n++; } } }
  return n;
}
async function wordCount() {
  closeMenus(); const inc = store.get('wcIncludeNotes', true);
  const calc = (incl) => {
    let text = ''; editor.state.doc.descendants((n) => { if (n.isText) { const inBox = false; void inBox; text += n.text + ' '; } if (n.type.name === 'footnote' && incl) text += ' ' + (n.attrs.text || ''); if (n.isBlock) text += '\n'; return true; });
    if (!incl) { const t2 = []; editor.state.doc.descendants((n, pos, parent) => { if (n.type.name === 'textBox') return false; if (n.isText) t2.push(n.text); if (n.isBlock) t2.push('\n'); return true; }); text = t2.join(' '); }
    const words = (text.match(/[\p{L}\p{N}][\p{L}\p{N}'’.-]*/gu) || []).length; let paras = 0; editor.state.doc.descendants((n) => { if (n.isTextblock && n.textContent.trim()) paras++; return true; });
    return { words, chars: text.replace(/\s/g, '').length, charsSp: text.replace(/\n/g, '').length, paras };
  };
  const { from, to, empty } = editor.state.selection; const selWords = empty ? null : (editor.state.doc.textBetween(from, to, ' ').match(/[\p{L}\p{N}][\p{L}\p{N}'’.-]*/gu) || []).length;
  const pages = document.querySelectorAll('.rm-page-break, .page-break-marker').length || Math.max(1, Math.ceil(editor.view.dom.scrollHeight / (pageDims().h + 28)));
  const r0 = calc(inc); const lines = lineCount();
  await dialog('Μέτρηση λέξεων', `<div class="stats" id="wcStats"></div><label class="tg"><input type="checkbox" id="wcInc" ${inc ? 'checked' : ''}> Συμπερίληψη πλαισίων κειμένου, υποσημειώσεων και σημειώσεων τέλους</label>${selWords != null ? `<p class="muted small">Στην επιλογή: ${selWords} λέξεις.</p>` : ''}`,
  [{ label: 'Κλείσιμο', value: 'ok', primary: true }], (d) => {
    const draw = (r) => { d.querySelector('#wcStats').innerHTML = `<span>Σελίδες</span><b>${pages}</b><span>Λέξεις</span><b>${r.words.toLocaleString('el-GR')}</b><span>Χαρακτήρες (χωρίς κενά)</span><b>${r.chars.toLocaleString('el-GR')}</b><span>Χαρακτήρες (με κενά)</span><b>${r.charsSp.toLocaleString('el-GR')}</b><span>Παράγραφοι</span><b>${r.paras.toLocaleString('el-GR')}</b><span>Γραμμές</span><b>${lines.toLocaleString('el-GR')}</b><span>Χρόνος ανάγνωσης</span><b>${Math.max(1, Math.round(r.words / 230))}′</b>`; };
    draw(r0); d.querySelector('#wcInc').addEventListener('change', (e) => { store.set('wcIncludeNotes', e.target.checked); draw(calc(e.target.checked)); });
  });
}

/* =================== Ανάγνωση φωναχτά =================== */
const RA = { on: false, paused: false, idx: 0, blocks: [], rate: store.get('raRate', 1), voice: store.get('raVoice', '') };
function raBlocks() { const out = []; editor.state.doc.descendants((n, pos) => { if (n.isTextblock && n.textContent.trim()) out.push({ pos, text: n.textContent }); return !n.isTextblock; }); return out; }
function raBar() {
  let b = $('#raBar'); if (b) return b;
  document.body.insertAdjacentHTML('beforeend', `<div id="raBar" class="ra-bar"><button data-ra="prev" title="Προηγούμενη παράγραφος">⏮</button><button data-ra="play" title="Αναπαραγωγή/Παύση">⏸</button><button data-ra="next" title="Επόμενη παράγραφος">⏭</button><button data-ra="stop" title="Διακοπή">⏹</button><label>Ταχύτητα <input type="range" id="raRate" min="0.5" max="2" step="0.1" value="${RA.rate}"></label><select id="raVoice"></select><button data-ra="close" title="Κλείσιμο">×</button></div>`);
  b = $('#raBar');
  const fillVoices = () => { const vs = speechSynthesis.getVoices(); $('#raVoice').innerHTML = '<option value="">Προεπιλεγμένη φωνή</option>' + vs.map((v) => `<option value="${escHtml(v.name)}" ${v.name === RA.voice ? 'selected' : ''}>${escHtml(v.name)} (${v.lang})</option>`).join(''); };
  fillVoices(); speechSynthesis.onvoiceschanged = fillVoices;
  $('#raRate').addEventListener('input', (e) => { RA.rate = +e.target.value; store.set('raRate', RA.rate); if (RA.on && !RA.paused) speak(RA.idx); });
  $('#raVoice').addEventListener('change', (e) => { RA.voice = e.target.value; store.set('raVoice', RA.voice); if (RA.on && !RA.paused) speak(RA.idx); });
  b.addEventListener('click', (e) => { const k = e.target.closest('[data-ra]')?.dataset.ra; if (!k) return; if (k === 'prev') speak(Math.max(0, RA.idx - 1)); if (k === 'next') speak(Math.min(RA.blocks.length - 1, RA.idx + 1)); if (k === 'play') { if (RA.paused) { speechSynthesis.resume(); RA.paused = false; } else { speechSynthesis.pause(); RA.paused = true; } b.querySelector('[data-ra="play"]').textContent = RA.paused ? '▶' : '⏸'; } if (k === 'stop' || k === 'close') stopRead(k === 'close'); });
  return b;
}
function highlightWord(blk, start, len) {
  const sel = $('#raHl') || Object.assign(document.createElement('div'), { id: 'raHl', className: 'ra-hl' }); if (!sel.parentElement) document.body.appendChild(sel);
  try { const a = editor.view.coordsAtPos(blk.pos + 1 + start); const z = editor.view.coordsAtPos(blk.pos + 1 + start + len); Object.assign(sel.style, { left: a.left + 'px', top: a.top + 'px', width: Math.max(6, z.left - a.left) + 'px', height: a.bottom - a.top + 'px', display: 'block' }); if (a.top < 80 || a.bottom > innerHeight - 40) editor.view.dom.ownerDocument.querySelector('#canvas')?.scrollBy({ top: a.top - innerHeight / 2, behavior: 'smooth' }); } catch { /* */ }
}
function speak(i) {
  speechSynthesis.cancel(); RA.idx = i; RA.paused = false; const blk = RA.blocks[i]; if (!blk) return stopRead();
  const u = new SpeechSynthesisUtterance(blk.text); u.rate = RA.rate; u.lang = /[Ͱ-Ͽ]/.test(blk.text) ? 'el-GR' : 'en-US';
  const v = speechSynthesis.getVoices().find((x) => x.name === RA.voice); if (v) u.voice = v;
  u.onboundary = (e) => { if (e.name === 'word' || e.charLength) highlightWord(blk, e.charIndex, e.charLength || (blk.text.slice(e.charIndex).match(/^\S+/) || [''])[0].length); };
  u.onend = () => { if (RA.on && RA.idx === i) speak(i + 1); };
  speechSynthesis.speak(u); $('#raBar [data-ra="play"]') && ($('#raBar [data-ra="play"]').textContent = '⏸');
}
function startRead() {
  if (!('speechSynthesis' in window)) return toast('Η ανάγνωση φωναχτά δεν υποστηρίζεται εδώ.');
  RA.blocks = raBlocks(); const p = editor.state.selection.from; RA.on = true; raBar().hidden = false;
  const i = Math.max(0, RA.blocks.findIndex((b, k) => p >= b.pos && (k === RA.blocks.length - 1 || p < RA.blocks[k + 1].pos))); speak(i);
}
function stopRead(close = true) { RA.on = false; speechSynthesis.cancel(); $('#raHl')?.style && ($('#raHl').style.display = 'none'); if (close && $('#raBar')) $('#raBar').hidden = true; }

/* =================== Μεταφραστής =================== */
function translatorPane() {
  closeMenus(); let p = $('#trPane');
  if (!p) {
    p = document.createElement('aside'); p.id = 'trPane'; p.className = 'side tr-pane'; p.hidden = true; $('.workspace').appendChild(p);
    const LANGS = { auto: 'Αυτόματος εντοπισμός', el: 'Ελληνικά', en: 'Αγγλικά', de: 'Γερμανικά', fr: 'Γαλλικά', es: 'Ισπανικά', it: 'Ιταλικά', pt: 'Πορτογαλικά', ru: 'Ρωσικά', tr: 'Τουρκικά', bg: 'Βουλγαρικά', ar: 'Αραβικά', zh: 'Κινεζικά', ja: 'Ιαπωνικά' };
    p.innerHTML = `<div class="side-h">Μεταφραστής <button class="btn sm" data-tr="close"><i data-lucide="x"></i></button></div><div class="tr-body">
      <div class="ms-row"><button class="pill sm primary" data-tr="modeSel">Επιλογή</button><button class="pill sm" data-tr="modeDoc">Έγγραφο</button></div>
      <label>Από</label><select id="trFrom">${Object.entries(LANGS).map(([k, l]) => `<option value="${k}">${l}</option>`).join('')}</select><div id="trDetected" class="muted small"></div>
      <textarea id="trSrc" rows="5" readonly></textarea><label>Σε</label><select id="trTo">${Object.entries(LANGS).filter(([k]) => k !== 'auto').map(([k, l]) => `<option value="${k}" ${k === store.get('trTo', 'en') ? 'selected' : ''}>${l}</option>`).join('')}</select>
      <textarea id="trOut" rows="6" readonly placeholder="Η μετάφραση θα εμφανιστεί εδώ"></textarea>
      <div class="ms-row"><button class="pill sm primary" data-tr="go">Μετάφραση</button><button class="pill sm" data-tr="insert">Εισαγωγή</button><button class="pill sm" data-tr="copy">Αντιγραφή</button></div><p class="muted small">Η μετάφραση γίνεται με το Claude (χρειάζεται κλειδί API).</p></div>`;
    icons();
    const detect = (t) => (/[Ͱ-Ͽ]/.test(t) ? 'el' : /[Ѐ-ӿ]/.test(t) ? 'ru' : /[؀-ۿ]/.test(t) ? 'ar' : /[぀-ヿ]/.test(t) ? 'ja' : /[一-鿿]/.test(t) ? 'zh' : /[äöüß]/i.test(t) ? 'de' : /[éèêàçù]/i.test(t) ? 'fr' : /[ñ¿¡]/i.test(t) ? 'es' : 'en');
    const refresh = () => { const { from, to, empty } = editor.state.selection; const t = p.dataset.mode === 'doc' ? editor.getText().slice(0, 4000) : empty ? '' : editor.state.doc.textBetween(from, to, '\n'); $('#trSrc').value = t; $('#trDetected').textContent = t ? `Εντοπίστηκε: ${LANGS[detect(t)] || detect(t)}` : 'Επίλεξε κείμενο στο έγγραφο.'; };
    editor.on('selectionUpdate', () => { if (!p.hidden) refresh(); }); p._refresh = refresh;
    p.addEventListener('click', async (e) => {
      const k = e.target.closest('[data-tr]')?.dataset.tr; if (!k) return;
      if (k === 'close') { p.hidden = true; return; }
      if (k === 'modeSel' || k === 'modeDoc') { p.dataset.mode = k === 'modeDoc' ? 'doc' : 'sel'; p.querySelectorAll('[data-tr^="mode"]').forEach((b) => b.classList.toggle('primary', b.dataset.tr === k)); refresh(); }
      if (k === 'go') { const t = $('#trSrc').value; if (!t.trim()) return; store.set('trTo', $('#trTo').value); $('#trOut').value = 'Μετάφραση…'; try { const { callClaude } = await import('./claude.js'); const to = $('#trTo').selectedOptions[0].textContent; $('#trOut').value = (await callClaude(`Μεταφράζεις κείμενα με ακρίβεια και φυσική διατύπωση. Μετάφρασε στα ${to}. Επέστρεψε μόνο τη μετάφραση, κρατώντας τις αλλαγές γραμμής.`, [{ role: 'user', content: t }], 4000)).trim(); } catch (er) { $('#trOut').value = er.message || String(er); } }
      if (k === 'insert') { const v = $('#trOut').value; if (!v) return; if (p.dataset.mode === 'doc') { if (await dialog('Μετάφραση εγγράφου', '<p>Να δημιουργηθεί νέο έγγραφο με τη μετάφραση;</p>', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]) === 'ok') { const { confirmDiscard } = await import('./file.js'); if (await confirmDiscard()) editor.commands.setContent(v.split('\n').map((l) => `<p>${escHtml(l)}</p>`).join('')); } } else editor.chain().focus().insertContent(v.split('\n').map((l) => `<p>${escHtml(l)}</p>`).join('')).run(); }
      if (k === 'copy') navigator.clipboard?.writeText($('#trOut').value).then(() => toast('Αντιγράφηκε.'));
    });
  }
  p.hidden = !p.hidden; if (!p.hidden) p._refresh();
}

/* =================== Εμφάνιση σημάνσεων =================== */
function markupMenu() {
  const host = $('[data-cmd="showMarkupMenu"]')?.parentElement?.querySelector('.menu') || $('#markupMenu');
  const items = [['ink', 'Μελάνι', 'hide-ink-markup'], ['format', 'Μορφοποίηση', 'hide-format-changes'], ['highlightUpdates', 'Επισήμανση ενημερώσεων', 'show-updates'], ['others', 'Άλλοι συντάκτες', 'hide-others']];
  const html = items.map(([k, l]) => `<button data-mk="${k}"><span class="chk">${store.get('mk.' + k, k !== 'highlightUpdates') ? '✓' : ''}</span> ${l}</button>`).join('');
  if (host) host.insertAdjacentHTML('beforeend', '<div class="menu-sep"></div>' + html);
  else $('[data-panel="review"] .group')?.insertAdjacentHTML('beforeend', `<div class="dropdown"><button class="btn lbl" data-cmd="markupExtraMenu"><i data-lucide="eye"></i><span>Επιπλέον σημάνσεις</span></button><div class="menu list-menu" id="markupExtra">${html}</div></div>`);
  const apply = () => { for (const [k, , cls] of items) { const on = store.get('mk.' + k, k !== 'highlightUpdates'); document.body.classList.toggle(cls, k === 'highlightUpdates' ? on : !on); } };
  document.addEventListener('click', (e) => { const b = e.target.closest('[data-mk]'); if (!b) return; const k = b.dataset.mk; store.set('mk.' + k, !store.get('mk.' + k, k !== 'highlightUpdates')); b.querySelector('.chk').textContent = store.get('mk.' + k) ? '✓' : ''; apply(); });
  commands.markupExtraMenu = () => import('../app/ui.js').then((u) => u.toggleMenu('#markupExtra'));
  apply();
}

/* =================== Περιορισμός επεξεργασίας =================== */
async function restrictDialog() {
  closeMenus(); const R = state.page.restrict || {};
  const r = await dialog('Περιορισμός επεξεργασίας', `<h4>1. Περιορισμοί μορφοποίησης</h4><label class="tg"><input type="checkbox" id="rsFmt" ${R.fmt ? 'checked' : ''}> Περιορισμός μορφοποίησης σε μια επιλογή στυλ (χωρίς άμεση μορφοποίηση)</label>
    <h4>2. Περιορισμοί επεξεργασίας</h4><label class="tg"><input type="checkbox" id="rsEdit" ${R.mode ? 'checked' : ''}> Να επιτρέπεται μόνο αυτός ο τύπος επεξεργασίας:</label> <select id="rsMode"><option value="readonly">Χωρίς αλλαγές (Μόνο για ανάγνωση)</option><option value="tracked">Παρακολουθούμενες αλλαγές</option><option value="comments">Σχόλια</option><option value="forms">Συμπλήρωση φορμών</option></select>
    <label>Εξαιρέσεις (προαιρετικά): επίλεξε τμήματα του εγγράφου που μπορούν να επεξεργαστούν όλοι</label><div class="ms-row"><button type="button" class="pill sm" id="rsExc">Εξαίρεση επιλογής</button><button type="button" class="pill sm" id="rsExcClr">Κατάργηση εξαιρέσεων</button><span class="muted small" id="rsExcN"></span></div>
    <h4>3. Έναρξη επιβολής</h4><label>Κωδικός πρόσβασης (προαιρετικό)</label><input type="password" id="rsPw" autocomplete="new-password">`,
  [{ label: 'Διακοπή προστασίας', value: 'stop', danger: true }, { label: 'Άκυρο', value: 'cancel' }, { label: 'Ναι, έναρξη επιβολής προστασίας', value: 'ok', primary: true }], (d) => {
    d.querySelector('#rsMode').value = R.mode || 'readonly';
    const cnt = () => { let n = 0; editor.state.doc.descendants((x) => { if (x.marks?.some((m) => m.type.name === 'textStyle' && m.attrs.editable)) n++; return true; }); d.querySelector('#rsExcN').textContent = n ? `${n} τμήματα εξαιρούνται` : ''; };
    d.querySelector('#rsExc').onclick = () => { if (editor.state.selection.empty) return toast('Επίλεξε πρώτα το τμήμα.'); editor.chain().setMark('textStyle', { editable: true }).run(); cnt(); };
    d.querySelector('#rsExcClr').onclick = () => { editor.chain().selectAll().setMark('textStyle', { editable: null }).run(); cnt(); };
    cnt();
  });
  if (r === 'stop') {
    if (R.hash) { const pw = await dialog('Διακοπή προστασίας', '<label>Κωδικός πρόσβασης</label><input type="password" id="rsPw2">', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]); if (pw !== 'ok') return; const C = await import('../io/crypto.js'); if (!(await C.checkWriteProtection($('#rsPw2').value, R.hash))) return toast('Λάθος κωδικός.', null, true); }
    state.page.restrict = null; applyRestrict(); setDirty(true); return;
  }
  if (r !== 'ok') return;
  const pw = $('#rsPw').value; let hash = null; if (pw) { toast('Υπολογισμός…'); const C = await import('../io/crypto.js'); hash = await C.writeProtectionHash(pw, 50000); }
  state.page.restrict = { fmt: $('#rsFmt').checked, mode: $('#rsEdit').checked ? $('#rsMode').value : null, hash }; applyRestrict(); setDirty(true);
}
async function applyRestrict() {
  const R = state.page.restrict || {}; const { setMode } = await import('./review.js');
  document.body.classList.toggle('restrict-fmt', !!R.fmt); document.body.classList.toggle('restrict-on', !!R.mode);
  state.restrictMode = R.mode || null;
  if (R.mode === 'readonly') setMode('view');
  else if (R.mode === 'tracked') { setMode('review'); }
  else if (R.mode === 'comments') { setMode('view'); }
  else if (R.mode === 'forms') { if (!state.formsLocked) commands.protectForms?.(); }
  else setMode('edit');
  if (R.mode && R.mode !== 'forms') { editor.setEditable(R.mode === 'tracked'); }
  if (R.mode) toast({ readonly: 'Το έγγραφο προστατεύεται: μόνο ανάγνωση (εκτός από τις εξαιρέσεις).', tracked: 'Όλες οι αλλαγές καταγράφονται ως παρακολουθούμενες.', comments: 'Επιτρέπονται μόνο σχόλια.', forms: 'Επιτρέπεται μόνο η συμπλήρωση φορμών.' }[R.mode]);
}

/* =================== Λειτουργία ανάγνωσης / Πρόχειρο / Συμπαγές πρόγραμμα ανάγνωσης =================== */
function readModeTools() {
  document.body.insertAdjacentHTML('beforeend', `<div id="readTools" class="read-tools" hidden><button data-rt="find" title="Εύρεση">🔍</button><select id="rtWidth" title="Πλάτος στήλης"><option value="narrow">Στενή στήλη</option><option value="default" selected>Προεπιλογή</option><option value="wide">Φαρδιά στήλη</option></select><select id="rtColor" title="Χρώμα σελίδας"><option value="none">Κανένα</option><option value="sepia">Σέπια</option><option value="inverse">Αντεστραμμένο</option></select><select id="rtLayout"><option value="vertical">Κατακόρυφη κύλιση</option><option value="pages">Οριζόντια διάταξη σελίδων</option></select><button data-rt="exit" title="Έξοδος">×</button></div>`);
  const apply = () => { const on = document.body.classList.contains('read-mode'); $('#readTools').hidden = !on; document.body.dataset.rtWidth = $('#rtWidth').value; document.body.dataset.rtColor = $('#rtColor').value; document.body.dataset.rtLayout = $('#rtLayout').value; };
  new MutationObserver(apply).observe(document.body, { attributes: true, attributeFilter: ['class'] });
  $('#readTools').addEventListener('change', apply);
  $('#readTools').addEventListener('click', (e) => { const k = e.target.closest('[data-rt]')?.dataset.rt; if (k === 'find') commands.find?.(); if (k === 'exit') commands.readMode?.(); });
  // ζουμ αντικειμένου με διπλό κλικ στη λειτουργία ανάγνωσης
  editor.view.dom.addEventListener('dblclick', (e) => { if (!document.body.classList.contains('read-mode')) return; const t = e.target.closest('img, table, .equation'); if (!t) return; e.preventDefault(); const ov = document.createElement('div'); ov.className = 'obj-zoom'; ov.appendChild(t.cloneNode(true)); ov.onclick = () => ov.remove(); document.body.appendChild(ov); });
}
function draftStyleArea() {
  const area = document.createElement('div'); area.id = 'styleArea'; area.className = 'style-area'; editor.view.dom.parentElement.appendChild(area);
  const draw = () => {
    const w = store.get('styleAreaWidth', 0); document.body.classList.toggle('has-style-area', !!w && document.body.classList.contains('draft-view'));
    area.innerHTML = ''; if (!w || !document.body.classList.contains('draft-view')) return;
    area.style.width = w + 'px'; const rr = editor.view.dom.getBoundingClientRect();
    for (const el of editor.view.dom.querySelectorAll(':scope > *')) { const r = el.getBoundingClientRect(); const s = document.createElement('div'); s.textContent = el.tagName.match(/^H(\d)$/) ? `Επικεφαλίδα ${el.tagName[1]}` : el.dataset.pstyle || (el.tagName === 'P' ? 'Κανονικό' : el.tagName === 'UL' ? 'Λίστα' : el.tagName === 'TABLE' ? 'Πίνακας' : ''); s.style.top = r.top - rr.top + 'px'; area.appendChild(s); }
  };
  editor.on('update', () => { clearTimeout(draw.t); draw.t = setTimeout(draw, 300); }); new MutationObserver(draw).observe(document.body, { attributes: true, attributeFilter: ['class'] });
  const font = () => { document.body.classList.toggle('draft-font', !!store.get('draftFont', '')); document.documentElement.style.setProperty('--draft-font', store.get('draftFont', 'Consolas')); };
  font(); commands.draftOptions = async () => { closeMenus(); const r = await dialog('Επιλογές Προχείρου', `<label>Πλάτος περιοχής στυλ (px, 0 = χωρίς)</label><input type="number" id="dsW" min="0" max="300" value="${store.get('styleAreaWidth', 0)}"><label>Γραμματοσειρά προχείρου</label><input type="text" id="dsF" list="defaultFontList" value="${escHtml(store.get('draftFont', ''))}" placeholder="(του εγγράφου)">`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]); if (r !== 'ok') return; store.set('styleAreaWidth', +$('#dsW').value || 0); store.set('draftFont', $('#dsF').value.trim()); font(); draw(); };
}
function immersiveExtras() {
  let mask = null;
  commands.lineFocus = async (n) => {
    closeMenus(); if (n == null) { const r = await dialog('Εστίαση γραμμής', '<select id="lfN"><option value="0">Κανένα</option><option value="1">Μία γραμμή</option><option value="3">Τρεις γραμμές</option><option value="5">Πέντε γραμμές</option></select>', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]); if (r !== 'ok') return; n = +$('#lfN').value; }
    mask?.remove(); mask = null; if (!n) return;
    mask = document.createElement('div'); mask.className = 'line-focus'; document.body.appendChild(mask);
    const place = () => { try { const c = editor.view.coordsAtPos(editor.state.selection.head); const lh = (c.bottom - c.top) * 1.25; const h = lh * n; const top = c.top - lh * Math.floor(n / 2) - 4; mask.style.setProperty('--lf-top', top + 'px'); mask.style.setProperty('--lf-h', h + 8 + 'px'); } catch { /* */ } };
    place(); editor.on('selectionUpdate', place); $('#canvas')?.addEventListener('scroll', place, { passive: true });
    document.addEventListener('keydown', function esc(e) { if (e.key === 'Escape' && mask) { mask.remove(); mask = null; document.removeEventListener('keydown', esc); } });
  };
  commands.immersiveRead = () => (RA.on ? stopRead() : startRead());
}

/* =================== Ζουμ =================== */
function zoomExtras() {
  const setZoom = (z) => { if (commands.setZoom) return commands.setZoom(z); const el = $('#zoomRange') || $('#zoomSlider'); if (el) { el.value = Math.round(z * 100); el.dispatchEvent(new Event('input', { bubbles: true })); } };
  commands.zoomTextWidth = () => { closeMenus(); const pd = pageDims(); const cw = ($('#canvas')?.clientWidth || innerWidth) - 40; setZoom(cw / (pd.w - pd.ml - pd.mr + 20)); setTimeout(() => { const pg = editor.view.dom.getBoundingClientRect(); $('#canvas')?.scrollBy({ left: pg.left + pd.ml * 1 - 20 }); }, 100); };
  commands.zoomManyPages = async () => { closeMenus(); const r = await dialog('Πολλές σελίδες', '<select id="mpN"><option>2</option><option>3</option><option>4</option><option>6</option></select>', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]); if (r !== 'ok') return; const n = +$('#mpN').value; document.body.classList.add('many-pages'); document.body.style.setProperty('--mp-n', n); const pd = pageDims(); setZoom(Math.min(1, (($('#canvas')?.clientWidth || innerWidth) - 40) / (pd.w * n + 20 * (n - 1)))); };
}

/* =================== Γραμμή κατάστασης =================== */
const ST_ITEMS = { stSection: 'Ενότητα', stPos: 'Γραμμή/Στήλη', stCaps: 'Caps Lock', stOvr: 'Αντικατάσταση', stA11y: 'Έλεγχος προσβασιμότητας', stWords: 'Μέτρηση λέξεων', stPages: 'Αριθμός σελίδας', stLang: 'Γλώσσα', stTrack: 'Παρακολούθηση αλλαγών', stZoom: 'Ζουμ' };
function statusExtras() {
  const bar = $('.statusbar'); if (!bar) return;
  $('#stPages')?.insertAdjacentHTML('afterend', '<span class="st-item" id="stSection" hidden>Ενότητα: 1</span><span class="st-item" id="stPos" hidden>Γρ. 1 Στ. 1</span><span class="st-item" id="stCaps" hidden>Caps Lock</span>');
  const upd = () => {
    const vis = store.get('statusItems', { stSection: false, stPos: false, stCaps: true });
    let sec = 1; const p = editor.state.selection.from; editor.state.doc.forEach((n, pos) => { if (pos < p && n.type.name === 'pageBreak' && n.attrs.section) sec++; });
    $('#stSection').textContent = `Ενότητα: ${sec}`; $('#stSection').hidden = !vis.stSection;
    try { const $p = editor.state.selection.$from; const col = $p.parentOffset + 1; const c = editor.view.coordsAtPos(p); let line = 1; const lh = c.bottom - c.top || 18; const pTop = editor.view.coordsAtPos($p.start()).top; line = Math.round((c.top - pTop) / lh) + 1; $('#stPos').textContent = `Γρ. ${line} Στ. ${col}`; } catch { /* */ }
    $('#stPos').hidden = !vis.stPos;
    for (const id of ['stWords', 'stPages', 'stLang', 'stZoom']) { const el = $('#' + id) || (id === 'stZoom' ? $('.statusbar [data-cmd="zoomOut"]')?.parentElement : null); if (el && vis[id] === false) el.style.display = 'none'; else if (el) el.style.display = ''; }
  };
  editor.on('selectionUpdate', upd); editor.on('update', upd);
  document.addEventListener('keydown', (e) => { if (e.getModifierState) { const on = e.getModifierState('CapsLock'); const vis = store.get('statusItems', { stCaps: true }); $('#stCaps').hidden = !(on && vis.stCaps !== false); } });
  bar.addEventListener('contextmenu', (e) => {
    e.preventDefault(); let m = $('#stMenu'); m?.remove();
    const vis = store.get('statusItems', { stSection: false, stPos: false, stCaps: true });
    document.body.insertAdjacentHTML('beforeend', `<div id="stMenu" class="cc-menu st-menu"><div class="menu-h">Προσαρμογή γραμμής κατάστασης</div>${Object.entries(ST_ITEMS).map(([k, l]) => `<button data-st="${k}"><span class="chk">${vis[k] !== false && (vis[k] || !['stSection', 'stPos'].includes(k)) ? '✓' : ''}</span> ${l}</button>`).join('')}</div>`);
    m = $('#stMenu'); Object.assign(m.style, { left: e.clientX + 'px', top: Math.max(10, e.clientY - 330) + 'px', display: 'flex' });
    m.addEventListener('mousedown', (ev) => { const b = ev.target.closest('[data-st]'); if (!b) return; ev.preventDefault(); const v = store.get('statusItems', { stSection: false, stPos: false, stCaps: true }); const k = b.dataset.st; const cur = v[k] !== false && (v[k] || !['stSection', 'stPos'].includes(k)); v[k] = !cur; store.set('statusItems', v); b.querySelector('.chk').textContent = v[k] ? '✓' : ''; if (k === 'stA11y') store.set('a11yLive', v[k]); upd(); });
    setTimeout(() => document.addEventListener('mousedown', function cl(ev) { if (!m.contains(ev.target)) { m.remove(); document.removeEventListener('mousedown', cl); } }), 0);
  });
  upd();
}

/* =================== Νέο παράθυρο (δεύτερη προβολή) =================== */
function newWindowView() {
  commands.newWindowSame = () => { closeMenus(); if (commands.splitWindow) return commands.splitWindow(); toast('Χρησιμοποίησε «Διαίρεση» για δεύτερη προβολή του ίδιου εγγράφου.'); };
}

export function init() {
  commands.crossRef = crossRef; commands.wordCount = wordCount;
  commands.readAloud = () => (RA.on ? stopRead() : startRead());
  commands.translatorPane = translatorPane; commands.restrictEditing = restrictDialog;
  markupMenu(); readModeTools(); draftStyleArea(); immersiveExtras(); zoomExtras(); statusExtras(); newWindowView();
  $('[data-cmd="translate"], [data-cmd="translateMenu"]')?.closest('.group')?.querySelector('.row')?.insertAdjacentHTML('beforeend', '<button class="btn lbl" data-cmd="translatorPane"><i data-lucide="languages"></i><span>Μεταφραστής</span></button>');
  $('#protectBtn')?.insertAdjacentHTML('afterend', '<button class="btn lbl" data-cmd="restrictEditing"><i data-lucide="lock"></i><span>Περιορισμοί…</span></button>');
  const zoomGrp = $('[data-cmd="zoom100"]')?.closest('.row') || $('[data-cmd="onePage"]')?.closest('.row');
  zoomGrp?.insertAdjacentHTML('beforeend', '<div class="col"><button class="btn lbl" data-cmd="zoomTextWidth"><i data-lucide="move-horizontal"></i><span>Πλάτος κειμένου</span></button><button class="btn lbl" data-cmd="zoomManyPages"><i data-lucide="layout-grid"></i><span>Πολλές σελίδες</span></button></div>');
  $('[data-cmd="draftView"]')?.insertAdjacentHTML('afterend', '<button class="btn lbl" data-cmd="draftOptions"><i data-lucide="settings-2"></i><span>Επιλογές Προχείρου</span></button>');
  $('[data-cmd="immersiveReader"], [data-cmd="immersive"]')?.closest('.row')?.insertAdjacentHTML('beforeend', '<div class="col"><button class="btn lbl" data-cmd="lineFocus"><i data-lucide="scan-text"></i><span>Εστίαση γραμμής</span></button><button class="btn lbl" data-cmd="immersiveRead"><i data-lucide="volume-2"></i><span>Ανάγνωση φωναχτά</span></button></div>');
  window.addEventListener('doc-opened', () => { if (state.page.restrict?.mode) applyRestrict(); });
  // επιτρέπονται αλλαγές στις εξαιρέσεις όταν το έγγραφο είναι «μόνο για ανάγνωση»
  editor.view.dom.addEventListener('mousedown', (e) => { if (state.restrictMode !== 'readonly' && state.restrictMode !== 'comments') return; const ex = e.target.closest('[data-editable]'); if (ex && !editor.isEditable) { editor.setEditable(true); const off = () => { if (!editor.view.dom.ownerDocument.getSelection()?.anchorNode?.parentElement?.closest('[data-editable]')) { editor.setEditable(false); document.removeEventListener('selectionchange', off); } }; setTimeout(() => document.addEventListener('selectionchange', off), 50); } });
  icons();
}
