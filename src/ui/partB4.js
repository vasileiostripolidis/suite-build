// Μέρος Β — Αναφορές, Αναθεώρηση, Προβολή: παραπομπή με πεδία που ενημερώνονται (επικεφαλίδες, σελιδοδείκτες, λεζάντες,
// υποσημειώσεις, σημειώσεις τέλους, αριθμημένα στοιχεία, «πάνω/κάτω»), Μέτρηση λέξεων (γραμμές, πλαίσια/υποσημειώσεις),
// Ανάγνωση φωναχτά με έλεγχο, παράθυρο Μεταφραστή, Εμφάνιση σημάνσεων, Περιορισμός επεξεργασίας με κωδικό και εξαιρέσεις,
// εργαλεία Λειτουργίας ανάγνωσης, Πρόχειρο με περιοχή στυλ, Συμπαγές πρόγραμμα ανάγνωσης (εστίαση 1/3/5 γραμμών, ανάγνωση),
// Ζουμ «Πλάτος κειμένου» / «Πολλές σελίδες», γραμμή κατάστασης (ενότητα, γραμμή/στήλη, Caps Lock) με προσαρμογή.
import { $, ch, commands, escHtml, state, store } from '../app/context.js';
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
// Πέρα από το Word: αυτόματη επιλογή φωνής ανά γλώσσα παραγράφου (προτιμώνται οι φυσικές φωνές Microsoft),
// επισήμανση λέξης και πρότασης, πλοήγηση ανά πρόταση και παράγραφο, τόνος και ένταση,
// προφορά συντομογραφιών (π.χ., κ.λπ., κ.) και προσωπικό λεξικό προφοράς, κλικ στο κείμενο για μετάβαση.
const RA = { on: false, paused: false, idx: 0, units: [], rate: store.get('raRate', 1), pitch: store.get('raPitch', 1), volume: store.get('raVol', 1), voice: store.get('raVoice', ''), voiceEn: store.get('raVoiceEn', ''), gen: 0 };
const ABBR = [[/(?<![\p{L}])π\.χ\./gu, 'παραδείγματος χάρη'], [/(?<![\p{L}])κ\.λπ\.?/gu, 'και λοιπά'], [/(?<![\p{L}])κλπ\.?/gu, 'και λοιπά'], [/(?<![\p{L}])δηλ\./gu, 'δηλαδή'], [/(?<![\p{L}])βλ\./gu, 'βλέπε'], [/(?<![\p{L}])σελ\./gu, 'σελίδα'], [/(?<![\p{L}])αρ\./gu, 'αριθμός'], [/(?<![\p{L}])κ\.(?=\s\p{Lu}\p{L}*ε(?!\p{L}))/gu, 'κύριε'], [/(?<![\p{L}])κ\.(?=\s\p{Lu}\p{L}*(?:ου|η)(?!\p{L}))/gu, 'κυρίου'], [/(?<![\p{L}])κ\.(?=\s\p{Lu})/gu, 'κύριος'], [/(?<![\p{L}])κα\.?(?=\s\p{Lu})/gu, 'κυρία'], [/(?<![\p{L}])π\.Χ\./gu, 'προ Χριστού'], [/(?<![\p{L}])μ\.Χ\./gu, 'μετά Χριστόν'], [/(?<![\p{L}])e\.g\./giu, 'for example'], [/(?<![\p{L}])i\.e\./giu, 'that is'], [/(?<![\p{L}])etc\./giu, 'et cetera'], [/(?<![\p{L}])Dr\./gu, 'Doctor'], [/(?<![\p{L}])Mr\./gu, 'Mister'], [/(?<![\p{L}])Mrs\./gu, 'Missis']];
/** Κείμενο προς εκφώνηση με αντιστοίχιση κάθε χαρακτήρα στη θέση του αρχικού. */
function spoken(text) {
  const reps = []; const lex = store.get('raLexicon', []);
  const all = [...ABBR, ...lex.filter((x) => x.word).map((x) => [new RegExp(`(?<![\\p{L}])${x.word.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}(?![\\p{L}])`, 'giu'), x.say])];
  for (const [re, say] of all) for (const m of text.matchAll(re)) reps.push({ i: m.index, len: m[0].length, say });
  reps.sort((x, y) => x.i - y.i); let out = ''; const map = []; let k = 0;
  for (const r of reps) { if (r.i < k) continue; for (; k < r.i; k++) { map.push(k); out += text[k]; } for (const ch of r.say) { map.push(r.i); out += ch; } k = r.i + r.len; }
  for (; k < text.length; k++) { map.push(k); out += text[k]; }
  return { out, map };
}
function raUnits() {
  const out = [];
  editor.state.doc.descendants((n, pos) => {
    if (!n.isTextblock) return true; const t = n.textContent; if (!t.trim()) return false;
    const lang = n.attrs?.lang || (/[Ͱ-Ͽἀ-῿]/.test(t) ? 'el' : (state.lang === 'el' && /[A-Za-z]{3}/.test(t) ? 'en' : state.lang || 'el'));
    // προτάσεις (χωρίς διάσπαση σε συντομογραφίες)
    const re = /[^.!;?…]+(?:[.!;?…]+["»”)]*\s*|$)/gu; let m; let p = out.length;
    while ((m = re.exec(t)) && m[0]) {
      if (!m[0].trim()) continue;
      const prev = out[out.length - 1];
      if (prev && prev.para === p && /(?:^|\s)(?:\p{L}{1,3}\.)+\s*$/u.test(prev.text) && !/[!;?]\s*$/.test(prev.text)) { prev.text += m[0]; prev.end = m.index + m[0].length; continue; }
      out.push({ para: p, pos, start: m.index, end: m.index + m[0].length, text: m[0], lang });
    }
    out.filter((u) => u.para === p).forEach((u) => { u.para = p; });
    return false;
  });
  // αρίθμηση παραγράφων
  let pi = -1; let lastPos = null; for (const u of out) { if (u.pos !== lastPos) { pi++; lastPos = u.pos; } u.para = pi; }
  return out;
}
const voices = () => speechSynthesis.getVoices();
const rank = (v) => (/natural/i.test(v.name) ? 0 : /online|neural/i.test(v.name) ? 1 : /microsoft/i.test(v.name) ? 2 : 3);
function voiceFor(lang) {
  const vs = voices(); const pick = lang.startsWith('el') ? RA.voice : RA.voiceEn;
  const chosen = vs.find((x) => x.name === pick && x.lang?.toLowerCase().startsWith(lang.slice(0, 2)));
  if (chosen) return chosen;
  if (!lang.startsWith('el') && !lang.startsWith('en')) { const any = vs.find((x) => x.name === RA.voice); if (any?.lang?.toLowerCase().startsWith(lang.slice(0, 2))) return any; }
  return vs.filter((x) => x.lang?.toLowerCase().startsWith(lang.slice(0, 2))).sort((a, b) => rank(a) - rank(b))[0] || null;
}
function raBar() {
  let b = $('#raBar'); if (b) return b;
  document.body.insertAdjacentHTML('beforeend', `<div id="raBar" class="ra-bar ra-bar2" role="toolbar" aria-label="Ανάγνωση φωναχτά">
    <button data-ra="prevp" title="Προηγούμενη παράγραφος (Ctrl+Alt+↑)">⏮</button><button data-ra="prev" title="Προηγούμενη πρόταση (Ctrl+Alt+←)">◀</button><button data-ra="play" title="Αναπαραγωγή/Παύση (Ctrl+Alt+Space)">⏸</button><button data-ra="next" title="Επόμενη πρόταση (Ctrl+Alt+→)">▶</button><button data-ra="nextp" title="Επόμενη παράγραφος (Ctrl+Alt+↓)">⏭</button><button data-ra="stop" title="Διακοπή">⏹</button>
    <button data-ra="cfg" title="Ρυθμίσεις ανάγνωσης">⚙</button><button data-ra="close" title="Κλείσιμο">×</button>
    <div id="raCfg" class="ra-cfg" hidden>
      <label>Ταχύτητα <input type="range" id="raRate" min="0.5" max="2.5" step="0.1" value="${RA.rate}"><output id="raRateV">${RA.rate}×</output></label>
      <label>Τόνος <input type="range" id="raPitch" min="0.5" max="1.5" step="0.1" value="${RA.pitch}"></label>
      <label>Ένταση <input type="range" id="raVol" min="0.1" max="1" step="0.1" value="${RA.volume}"></label>
      <label>Φωνή για ελληνικά <select id="raVoice"></select></label>
      <label>Φωνή για αγγλικά <select id="raVoiceEn"></select></label>
      <label class="tg small"><input type="checkbox" id="raSent" ${store.get('raSent', true) ? 'checked' : ''}> Επισήμανση πρότασης</label>
      <button class="pill sm" id="raLex">Λεξικό προφοράς…</button>
      <p class="muted small" id="raHint"></p>
    </div></div>`);
  b = $('#raBar');
  const fillVoices = () => {
    const vs = voices(); const opt = (pref, cur) => '<option value="">Αυτόματη (καλύτερη διαθέσιμη)</option>' + vs.filter((v) => v.lang?.toLowerCase().startsWith(pref)).sort((a, c) => rank(a) - rank(c)).map((v) => `<option value="${escHtml(v.name)}" ${v.name === cur ? 'selected' : ''}>${escHtml(v.name.replace(/^Microsoft\s+/, ''))}</option>`).join('');
    $('#raVoice').innerHTML = opt('el', RA.voice); $('#raVoiceEn').innerHTML = opt('en', RA.voiceEn);
    $('#raHint').textContent = vs.some((v) => v.lang?.toLowerCase().startsWith('el')) ? '' : 'Δεν βρέθηκε ελληνική φωνή. Πρόσθεσέ την από Ρυθμίσεις Windows → Ώρα και γλώσσα → Ομιλία → Προσθήκη φωνών.';
  };
  fillVoices(); speechSynthesis.onvoiceschanged = fillVoices;
  const live = () => { if (RA.on && !RA.paused) speak(RA.idx); };
  $('#raRate').addEventListener('input', (e) => { RA.rate = +e.target.value; store.set('raRate', RA.rate); $('#raRateV').textContent = RA.rate + '×'; });
  $('#raRate').addEventListener('change', live);
  $('#raPitch').addEventListener('change', (e) => { RA.pitch = +e.target.value; store.set('raPitch', RA.pitch); live(); });
  $('#raVol').addEventListener('change', (e) => { RA.volume = +e.target.value; store.set('raVol', RA.volume); live(); });
  $('#raVoice').addEventListener('change', (e) => { RA.voice = e.target.value; store.set('raVoice', RA.voice); live(); });
  $('#raVoiceEn').addEventListener('change', (e) => { RA.voiceEn = e.target.value; store.set('raVoiceEn', RA.voiceEn); live(); });
  $('#raSent').addEventListener('change', (e) => { store.set('raSent', e.target.checked); if (!e.target.checked) $('#raSentHl')?.remove(); });
  $('#raLex').addEventListener('click', lexiconDialog);
  b.addEventListener('click', (e) => { const k = e.target.closest('[data-ra]')?.dataset.ra; if (k) raAction(k); });
  return b;
}
function raAction(k) {
  const paraStart = (p) => RA.units.findIndex((u) => u.para === p);
  if (k === 'prev') speak(Math.max(0, RA.idx - 1));
  if (k === 'next') speak(Math.min(RA.units.length - 1, RA.idx + 1));
  if (k === 'prevp') { const cur = RA.units[RA.idx]; const st = paraStart(cur?.para ?? 0); speak(RA.idx > st ? st : Math.max(0, paraStart(Math.max(0, (cur?.para ?? 0) - 1)))); }
  if (k === 'nextp') { const cur = RA.units[RA.idx]; const n = paraStart((cur?.para ?? 0) + 1); if (n >= 0) speak(n); }
  if (k === 'play') { if (!RA.on) return startRead(); if (RA.paused) { speechSynthesis.resume(); RA.paused = false; if (!speechSynthesis.speaking) speak(RA.idx); } else { speechSynthesis.pause(); RA.paused = true; } const pb = $('#raBar [data-ra="play"]'); if (pb) pb.textContent = RA.paused ? '▶️' : '⏸'; }
  if (k === 'stop') stopRead(false);
  if (k === 'close') stopRead(true);
  if (k === 'cfg') { const c = $('#raCfg'); c.hidden = !c.hidden; }
}
async function lexiconDialog() {
  const rows = () => store.get('raLexicon', []).map((x, i) => `<tr><td>${escHtml(x.word)}</td><td>${escHtml(x.say)}</td><td><button class="pill sm" data-lx="${i}">✕</button></td></tr>`).join('') || '<tr><td colspan="3" class="muted small">Δεν υπάρχουν καταχωρήσεις.</td></tr>';
  const p = dialog('Λεξικό προφοράς', `<p class="small">Πώς θα προφέρεται μια λέξη ή συντομογραφία κατά την ανάγνωση φωναχτά (π.χ. «ΑΑΔΕ» → «Α-Α-Δ-Ε», «ΦΠΑ» → «φι-πι-άλφα»).</p>
    <table class="dlg-table" id="lxT"><thead><tr><th>Λέξη</th><th>Προφορά</th><th></th></tr></thead><tbody>${rows()}</tbody></table>
    <div class="row" style="gap:6px;margin-top:8px"><input id="lxW" placeholder="Λέξη"><input id="lxS" placeholder="Προφορά"><button class="pill" id="lxTry" title="Δοκιμή">🔊</button><button class="pill" id="lxAdd">Προσθήκη</button></div>`, [{ label: 'Κλείσιμο', value: 'ok', primary: true }]);
  setTimeout(() => {
    const refresh = () => { $('#lxT tbody').innerHTML = rows(); };
    $('#lxT')?.addEventListener('click', (e) => { const i = e.target.dataset?.lx; if (i == null) return; const l = store.get('raLexicon', []); l.splice(+i, 1); store.set('raLexicon', l); refresh(); });
    $('#lxAdd')?.addEventListener('click', () => { const word = $('#lxW').value.trim(); const say = $('#lxS').value.trim(); if (!word || !say) return; store.set('raLexicon', [...store.get('raLexicon', []), { word, say }]); $('#lxW').value = ''; $('#lxS').value = ''; refresh(); });
    $('#lxTry')?.addEventListener('click', () => { const t = $('#lxS').value.trim() || $('#lxW').value.trim(); if (!t) return; const u = new SpeechSynthesisUtterance(t); const lang = /[Ͱ-Ͽ]/.test(t) ? 'el' : 'en'; u.lang = lang === 'el' ? 'el-GR' : 'en-US'; const v = voiceFor(lang); if (v) u.voice = v; speechSynthesis.cancel(); speechSynthesis.speak(u); });
  }, 30);
  await p;
}
function placeBox(id, cls, from, to) {
  const el = $('#' + id) || Object.assign(document.createElement('div'), { id, className: cls }); if (!el.parentElement) document.body.appendChild(el);
  try {
    const a = editor.view.coordsAtPos(from); const z = editor.view.coordsAtPos(to);
    if (Math.abs(a.top - z.top) < 4) Object.assign(el.style, { left: a.left + 'px', top: a.top + 'px', width: Math.max(6, z.left - a.left) + 'px', height: a.bottom - a.top + 'px', display: 'block' });
    else { const dom = editor.view.dom.getBoundingClientRect(); Object.assign(el.style, { left: Math.min(a.left, dom.left + 4) + 'px', top: a.top + 'px', width: Math.max(10, Math.max(z.left, dom.right - 4) - Math.min(a.left, dom.left + 4)) + 'px', height: z.bottom - a.top + 'px', display: 'block' }); }
    return a;
  } catch { el.style.display = 'none'; return null; }
}
function highlightWord(u, start, len) {
  const from = u.pos + 1 + u.start + start; const a = placeBox('raHl', 'ra-hl', from, from + len);
  if (a && (a.top < 90 || a.bottom > innerHeight - 50)) { const c = document.querySelector('#canvas'); c?.scrollBy({ top: a.top - innerHeight / 3, behavior: 'smooth' }); }
}
function speak(i) {
  speechSynthesis.cancel(); const gen = ++RA.gen; RA.idx = i; RA.paused = false; const u0 = RA.units[i]; if (!u0) return stopRead(false);
  const { out, map } = spoken(u0.text);
  const u = new SpeechSynthesisUtterance(out); u.rate = RA.rate; u.pitch = RA.pitch; u.volume = RA.volume;
  u.lang = u0.lang === 'el' ? 'el-GR' : u0.lang === 'en' ? 'en-US' : u0.lang; const v = voiceFor(u0.lang); if (v) u.voice = v;
  if (store.get('raSent', true)) placeBox('raSentHl', 'ra-sent', u0.pos + 1 + u0.start, u0.pos + 1 + u0.start + u0.text.trimEnd().length);
  u.onboundary = (e) => { if (gen !== RA.gen) return; if (e.name && e.name !== 'word') return; const s0 = map[e.charIndex] ?? 0; const wl = e.charLength || (out.slice(e.charIndex).match(/^\S+/) || [''])[0].length; const s1 = (map[Math.min(out.length - 1, e.charIndex + wl - 1)] ?? s0) + 1; highlightWord(u0, s0, Math.max(1, s1 - s0)); };
  u.onend = () => { if (RA.on && gen === RA.gen && !RA.paused) { if (i + 1 < RA.units.length) speak(i + 1); else stopRead(false); } };
  speechSynthesis.speak(u); const pb = $('#raBar [data-ra="play"]'); if (pb) pb.textContent = '⏸';
}
function unitAt(p) { let best = 0; RA.units.forEach((u, k) => { if (p >= u.pos + 1 + u.start) best = k; }); return best; }
function startRead() {
  if (!('speechSynthesis' in window)) return toast('Η ανάγνωση φωναχτά δεν υποστηρίζεται εδώ.');
  const { from, to, empty } = editor.state.selection;
  RA.units = raUnits(); if (!empty) RA.units = RA.units.filter((u) => u.pos + 1 + u.end > from && u.pos + 1 + u.start < to);
  if (!RA.units.length) return toast('Δεν υπάρχει κείμενο για ανάγνωση.');
  RA.on = true; raBar().hidden = false; speak(empty ? unitAt(from) : 0);
}
function stopRead(close = true) { RA.on = false; RA.gen++; speechSynthesis.cancel(); for (const id of ['raHl', 'raSentHl']) { const e = $('#' + id); if (e) e.style.display = 'none'; } const pb = $('#raBar [data-ra="play"]'); if (pb) pb.textContent = '▶️'; if (close && $('#raBar')) $('#raBar').hidden = true; }
function raKeys(e) {
  if (!(e.ctrlKey && e.altKey) || e.shiftKey) return;
  const k = { ' ': 'play', ArrowLeft: 'prev', ArrowRight: 'next', ArrowUp: 'prevp', ArrowDown: 'nextp' }[e.key]; if (!k) return;
  if (!RA.on && k !== 'play') return; e.preventDefault(); if (k === 'play' && !RA.on) startRead(); else raAction(k);
}
function raClick() { if (!RA.on) return; setTimeout(() => { const { from, empty } = editor.state.selection; if (empty) { RA.units = raUnits(); speak(unitAt(from)); } }, 0); }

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
      if (k === 'insert' && p.dataset.mode === 'doc') return commands.translateDocument?.($('#trTo').selectedOptions[0]?.textContent);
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
  // ενημερώνεται μία φορά ανά καρέ· η γραμμή/στήλη (που απαιτεί μέτρηση) μόνο αν εμφανίζεται
  let raf = 0;
  const upd = () => { if (!raf) raf = requestAnimationFrame(() => { raf = 0; updNow(); }); };
  const updNow = () => {
    const vis = store.get('statusItems', { stSection: false, stPos: false, stCaps: true });
    if (vis.stSection) { let sec = 1; const p = editor.state.selection.from; editor.state.doc.forEach((n, pos) => { if (pos < p && n.type.name === 'pageBreak' && n.attrs.section) sec++; }); $('#stSection').textContent = `Ενότητα: ${sec}`; }
    $('#stSection').hidden = !vis.stSection;
    if (vis.stPos) try { const p = editor.state.selection.from; const $p = editor.state.selection.$from; const col = $p.parentOffset + 1; const c = editor.view.coordsAtPos(p); const lh = c.bottom - c.top || 18; const pTop = editor.view.coordsAtPos($p.start()).top; const line = Math.round((c.top - pTop) / lh) + 1; $('#stPos').textContent = `Γρ. ${line} Στ. ${col}`; } catch { /* */ }
    $('#stPos').hidden = !vis.stPos;
    for (const id of ['stWords', 'stPages', 'stLang', 'stZoom']) { const el = $('#' + id) || (id === 'stZoom' ? $('.statusbar [data-cmd="zoomOut"]')?.parentElement : null); const want = el && vis[id] === false ? 'none' : ''; if (el && el.style.display !== want) el.style.display = want; }
  };
  editor.on('selectionUpdate', upd); editor.on('update', upd);
  document.addEventListener('keydown', (e) => { if (e.getModifierState) { const on = e.getModifierState('CapsLock'); const vis = store.get('statusItems', { stCaps: true }); $('#stCaps').hidden = !(on && vis.stCaps !== false); } });
  bar.addEventListener('contextmenu', (e) => {
    e.preventDefault(); let m = $('#stMenu'); m?.remove();
    const vis = store.get('statusItems', { stSection: false, stPos: false, stCaps: true });
    document.body.insertAdjacentHTML('beforeend', `<div id="stMenu" class="cc-menu st-menu"><div class="menu-h">Προσαρμογή γραμμής κατάστασης</div>${Object.entries(ST_ITEMS).map(([k, l]) => `<button data-st="${k}"><span class="chk">${vis[k] !== false && (vis[k] || !['stSection', 'stPos'].includes(k)) ? '✓' : ''}</span> ${l}</button>`).join('')}</div>`);
    m = $('#stMenu'); Object.assign(m.style, { left: e.clientX + 'px', top: Math.max(10, e.clientY - 330) + 'px', display: 'flex' });
    m.addEventListener('mousedown', (ev) => { const b = ev.target.closest('[data-st]'); if (!b) return; ev.preventDefault(); const v = store.get('statusItems', { stSection: false, stPos: false, stCaps: true }); const k = b.dataset.st; const cur = v[k] !== false && (v[k] || !['stSection', 'stPos'].includes(k)); v[k] = !cur; store.set('statusItems', v); b.querySelector('.chk').textContent = v[k] ? '✓' : ''; if (k === 'stA11y') store.set('a11yLive', v[k]); updNow(); });
    setTimeout(() => document.addEventListener('mousedown', function cl(ev) { if (!m.contains(ev.target)) { m.remove(); document.removeEventListener('mousedown', cl); } }), 0);
  });
  updNow();
}

/* =================== Νέο παράθυρο (δεύτερη προβολή) =================== */
function newWindowView() {
  commands.newWindowSame = () => { closeMenus(); if (commands.splitWindow) return commands.splitWindow(); toast('Χρησιμοποίησε «Διαίρεση» για δεύτερη προβολή του ίδιου εγγράφου.'); };
}

export function init() {
  commands.crossRef = crossRef; commands.wordCount = wordCount;
  commands.readAloud = () => (RA.on ? stopRead() : startRead());
  commands.readAloudLexicon = lexiconDialog;
  document.addEventListener('keydown', raKeys, true); editor.view.dom.addEventListener('mouseup', raClick);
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
