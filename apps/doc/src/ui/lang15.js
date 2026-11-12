// Γλωσσικός έλεγχος και αυτόματη διόρθωση: επιλογές/εξαιρέσεις αυτόματης διόρθωσης, κουμπί επιλογών μετά από διόρθωση,
// «Αυτόματη μορφοποίηση τώρα» με έλεγχο αλλαγών, στατιστικά αναγνωσιμότητας και χρόνος ανάγνωσης/ομιλίας, απόκρυψη ορθογραφικών
// λαθών σε αυτό το έγγραφο / επανέλεγχος, ορισμός λέξης (Βικιλεξικό), γλώσσα επιμέλειας ανά επιλογή/παράγραφο, «Να μη γίνεται
// έλεγχος», αυτόματος εντοπισμός γλώσσας, προσαρμοσμένο λεξικό, επισήμανση διπλών λέξεων, παράθυρο «Επιμελητής».
import { Plugin, PluginKey } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';
import { $, $$, commands, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, setDirty, toast } from '../app/ui.js';
import { icons } from '../core/icons.js';
import { MATH_AC, acCfg } from '../editor/autocorrect.js';
import { check as grammarCheck } from '../editor/grammar.js';
import { syllableBreaks } from '../editor/viewext.js';

const RULES = [['caps', 'Κεφαλαίο το πρώτο γράμμα των προτάσεων'], ['twoCaps', 'Διόρθωση ΔΥο ΑΡχικών ΚΕφαλαίων'], ['days', 'Κεφαλαίο το πρώτο γράμμα των ημερών (Monday)'], ['capsLock', 'Διόρθωση τυχαίας χρήσης του cAPS LOCK'], ['quotes', 'Ευθέα εισαγωγικά σε «έξυπνα»'], ['symbols', 'Σύμβολα: (c) → ©, -- → –, ... → …'], ['ordinals', 'Τακτικά αριθμητικά σε εκθέτη (1ος, 1st)'], ['fractions', 'Κλάσματα (1/2) με χαρακτήρα κλάσματος (½)'], ['math', 'Μαθηματική αυτόματη διόρθωση (\\alpha → α) έξω από εξισώσεις'], ['lines', 'Γραμμές περιγράμματος από ---, ===, ___'], ['tables', 'Πίνακες από +---+---+'], ['headings', 'Αυτόματες επικεφαλίδες'], ['indentKeys', 'Εσοχές με Tab και Backspace'], ['listLikePrev', 'Μορφή αρχής στοιχείου λίστας όπως το προηγούμενο'], ['defineStyles', 'Ορισμός στυλ με βάση τη μορφοποίησή σας']];
function loadAc() {
  for (const [k] of RULES) { const v = store.get('ac.' + k, null); if (v != null) acCfg[k] = v; }
  const ec = store.get('ac.exceptCaps', null); if (ec) acCfg.exceptCaps = ec;
  const et = store.get('ac.exceptTwo', null); if (et) acCfg.exceptTwo = et;
}

/* ---------- κουμπί επιλογών αυτόματης διόρθωσης ---------- */
let lastFix = null;
const RULE_NAME = Object.fromEntries(RULES);
function showFixButton(info) {
  lastFix = info; let b = $('#acBtn');
  if (!b) { b = document.createElement('div'); b.id = 'acBtn'; b.className = 'ac-btn'; document.body.appendChild(b); b.addEventListener('mousedown', (e) => { e.preventDefault(); openFixMenu(); }); }
  if (info.from == null) { b.hidden = true; return; }
  setTimeout(() => { try { const c = editor.view.coordsAtPos(Math.min(info.from, editor.state.doc.content.size)); Object.assign(b.style, { left: c.left + 'px', top: c.bottom + 1 + 'px' }); b.hidden = false; b.innerHTML = '<i data-lucide="zap"></i>'; icons(); clearTimeout(b._t); b._t = setTimeout(() => { b.hidden = true; }, 5000); } catch { /* */ } }, 0);
}
function openFixMenu() {
  const f = lastFix; if (!f) return; let m = $('#acMenu');
  if (!m) { m = document.createElement('div'); m.id = 'acMenu'; m.className = 'cc-menu'; document.body.appendChild(m); }
  const b = $('#acBtn').getBoundingClientRect();
  m.innerHTML = `<button data-acm="undo">Επαναφορά σε «${escHtml(f.orig || '')}»</button>${f.rule === 'caps' || f.rule === 'twoCaps' ? '<button data-acm="except">Να μη γίνεται ξανά για αυτή τη λέξη</button>' : ''}<button data-acm="off">Διακοπή: ${escHtml(RULE_NAME[f.rule] || 'αυτόματη διόρθωση')}</button><button data-acm="opts">Επιλογές αυτόματης διόρθωσης…</button>`;
  Object.assign(m.style, { left: b.left + 'px', top: b.bottom + 2 + 'px', display: 'flex' });
  m.onmousedown = (e) => {
    const x = e.target.closest('[data-acm]'); if (!x) return; e.preventDefault(); m.style.display = 'none'; $('#acBtn').hidden = true;
    if (x.dataset.acm === 'undo') { if (f.unmark) editor.chain().focus().command(({ tr }) => { tr.removeMark(f.unmark.from, f.unmark.to, editor.schema.marks.superscript); return true; }).run(); else if (f.from != null) editor.chain().focus().insertContentAt({ from: f.from, to: f.to }, f.orig).run(); }
    if (x.dataset.acm === 'except') { const w = (editor.state.doc.textBetween(Math.max(0, f.from - 30), f.from).match(/(\S+)\s*$/) || [])[1] || f.orig; if (f.rule === 'twoCaps') { acCfg.exceptTwo.push(f.orig); store.set('ac.exceptTwo', acCfg.exceptTwo); } else { acCfg.exceptCaps.push(w); store.set('ac.exceptCaps', acCfg.exceptCaps); } if (f.from != null) editor.chain().focus().insertContentAt({ from: f.from, to: f.to }, f.orig).run(); }
    if (x.dataset.acm === 'off') { acCfg[f.rule] = false; store.set('ac.' + f.rule, false); if (f.rule === 'caps') store.set('acCaps', false); if (f.rule === 'quotes') store.set('acQuotes', false); if (f.rule === 'symbols') store.set('acSymbols', false); toast('Η αυτόματη διόρθωση απενεργοποιήθηκε για αυτόν τον κανόνα.'); }
    if (x.dataset.acm === 'opts') acOptions();
  };
  const close = (ev) => { if (!m.contains(ev.target)) { m.style.display = 'none'; document.removeEventListener('mousedown', close, true); } }; setTimeout(() => document.addEventListener('mousedown', close, true), 0);
}

async function acOptions() {
  closeMenus();
  const r = await dialog('Αυτόματη διόρθωση', `<div class="checks1">${RULES.map(([k, l]) => `<label class="tg"><input type="checkbox" data-acr="${k}" ${acCfg[k] ? 'checked' : ''}> ${escHtml(l)}</label>`).join('')}</div>
    <div class="grid2"><div><label>Εξαιρέσεις κεφαλαίου μετά από τελεία</label><textarea id="acEx1" rows="5">${escHtml(acCfg.exceptCaps.join('\n'))}</textarea></div><div><label>Εξαιρέσεις ΔΥο ΑΡχικών</label><textarea id="acEx2" rows="5">${escHtml(acCfg.exceptTwo.join('\n'))}</textarea></div></div>
    <label>Αντικαταστάσεις κατά την πληκτρολόγηση (μία ανά γραμμή: <code>από = σε</code>)</label><textarea id="acList2" rows="5">${escHtml(store.get('acList', 'κλπ = κ.λπ.\nπχ = π.χ.\nαπο = από'))}</textarea>
    <details><summary>Μαθηματικές αντικαταστάσεις (${Object.keys(MATH_AC).length})</summary><div class="math-ac">${Object.entries(MATH_AC).map(([k, v]) => `<span><code>${escHtml(k)}</code> ${v}</span>`).join('')}</div></details>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r !== 'ok') return;
  $$('[data-acr]').forEach((c) => { acCfg[c.dataset.acr] = c.checked; store.set('ac.' + c.dataset.acr, c.checked); });
  store.set('acCaps', acCfg.caps); store.set('acQuotes', acCfg.quotes); store.set('acSymbols', acCfg.symbols);
  acCfg.exceptCaps = $('#acEx1').value.split('\n').map((x) => x.trim()).filter(Boolean); store.set('ac.exceptCaps', acCfg.exceptCaps);
  acCfg.exceptTwo = $('#acEx2').value.split('\n').map((x) => x.trim()).filter(Boolean); store.set('ac.exceptTwo', acCfg.exceptTwo);
  store.set('acList', $('#acList2').value); acCfg.list = Object.fromEntries($('#acList2').value.split('\n').map((l) => l.split('=').map((x) => x.trim())).filter((x) => x.length === 2 && x[0]));
  if ($('#acList')) $('#acList').value = $('#acList2').value;
}

/* ---------- Αυτόματη μορφοποίηση τώρα ---------- */
function collectAutoFormat() {
  const out = []; const gr = (state.lang || 'el') === 'el';
  editor.state.doc.descendants((n, pos) => {
    if (!n.isTextblock || n.type.spec.code) return true;
    const t = n.textContent; const base = pos + 1;
    const textPos = (i) => { let off = 0; let res = null; n.forEach((c, o) => { if (res != null) return; const len = c.isText ? c.text.length : 1; if (i < off + len) res = base + o + (c.isText ? i - off : 0); off += len; }); return res ?? base + n.content.size; };
    const add = (re, fn, kind) => { for (const m of t.matchAll(re)) { const rep = fn(m); if (rep == null || rep === m[0]) continue; const from = textPos(m.index); const to = textPos(m.index + m[0].length); out.push({ from, to, orig: m[0], rep, kind }); } };
    add(/"([^"\n]+)"/g, (m) => (gr ? `«${m[1]}»` : `“${m[1]}”`), 'Εισαγωγικά');
    add(/(\S) - (\S)/g, (m) => `${m[1]} – ${m[2]}`, 'Παύλες');
    add(/--/g, () => '–', 'Παύλες');
    add(/\.\.\./g, () => '…', 'Αποσιωπητικά');
    add(/\((c|r|tm)\)/gi, (m) => ({ c: '©', r: '®', tm: '™' })[m[1].toLowerCase()], 'Σύμβολα');
    add(/(^|\s)(1\/2|1\/4|3\/4)(?=\s|$)/g, (m) => m[1] + ({ '1/2': '½', '1/4': '¼', '3/4': '¾' })[m[2]], 'Κλάσματα');
    add(/ {2,}/g, () => ' ', 'Διπλά κενά');
    add(/(^|[.!;?]\s+)(\p{Ll})/gu, (m) => m[1] + m[2].toLocaleUpperCase(), 'Κεφαλαίο στην αρχή πρότασης');
    if (n.type.name === 'paragraph' && pos !== undefined) {
      const lm = t.match(/^([*•-]|\d+[.)])\s+/); if (lm && editor.state.doc.resolve(pos).depth === 0) out.push({ from: pos, to: pos + n.nodeSize, orig: t.slice(0, 30), rep: null, kind: /\d/.test(lm[1]) ? 'Αριθμημένη λίστα' : 'Λίστα κουκκίδων', list: /\d/.test(lm[1]) ? 'ordered' : 'bullet', strip: lm[0].length });
    }
    return false;
  });
  return out;
}
async function autoFormatNow() {
  closeMenus(); const items = collectAutoFormat();
  if (!items.length) return toast('Δεν βρέθηκαν αλλαγές αυτόματης μορφοποίησης.');
  const r = await dialog('Αυτόματη μορφοποίηση', `<p class="muted small">Βρέθηκαν ${items.length} αλλαγές. Αποεπίλεξε όσες δεν θέλεις.</p><div class="af-list">${items.map((it, i) => `<label class="tg af-row"><input type="checkbox" data-af="${i}" checked> <span class="muted small">${escHtml(it.kind)}</span> <del>${escHtml(it.orig)}</del>${it.rep != null ? ` → <ins>${escHtml(it.rep)}</ins>` : ''}</label>`).join('')}</div>`, [{ label: 'Απόρριψη όλων', value: 'cancel' }, { label: 'Αποδοχή επιλεγμένων', value: 'ok', primary: true }]);
  if (r !== 'ok') return;
  const chosen = $$('[data-af]').filter((c) => c.checked).map((c) => items[+c.dataset.af]);
  const tr = editor.state.tr; const S = editor.schema;
  const lists = chosen.filter((x) => x.list); const texts = chosen.filter((x) => !x.list).sort((a, b) => b.from - a.from);
  for (const it of texts) tr.insertText(it.rep, tr.mapping.map(it.from), tr.mapping.map(it.to));
  for (const it of lists.sort((a, b) => b.from - a.from)) {
    const from = tr.mapping.map(it.from); const node = tr.doc.nodeAt(from); if (!node) continue;
    tr.delete(from + 1, from + 1 + it.strip);
    const para = tr.doc.nodeAt(from); const L = it.list === 'ordered' ? S.nodes.orderedList : S.nodes.bulletList; if (!L || !S.nodes.listItem) continue;
    tr.replaceWith(from, from + para.nodeSize, L.create(null, S.nodes.listItem.create(null, para)));
  }
  // ένωση διαδοχικών λιστών ίδιου τύπου
  for (let i = tr.doc.childCount - 1; i > 0; i--) { const a = tr.doc.child(i - 1); const b2 = tr.doc.child(i); if (a.type === b2.type && /List$/.test(a.type.name)) { let pos = 0; for (let k = 0; k < i; k++) pos += tr.doc.child(k).nodeSize; tr.join(pos); } }
  editor.view.dispatch(tr); setDirty(true); toast(`Εφαρμόστηκαν ${chosen.length} αλλαγές.`);
}

/* ---------- αναγνωσιμότητα ---------- */
function sentences(text) { return text.split(/(?<=[.!;?…])\s+|\n+/).map((s) => s.trim()).filter((s) => /\p{L}/u.test(s)); }
function syllables(w) { if (/[α-ωάέήίόύώϊϋΐΰ]/i.test(w)) return syllableBreaks(w).length + 1; const s = w.toLowerCase().replace(/[^a-z]/g, ''); if (!s) return 0; const m = s.replace(/e$/, '').match(/[aeiouy]+/g); return Math.max(1, m ? m.length : 1); }
export function readability() {
  const text = editor.getText(); const words = text.match(/[\p{L}\p{N}'’-]+/gu) || []; const sents = sentences(text);
  let paras = 0; editor.state.doc.descendants((n) => { if (n.isTextblock && n.textContent.trim()) paras++; return true; });
  const syl = words.reduce((a, w) => a + syllables(w), 0); const W = words.length || 1; const S = sents.length || 1;
  const fre = 206.835 - 1.015 * (W / S) - 84.6 * (syl / W); const fk = 0.39 * (W / S) + 11.8 * (syl / W) - 15.59;
  const passive = sents.filter((s) => /\b(θηκ|θηκα|θηκε|θήκαν|ται|νται|μαι|σαι|στηκ|ήθηκ)\p{L}*/u.test(s) && /\b(από τον|από την|από το|από τους|από τις)\b/u.test(s) || /\b(is|are|was|were|be|been|being)\s+\w+(ed|en)\b/i.test(s)).length;
  return { words: words.length, chars: text.replace(/\s/g, '').length, sents: sents.length, paras, wps: W / S, spp: sents.length / (paras || 1), cpw: words.join('').length / W, fre: Math.max(0, Math.min(100, fre)), fk: Math.max(0, fk), passive: (passive / S) * 100, read: words.length / 230, speak: words.length / 130 };
}
const mins = (m) => (m < 1 ? '< 1 λεπτό' : `${Math.round(m)} λεπτ${Math.round(m) === 1 ? 'ό' : 'ά'}`);
function readabilityDialog() {
  closeMenus(); const r = readability(); const f = (x, d = 1) => x.toLocaleString('el-GR', { maximumFractionDigits: d });
  const level = r.fre >= 70 ? 'Εύκολο' : r.fre >= 50 ? 'Μέτριο' : r.fre >= 30 ? 'Δύσκολο' : 'Πολύ δύσκολο';
  dialog('Στατιστικά αναγνωσιμότητας', `<div class="stats"><b class="st-h">Μετρήσεις</b><span></span>
    <span>Λέξεις</span><b>${f(r.words, 0)}</b><span>Χαρακτήρες</span><b>${f(r.chars, 0)}</b><span>Παράγραφοι</span><b>${f(r.paras, 0)}</b><span>Προτάσεις</span><b>${f(r.sents, 0)}</b>
    <b class="st-h">Μέσοι όροι</b><span></span><span>Προτάσεις ανά παράγραφο</span><b>${f(r.spp)}</b><span>Λέξεις ανά πρόταση</span><b>${f(r.wps)}</b><span>Χαρακτήρες ανά λέξη</span><b>${f(r.cpw)}</b>
    <b class="st-h">Αναγνωσιμότητα</b><span></span><span>Παθητική φωνή</span><b>${f(r.passive, 0)}%</b><span>Ευκολία ανάγνωσης Flesch</span><b>${f(r.fre)} (${level})</b><span>Επίπεδο τάξης Flesch-Kincaid</span><b>${f(r.fk)}</b>
    <b class="st-h">Χρόνος</b><span></span><span>Χρόνος ανάγνωσης</span><b>${mins(r.read)}</b><span>Χρόνος ομιλίας</span><b>${mins(r.speak)}</b></div>
    <p class="muted small">Ο τύπος Flesch είναι σχεδιασμένος για τα αγγλικά· στα ελληνικά δίνει ενδεικτική εικόνα (οι συλλαβές μετρώνται με ελληνικούς κανόνες).</p>`, [{ label: 'OK', value: 'ok', primary: true }]);
}

/* ---------- ορθογραφία ---------- */
function setDocSpell(on) {
  state.page.noSpell = !on; editor.view.dom.setAttribute('spellcheck', String(on && store.get('spell', true))); setDirty(true);
  toast(on ? 'Τα ορθογραφικά λάθη εμφανίζονται ξανά.' : 'Τα ορθογραφικά λάθη κρύβονται σε αυτό το έγγραφο.');
}
function recheck() { const d = editor.view.dom; const v = d.getAttribute('spellcheck'); d.setAttribute('spellcheck', 'false'); store.set('ignoredWords', []); setTimeout(() => { d.setAttribute('spellcheck', v === 'false' ? 'false' : 'true'); d.blur(); editor.commands.focus(); }, 60); toast('Ο έλεγχος ορθογραφίας θα επαναληφθεί (οι λέξεις που είχαν παραβλεφθεί ελέγχονται ξανά).'); }

/* ---------- ορισμός ---------- */
async function defineWord(word) {
  closeMenus();
  if (!word) { const { from, to, empty } = editor.state.selection; if (empty) { const r = (await import('../app/ui.js')).wordAtCursor(); word = r ? editor.state.doc.textBetween(r.from, r.to) : ''; } else word = editor.state.doc.textBetween(from, to, ' '); }
  word = String(word || '').trim().replace(/[^\p{L}\p{M}'’-]/gu, ''); if (!word) return toast('Επίλεξε μια λέξη.');
  const el = /[Ͱ-Ͽἀ-῿]/.test(word); const host = el ? 'el.wiktionary.org' : 'en.wiktionary.org';
  dialog(`Ορισμός: ${word}`, '<div id="defBody" class="def-body">Αναζήτηση στο Βικιλεξικό…</div>', [{ label: 'Κλείσιμο', value: 'ok', primary: true }]);
  try {
    const tryWord = async (w) => { const res = await fetch(`https://${host}/w/api.php?action=parse&page=${encodeURIComponent(w)}&prop=wikitext&format=json&redirects=1&origin=*`); const j = await res.json(); return j?.parse?.wikitext?.['*'] || null; };
    let wt = await tryWord(word); if (!wt) wt = await tryWord(word.toLocaleLowerCase(el ? 'el' : 'en'));
    if (!wt) { $('#defBody').textContent = 'Δεν βρέθηκε ορισμός.'; return; }
    const sec = el ? (wt.split(/==\s*\{\{-el-\}\}\s*==/)[1] || wt) : (wt.split(/==English==/)[1] || wt);
    const clean = (s) => s.replace(/\{\{([^{}|]+)((?:\|[^{}|]*)*)\}\}/g, (m, a, rest) => { const ps = rest.split('|').filter(Boolean); const last = ps[ps.length - 1] || ''; return /^[a-z]{2,3}$/.test(last) || !ps.length ? (ps.length ? `(${a})` : '') : last; }).replace(/\{\{[^{}]*\}\}/g, '').replace(/\[\[(?:[^\]|]*\|)?([^\]]+)\]\]/g, '$1').replace(/'''?/g, '').replace(/<[^>]+>/g, '').trim();
    const pos = []; let curPos = '';
    for (const line of sec.split('\n')) {
      if (/^={3,}/.test(line)) { curPos = clean(line.replace(/=+/g, '')).replace(/^\((.*)\)$/, '$1').replace(/^-|-$/g, ''); if (/^\{\{-?el-?\}\}$|^Greek$/.test(curPos)) curPos = ''; continue; }
      if (/^#[^:*]/.test(line)) { const d = clean(line.replace(/^#+\s*/, '')); if (d) pos.push({ p: curPos, d }); }
      if (pos.length >= 8 || /^==[^=]/.test(line) && pos.length) break;
    }
    $('#defBody').innerHTML = pos.length ? `<ol>${pos.map((x) => `<li>${x.p ? `<span class="muted small">${escHtml(x.p)}</span> ` : ''}${escHtml(x.d)}</li>`).join('')}</ol><p class="muted small">Πηγή: Βικιλεξικό (${host}), CC BY-SA.</p>` : 'Δεν βρέθηκε ορισμός.';
  } catch { if ($('#defBody')) $('#defBody').textContent = 'Δεν ήταν δυνατή η σύνδεση με το Βικιλεξικό.'; }
}

/* ---------- γλώσσα επιμέλειας ---------- */
const LANGS = { el: 'Ελληνικά', en: 'Αγγλικά (ΗΠΑ)', 'en-GB': 'Αγγλικά (ΗΒ)', de: 'Γερμανικά', fr: 'Γαλλικά', es: 'Ισπανικά', it: 'Ιταλικά', pt: 'Πορτογαλικά', ru: 'Ρωσικά', bg: 'Βουλγαρικά', ro: 'Ρουμανικά', tr: 'Τουρκικά', ar: 'Αραβικά', he: 'Εβραϊκά' };
async function languageDialog() {
  closeMenus(); const { empty } = editor.state.selection;
  const r = await dialog('Γλώσσα', `<label>Σήμανση ${empty ? 'της τρέχουσας παραγράφου' : 'του επιλεγμένου κειμένου'} ως:</label><select id="lgSel" size="8" style="width:100%">${Object.entries(LANGS).map(([k, v]) => `<option value="${k}">${v}</option>`).join('')}</select>
    <label class="tg"><input type="checkbox" id="lgNo"> Να μη γίνεται έλεγχος ορθογραφίας ή γραμματικής</label><br><label class="tg"><input type="checkbox" id="lgAuto" ${store.get('autoDetectLang', true) ? 'checked' : ''}> Αυτόματος εντοπισμός γλώσσας</label><br>
    <label class="tg"><input type="checkbox" id="lgDef"> Ορισμός ως προεπιλογής για το έγγραφο</label>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => { d.querySelector('#lgSel').value = state.lang || 'el'; });
  if (r !== 'ok') return;
  const lang = $('#lgSel').value; const noProof = $('#lgNo').checked; store.set('autoDetectLang', $('#lgAuto').checked);
  if ($('#lgDef').checked) commands.lang?.(lang.slice(0, 2));
  if (empty) { const $f = editor.state.selection.$from; const pos = $f.before(1); const n = editor.state.doc.nodeAt(pos); if (n && 'lang' in n.attrs) editor.view.dispatch(editor.state.tr.setNodeMarkup(pos, undefined, { ...n.attrs, lang })); }
  else editor.chain().focus().setMark('textStyle', { lang, noProof }).run();
  if ($('#lgAuto').checked) detectLanguages(true);
  setDirty(true);
}
/** Αυτόματος εντοπισμός: παράγραφοι κυρίως με λατινικούς χαρακτήρες σε ελληνικό έγγραφο → αγγλικά (και αντίστροφα). */
function detectLanguages(silent = false) {
  const docLang = state.lang || 'el'; const tr = editor.state.tr; let k = 0;
  editor.state.doc.descendants((n, pos) => {
    if (!(n.type.name === 'paragraph' || n.type.name === 'heading') || !('lang' in n.attrs)) return true;
    const t = n.textContent; const gr = (t.match(/[Ͱ-Ͽἀ-῿]/g) || []).length; const lat = (t.match(/[A-Za-z]/g) || []).length; const cyr = (t.match(/[Ѐ-ӿ]/g) || []).length;
    if (gr + lat + cyr < 12) return false;
    const det = cyr > gr + lat ? 'ru' : lat > gr * 2 ? 'en' : gr > lat * 2 ? 'el' : null;
    const want = det && det !== docLang ? det : null;
    if (want !== n.attrs.lang && (det || n.attrs.lang)) { tr.setNodeMarkup(pos, undefined, { ...n.attrs, lang: want }); k++; }
    return false;
  });
  if (k) { tr.setMeta('addToHistory', false); editor.view.dispatch(tr); }
  if (!silent) toast(k ? `Ορίστηκε γλώσσα σε ${k} παραγράφους.` : 'Δεν χρειάστηκαν αλλαγές γλώσσας.');
}

/* ---------- προσαρμοσμένο λεξικό ---------- */
async function dictDialog() {
  closeMenus(); const words = store.get('customDict', []);
  const r = await dialog('Προσαρμοσμένα λεξικά', `<p class="muted small">Λέξεις που πρόσθεσες με «Προσθήκη στο λεξικό». Στα Windows προστίθενται και στο λεξικό του συστήματος.</p><textarea id="dictWords" rows="12" style="width:100%">${escHtml(words.join('\n'))}</textarea>
    <div class="ms-row"><button type="button" class="pill sm" id="dictSort">Ταξινόμηση</button><button type="button" class="pill sm" id="dictExport">Εξαγωγή .dic</button><button type="button" class="pill sm" id="dictImport">Εισαγωγή .dic</button></div>
    <label>Λεξικό εξαιρέσεων (λέξεις που θα σημειώνονται πάντα ως λάθος)</label><textarea id="dictExcl" rows="3" style="width:100%">${escHtml(store.get('exclusionDict', []).join('\n'))}</textarea>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => {
    d.querySelector('#dictSort').onclick = () => { const ta = d.querySelector('#dictWords'); ta.value = [...new Set(ta.value.split('\n').map((x) => x.trim()).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'el')).join('\n'); };
    d.querySelector('#dictExport').onclick = async () => { const P = await import('../core/platform.js'); await P.saveFile(new TextEncoder().encode('﻿' + d.querySelector('#dictWords').value), { suggestedName: 'CUSTOM.DIC' }); };
    d.querySelector('#dictImport').onclick = async () => { const P = await import('../core/platform.js'); const f = await P.openFile(); if (!f) return; const t = new TextDecoder().decode(f.data).replace(/^﻿/, ''); const ta = d.querySelector('#dictWords'); ta.value = [...new Set([...ta.value.split('\n'), ...t.split(/\r?\n/)].map((x) => x.trim()).filter(Boolean))].join('\n'); };
  });
  if (r !== 'ok') return;
  const list = [...new Set($('#dictWords').value.split('\n').map((x) => x.trim()).filter(Boolean))]; store.set('customDict', list);
  store.set('exclusionDict', $('#dictExcl').value.split('\n').map((x) => x.trim()).filter(Boolean)); refreshDecos();
  try { const P = await import('../core/platform.js'); if (P.isDesktop) { const { invoke } = await import('@tauri-apps/api/core'); for (const w of list.filter((x) => !words.includes(x))) await invoke('spell_add', { word: w, lang: /[Ͱ-Ͽ]/.test(w) ? 'el-GR' : 'en-US' }).catch(() => {}); } } catch { /* */ }
}

/* ---------- διπλές λέξεις + λεξικό εξαιρέσεων (διακοσμήσεις) ---------- */
const dkey = new PluginKey('proofDecos');
const proofPlugin = new Plugin({
  key: dkey,
  state: { init: (_, st) => build(st.doc), apply: (tr, v) => (tr.getMeta(dkey) ? build(tr.doc) : tr.docChanged ? update(tr, v) : v) },
  props: { decorations: (st) => dkey.getState(st) },
});
function proofOpts() { return { dup: store.get('flagRepeated', true), excl: new Set(store.get('exclusionDict', []).map((w) => w.toLowerCase())) }; }
/** Διακοσμήσεις ενός κόμβου κειμένου στη θέση pos. */
function scanText(text, pos, o, decos) {
  if (o.dup) for (const m of text.matchAll(/(?<![\p{L}])([\p{L}]{2,})(\s+)\1(?![\p{L}])/giu)) { const s = pos + m.index + m[1].length + m[2].length; decos.push(Decoration.inline(s, s + m[1].length, { class: 'proof-dup', title: 'Επανάληψη λέξης' })); }
  if (o.excl.size) for (const m of text.matchAll(/[\p{L}'’-]+/gu)) if (o.excl.has(m[0].toLowerCase())) decos.push(Decoration.inline(pos + m.index, pos + m.index + m[0].length, { class: 'proof-excl', title: 'Λέξη από το λεξικό εξαιρέσεων' }));
}
function build(doc) {
  const o = proofOpts(); if (!o.dup && !o.excl.size) return DecorationSet.empty;
  const decos = [];
  doc.descendants((n, pos) => { if (!n.isText) return true; scanText(n.text, pos, o, decos); return false; });
  return DecorationSet.create(doc, decos);
}
/** Σε κάθε αλλαγή ξανασαρώνονται μόνο οι παράγραφοι που άλλαξαν (όχι όλο το έγγραφο). */
function update(tr, v) {
  const o = proofOpts(); if (!o.dup && !o.excl.size) return DecorationSet.empty;
  let set = v.map(tr.mapping, tr.doc); const doc = tr.doc; const maps = tr.mapping.maps; const blocks = new Map();
  maps.forEach((m, i) => m.forEach((_os, _oe, ns, ne) => {
    let a = ns; let b = ne; for (let j = i + 1; j < maps.length; j++) { a = maps[j].map(a, -1); b = maps[j].map(b, 1); }
    a = Math.max(0, a - 1); b = Math.min(doc.content.size, b + 1);
    doc.nodesBetween(a, b, (n, pos) => { if (n.isTextblock) { blocks.set(pos, n); return false; } return true; });
  }));
  if (blocks.size > 300) return build(doc);
  for (const [pos, n] of blocks) {
    set = set.remove(set.find(pos, pos + n.nodeSize));
    const decos = []; n.descendants((c, off) => { if (c.isText) scanText(c.text, pos + 1 + off, o, decos); return !c.isText; });
    if (decos.length) set = set.add(doc, decos);
  }
  return set;
}
const refreshDecos = () => editor.view.dispatch(editor.state.tr.setMeta(dkey, true).setMeta('addToHistory', false));

/* ---------- Επιμελητής (Editor) ---------- */
const WORDY = { el: [['προκειμένου να', 'για να'], ['λόγω του γεγονότος ότι', 'επειδή'], ['κατά τη διάρκεια', 'κατά'], ['σε περίπτωση που', 'αν'], ['με σκοπό να', 'για να'], ['στην παρούσα χρονική στιγμή', 'τώρα'], ['έχει τη δυνατότητα να', 'μπορεί να'], ['είναι σε θέση να', 'μπορεί να'], ['στο πλαίσιο του', 'στο'], ['όσον αφορά', 'για'], ['πραγματοποιήθηκε', 'έγινε'], ['προβαίνει σε', 'κάνει']], en: [['in order to', 'to'], ['due to the fact that', 'because'], ['at this point in time', 'now'], ['in the event that', 'if'], ['is able to', 'can'], ['a large number of', 'many'], ['with regard to', 'about'], ['for the purpose of', 'for']] };
const INCLUSIVE = [['chairman', 'chair / chairperson'], ['mankind', 'humankind'], ['manpower', 'workforce'], ['policeman', 'police officer'], ['fireman', 'firefighter']];
const CHECKS = { grammar: 'Γραμματική και σύνταξη', spelling: 'Επαναλήψεις λέξεων', clarity: 'Σαφήνεια (μεγάλες προτάσεις, παθητική φωνή, επαναλαμβανόμενες αρχές προτάσεων)', vocabulary: 'Λεξιλόγιο (λέξεις που επαναλαμβάνονται συχνά, κλισέ)', conciseness: 'Συντομία (περιττές φράσεις)', formality: 'Επισημότητα (ανεπίσημες εκφράσεις)', punctuation: 'Στίξη (διπλά κενά, κενό πριν από σημείο στίξης)', inclusive: 'Γλώσσα συμπερίληψης' };
function editorIssues() {
  const on = store.get('editorChecks', Object.fromEntries(Object.keys(CHECKS).map((k) => [k, true]))); const out = [];
  editor.state.doc.descendants((n, pos) => {
    if (!n.isTextblock) return true; const t = n.textContent; if (!t.trim()) return false;
    const at = (i) => { let off = 0; let res = null; n.forEach((c, o) => { if (res != null) return; const len = c.isText ? c.text.length : 1; if (i <= off + len) res = pos + 1 + o + (c.isText ? i - off : 0); off += len; }); return res ?? pos + 1 + n.content.size; };
    const add = (k, i, len, msg, rep) => out.push({ k, from: at(i), to: at(i + len), text: t.slice(i, i + len), msg, rep });
    if (on.spelling) for (const m of t.matchAll(/(?<![\p{L}])([\p{L}]{2,})\s+\1(?![\p{L}])/giu)) add('spelling', m.index, m[0].length, 'Η λέξη επαναλαμβάνεται.', m[1]);
    if (on.punctuation) { for (const m of t.matchAll(/ {2,}/g)) add('punctuation', m.index, m[0].length, 'Διπλό κενό.', ' '); for (const m of t.matchAll(/ ([,.;:!?])/g)) add('punctuation', m.index, m[0].length, 'Κενό πριν από σημείο στίξης.', m[1]); }
    if (on.conciseness) for (const [a, b] of [...WORDY.el, ...WORDY.en]) for (const m of t.matchAll(new RegExp(a.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'giu'))) add('conciseness', m.index, m[0].length, `Πιο σύντομα: «${b}».`, b);
    if (on.inclusive) for (const [a, b] of INCLUSIVE) for (const m of t.matchAll(new RegExp(`\\b${a}\\b`, 'gi'))) add('inclusive', m.index, m[0].length, `Εναλλακτικά: «${b}».`, b.split(' / ')[0]);
    if (on.formality) for (const m of t.matchAll(/\b(ok|οκ|ρε|μάγκα|τέλεια|gonna|wanna|kinda|stuff)\b/giu)) add('formality', m.index, m[0].length, 'Ανεπίσημη έκφραση.', null);
    if (on.grammar !== false) for (const x of grammarCheck(t, n.attrs?.lang || null)) add('grammar', x.i, x.len, x.msg, x.rep[0] ?? null);
    if (on.clarity !== false) {
      // παθητική φωνή
      for (const m of t.matchAll(/(?<![\p{L}])([\p{L}]+(?:θηκε|θηκαν|θήκαμε|θήκατε|θήκα|ήθηκε|ώθηκε|ίστηκε|άστηκε|ύθηκε|ται|νται|μένος|μένη|μένο|μένοι|μένες|μένα))\s+από(?![\p{L}])/giu)) if (!/^(είναι|γίνεται|έρχεται|φαίνεται|χρειάζεται|πρόκειται|σκέφτεται|αισθάνεται|κάθεται|ανήκει)$/i.test(m[1])) add('clarity', m.index, m[0].length, 'Παθητική φωνή: η ενεργητική είναι συνήθως πιο σαφής.', null);
      for (const m of t.matchAll(/(?<![\p{L}])(?:is|are|was|were|been|being|be)\s+(?:\w+ly\s+)?(\w+(?:ed|en))\s+by(?![\p{L}])/giu)) add('clarity', m.index, m[0].length, 'Passive voice: consider the active voice.', null);
    }
    if (on.vocabulary !== false) {
      const CLICHE = [['εν κατακλείδι', 'τέλος'], ['εκ των ων ουκ άνευ', 'απαραίτητο'], ['άνευ προηγουμένου', 'πρωτοφανές'], ['σε καθημερινή βάση', 'καθημερινά'], ['σε μόνιμη βάση', 'μόνιμα'], ['σε τακτική βάση', 'τακτικά'], ['at the end of the day', 'ultimately'], ['think outside the box', 'think creatively'], ['in today\'s world', 'today'], ['each and every', 'every'], ['first and foremost', 'first']];
      for (const [a, b] of CLICHE) for (const m of t.matchAll(new RegExp(a.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'giu'))) add('vocabulary', m.index, m[0].length, `Κλισέ· πιο απλά: «${b}».`, b);
      for (const m of t.matchAll(/(?<![\p{L}])(πολύ|πάρα πολύ|really|very|extremely) (σημαντικ\p{L}*|μεγάλ\p{L}*|μικρ\p{L}*|καλ\p{L}*|important|big|small|good|bad)(?![\p{L}])/giu)) add('vocabulary', m.index, m[0].length, 'Αδύναμος επιτατικός· προτίμησε πιο ακριβή λέξη (π.χ. «κρίσιμος», «τεράστιος», «crucial», «huge»).', null);
    }
    if (on.clarity) { let i = 0; for (const s of t.split(/(?<=[.!;?])\s+/)) { const wc = (s.match(/[\p{L}\p{N}]+/gu) || []).length; if (wc > 35) add('clarity', t.indexOf(s, i), s.length, `Μεγάλη πρόταση (${wc} λέξεις)· σκέψου να τη χωρίσεις.`, null); i += s.length; } }
    return false;
  });
  // σε επίπεδο εγγράφου: τρεις διαδοχικές προτάσεις με την ίδια αρχή, λέξεις που χρησιμοποιούνται υπερβολικά
  if (on.clarity !== false || on.vocabulary !== false) {
    const sents = []; editor.state.doc.descendants((n, pos) => { if (!n.isTextblock) return true; const t = n.textContent; let i = 0; for (const s of t.split(/(?<=[.!;?])\s+/)) { const k = t.indexOf(s, i); i = k + s.length; const w = (s.match(/^[\p{L}]+/u) || [''])[0].toLowerCase(); if (s.trim()) sents.push({ w, from: pos + 1 + k, to: pos + 1 + k + w.length, text: w }); } return false; });
    const STOP = new Set(['ο', 'η', 'το', 'οι', 'τα', 'the', 'a', 'an', 'και', 'and', '']);
    if (on.clarity !== false) for (let k = 2; k < sents.length; k++) if (!STOP.has(sents[k].w) && sents[k].w === sents[k - 1].w && sents[k].w === sents[k - 2].w) out.push({ k: 'clarity', from: sents[k].from, to: sents[k].to, text: sents[k].text, msg: `Τρεις διαδοχικές προτάσεις αρχίζουν με «${sents[k].w}»· διαφοροποίησε την αρχή.`, rep: null });
    if (on.vocabulary !== false) {
      const words = editor.getText().toLowerCase().match(/[\p{L}]{6,}/gu) || []; const cnt = new Map(); words.forEach((w) => cnt.set(w, (cnt.get(w) || 0) + 1));
      const total = words.length; const over = [...cnt].filter(([, c]) => total > 150 && c >= 6 && c / total > 0.012).slice(0, 5);
      for (const [w, c] of over) { let found = null; editor.state.doc.descendants((n, pos) => { if (found || !n.isText) return !found; const i = n.text.toLowerCase().indexOf(w); if (i >= 0) found = { from: pos + i, to: pos + i + w.length }; return false; }); if (found) out.push({ k: 'vocabulary', ...found, text: w, msg: `Η λέξη «${w}» εμφανίζεται ${c} φορές· σκέψου συνώνυμα (δεξί κλικ → Συνώνυμα).`, rep: null }); }
    }
  }
  return out;
}
function editorPane() {
  closeMenus(); let p = $('#editorPane');
  if (!p) { p = document.createElement('aside'); p.id = 'editorPane'; p.className = 'side editor-pane'; $('.workspace').appendChild(p); p.addEventListener('click', onEdPane); }
  if (!p.hidden && p.dataset.open === '1' && !p._refresh) { p.hidden = true; p.dataset.open = '0'; return; }
  p._refresh = false; p.hidden = false; p.dataset.open = '1';
  const iss = editorIssues(); const r = readability(); const words = Math.max(1, r.words);
  const score = Math.max(0, Math.min(100, Math.round(100 - (iss.length / Math.max(words, 60)) * 300)));
  const by = (k) => iss.filter((x) => x.k === k);
  const on = store.get('editorChecks', Object.fromEntries(Object.keys(CHECKS).map((k) => [k, true])));
  p.innerHTML = `<div class="side-h">Επιμελητής <button class="btn sm" data-ed="close"><i data-lucide="x"></i></button></div>
    <div class="ed-score"><div class="ed-ring" style="--p:${score}"><b>${score}%</b></div><div><b>Βαθμολογία επιμελητή</b><br><span class="muted small">${iss.length} προτάσεις βελτίωσης · ${mins(r.read)} ανάγνωση</span></div></div>
    <div class="ed-style"><label class="small">Ύφος γραφής</label><select id="edStyle" class="select"><option value="formal">Επίσημο</option><option value="pro">Επαγγελματικό</option><option value="casual">Ανεπίσημο</option></select></div>
    ${Object.entries(CHECKS).map(([k, l]) => `<details class="ed-cat" ${by(k).length ? 'open' : ''}><summary><label onclick="event.stopPropagation()"><input type="checkbox" data-edk="${k}" ${on[k] !== false ? 'checked' : ''}></label> ${l} <span class="ed-n">${by(k).length}</span></summary>${by(k).filter((x) => x.rep != null).length > 1 ? `<div class="ed-all"><button class="pill sm" data-ed="fixall" data-k="${k}">Διόρθωση όλων (${by(k).filter((x) => x.rep != null).length})</button></div>` : ''}${by(k).slice(0, 40).map((x) => `<div class="ed-item" data-ed-i="${iss.indexOf(x)}"><div><b>«${escHtml(x.text.slice(0, 50))}${x.text.length > 50 ? '…' : ''}»</b></div><div class="muted small">${escHtml(x.msg)}</div>${x.rep != null ? `<button class="pill sm" data-ed="fix" data-ed-i="${iss.indexOf(x)}">Διόρθωση</button>` : ''}</div>`).join('')}</details>`).join('')}
    <div class="ms-row" style="padding:8px 14px"><button class="pill sm" data-ed="refresh">Επανέλεγχος</button><button class="pill sm" data-ed="stats">Στατιστικά</button>${commands.claudeCoach ? '<button class="pill sm" data-ed="ai">✨ Συμβουλές Claude</button>' : ''}</div>`;
  p._iss = iss; $('#edStyle').value = store.get('editorStyle', 'formal'); $('#edStyle').onchange = (e) => { store.set('editorStyle', e.target.value); const c = store.get('editorChecks', {}); c.formality = e.target.value !== 'casual'; store.set('editorChecks', c); p._refresh = true; editorPane(); };
  p.querySelectorAll('[data-edk]').forEach((c) => c.addEventListener('change', () => { const cur = store.get('editorChecks', {}); cur[c.dataset.edk] = c.checked; store.set('editorChecks', cur); p._refresh = true; editorPane(); }));
  icons();
}
function onEdPane(e) {
  const p = $('#editorPane'); const b = e.target.closest('[data-ed]'); const it = e.target.closest('[data-ed-i]');
  if (b?.dataset.ed === 'close') { p.hidden = true; p.dataset.open = '0'; return; }
  if (b?.dataset.ed === 'refresh') { p._refresh = true; editorPane(); return; }
  if (b?.dataset.ed === 'stats') return readabilityDialog();
  if (b?.dataset.ed === 'ai') return commands.claudeCoach?.();
  if (b?.dataset.ed === 'fixall') { const list = p._iss.filter((x) => x.k === b.dataset.k && x.rep != null).sort((a, c) => c.from - a.from); let ch = editor.chain().focus(); let lim = Infinity; for (const x of list) { if (x.to > lim) continue; ch = ch.insertContentAt({ from: x.from, to: x.to }, x.rep); lim = x.from; } ch.run(); toast(`Έγιναν ${list.length} διορθώσεις.`); p._refresh = true; editorPane(); return; }
  if (b?.dataset.ed === 'fix') { const x = p._iss[+b.dataset.edI]; if (x) { editor.chain().focus().insertContentAt({ from: x.from, to: x.to }, x.rep).run(); p._refresh = true; editorPane(); } return; }
  if (it) { const x = p._iss[+it.dataset.edI]; if (x) editor.chain().focus().setTextSelection({ from: x.from, to: x.to }).scrollIntoView().run(); }
}

export function init() {
  loadAc(); acCfg.onFix = (info) => { if (store.get('acButton', true)) showFixButton(info); };
  editor.registerPlugin(proofPlugin);
  window.addEventListener('doc-opened', () => { editor.view.dom.setAttribute('spellcheck', String(!state.page.noSpell && store.get('spell', true))); if (store.get('autoDetectLang', true)) setTimeout(() => detectLanguages(true), 300); });
  const reviewPanel = document.querySelector('[data-panel="review"]');
  reviewPanel?.querySelector('.group')?.insertAdjacentHTML('afterend', `<div class="group"><div class="row"><button class="btn big" data-cmd="editorPane"><i data-lucide="spell-check"></i><span>Επιμελητής</span></button><div class="col">
    <div class="dropdown"><button class="btn lbl" data-cmd="langToolsMenu"><i data-lucide="languages"></i><span>Γλώσσα</span><i data-lucide="chevron-down" class="mini"></i></button><div class="menu list-menu" id="langToolsMenu"><button data-cmd="languageDialog">Ορισμός γλώσσας επιμέλειας…</button><button data-cmd="detectLanguages">Αυτόματος εντοπισμός γλώσσας</button><div class="menu-sep"></div><button data-cmd="hideSpelling">Απόκρυψη ορθογραφικών λαθών σε αυτό το έγγραφο</button><button data-cmd="recheckDoc">Επανέλεγχος εγγράφου</button><button data-cmd="dictDialog">Προσαρμοσμένα λεξικά…</button><button data-cmd="toggleRepeated">Επισήμανση διπλών λέξεων</button></div></div>
    <button class="btn lbl" data-cmd="readability"><i data-lucide="book-open-text"></i><span>Αναγνωσιμότητα</span></button>
    <button class="btn lbl" data-cmd="defineWord"><i data-lucide="book-a"></i><span>Ορισμός</span></button></div>
    <div class="col"><button class="btn lbl" data-cmd="autoFormatNow"><i data-lucide="wand-sparkles"></i><span>Αυτόματη μορφοποίηση</span></button><button class="btn lbl" data-cmd="acOptions"><i data-lucide="settings-2"></i><span>Αυτόματη διόρθωση…</span></button></div></div><label>Γλωσσικός έλεγχος</label></div>`);
  icons();
  // ο διάλογος «Σύμβολο» → αυτόματη διόρθωση
  new MutationObserver(() => {
    const d = $('#dlg'); if (!d?.open || !/Σύμβολ/.test($('#dlgTitle')?.textContent || '') || d.querySelector('#symAc')) return;
    $('#dlgActions')?.insertAdjacentHTML('afterbegin', '<button type="button" class="pill" id="symAc">Αυτόματη διόρθωση…</button>');
    $('#symAc').onclick = async (ev) => { ev.preventDefault(); const sel = d.querySelector('.sym.on, .sym.sel, [data-sym].on, [data-sym].active')?.textContent || prompt('Σύμβολο:'); if (!sel) return; const key = prompt(`Πληκτρολόγηση που θα αντικαθίσταται αυτόματα από «${sel}»:`); if (!key) return; const list = String(store.get('acList', '')).split('\n').filter(Boolean); list.push(`${key} = ${sel}`); store.set('acList', list.join('\n')); acCfg.list[key] = sel; toast(`Το «${escHtml(key)}» θα γίνεται «${escHtml(sel)}».`); };
  }).observe(document.body, { attributes: true, subtree: true, attributeFilter: ['open'] });
  // μέτρηση λέξεων με χρόνο ανάγνωσης/ομιλίας
  const wc = commands.wordCount; commands.wordCount = () => { wc?.(); setTimeout(() => { const s = $('#dlg .stats'); if (!s || s.querySelector('.st-time')) return; const r = readability(); s.insertAdjacentHTML('beforeend', `<span class="st-time">Χρόνος ανάγνωσης</span><b>${mins(r.read)}</b><span>Χρόνος ομιλίας</span><b>${mins(r.speak)}</b>`); }, 0); };
  Object.assign(commands, {
    acOptions, autoFormatNow, readability: readabilityDialog, defineWord: () => defineWord(), defineWordFor: (w) => defineWord(w), languageDialog, detectLanguages: () => detectLanguages(false), dictDialog, editorPane,
    hideSpelling: () => { closeMenus(); setDocSpell(!!state.page.noSpell); }, recheckDoc: () => { closeMenus(); recheck(); },
    toggleRepeated: () => { closeMenus(); store.set('flagRepeated', !store.get('flagRepeated', true)); refreshDecos(); toast(store.get('flagRepeated', true) ? 'Οι διπλές λέξεις επισημαίνονται.' : 'Οι διπλές λέξεις δεν επισημαίνονται.'); },
    langToolsMenu: () => import('../app/ui.js').then((u) => u.toggleMenu('#langToolsMenu')),
  });
}
