// Εύρεση και αντικατάσταση για προχωρημένους (όπως το παράθυρο του Word, Ctrl+H / «Περισσότερα»):
// επιλογές αναζήτησης, μπαλαντέρ, ειδικοί χαρακτήρες, μορφοποίηση, αναζήτηση σε κεφαλίδες/επιλογή, Μετάβαση (Ctrl+G/F5),
// επιστροφή στο τελευταίο σημείο επεξεργασίας (Shift+F5).
import { $, $$, commands, escHtml, state } from '../app/context.js';
import { editor } from '../app/editor.js';
import { gotoPos, toast } from '../app/ui.js';
import { icons } from '../core/icons.js';
import { search, findMatches, applyFormat } from '../editor/search.js';
import { listComments } from '../editor/comments.js';
import { pageDims, applyPage } from './page.js';

let panel; let format = null; let repFormat = null;
const SPECIALS = [['^p', 'Σημάδι παραγράφου'], ['^t', 'Χαρακτήρας tab'], ['^l', 'Χειροκίνητη αλλαγή γραμμής'], ['^m', 'Χειροκίνητη αλλαγή σελίδας'], ['^s', 'Αδιαίρετο κενό'],
  ['^+', 'Παύλα em (—)'], ['^=', 'Παύλα en (–)'], ['^~', 'Αδιαίρετη παύλα'], ['^?', 'Οποιοσδήποτε χαρακτήρας'], ['^#', 'Οποιοδήποτε ψηφίο'], ['^$', 'Οποιοδήποτε γράμμα'], ['^w', 'Λευκό διάστημα'], ['^^', 'Χαρακτήρας ^'],
  ['^&', 'Περιεχόμενα «Εύρεση» (αντικατάσταση)'], ['^c', 'Περιεχόμενα προχείρου (αντικατάσταση)']];

function build() {
  panel = document.createElement('div'); panel.className = 'fr-panel'; panel.hidden = true;
  panel.innerHTML = `
    <div class="fr-head"><div class="fr-tabs"><button data-frt="find" class="on">Εύρεση</button><button data-frt="replace">Αντικατάσταση</button><button data-frt="goto">Μετάβαση</button></div><button class="btn" data-fr="close" title="Κλείσιμο"><i data-lucide="x"></i></button></div>
    <div class="fr-body" data-frp="find">
      <label>Εύρεση:</label><input id="frFind" type="text" spellcheck="false" />
      <div class="fr-fmt" id="frFmtShow"></div>
      <div class="fr-rep"><label>Αντικατάσταση με:</label><input id="frRep" type="text" spellcheck="false" /><div class="fr-fmt" id="frRepFmtShow"></div></div>
      <details class="fr-more"><summary>Περισσότερες επιλογές</summary>
        <div class="fr-opts">
          <label><input type="checkbox" data-o="caseSensitive"> Ταίριασμα πεζών-κεφαλαίων</label><label><input type="checkbox" data-o="prefix"> Ταίριασμα προθέματος</label>
          <label><input type="checkbox" data-o="wholeWord"> Εύρεση μόνο ολόκληρων λέξεων</label><label><input type="checkbox" data-o="suffix"> Ταίριασμα επιθέματος</label>
          <label><input type="checkbox" data-o="wildcards"> Χρήση χαρακτήρων μπαλαντέρ</label><label><input type="checkbox" data-o="ignorePunct"> Παράβλεψη χαρακτήρων στίξης</label>
          <label><input type="checkbox" data-o="soundsLike"> Ακούγεται σαν</label><label><input type="checkbox" data-o="ignoreSpace"> Παράβλεψη κενών διαστημάτων</label>
          <label><input type="checkbox" data-o="wordForms"> Εύρεση όλων των τύπων λέξης</label>
        </div>
        <div class="fr-row"><label>Αναζήτηση σε:</label><select id="frIn"><option value="main">Κύριο έγγραφο</option><option value="sel">Τρέχουσα επιλογή</option><option value="hf">Κεφαλίδες και υποσέλιδα</option></select></div>
        <div class="fr-row"><button class="pill sm" data-fr="fmt">Μορφή ▾</button><button class="pill sm" data-fr="special">Ειδικοί χαρακτήρες ▾</button><button class="pill sm" data-fr="nofmt">Χωρίς μορφοποίηση</button></div>
        <p class="muted small">Μπαλαντέρ: ? ένας χαρακτήρας · * οποιοιδήποτε · [αβγ] ένας από · [!α] όχι · {1,3} επαναλήψεις · &lt; &gt; αρχή/τέλος λέξης · ( ) ομάδες, \\1 στην αντικατάσταση.</p>
      </details>
      <div class="fr-count" id="frCount"></div>
      <div class="fr-actions">
        <button class="pill sm" data-fr="hl">Επισήμανση όλων</button>
        <span class="grow"></span>
        <button class="pill sm fr-rep" data-fr="rep">Αντικατάσταση</button><button class="pill sm fr-rep" data-fr="repAll">Αντικατάσταση όλων</button>
        <button class="pill sm" data-fr="prev">Προηγούμενο</button><button class="pill sm primary" data-fr="next">Εύρεση επόμενου</button>
      </div>
    </div>
    <div class="fr-body" data-frp="goto" hidden>
      <div class="fr-goto"><div><label>Μετάβαση σε:</label><select id="frWhat" size="9">
        <option value="page" selected>Σελίδα</option><option value="section">Ενότητα</option><option value="line">Γραμμή</option><option value="bookmark">Σελιδοδείκτης</option><option value="comment">Σχόλιο</option><option value="footnote">Υποσημείωση</option><option value="table">Πίνακας</option><option value="graphic">Γραφικό</option><option value="heading">Επικεφαλίδα</option></select></div>
        <div><label id="frGotoLabel">Εισαγωγή αριθμού σελίδας:</label><input id="frGotoVal" type="text" list="frGotoList" /><datalist id="frGotoList"></datalist>
        <p class="muted small">Γράψε + ή − για μετακίνηση σε σχέση με την τρέχουσα θέση. Π.χ. +4 = τέσσερα στοιχεία μπροστά.</p></div></div>
      <div class="fr-actions"><span class="grow"></span><button class="pill sm" data-fr="gprev">Προηγούμενο</button><button class="pill sm primary" data-fr="gnext">Επόμενο</button></div>
    </div>`;
  document.body.appendChild(panel); icons();
  // σύρσιμο από την κεφαλίδα
  const head = panel.querySelector('.fr-head');
  head.addEventListener('mousedown', (e) => {
    if (e.target.closest('button')) return;
    const r = panel.getBoundingClientRect(); const dx = e.clientX - r.left; const dy = e.clientY - r.top;
    const mv = (ev) => { panel.style.left = Math.max(0, ev.clientX - dx) + 'px'; panel.style.top = Math.max(0, ev.clientY - dy) + 'px'; panel.style.right = 'auto'; };
    const up = () => { document.removeEventListener('mousemove', mv); document.removeEventListener('mouseup', up); };
    document.addEventListener('mousemove', mv); document.addEventListener('mouseup', up);
  });
  panel.addEventListener('click', onClick);
  panel.querySelector('#frFind').addEventListener('input', run);
  panel.querySelectorAll('[data-o]').forEach((c) => c.addEventListener('change', () => { if (c.dataset.o === 'wildcards' && c.checked) panel.querySelectorAll('[data-o]').forEach((x) => { if (!['wildcards', 'caseSensitive'].includes(x.dataset.o)) x.checked = false; }); run(); }));
  panel.querySelector('#frIn').addEventListener('change', run);
  panel.querySelector('#frFind').addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); next(e.shiftKey ? -1 : 1); } if (e.key === 'Escape') close(); });
  panel.querySelector('#frRep').addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); replaceOne(); } if (e.key === 'Escape') close(); });
  panel.querySelector('#frWhat').addEventListener('change', gotoLabel);
  panel.querySelector('#frGotoVal').addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); goTo(0); } });
}

const opts = () => {
  const o = {}; panel.querySelectorAll('[data-o]').forEach((c) => { o[c.dataset.o] = c.checked; });
  const where = $('#frIn').value;
  if (where === 'sel' && !editor.state.selection.empty) o.range = { from: editor.state.selection.from, to: editor.state.selection.to };
  if (format) o.format = format;
  return o;
};
function run() {
  const term = $('#frFind').value;
  if ($('#frIn').value === 'hf') { const n = hfMatches(term).length; $('#frCount').textContent = term ? `${n} εμφανίσεις σε κεφαλίδες/υποσέλιδα` : ''; search.set(editor, ''); return; }
  search.set(editor, term, opts());
  editor.storage.search.fromCursor = true;
  const n = editor.storage.search.results.length;
  $('#frCount').textContent = term || format ? (n ? `Βρέθηκαν ${n} εμφανίσεις` : 'Δεν βρέθηκε κανένα στοιχείο.') : '';
  // συγχρονισμός με τη γραμμή εύρεσης
  if ($('#findInput')) $('#findInput').value = term;
}
function next(dir) { if (!search.next(editor, dir)) { toast('Ολοκληρώθηκε η αναζήτηση στο έγγραφο. Δεν βρέθηκε το στοιχείο.'); return; } const s = editor.storage.search; $('#frCount').textContent = `${s.index + 1} από ${s.results.length}`; }
async function clip() { try { return await navigator.clipboard.readText(); } catch { return ''; } }
async function replaceOne() {
  if ($('#frIn').value === 'hf') return replaceHF(false);
  const extra = { clipboard: /\^c/.test($('#frRep').value) ? await clip() : '', replaceFormat: repFormat };
  if (!search.replaceCurrent(editor, $('#frRep').value, extra)) toast('Δεν βρέθηκε το στοιχείο.');
  run();
}
async function replaceAll() {
  if ($('#frIn').value === 'hf') return replaceHF(true);
  const extra = { clipboard: /\^c/.test($('#frRep').value) ? await clip() : '', replaceFormat: repFormat };
  const n = search.replaceAll(editor, $('#frRep').value, extra);
  toast(n ? `Ολοκληρώθηκε. Έγιναν ${n} αντικαταστάσεις.` : 'Δεν βρέθηκε το στοιχείο.');
  run();
}

/* ---------- κεφαλίδες/υποσέλιδα (κείμενο σελίδας) ---------- */
function hfMatches(term) {
  if (!term) return [];
  const re = new RegExp(term.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'gi'); const out = [];
  for (const k of ['header', 'footer']) for (const side of ['left', 'right']) for (const m of String(state.page[k]?.[side] || '').matchAll(re)) out.push({ k, side, m });
  return out;
}
function replaceHF(all) {
  const term = $('#frFind').value; if (!term) return;
  const re = new RegExp(term.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), all ? 'gi' : 'i'); let n = 0;
  for (const k of ['header', 'footer']) for (const side of ['left', 'right']) {
    const v = String(state.page[k]?.[side] || ''); const nv = v.replace(re, () => { n++; return $('#frRep').value; });
    if (nv !== v) { state.page[k][side] = nv; if (!all) { applyPage(); toast('Έγινε 1 αντικατάσταση.'); run(); return; } }
  }
  applyPage(); toast(n ? `Έγιναν ${n} αντικαταστάσεις σε κεφαλίδες/υποσέλιδα.` : 'Δεν βρέθηκε το στοιχείο.'); run();
}

/* ---------- Μορφή (για εύρεση ή αντικατάσταση) ---------- */
function formatMenu(btn) {
  const forRep = !panel.querySelector('.fr-rep').hidden && document.activeElement === $('#frRep');
  const m = $('#ctxMenu'); const r = btn.getBoundingClientRect();
  const it = (k, l) => `<button class="cx-item" data-ff="${k}"><i class="cx-noicon"></i><span>${l}</span></button>`;
  m.innerHTML = `<div class="cx-label">Μορφή για: ${forRep ? 'Αντικατάσταση' : 'Εύρεση'}</div>` + it('bold', 'Έντονα') + it('italic', 'Πλάγια') + it('underline', 'Υπογράμμιση') + it('highlight', 'Επισήμανση') + it('font', 'Γραμματοσειρά…') + it('size', 'Μέγεθος…') + it('color', 'Χρώμα…') + it('style', 'Στυλ…') + it('lang', 'Γλώσσα…');
  m.hidden = false; m.style.left = r.left + 'px'; m.style.top = r.bottom + 4 + 'px';
  m.onclick = (e) => {
    const b = e.target.closest('[data-ff]'); if (!b) return; m.hidden = true; m.onclick = null;
    const f = (forRep ? repFormat : format) || {}; const k = b.dataset.ff;
    if (['bold', 'italic', 'underline', 'highlight'].includes(k)) f[k] = f[k] === true ? false : f[k] === false ? undefined : true;
    else if (k === 'font') f.font = prompt('Γραμματοσειρά:', f.font || 'Calibri') || undefined;
    else if (k === 'size') f.size = +prompt('Μέγεθος (pt):', f.size || 11) || undefined;
    else if (k === 'color') f.color = prompt('Χρώμα (π.χ. #ff0000):', f.color || '#ff0000') || undefined;
    else if (k === 'style') f.style = prompt('Στυλ (p, h1, h2, h3, title, subtitle, quote ή όνομα στυλ):', f.style || 'h1') || undefined;
    else if (k === 'lang') toast('Η γλώσσα κειμένου ορίζεται για όλο το έγγραφο από Αναθεώρηση → Γλώσσα.');
    Object.keys(f).forEach((x) => f[x] === undefined && delete f[x]);
    if (forRep) repFormat = Object.keys(f).length ? f : null; else format = Object.keys(f).length ? f : null;
    showFmt(); run();
  };
}
const fmtText = (f) => (f ? 'Μορφή: ' + Object.entries(f).map(([k, v]) => ({ bold: v ? 'Έντονα' : 'Όχι έντονα', italic: v ? 'Πλάγια' : 'Όχι πλάγια', underline: v ? 'Υπογράμμιση' : 'Χωρίς υπογράμμιση', highlight: v ? 'Επισήμανση' : 'Χωρίς επισήμανση', font: 'Γραμματοσειρά: ' + v, size: v + ' pt', color: 'Χρώμα ' + v, style: 'Στυλ: ' + v, cstyle: 'Στυλ χαρακτήρα: ' + v }[k])).join(', ') : '');
function showFmt() { $('#frFmtShow').textContent = fmtText(format); $('#frRepFmtShow').textContent = fmtText(repFormat); }
function specialMenu(btn) {
  const m = $('#ctxMenu'); const r = btn.getBoundingClientRect();
  const target = document.activeElement === $('#frRep') ? $('#frRep') : $('#frFind');
  m.innerHTML = SPECIALS.map(([c, l]) => `<button class="cx-item" data-sp="${c}"><i class="cx-noicon"></i><span>${l}</span><kbd>${c}</kbd></button>`).join('');
  m.hidden = false; m.style.left = r.left + 'px'; m.style.top = Math.max(8, Math.min(r.bottom + 4, innerHeight - m.offsetHeight - 8)) + 'px';
  m.onclick = (e) => { const b = e.target.closest('[data-sp]'); if (!b) return; m.hidden = true; m.onclick = null; const s = target.selectionStart ?? target.value.length; target.value = target.value.slice(0, s) + b.dataset.sp + target.value.slice(target.selectionEnd ?? s); target.focus(); run(); };
}

/* ---------- Μετάβαση ---------- */
const LABELS = { page: 'Εισαγωγή αριθμού σελίδας:', section: 'Εισαγωγή αριθμού ενότητας:', line: 'Εισαγωγή αριθμού γραμμής:', bookmark: 'Εισαγωγή ονόματος σελιδοδείκτη:', comment: 'Εισαγωγή ονόματος συντάκτη (κενό = οποιοσδήποτε):', footnote: 'Εισαγωγή αριθμού υποσημείωσης:', table: 'Εισαγωγή αριθμού πίνακα:', graphic: 'Εισαγωγή αριθμού γραφικού:', heading: 'Εισαγωγή αριθμού επικεφαλίδας:' };
function gotoLabel() {
  const w = $('#frWhat').value; $('#frGotoLabel').textContent = LABELS[w];
  const list = w === 'bookmark' ? targets('bookmark').map((t) => t.name) : w === 'comment' ? [...new Set(listComments(editor.state.doc).map((c) => c.author))] : [];
  $('#frGotoList').innerHTML = list.map((x) => `<option value="${escHtml(x)}">`).join('');
}
function targets(kind) {
  const out = []; const doc = editor.state.doc;
  if (kind === 'comment') return listComments(doc).map((c) => ({ pos: c.from, name: c.author }));
  if (kind === 'line') {
    const lines = []; const dom = editor.view.dom; const seen = new Set();
    doc.descendants((n, pos) => { if (!n.isTextblock) return true; const el = editor.view.nodeDOM(pos); if (!el?.getClientRects) return false;
      const lh = parseFloat(getComputedStyle(el).lineHeight) || 18; const r = el.getBoundingClientRect(); const cnt = Math.max(1, Math.round(r.height / lh));
      for (let i = 0; i < cnt; i++) { const p = editor.view.posAtCoords({ left: r.left + 2, top: r.top + lh * i + lh / 2 }); if (p && !seen.has(p.pos)) { seen.add(p.pos); lines.push({ pos: p.pos }); } }
      return false; });
    void dom; return lines;
  }
  doc.descendants((n, pos) => {
    const t = n.type.name;
    if (kind === 'section' && (t === 'pageBreak' || n.attrs?.pageBreakBefore)) out.push({ pos: pos + 1 });
    if (kind === 'bookmark' && t === 'bookmark') out.push({ pos, name: n.attrs.name });
    if (kind === 'footnote' && t === 'footnote') out.push({ pos });
    if (kind === 'table' && t === 'table') out.push({ pos: pos + 3 });
    if (kind === 'graphic' && (t === 'image' || t === 'equation')) out.push({ pos, node: true });
    if (kind === 'heading' && t === 'heading') out.push({ pos: pos + 1 });
  });
  if (kind === 'section') out.unshift({ pos: 1 });
  return out;
}
function goTo(dir) {
  const w = $('#frWhat').value; const v = $('#frGotoVal').value.trim();
  if (w === 'page') {
    const d = pageDims(); const z = state.zoom / 100; const canvas = $('#canvas');
    const cur = Math.floor((canvas.scrollTop + 10) / ((d.h + 28) * z)) + 1;
    const n = !v ? cur + (dir || 1) : /^[+-]/.test(v) ? cur + parseInt(v, 10) : parseInt(v, 10);
    if (!n) return;
    const page = editor.view.dom.getBoundingClientRect(); const y = (n - 1) * (d.h + 28) * z + d.mt * z + 4;
    const hit = editor.view.posAtCoords({ left: page.left + d.ml * z + 6, top: page.top + y });
    if (hit) editor.commands.setTextSelection(hit.pos);
    canvas.scrollTop = (n - 1) * (d.h + 28) * z; editor.commands.focus(); return;
  }
  const list = targets(w); if (!list.length) return toast('Δεν υπάρχουν στοιχεία αυτού του τύπου στο έγγραφο.');
  const pos = editor.state.selection.from;
  let t;
  if (w === 'bookmark' && v) t = list.find((x) => x.name === v);
  else if (w === 'comment' && v && !/^[+-]?\d+$/.test(v)) t = (dir < 0 ? [...list].reverse() : list).find((x) => x.name === v && (dir < 0 ? x.pos < pos : x.pos > pos)) || list.find((x) => x.name === v);
  else if (/^[+-]\d+$/.test(v)) { const i = list.findIndex((x) => x.pos >= pos); t = list[Math.max(0, Math.min(list.length - 1, (i < 0 ? list.length : i) + parseInt(v, 10)))]; }
  else if (/^\d+$/.test(v)) t = list[Math.min(list.length, +v) - 1];
  else t = dir < 0 ? [...list].reverse().find((x) => x.pos < pos) || list[list.length - 1] : list.find((x) => x.pos > pos) || list[0];
  if (!t) return toast('Το στοιχείο δεν βρέθηκε.');
  if (t.node) { editor.chain().focus().setNodeSelection(t.pos).run(); editor.view.nodeDOM(t.pos)?.scrollIntoView({ block: 'center', behavior: 'smooth' }); }
  else gotoPos(Math.min(t.pos, editor.state.doc.content.size));
}

function onClick(e) {
  const tab = e.target.closest('[data-frt]');
  if (tab) return show(tab.dataset.frt);
  const a = e.target.closest('[data-fr]')?.dataset.fr; if (!a) return;
  if (a === 'close') close();
  else if (a === 'next') next(1); else if (a === 'prev') next(-1);
  else if (a === 'rep') replaceOne(); else if (a === 'repAll') replaceAll();
  else if (a === 'hl') { run(); toast(`Επισημάνθηκαν ${editor.storage.search.results.length} εμφανίσεις.`); }
  else if (a === 'fmt') formatMenu(e.target.closest('[data-fr]'));
  else if (a === 'special') specialMenu(e.target.closest('[data-fr]'));
  else if (a === 'nofmt') { if (document.activeElement === $('#frRep')) repFormat = null; else format = null; showFmt(); run(); }
  else if (a === 'gnext') goTo(1); else if (a === 'gprev') goTo(-1);
}
export function show(tab = 'find') {
  if (!panel) build();
  panel.hidden = false;
  panel.querySelectorAll('[data-frt]').forEach((b) => b.classList.toggle('on', b.dataset.frt === tab));
  panel.querySelector('[data-frp="find"]').hidden = tab === 'goto';
  panel.querySelector('[data-frp="goto"]').hidden = tab !== 'goto';
  panel.querySelectorAll('.fr-rep').forEach((el) => { el.hidden = tab !== 'replace'; });
  if (tab === 'goto') { gotoLabel(); setTimeout(() => $('#frGotoVal').focus(), 20); return; }
  const { from, to } = editor.state.selection;
  if (to > from && to - from < 200) $('#frFind').value = editor.state.doc.textBetween(from, to, ' ');
  else if ($('#findInput')?.value && !$('#frFind').value) $('#frFind').value = $('#findInput').value;
  setTimeout(() => { $('#frFind').focus(); $('#frFind').select(); }, 20);
  run();
}
function close() { if (panel) panel.hidden = true; search.set(editor, ''); editor.commands.focus(); $('#ctxMenu') && ($('#ctxMenu').hidden = true); }

/* ---------- Τελευταίο σημείο επεξεργασίας (Shift+F5) ---------- */
const edits = []; let editCycle = 0;
function trackEdits() {
  editor.on('transaction', ({ transaction }) => {
    if (!transaction.docChanged || transaction.getMeta('history$') || transaction.getMeta('pageBreakLayout')) return;
    const pos = transaction.selection.from;
    if (edits.length && Math.abs(edits[0] - pos) < 30) edits[0] = pos; else { edits.unshift(pos); edits.length = Math.min(edits.length, 4); }
    editCycle = 0;
  });
}
function lastEdit() {
  if (!edits.length) return toast('Δεν υπάρχει πρόσφατο σημείο επεξεργασίας.');
  const p = Math.min(edits[editCycle % edits.length], editor.state.doc.content.size); editCycle++;
  gotoPos(p);
}

export function init() {
  trackEdits();
  Object.assign(commands, {
    findWithFormat: (f, label) => { show('find'); $('#frFind').value = ''; format = f; showFmt(); run(); const n = editor.storage.search.results.length; toast(`${escHtml(label)}: ${n} εμφανίσεις (επισημάνθηκαν). Με «Αντικατάσταση» → «Μορφή» αλλάζεις όλες μαζί.`); },
    findAdvanced: () => show('find'), replaceAdvanced: () => show('replace'), goTo: () => show('goto'), lastEdit,
    browseNext: () => { if (!editor.storage.search.term) return show('find'); next(1); }, browsePrev: () => { if (!editor.storage.search.term) return show('find'); next(-1); },
  });
  document.addEventListener('keydown', (e) => {
    const mod = e.ctrlKey || e.metaKey;
    if (e.key === 'F5' && e.shiftKey) { e.preventDefault(); return lastEdit(); }
    if (e.key === 'F5' && !mod && !e.shiftKey) { e.preventDefault(); return show('goto'); }
    if (mod && !e.shiftKey && !e.altKey && e.key.toLowerCase() === 'g') { e.preventDefault(); return show('goto'); }
    if (mod && e.key === 'PageDown') { e.preventDefault(); return commands.browseNext(); }
    if (mod && e.key === 'PageUp') { e.preventDefault(); return commands.browsePrev(); }
  }, true);
  void $$; void findMatches; void applyFormat;
}
