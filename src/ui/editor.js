// Επεξεργασία κελιού: πλαίσιο πάνω στο κελί + γραμμή τύπων, αυτόματη συμπλήρωση συναρτήσεων,
// συμβουλή ορισμάτων, χρωματιστές αναφορές, «σημείωση» κελιών με βέλη/ποντίκι, F4, καταχώριση.
import { S, $, sheet, emit, toast } from './state.js';
import { cellRect, render, renderNow, geom } from './grid.js';
import { selectCell, extendTo, move, forEachSelected } from './sel.js';
import { styleAt, cssFont } from '../core/styles.js';
import { colName, key } from '../engine/address.js';
import { tokenize, parse, ParseError } from '../engine/parser.js';
import { listRefs, cycleAbs, offsetRefs } from '../engine/refedit.js';
import { FN, CATS } from './fninfo.js';
import { pivotAt } from '../core/pivot.js';
import { cellLocked } from '../core/protect.js';

const COLORS = ['#3b6fd8', '#d6453d', '#8c4fc4', '#1e9b5a', '#d98a1c', '#c2397a', '#2a9fae'];
let inp; let fx; let ac; let tip;
let acItems = []; let acIdx = 0;

export const isEditing = () => !!S.editing;
const input = () => (S.editing?.origin === 'fx' ? fx : inp);

/** Έναρξη επεξεργασίας. replace: το κελί ξεκινά κενό (πληκτρολόγηση) — αλλιώς F2/διπλό κλικ. */
export function startEdit({ replace = false, text = null, origin = 'cell', caret = null } = {}) {
  if (S.editing) return;
  if (S.doc?.readOnly) { S.doc.onBlocked?.('edit'); return; }
  const r = S.sel.r; const c = S.sel.c; const sh = sheet();
  if (S.wb.sheets[S.si].props.protection?.on && cellLocked(S.wb, sheet(), r, c)) { toast('Το κελί που προσπαθείτε να αλλάξετε βρίσκεται σε προστατευμένο φύλλο. Για αλλαγές, καταργήστε την προστασία (Αναθεώρηση → Κατάργηση προστασίας φύλλου).', 4500); return; }
  if (sh.cell(r, c)?.dt) { toast('Δεν είναι δυνατή η αλλαγή τμήματος ενός πίνακα δεδομένων.'); return; }
  if (pivotAt(S.wb, S.si, r, c)) { toast('Δεν μπορείτε να αλλάξετε αυτό το τμήμα ενός συγκεντρωτικού πίνακα.'); return; }
  const initial = text != null ? text : replace ? '' : S.wb.getInput(S.si, r, c);
  S.editing = { r, c, si: S.si, origin, mode: replace ? 'enter' : 'edit', orig: S.wb.getInput(S.si, r, c), point: null };
  const st = styleAt(S.wb, sh, r, c);
  inp.style.font = cssFont(st, S.zoom); inp.style.color = st.font?.color || '#000';
  inp.style.textAlign = st.align?.h === 'right' || st.align?.h === 'center' ? st.align.h : 'left';
  inp.style.background = st.fill?.color || '#fff';
  inp.value = initial; fx.value = initial;
  inp.classList.add('editing'); place();
  $('#fxCancel').hidden = false; $('#fxEnter').hidden = false;
  setMode(S.editing.mode === 'enter' ? 'Καταχώριση' : 'Επεξεργασία');
  const el = input(); el.focus();
  const pos = caret ?? el.value.length; el.setSelectionRange(pos, pos);
  refresh(); renderNow();
}
/** Θέση/μέγεθος του πλαισίου πάνω στο κελί (μεγαλώνει προς τα δεξιά όσο γράφεις). */
function place() {
  if (!S.editing || S.editing.si !== S.si) { inp.style.left = '-10000px'; return; }
  const rc = cellRect(S.editing.r, S.editing.c);
  const ctx = place.ctx ||= document.createElement('canvas').getContext('2d'); ctx.font = inp.style.font;
  const lines = inp.value.split('\n'); const tw = Math.max(...lines.map((l) => ctx.measureText(l).width)) + 14;
  const maxW = Math.max(rc.w, $('#gridWrap').clientWidth - rc.x - 20);
  const w = Math.min(maxW, Math.max(rc.w + 1, tw)); const lh = parseFloat(inp.style.font) * 1.25 || 18;
  const h = Math.max(rc.h + 1, lines.length * lh + 4);
  Object.assign(inp.style, { left: rc.x - 0.5 + 'px', top: rc.y - 0.5 + 'px', width: w + 'px', height: h + 'px', lineHeight: (lines.length > 1 ? lh : rc.h - 2) + 'px', whiteSpace: 'pre', paddingTop: '0px' });
}
function setMode(m) { S.mode = m; $('#stMode').textContent = m; }

/** Κλείσιμο χωρίς αλλαγή. */
export function cancelEdit() {
  if (!S.editing) return;
  finish(); render();
}
function finish() {
  S.editing = null; S.highlights = [];
  inp.classList.remove('editing'); inp.value = ''; inp.style.left = '-10000px'; inp.style.width = '1px';
  fx.value = S.wb.getInput(S.si, S.sel.r, S.sel.c);
  $('#fxCancel').hidden = true; $('#fxEnter').hidden = true; hideAc(); tip.hidden = true;
  setMode('Έτοιμο'); inp.focus();
}
/** Καταχώριση. dir: [dr, dc] ή null. all: Ctrl+Enter (σε όλα τα επιλεγμένα κελιά). */
export function commitEdit(dir = [1, 0], { all = false } = {}) {
  if (!S.editing) return true;
  const e = S.editing; let text = input().value;
  if (text.startsWith('=') && text.length > 1) {
    text = normalizeFormula(text);
    try { parse(text.slice(1)); } catch (err) {
      if (err instanceof ParseError) { toast(`Υπάρχει πρόβλημα με αυτόν τον τύπο: ${err.message}`, 4500); input().focus(); return false; }
    }
  }
  if (e.si !== S.si) { S.si = e.si; emit('sheets'); }
  const label = text === '' ? 'Διαγραφή' : 'Πληκτρολόγηση';
  const before = { ...S.sel, ranges: S.sel.ranges.map((x) => ({ ...x })) };
  S.doc.change(label, () => {
    if (all) {
      forEachSelected((r, c) => { const t = text.startsWith('=') ? '=' + offsetRefs(text.slice(1), r - e.r, c - e.c) : text; S.doc.input(S.si, r, c, t); });
    } else S.doc.input(S.si, e.r, e.c, text);
    // αυτόματη αναδίπλωση για κείμενο με αλλαγές γραμμής (Alt+Enter), όπως στο Excel
    if (text.includes('\n') && !text.startsWith('=')) autoWrap(e.r, e.c, text);
  }, before);
  finish();
  emit('committed', { si: S.si, r: e.r, c: e.c, text, all });
  if (dir && !all) moveAfterCommit(dir);
  emit('changed'); render();
  return true;
}
function autoWrap(r, c, text) {
  const st = styleAt(S.wb, sheet(), r, c); if (st.align?.wrap) return;
  emit('applyStyle', { cells: [[r, c]], patch: { align: { wrap: true } } });
  const lines = text.split('\n').length; const h = Math.round(lines * (st.font?.size || 11) * 1.33 * 1.2 + 4);
  if (!sheet().rows.get(r)?.h || sheet().rows.get(r).h < h) S.doc.setLine(S.si, 'row', r, { h }); emit('geom');
}
/** Μετακίνηση μετά την καταχώριση· μέσα σε επιλογή πολλών κελιών κυκλοφορεί μέσα της. */
export function moveAfterCommit([dr, dc]) {
  const rg = S.sel.ranges[S.sel.ranges.length - 1];
  if (S.sel.ranges.length === 1 && (rg.r1 !== rg.r2 || rg.c1 !== rg.c2)) {
    let r = S.sel.r + dr; let c = S.sel.c + dc;
    if (dr) { if (r > rg.r2) { r = rg.r1; c = c + 1 > rg.c2 ? rg.c1 : c + 1; } if (r < rg.r1) { r = rg.r2; c = c - 1 < rg.c1 ? rg.c2 : c - 1; } }
    if (dc) { if (c > rg.c2) { c = rg.c1; r = r + 1 > rg.r2 ? rg.r1 : r + 1; } if (c < rg.c1) { c = rg.c2; r = r - 1 < rg.r1 ? rg.r2 : r - 1; } }
    S.sel.r = r; S.sel.c = c; S.sel.ar = r; S.sel.ac = c; emit('selection'); render(); return;
  }
  move(dr, dc);
}
/** Κεφαλαία σε ονόματα συναρτήσεων και αναφορές, κλείσιμο παρενθέσεων που λείπουν (όπως το Excel). */
export function normalizeFormula(text) {
  let body = text.slice(1);
  try {
    const toks = tokenize(body); let depth = 0; let out = '';
    toks.forEach((t, i) => {
      let raw = t.raw;
      if (t.k === 'id') { const nx = toks.slice(i + 1).find((x) => x.k !== 'ws'); if (nx && nx.k === 'op' && nx.v === '(' && S.wb.functions.has(t.v.toUpperCase())) raw = raw.toUpperCase(); else if (/^\$?[A-Za-z]{1,3}\$?\d+$/.test(t.v)) raw = raw.toUpperCase(); else if (/^(true|false)$/i.test(t.v)) raw = raw.toUpperCase(); }
      if (t.k === 'op' && t.v === '(') depth++; if (t.k === 'op' && t.v === ')') depth--;
      out += raw;
    });
    body = out + ')'.repeat(Math.max(0, depth));
  } catch { /* ημιτελής: ο έλεγχος θα το αναφέρει */ }
  return '=' + body;
}

/* ---------- ενημέρωση κατά την πληκτρολόγηση ---------- */
function refresh() {
  if (!S.editing) return;
  const el = input(); const v = el.value;
  if (el === inp) fx.value = v; else inp.value = v;
  place(); highlight(v); autocomplete(el); fnTip(el);
}
function highlight(v) {
  S.highlights = [];
  if (!v.startsWith('=')) { render(); return; }
  const refs = listRefs(v.slice(1)); let k = 0;
  for (const r of refs) {
    const si = r.sheet ? S.wb.sheetIndex(r.sheet) : S.editing.si; if (si < 0) continue;
    S.highlights.push({ si, r1: r.r1, c1: r.c1, r2: Math.min(r.r2, r.r1 + 100000), c2: r.c2, color: COLORS[k++ % COLORS.length], start: r.start + 1, end: r.end + 1, active: S.editing.point && S.editing.point.start === r.start + 1 });
  }
  render();
}
/** Μπορεί να εισαχθεί αναφορά στη θέση του δρομέα; */
function insertable(el) {
  const v = el.value; if (!v.startsWith('=')) return false;
  const pt = S.editing.point; const caret = el.selectionStart;
  if (pt && caret === pt.end && el.selectionEnd === caret) return true;
  if (el.selectionStart !== el.selectionEnd) return false;
  const before = v.slice(0, caret).replace(/\s+$/, ''); const last = before.slice(-1);
  return '=(,;+-*/^&<>:'.includes(last) || before.endsWith('=');
}
/** Εισαγωγή/αντικατάσταση της αναφοράς που «σημειώνεται» (βέλη ή ποντίκι). */
function pointTo(r1, c1, r2 = r1, c2 = c1) {
  const el = input(); const pt = S.editing.point || { start: el.selectionStart, end: el.selectionStart, ar: r1, ac: c1 };
  const sheetPre = S.si !== S.editing.si ? sheetRef(sheet().name) : '';
  const a = colName(Math.min(c1, c2)) + (Math.min(r1, r2) + 1); const b = colName(Math.max(c1, c2)) + (Math.max(r1, r2) + 1);
  const ref = sheetPre + (a === b ? a : a + ':' + b);
  el.value = el.value.slice(0, pt.start) + ref + el.value.slice(pt.end);
  pt.end = pt.start + ref.length; pt.r = r2; pt.c = c2; S.editing.point = pt;
  el.setSelectionRange(pt.end, pt.end); setMode('Σημείωση'); refresh();
}
const sheetRef = (n) => (/^[A-Za-z_Ͱ-Ͽ][\w.Ͱ-Ͽ]*$/.test(n) && !/^[A-Za-z]{1,3}\d+$/.test(n) ? n : `'${n.replace(/'/g, "''")}'`) + '!';

/** Κλικ/σύρσιμο στο πλέγμα ενώ γράφεις τύπο. Επιστρέφει true αν χειρίστηκε. */
export function gridPointer(r, c, phase) {
  if (!S.editing) return false;
  const el = input();
  if (phase === 'down') { if (!insertable(el)) return false; S.editing.point = null; S.editing.drag = { r, c }; pointTo(r, c); return true; }
  if (phase === 'move' && S.editing.drag) { pointTo(S.editing.drag.r, S.editing.drag.c, r, c); return true; }
  if (phase === 'up' && S.editing.drag) { S.editing.drag = null; el.focus(); return true; }
  return false;
}

/* ---------- αυτόματη συμπλήρωση και συμβουλή ---------- */
function autocomplete(el) {
  const v = el.value; const caret = el.selectionStart;
  if (!v.startsWith('=') || el.selectionStart !== el.selectionEnd) return hideAc();
  const m = /(^|[=(,;+\-*/^&<>:\s])([A-Za-z_][A-Za-z0-9_.]*)$/.exec(v.slice(0, caret));
  if (!m) return hideAc();
  const word = m[2].toUpperCase();
  const fns = [...new Set([...S.wb.functions.values()].map((d) => d.name))].filter((n) => n.startsWith(word)).sort();
  const names = [...S.wb.names.values()].map((n) => n.name).filter((n) => n.toUpperCase().startsWith(word));
  acItems = [...fns.map((n) => ({ n, kind: 'fn' })), ...names.map((n) => ({ n, kind: 'name' }))].slice(0, 12);
  if (!acItems.length || (acItems.length === 1 && acItems[0].n === word)) return hideAc();
  acIdx = 0; ac.innerHTML = acItems.map((x, i) => `<div data-i="${i}" class="${i ? '' : 'on'}"><span>${x.n}</span><small>${x.kind === 'fn' ? (FN[x.n]?.[1] || CATS[S.wb.functions.get(x.n)?.cat] || '') : 'Όνομα'}</small></div>`).join('');
  const r = el === inp ? inp.getBoundingClientRect() : fx.getBoundingClientRect(); const wr = $('#gridWrap').getBoundingClientRect();
  Object.assign(ac.style, { left: Math.max(0, r.left - wr.left) + 'px', top: (el === inp ? r.bottom - wr.top + 2 : 2) + 'px' });
  ac.hidden = false; ac.dataset.from = String(caret - m[2].length);
}
function hideAc() { ac.hidden = true; acItems = []; }
function acPick(i = acIdx) {
  const it = acItems[i]; if (!it) return; const el = input(); const from = +ac.dataset.from; const caret = el.selectionStart;
  const ins = it.n + (it.kind === 'fn' ? '(' : '');
  el.value = el.value.slice(0, from) + ins + el.value.slice(caret); const p = from + ins.length; el.setSelectionRange(p, p); hideAc(); refresh();
}
function fnTip(el) {
  const v = el.value.slice(0, el.selectionStart); if (!v.startsWith('=')) { tip.hidden = true; return; }
  // η πιο εσωτερική ανοιχτή συνάρτηση και ο αριθμός του τρέχοντος ορίσματος
  let depth = 0; let arg = 0; let inStr = false;
  for (let i = v.length - 1; i >= 1; i--) {
    const ch = v[i]; if (ch === '"') inStr = !inStr; if (inStr) continue;
    if (ch === ')') depth++; else if (ch === '(') { if (depth === 0) { const m = /([A-Za-z_][A-Za-z0-9_.]*)$/.exec(v.slice(0, i)); if (!m) break; const name = m[1].toUpperCase(); const def = S.wb.functions.get(name); if (!def) break; showTip(name, def, arg, el); return; } depth--; }
    else if ((ch === ',' || ch === ';') && depth === 0) arg++;
  }
  tip.hidden = true;
}
function showTip(name, def, arg, el) {
  const sig = FN[name]?.[0] ?? (def.max === 0 ? '' : Array.from({ length: Math.min(def.max, Math.max(def.min, 1)) }, (_, i) => (i < def.min ? `όρισμα${i + 1}` : `[όρισμα${i + 1}]`)).join(', ') + (def.max > 10 ? ', …' : ''));
  const parts = sig ? sig.split(', ') : []; const k = Math.min(arg, parts.length - 1);
  tip.innerHTML = `${name}(${parts.map((p, i) => (i === k || (i === parts.length - 1 && p === '…' && arg >= k) ? `<b>${esc(p)}</b>` : esc(p))).join(', ')})`;
  const r = el.getBoundingClientRect(); const wr = $('#gridWrap').getBoundingClientRect();
  Object.assign(tip.style, { left: Math.max(0, r.left - wr.left) + 'px', top: (el === inp ? r.bottom - wr.top + (ac.hidden ? 2 : ac.offsetHeight + 4) : 2) + 'px' });
  tip.hidden = false;
}
const esc = (s) => s.replace(/[&<>]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' })[c]);

/* ---------- πλήκτρα κατά την επεξεργασία ---------- */
function onKey(e) {
  if (!S.editing) return;
  // το πλήκτρο ανήκει στην επεξεργασία: δεν φτάνει στην πλοήγηση του πλέγματος
  e.stopImmediatePropagation();
  const el = input();
  if (!ac.hidden && acItems.length) {
    if (e.key === 'ArrowDown' || e.key === 'ArrowUp') { e.preventDefault(); acIdx = (acIdx + (e.key === 'ArrowDown' ? 1 : acItems.length - 1)) % acItems.length; [...ac.children].forEach((d, i) => d.classList.toggle('on', i === acIdx)); return; }
    if (e.key === 'Tab') { e.preventDefault(); acPick(); return; }
    if (e.key === 'Escape') { e.preventDefault(); hideAc(); return; }
  }
  if (e.key === 'Enter' && e.altKey) { e.preventDefault(); const p = el.selectionStart; el.value = el.value.slice(0, p) + '\n' + el.value.slice(el.selectionEnd); el.setSelectionRange(p + 1, p + 1); refresh(); return; }
  if (e.key === 'Enter') { e.preventDefault(); commitEdit(e.shiftKey ? [-1, 0] : [1, 0], { all: e.ctrlKey }); return; }
  if (e.key === 'Tab') { e.preventDefault(); commitEdit(e.shiftKey ? [0, -1] : [0, 1]); return; }
  if (e.key === 'Escape') { e.preventDefault(); cancelEdit(); return; }
  if (e.key === 'F2') { e.preventDefault(); S.editing.mode = S.editing.mode === 'edit' ? 'enter' : 'edit'; S.editing.point = null; setMode(S.editing.mode === 'edit' ? 'Επεξεργασία' : 'Καταχώριση'); return; }
  if (e.key === 'F4') { e.preventDefault(); const res = cycleAbs(el.value.slice(1), el.selectionStart - 1); if (res) { el.value = '=' + res.text; el.setSelectionRange(res.end + 1, res.end + 1); S.editing.point = null; refresh(); } return; }
  if (e.key.startsWith('Arrow')) {
    const d = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] }[e.key];
    if (S.editing.mode === 'enter' && insertable(el)) {
      e.preventDefault(); const pt = S.editing.point;
      if (e.shiftKey && pt) { pointTo(pt.ar, pt.ac, Math.max(0, pt.r + d[0]), Math.max(0, pt.c + d[1])); return; }
      const base = pt ? { r: pt.r, c: pt.c } : { r: S.editing.r, c: S.editing.c };
      const r = Math.max(0, base.r + d[0]); const c = Math.max(0, base.c + d[1]); if (!pt) S.editing.point = null;
      if (S.editing.point) { S.editing.point.ar = r; S.editing.point.ac = c; } pointTo(r, c); if (S.editing.point) { S.editing.point.ar = r; S.editing.point.ac = c; }
      return;
    }
    if (S.editing.mode === 'enter' && el === inp) { e.preventDefault(); if (commitEdit(null)) move(d[0], d[1]); return; }
  }
  // οποιοδήποτε άλλο πλήκτρο τερματίζει τη «σημείωση»
  if (!['Shift', 'Control', 'Alt'].includes(e.key)) { S.editing.point = null; if (S.mode === 'Σημείωση') setMode(S.editing.mode === 'edit' ? 'Επεξεργασία' : 'Καταχώριση'); }
}

export function initEditor() {
  inp = $('#cellInput'); fx = $('#fx'); ac = $('#acList'); tip = $('#fnTip');
  inp.addEventListener('input', () => { if (S.editing) refresh(); });
  fx.addEventListener('input', () => { if (!S.editing) { startEdit({ origin: 'fx', text: fx.value, caret: fx.selectionStart }); } refresh(); });
  fx.addEventListener('focus', () => { if (!S.editing) { S.editing = null; startEdit({ origin: 'fx', caret: fx.selectionStart }); } });
  for (const el of [inp, fx]) { el.addEventListener('keydown', onKey); el.addEventListener('click', () => { if (S.editing) { S.editing.point = null; refresh(); } }); el.addEventListener('keyup', (e) => { if (S.editing && e.key.startsWith('Arrow')) { fnTip(el); } }); }
  ac.addEventListener('mousedown', (e) => { const d = e.target.closest('[data-i]'); if (!d) return; e.preventDefault(); acPick(+d.dataset.i); });
  $('#fxCancel').addEventListener('mousedown', (e) => { e.preventDefault(); cancelEdit(); });
  $('#fxEnter').addEventListener('mousedown', (e) => { e.preventDefault(); commitEdit(null); });
  // το πλαίσιο ακολουθεί την κύλιση και το ζουμ
  const follow = () => { if (S.editing) { const st = styleAt(S.wb, sheet(), S.editing.r, S.editing.c); inp.style.font = cssFont(st, S.zoom); place(); } };
  import('./state.js').then(({ on }) => { on('scroll', follow); on('zoom', follow); });
}
function isLocked(r, c) { const p = sheet().props.protection; if (!p?.on) return false; const st = styleAt(S.wb, sheet(), r, c); return st.locked !== false; }
export { geom, selectCell, extendTo, key };
