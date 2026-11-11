// Εύρεση και αντικατάσταση (Ctrl+F / Ctrl+H) και «Μετάβαση σε ειδικά».
import { S, $, sheet, toast } from './state.js';
import { selectCell, setSelection, currentRegion, lastCell } from './sel.js';
import { activateSheet } from './sheets.js';
import { displayText, render } from './grid.js';
import { styleAt, cssFont } from '../core/styles.js';
import { key, keyRow, keyCol, colName, MAX_ROWS, MAX_COLS } from '../engine/address.js';
import { isErr } from '../engine/values.js';
import { registerMenu } from './menus.js';
import { dialog } from './dialogs.js';

const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
const opt = { within: 'sheet', by: 'rows', look: 'formulas', matchCase: false, whole: false, find: '', repl: '' };
let panel = null;

/** Κείμενο αναζήτησης → RegExp (με τα μπαλαντέρ του Excel: * ? και ~ για κυριολεκτικούς). */
export function makeRegex(text, { matchCase, whole }, global = false) {
  let src = '';
  for (let i = 0; i < text.length; i++) { const ch = text[i]; if (ch === '~' && i + 1 < text.length && '*?~'.includes(text[i + 1])) { src += '\\' + text[++i]; continue; } src += ch === '*' ? '[\\s\\S]*' : ch === '?' ? '[\\s\\S]' : ch.replace(/[.+^${}()|[\]\\]/g, '\\$&'); }
  if (whole) src = '^' + src + '$';
  return new RegExp(src, (matchCase ? '' : 'i') + (global ? 'g' : '') + 'u');
}
/** Το κείμενο ενός κελιού όπως το βλέπει η αναζήτηση. */
function cellText(si, r, c, look) {
  if (look === 'formulas') return S.wb.getInput(si, r, c) ?? '';
  const v = S.wb.getValue(si, r, c); if (v == null) return '';
  const st = styleAt(S.wb, S.wb.sheets[si], r, c); return displayText(v, st, 1e6, cssFont(st)).text ?? '';
}
/** Κελιά υποψήφια, με τη σειρά αναζήτησης. */
function candidates(si, area) {
  const sh = S.wb.sheets[si]; const keys = [];
  const add = (k) => { const r = keyRow(k); const c = keyCol(k); if (!area || area.some((g) => r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2)) keys.push(k); };
  for (const k of sh.cells.keys()) add(k);
  if (opt.look === 'values') for (const k of sh.spill.keys()) if (!sh.cells.has(k)) add(k);
  if (opt.by === 'rows') keys.sort((a, b) => a - b); else keys.sort((a, b) => keyCol(a) - keyCol(b) || keyRow(a) - keyRow(b));
  return keys;
}
/** Περιοχή αναζήτησης: η επιλογή αν είναι πάνω από ένα κελί (όπως στο Excel). */
function area() { const rs = S.sel.ranges; const g = rs[0]; const one = rs.length === 1 && ((g.r1 === g.r2 && g.c1 === g.c2) || sheet().merges.some((m) => m.r1 === g.r1 && m.c1 === g.c1 && m.r2 === g.r2 && m.c2 === g.c2)); return one ? null : rs.map((x) => ({ ...x })); }
function sheetsOrder() { const n = S.wb.sheets.length; const out = []; if (opt.within === 'sheet') return [S.si]; for (let i = 0; i < n; i++) out.push((S.si + i) % n); return out.filter((i) => !S.wb.sheets[i].hidden); }

export function findAll() {
  if (!opt.find) return [];
  const re = makeRegex(opt.find, opt); const ar = area(); const out = [];
  for (const si of sheetsOrder()) for (const k of candidates(si, opt.within === 'sheet' ? ar : null)) { const r = keyRow(k); const c = keyCol(k); const t = cellText(si, r, c, opt.look); if (t !== '' && re.test(t)) { out.push({ si, r, c }); if (out.length >= 100000) return out; } }
  return out;
}
/** Επόμενο (ή προηγούμενο) αποτέλεσμα από το ενεργό κελί. */
export function findNext(back = false) {
  if (!opt.find) return null;
  const all = findAll(); if (!all.length) { status('Δεν βρέθηκαν τα δεδομένα που αναζητάτε.'); return null; }
  const cur = { si: S.si, r: S.sel.r, c: S.sel.c };
  const ord = (x) => [sheetsOrder().indexOf(x.si), ...(opt.by === 'rows' ? [x.r, x.c] : [x.c, x.r])];
  const cmp = (a, b) => { const A = ord(a); const B = ord(b); for (let i = 0; i < 3; i++) if (A[i] !== B[i]) return A[i] - B[i]; return 0; };
  let hit = back ? [...all].reverse().find((x) => cmp(x, cur) < 0) : all.find((x) => cmp(x, cur) > 0);
  if (!hit) hit = back ? all[all.length - 1] : all[0];
  go(hit); status(''); return hit;
}
function go(x) { if (x.si !== S.si) activateSheet(x.si); const ar = area(); if (ar && opt.within === 'sheet') setSelection(ar, x.r, x.c, { keepAnchor: true }); else selectCell(x.r, x.c); }

/** Αντικατάσταση στο ενεργό κελί (αν ταιριάζει) και μετάβαση στο επόμενο. */
export function replaceOne() {
  const re = makeRegex(opt.find, opt); const t = S.wb.getInput(S.si, S.sel.r, S.sel.c) ?? '';
  if (t !== '' && re.test(t)) { const nt = replaceText(t); S.doc.change('Αντικατάσταση', () => S.doc.input(S.si, S.sel.r, S.sel.c, nt)); render(); }
  return findNext();
}
function replaceText(t) { const re = makeRegex(opt.find, opt, !opt.whole); const repl = opt.repl.replace(/\$/g, '$$$$'); return opt.whole ? (re.test(t) ? opt.repl : t) : t.replace(re, repl); }
export function replaceAll() {
  if (!opt.find) return 0;
  const re = makeRegex(opt.find, opt); const ar = area(); let n = 0; const save = opt.look; opt.look = 'formulas';
  const before = { ...S.sel, ranges: S.sel.ranges.map((x) => ({ ...x })) };
  S.doc.change('Αντικατάσταση όλων', () => {
    for (const si of sheetsOrder()) for (const k of candidates(si, opt.within === 'sheet' ? ar : null)) {
      const r = keyRow(k); const c = keyCol(k); const t = S.wb.getInput(si, r, c) ?? ''; if (t === '' || !re.test(t)) continue;
      const nt = replaceText(t); if (nt !== t) { S.doc.input(si, r, c, nt); n++; }
    }
  }, before);
  opt.look = save; render(); return n;
}

/* ---------- πλαίσιο (μη αποκλειστικό, όπως στο Excel) ---------- */
function status(t) { if (panel) panel.querySelector('[data-status]').textContent = t; }
export function openFind(tab = 'find') {
  if (!panel) build();
  panel.hidden = false; setTab(tab);
  const sel = S.wb.getValue(S.si, S.sel.r, S.sel.c); const inp = panel.querySelector('[data-o=find]'); if (!inp.value && typeof sel === 'string' && sel.length < 60) inp.value = sel;
  inp.focus(); inp.select();
}
function setTab(tab) { panel.dataset.tab = tab; panel.querySelectorAll('.fr-tabs button').forEach((b) => b.classList.toggle('on', b.dataset.t === tab)); panel.querySelectorAll('[data-replace]').forEach((x) => { x.hidden = tab !== 'replace'; }); const look = panel.querySelector('[data-o=look]'); if (tab === 'replace') { look.value = 'formulas'; look.disabled = true; opt.look = 'formulas'; } else look.disabled = false; }
function close() { if (panel) panel.hidden = true; $('#cellInput').focus(); }
function build() {
  panel = document.createElement('div'); panel.className = 'fr-panel'; panel.hidden = true;
  panel.innerHTML = `<div class="fr-head"><span>Εύρεση και αντικατάσταση</span><button type="button" data-a="close" title="Κλείσιμο">✕</button></div>
    <div class="fr-tabs"><button type="button" data-t="find">Εύρεση</button><button type="button" data-t="replace">Αντικατάσταση</button></div>
    <div class="fr-body"><label>Εύρεση:<input data-o="find" spellcheck="false"></label><label data-replace>Αντικατάσταση με:<input data-o="repl" spellcheck="false"></label>
      <details class="fr-more"><summary>Επιλογές</summary><div class="fr-opts"><label>Εντός:<select data-o="within"><option value="sheet">Φύλλο</option><option value="book">Βιβλίο εργασίας</option></select></label><label>Αναζήτηση:<select data-o="by"><option value="rows">Κατά γραμμές</option><option value="cols">Κατά στήλες</option></select></label><label>Αναζήτηση σε:<select data-o="look"><option value="formulas">Τύπους</option><option value="values">Τιμές</option></select></label><label><input type="checkbox" data-o="matchCase"> Ταίριασμα πεζών-κεφαλαίων</label><label><input type="checkbox" data-o="whole"> Ταίριασμα ολόκληρου του περιεχομένου</label><div class="fc-note">Μπαλαντέρ: * (οτιδήποτε), ? (ένας χαρακτήρας), ~* για αστερίσκο.</div></div></details>
      <div class="fr-btns"><button type="button" class="pbtn" data-a="all">Εύρεση όλων</button><button type="button" class="pbtn primary" data-a="next">Εύρεση επομένου</button><button type="button" class="pbtn" data-a="rep" data-replace>Αντικατάσταση</button><button type="button" class="pbtn" data-a="repall" data-replace>Αντικατάσταση όλων</button></div>
      <div class="fr-status" data-status></div><div class="fr-results" data-results></div></div>`;
  document.body.appendChild(panel);
  panel.querySelectorAll('[data-o]').forEach((el) => el.addEventListener(el.type === 'checkbox' || el.tagName === 'SELECT' ? 'change' : 'input', () => { const k = el.dataset.o; opt[k] = el.type === 'checkbox' ? el.checked : el.value; }));
  panel.querySelector('.fr-tabs').addEventListener('click', (e) => { const b = e.target.closest('[data-t]'); if (b) setTab(b.dataset.t); });
  const res = panel.querySelector('[data-results]');
  panel.addEventListener('click', (e) => {
    const b = e.target.closest('[data-a]'); if (!b) return; const a = b.dataset.a;
    if (a === 'close') return close();
    if (!opt.find) { status('Γράψε τι θέλεις να βρεις.'); return; }
    if (a === 'next') findNext(e.shiftKey);
    if (a === 'all') { const list = findAll(); status(`Βρέθηκαν ${list.length.toLocaleString('el-GR')} κελιά`); res.innerHTML = list.length ? `<table><thead><tr><th>Φύλλο</th><th>Κελί</th><th>Τιμή</th><th>Τύπος</th></tr></thead><tbody>${list.slice(0, 2000).map((x, i) => { const v = S.wb.getValue(x.si, x.r, x.c); const f = S.wb.getFormula(x.si, x.r, x.c); return `<tr data-i="${i}"><td>${esc(S.wb.sheets[x.si].name)}</td><td>$${colName(x.c)}$${x.r + 1}</td><td>${esc(isErr(v) ? v.code : v ?? '')}</td><td>${esc(f || '')}</td></tr>`; }).join('')}</tbody></table>` : ''; res._list = list; if (list.length) go(list[0]); }
    if (a === 'rep') replaceOne();
    if (a === 'repall') { const n = replaceAll(); res.innerHTML = ''; status(n ? `Ολοκληρώθηκε. Έγιναν ${n.toLocaleString('el-GR')} αντικαταστάσεις.` : 'Δεν βρέθηκαν δεδομένα για αντικατάσταση.'); }
  });
  res.addEventListener('click', (e) => { const tr = e.target.closest('tr[data-i]'); if (tr && res._list) { res.querySelectorAll('tr').forEach((x) => x.classList.toggle('on', x === tr)); go(res._list[+tr.dataset.i]); } });
  panel.addEventListener('keydown', (e) => { if (e.key === 'Escape') { e.preventDefault(); close(); } if (e.key === 'Enter' && e.target.tagName === 'INPUT' && e.target.type !== 'checkbox') { e.preventDefault(); if (!opt.find) return; findNext(e.shiftKey); } });
  // μετακίνηση του πλαισίου από την κεφαλίδα
  const head = panel.querySelector('.fr-head'); head.addEventListener('mousedown', (e) => { if (e.target.closest('button')) return; const r = panel.getBoundingClientRect(); const dx = e.clientX - r.left; const dy = e.clientY - r.top; const mv = (ev) => { panel.style.left = Math.max(0, ev.clientX - dx) + 'px'; panel.style.top = Math.max(0, ev.clientY - dy) + 'px'; panel.style.right = 'auto'; }; const up = () => { removeEventListener('mousemove', mv); removeEventListener('mouseup', up); }; addEventListener('mousemove', mv); addEventListener('mouseup', up); });
}

/* ---------- Μετάβαση σε ειδικά ---------- */
export async function goToSpecial() {
  const r = await dialog({ title: 'Μετάβαση σε ειδικά', body: `<div class="gts">${[['constants', 'Σταθερές'], ['formulas', 'Τύποι'], ['blanks', 'Κενά'], ['region', 'Τρέχουσα περιοχή'], ['last', 'Τελευταίο κελί'], ['cf', 'Μορφοποίηση υπό όρους'], ['merged', 'Συγχωνευμένα κελιά'], ['errors', 'Σφάλματα']].map(([v, l], i) => `<label><input type="radio" name="k" value="${v}"${i === 0 ? ' checked' : ''}> ${l}</label>`).join('')}</div><fieldset style="margin-top:8px"><legend>Για σταθερές/τύπους</legend><label><input type="checkbox" name="num" checked> Αριθμοί</label> <label><input type="checkbox" name="txt" checked> Κείμενο</label> <label><input type="checkbox" name="log" checked> Λογικές</label> <label><input type="checkbox" name="err" checked> Σφάλματα</label></fieldset>` });
  if (!r) return; selectSpecial(r.k, r);
}
export function selectSpecial(kind, o = { num: true, txt: true, log: true, err: true }) {
  const sh = sheet(); const ar = area(); const inArea = (rr, cc) => !ar || ar.some((g) => rr >= g.r1 && rr <= g.r2 && cc >= g.c1 && cc <= g.c2);
  const typeOk = (v) => (typeof v === 'number' ? o.num : typeof v === 'string' ? o.txt : typeof v === 'boolean' ? o.log : isErr(v) ? o.err : false);
  let cells = [];
  if (kind === 'region') { const g = currentRegion(S.sel.r, S.sel.c); return setSelection([g], S.sel.r, S.sel.c, { keepAnchor: true }); }
  if (kind === 'last') { const l = lastCell(); return selectCell(l.r, l.c); }
  if (kind === 'merged') { const list = sh.merges.filter((m) => !ar || ar.some((g) => !(m.r2 < g.r1 || m.r1 > g.r2 || m.c2 < g.c1 || m.c1 > g.c2))); if (!list.length) return toast('Δεν βρέθηκαν κελιά.'); return setSelection(list.map((m) => ({ ...m })), list[0].r1, list[0].c1); }
  if (kind === 'cf') { const rs = sh.cf.flatMap((x) => x.ranges); if (!rs.length) return toast('Δεν βρέθηκαν κελιά.'); return setSelection(rs.map((g) => ({ ...g })), rs[0].r1, rs[0].c1); }
  if (kind === 'blanks') { const u = sh.usedRange(); if (!u) return toast('Δεν βρέθηκαν κελιά.'); const g = ar ? ar[0] : u; for (let rr = g.r1; rr <= Math.min(g.r2, u.r2); rr++) for (let cc = g.c1; cc <= Math.min(g.c2, u.c2); cc++) { if (S.wb.getValue(S.si, rr, cc) == null) cells.push([rr, cc]); if (cells.length > 50000) break; } }
  else for (const [k, x] of sh.cells) { const rr = keyRow(k); const cc = keyCol(k); if (!inArea(rr, cc)) continue; const v = S.wb.getValue(S.si, rr, cc);
    if (kind === 'constants' && x.f == null && v != null && v !== '' && typeOk(v)) cells.push([rr, cc]);
    if (kind === 'formulas' && x.f != null && typeOk(v)) cells.push([rr, cc]);
    if (kind === 'errors' && isErr(v)) cells.push([rr, cc]); }
  if (!cells.length) return toast('Δεν βρέθηκαν κελιά.');
  cells.sort((a, b) => a[0] - b[0] || a[1] - b[1]);
  // συνένωση συνεχόμενων κελιών κάθε γραμμής σε περιοχές
  const ranges = []; for (const [rr, cc] of cells) { const last = ranges[ranges.length - 1]; if (last && last.r1 === rr && last.c2 === cc - 1) last.c2 = cc; else ranges.push({ r1: rr, c1: cc, r2: rr, c2: cc }); }
  setSelection(ranges.slice(0, 20000), ranges[0].r1, ranges[0].c1);
  toast(`Επιλέχθηκαν ${cells.length.toLocaleString('el-GR')} κελιά.`, 1800);
}
registerMenu('findMenu', () => [
  { label: 'Εύρεση…', icon: 'search', kbd: 'Ctrl+F', fn: () => openFind('find') },
  { label: 'Αντικατάσταση…', icon: 'replace', kbd: 'Ctrl+H', fn: () => openFind('replace') },
  { label: 'Μετάβαση σε…', icon: 'corner-down-right', kbd: 'F5', cmd: 'goTo' },
  { label: 'Μετάβαση σε ειδικά…', fn: goToSpecial },
  '-',
  { label: 'Τύποι', fn: () => selectSpecial('formulas') }, { label: 'Σταθερές', fn: () => selectSpecial('constants') },
  { label: 'Μορφοποίηση υπό όρους', fn: () => selectSpecial('cf') },
]);
void MAX_ROWS; void MAX_COLS; void key;
