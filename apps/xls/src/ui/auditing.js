// Τύποι και προβολή, όπως στο Excel: βιβλιοθήκη συναρτήσεων ανά κατηγορία, εντοπισμός προηγούμενων/εξαρτημένων (βέλη),
// έλεγχος σφαλμάτων, επιλογές υπολογισμού, εμφάνιση τύπων, γραμμές πλέγματος/επικεφαλίδες/γραμμή τύπων,
// σύνδεσμοι σε κελιά (εισαγωγή, άνοιγμα με Ctrl+κλικ, επεξεργασία, κατάργηση) και σύμβολα.
import { S, sheet, commands, on, emit, toast } from './state.js';
const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
import { render, onPaneDraw } from './grid.js';
import { registerMenu } from './menus.js';
import { dialog } from './dialogs.js';
import { selectCell } from './sel.js';
import { startEdit } from './editor.js';
import { applyStyle } from './actions.js';
import { CATS } from './fninfo.js';
import { key, keyRow, keyCol, colName, MAX_ROWS, MAX_COLS } from '../engine/address.js';
import { XErr } from '../engine/values.js';
import { safeParse } from '../engine/workbook.js';

const MAXR = MAX_ROWS * MAX_COLS;
const fidOf = (si, r, c) => si * MAXR + key(r, c);
const sheetOf = (f) => Math.floor(f / MAXR); const kOf = (f) => f % MAXR;
const A1 = (r, c) => `${colName(c)}${r + 1}`;
const isErr = (v) => v instanceof XErr;
const errText = (v) => String(v?.code || v);

/* ---------- βέλη εντοπισμού ---------- */
S.arrows = []; // [{ si, from: {r1,c1,r2,c2}, to: {r,c}, ext }]
function addArrow(a) { if (!S.arrows.some((x) => x.si === a.si && x.to.r === a.to.r && x.to.c === a.to.c && x.from.r1 === a.from.r1 && x.from.c1 === a.from.c1 && x.from.r2 === a.from.r2 && x.from.c2 === a.from.c2)) S.arrows.push(a); }
function tracePrecedents() {
  const { r, c } = S.sel; const wb = S.wb; const areas = wb.prec?.get(fidOf(S.si, r, c));
  if (!areas) { toast('Το επιλεγμένο κελί δεν περιέχει τύπο με αναφορές σε άλλα κελιά.'); return; }
  let n = 0; let ext = 0;
  for (const g of areas) { if (g.si !== S.si) { ext++; addArrow({ si: S.si, from: { r1: r, c1: c, r2: r, c2: c }, to: { r, c }, ext: wb.sheets[g.si]?.name }); continue; } addArrow({ si: S.si, from: { r1: g.r1, c1: g.c1, r2: g.r2, c2: g.c2 }, to: { r, c } }); n++; }
  if (!n && !ext) toast('Ο τύπος δεν αναφέρεται σε κελιά.'); else if (ext) toast(`Ο τύπος αναφέρεται και σε άλλο φύλλο (${[...new Set(areas.filter((g) => g.si !== S.si).map((g) => wb.sheets[g.si]?.name))].join(', ')}).`);
  render();
}
function traceDependents() {
  const { r, c } = S.sel; const deps = S.wb.directDependents(S.si, r, c, r, c);
  if (!deps.size) { toast('Κανένας τύπος δεν αναφέρεται στο επιλεγμένο κελί.'); return; }
  let other = 0;
  for (const f of deps) { if (sheetOf(f) !== S.si) { other++; continue; } const k = kOf(f); addArrow({ si: S.si, from: { r1: r, c1: c, r2: r, c2: c }, to: { r: keyRow(k), c: keyCol(k) } }); }
  if (other) toast(`${other} ${other === 1 ? 'τύπος σε άλλο φύλλο εξαρτάται' : 'τύποι σε άλλα φύλλα εξαρτώνται'} από αυτό το κελί.`);
  render();
}
function removeArrows() { S.arrows = []; render(); }
onPaneDraw(({ ctx, z, rectIn }) => {
  if (!S.arrows?.length) return;
  ctx.save(); ctx.strokeStyle = '#2f62c9'; ctx.fillStyle = '#2f62c9'; ctx.lineWidth = Math.max(1, 1.4 * z);
  for (const a of S.arrows) {
    if (a.si !== S.si) continue;
    const to = rectIn(a.to.r, a.to.c, a.to.r, a.to.c); const from = rectIn(a.from.r1, a.from.c1, a.from.r2, a.from.c2); if (!to || !from) continue;
    const multi = a.from.r1 !== a.from.r2 || a.from.c1 !== a.from.c2;
    if (multi) ctx.strokeRect(from.x + 1, from.y + 1, from.w - 2, from.h - 2);
    const x1 = multi ? from.x + Math.min(from.w, 40 * z) / 2 : from.x + from.w / 2; const y1 = multi ? from.y + Math.min(from.h, 20 * z) / 2 : from.y + from.h / 2;
    const x2 = to.x + Math.min(to.w / 2, 12 * z); const y2 = to.y + to.h / 2;
    if (a.ext) { // αναφορά σε άλλο φύλλο: σύμβολο φύλλου με διακεκομμένο βέλος
      ctx.setLineDash([4, 3]); const sx = x2 - 46 * z; const sy = y2 - 30 * z; ctx.beginPath(); ctx.moveTo(sx + 8 * z, sy + 8 * z); ctx.lineTo(x2, y2); ctx.stroke(); ctx.setLineDash([]); ctx.strokeRect(sx, sy, 16 * z, 12 * z); continue;
    }
    ctx.beginPath(); ctx.arc(x1, y1, 2.5 * z, 0, Math.PI * 2); ctx.fill();
    ctx.beginPath(); ctx.moveTo(x1, y1); ctx.lineTo(x2, y2); ctx.stroke();
    const ang = Math.atan2(y2 - y1, x2 - x1); const L = 8 * z;
    ctx.beginPath(); ctx.moveTo(x2, y2); ctx.lineTo(x2 - L * Math.cos(ang - 0.4), y2 - L * Math.sin(ang - 0.4)); ctx.lineTo(x2 - L * Math.cos(ang + 0.4), y2 - L * Math.sin(ang + 0.4)); ctx.closePath(); ctx.fill();
  }
  ctx.restore();
});
on('changed', () => { if (S.arrows?.length) { S.arrows = []; } });

/* ---------- έλεγχος σφαλμάτων ---------- */
async function errorCheck() {
  const sh = sheet(); const list = [];
  for (const [k, cell] of sh.cells) { if (cell.f == null) continue; const r = keyRow(k); const c = keyCol(k); const v = S.wb.getValue(S.si, r, c); if (isErr(v)) list.push({ r, c, v: errText(v), f: S.wb.getInput(S.si, r, c) }); }
  list.sort((a, b) => a.r - b.r || a.c - b.c);
  if (!list.length) { await dialog({ title: 'Έλεγχος σφαλμάτων', body: '<p>Ο έλεγχος σφαλμάτων ολοκληρώθηκε για όλο το φύλλο. Δεν βρέθηκαν σφάλματα.</p>', ok: 'OK', cancel: null }); return; }
  const HELP = { '#DIV/0!': 'Διαίρεση με το μηδέν ή με κενό κελί.', '#N/A': 'Η τιμή δεν είναι διαθέσιμη (π.χ. δεν βρέθηκε σε αναζήτηση).', '#NAME?': 'Άγνωστο όνομα συνάρτησης ή περιοχής.', '#REF!': 'Μη έγκυρη αναφορά κελιού (π.χ. διαγράφηκε).', '#VALUE!': 'Λάθος τύπος τιμής (π.χ. κείμενο αντί για αριθμό).', '#NUM!': 'Μη έγκυρη αριθμητική τιμή.', '#NULL!': 'Οι περιοχές δεν τέμνονται.', '#SPILL!': 'Η περιοχή εκχείλισης δεν είναι κενή.' };
  await dialog({ title: `Έλεγχος σφαλμάτων — ${list.length} ${list.length === 1 ? 'σφάλμα' : 'σφάλματα'}`, width: '560px', ok: null, cancel: 'Κλείσιμο',
    body: `<div class="err-list">${list.map((x, i) => `<div class="err-row" data-i="${i}"><b>${A1(x.r, x.c)}</b><code>${esc(x.f)}</code><span class="err-v">${esc(x.v)}</span><small>${esc(HELP[x.v] || 'Σφάλμα στον τύπο.')}</small></div>`).join('')}</div><p class="fc-note">Κάντε κλικ σε ένα σφάλμα για να μεταβείτε στο κελί.</p>`,
    onOpen: (d) => { d.querySelectorAll('.err-row').forEach((el) => { el.onclick = () => { const x = list[+el.dataset.i]; selectCell(x.r, x.c); d.querySelectorAll('.err-row').forEach((y) => y.classList.toggle('on', y === el)); }; }); } });
}

/* ---------- αξιολόγηση τύπου (βήμα-βήμα) ---------- */
async function evaluateFormula() {
  const { r, c } = S.sel; const f = S.wb.getInput(S.si, r, c);
  if (!f.startsWith('=')) { toast('Το επιλεγμένο κελί δεν περιέχει τύπο.'); return; }
  // κάθε βήμα αντικαθιστά την πρώτη αναφορά ή την πιο εσωτερική συνάρτηση με την τιμή της
  const fmt = (v) => (typeof v === 'string' ? JSON.stringify(v) : v === true ? 'TRUE' : v === false ? 'FALSE' : v == null ? '0' : isErr(v) ? errText(v) : Array.isArray(v) ? '{…}' : String(v));
  const evalExpr = (expr) => { try { const ast = safeParse(expr.slice(1)); if (ast instanceof XErr) return undefined; let v = S.wb.ev.evalFormula(ast, S.si, r, c); if (v && typeof v === 'object' && v.constructor?.name === 'XRef') v = S.wb.ev.deref(v); if (Array.isArray(v) && v.length === 1 && Array.isArray(v[0]) && v[0].length === 1) v = v[0][0]; return v; } catch (e) { return e instanceof XErr ? e : undefined; } };
  const steps = [f]; let cur = f.slice(1);
  for (let guard = 0; guard < 40; guard++) {
    const ref = cur.match(/(?<![A-Za-z_\d."'])(?:'[^']+'!|[A-Za-zΑ-Ωα-ω_][\w.]*!)?\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?(?![\w(])/);
    const call = [...cur.matchAll(/[A-Z][A-Z0-9.]*\(([^()]*)\)/g)].at(-1);
    let target = null;
    if (ref && !/:/.test(ref[0])) target = { s: ref.index, e: ref.index + ref[0].length };
    else if (call) target = { s: call.index, e: call.index + call[0].length };
    else if (ref) target = { s: ref.index, e: ref.index + ref[0].length };
    if (!target) break;
    const v = evalExpr('=' + cur.slice(target.s, target.e)); if (v === undefined) break;
    cur = cur.slice(0, target.s) + fmt(v) + cur.slice(target.e); steps.push('=' + cur);
  }
  const final = S.wb.getValue(S.si, r, c); if (steps.at(-1) !== '=' + fmt(final)) steps.push('= ' + fmt(final));
  let i = 0;
  await dialog({ title: `Αξιολόγηση τύπου — ${A1(r, c)}`, width: '600px', ok: null, cancel: 'Κλείσιμο',
    body: `<div class="fc-lbl">Αξιολόγηση:</div><div class="eval-box" id="evBox"></div><div class="eval-steps" id="evN"></div><div class="cf-row"><button type="button" class="pbtn" id="evPrev">Προηγούμενο</button><button type="button" class="pbtn primary" id="evNext">Αξιολόγηση</button><button type="button" class="pbtn" id="evAll">Όλα τα βήματα</button></div>`,
    onOpen: (d) => {
      const show = () => { d.querySelector('#evBox').textContent = steps[i]; d.querySelector('#evN').textContent = `Βήμα ${i + 1} από ${steps.length}`; d.querySelector('#evNext').disabled = i >= steps.length - 1; d.querySelector('#evPrev').disabled = i === 0; };
      d.querySelector('#evNext').onclick = () => { i = Math.min(steps.length - 1, i + 1); show(); };
      d.querySelector('#evPrev').onclick = () => { i = Math.max(0, i - 1); show(); };
      d.querySelector('#evAll').onclick = () => { d.querySelector('#evBox').innerHTML = steps.map((x) => `<div>${esc(x)}</div>`).join(''); };
      show();
    } });
}

/* ---------- βιβλιοθήκη συναρτήσεων ---------- */
const RECENT = () => { try { return JSON.parse(localStorage.getItem('xls.recentFns') || '[]'); } catch { return []; } };
export function insertFn(name) {
  localStorage.setItem('xls.recentFns', JSON.stringify([name, ...RECENT().filter((n) => n !== name)].slice(0, 10)));
  const cur = S.wb.getInput(S.si, S.sel.r, S.sel.c);
  if (cur.startsWith('=')) startEdit({ text: cur.replace(/\)?$/, '') + (cur.length > 1 ? '+' : '') + name + '()', caret: cur.length + name.length + 1 });
  else startEdit({ replace: true, text: `=${name}()`, caret: name.length + 2 });
}
const fnsOf = (cat) => [...new Set([...S.wb.functions.values()])].filter((d) => (d.cat || 'other') === cat).map((d) => d.name).sort((a, b) => a.localeCompare(b));
const fnMenu = (cat) => () => { const list = fnsOf(cat); return list.length ? [{ header: CATS[cat] }, ...list.map((n) => ({ label: n, fn: () => insertFn(n) })), '-', { label: 'Εισαγωγή συνάρτησης…', icon: 'function-square', cmd: 'insertFunction' }] : [{ label: 'Καμία συνάρτηση', disabled: true }]; };
for (const cat of ['financial', 'logical', 'text', 'date', 'lookup', 'math', 'stats', 'engineering', 'info', 'database']) registerMenu(`fn_${cat}`, fnMenu(cat));
registerMenu('fnRecent', () => { const r = RECENT(); return r.length ? [{ header: 'Χρησιμοποιήθηκαν πρόσφατα' }, ...r.map((n) => ({ label: n, fn: () => insertFn(n) }))] : [{ label: 'Δεν υπάρχουν ακόμα', disabled: true }]; });
registerMenu('fnMore', () => ['stats', 'engineering', 'info', 'database'].map((cat) => ({ label: CATS[cat], sub: fnMenu(cat) })));

/* ---------- σύνδεσμοι ---------- */
const linkAt = (r, c, sh = sheet()) => sh.props.links?.find((l) => l.r === r && l.c === c) || null;
function setLinks(label, fn) { S.doc.part(label, S.si, 'props', () => { const sh = sheet(); const list = [...(sh.props.links || [])]; fn(list); sh.props.links = list.length ? list : undefined; }); emit('changed'); render(); }
async function insertLink() {
  const { r, c } = S.sel; const cur = linkAt(r, c); const shown = S.wb.getInput(S.si, r, c);
  const places = S.wb.sheets.map((s) => s.name);
  const res = await dialog({ title: cur ? 'Επεξεργασία συνδέσμου' : 'Εισαγωγή συνδέσμου', width: '500px', ok: 'OK',
    body: `<label>Κείμενο προς εμφάνιση:<input name="text" value="${esc(shown && !shown.startsWith('=') ? shown : '')}"></label>
      <div class="cf-row"><label class="rad"><input type="radio" name="kind" value="url" ${!cur || !cur.target.startsWith('#') ? 'checked' : ''}> Ιστοσελίδα ή email</label><label class="rad"><input type="radio" name="kind" value="place" ${cur?.target.startsWith('#') ? 'checked' : ''}> Θέση σε αυτό το βιβλίο</label></div>
      <label>Διεύθυνση:<input name="url" placeholder="https://…" value="${esc(cur && !cur.target.startsWith('#') ? cur.target : '')}"></label>
      <div class="cf-row"><label>Φύλλο:<select name="sheet">${places.map((n) => `<option${cur?.target.startsWith('#') && cur.target.includes(n) ? ' selected' : ''}>${esc(n)}</option>`).join('')}</select></label><label>Κελί:<input name="cell" value="A1" style="width:80px"></label></div>
      <label>Συμβουλή οθόνης:<input name="tip" value="${esc(cur?.tip || '')}"></label>` });
  if (!res) return;
  let target;
  if (res.kind === 'place') target = `#'${String(res.sheet).replace(/'/g, "''")}'!${String(res.cell || 'A1').toUpperCase().replace(/[^A-Z0-9$:]/g, '') || 'A1'}`;
  else { let u = String(res.url || '').trim(); if (!u) { toast('Δεν δόθηκε διεύθυνση.'); return; } if (!/^(https?:|mailto:|ftp:)/i.test(u)) u = /@/.test(u) && !/\//.test(u) ? 'mailto:' + u : 'https://' + u; target = u; }
  const text = String(res.text || '').trim() || (target.startsWith('#') ? target.slice(1) : target.replace(/^mailto:/, ''));
  S.doc.change(cur ? 'Επεξεργασία συνδέσμου' : 'Εισαγωγή συνδέσμου', () => {
    if (!shown || shown !== text) S.doc.input(S.si, r, c, text);
    S.doc.capturePart(S.si, 'props'); const sh = sheet(); const list = (sh.props.links || []).filter((l) => !(l.r === r && l.c === c)); list.push({ r, c, target, tip: res.tip || undefined }); sh.props.links = list;
    if (!cur) applyStyle({ font: { color: '#0563C1', u: true } }, [[r, c]]); // στην ίδια αναίρεση
  });
  emit('changed'); render();
}
function removeLink() { const { r, c } = S.sel; if (!linkAt(r, c)) { toast('Το κελί δεν έχει σύνδεσμο.'); return; } S.doc.change('Κατάργηση συνδέσμου', () => { setLinks('Κατάργηση συνδέσμου', (l) => { const i = l.findIndex((x) => x.r === r && x.c === c); l.splice(i, 1); }); applyStyle({ font: { color: null, u: null } }, [[r, c]]); }); }
async function openLink(l) {
  if (!l) return;
  if (l.target.startsWith('#')) {
    const m = l.target.slice(1).match(/^(?:'((?:[^']|'')+)'|([^!]+))!\$?([A-Z]+)\$?(\d+)/); if (!m) return;
    const name = (m[1] || m[2]).replace(/''/g, "'"); const si = S.wb.sheets.findIndex((s) => s.name === name); if (si < 0) { toast('Το φύλλο δεν βρέθηκε.'); return; }
    const c = m[3].split('').reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1; commands.activateSheet?.(si); selectCell(+m[4] - 1, c); return;
  }
  if (!/^(https?:|mailto:|ftp:)/i.test(l.target)) return;
  if (window.__TAURI_INTERNALS__) { const { openUrl } = await import('@tauri-apps/plugin-opener'); openUrl(l.target); } else window.open(l.target, '_blank', 'noopener');
}
// Ctrl+κλικ σε κελί με σύνδεσμο: άνοιγμα (όπως στο Excel όταν ο σύνδεσμος δεν ανοίγει με απλό κλικ)
document.addEventListener('mousedown', (e) => {
  if (!(e.ctrlKey || e.metaKey) || e.button !== 0 || !e.target.closest?.('#gridWrap')) return;
  setTimeout(() => { const l = linkAt(S.sel.r, S.sel.c); if (l) openLink(l); }, 0);
}, true);
export const cellLink = (r, c) => linkAt(r, c);

/* ---------- σύμβολα ---------- */
const SYMBOLS = '€ £ $ ¥ © ® ™ ° ± × ÷ ≠ ≈ ≤ ≥ ∞ √ ∑ ∏ π Ω µ α β γ δ Δ ‰ ½ ¼ ¾ ² ³ → ← ↑ ↓ ✓ ✗ • … § ¶ ★'.split(' ');
registerMenu('symbolMenu', () => [{ header: 'Σύμβολα' }, { grid: SYMBOLS.map((s) => ({ html: `<span style="font-size:15px">${s}</span>`, title: s, fn: () => insertSymbol(s) })), cols: 10 }]);
function insertSymbol(s) { const cur = S.wb.getInput(S.si, S.sel.r, S.sel.c); startEdit({ text: (cur.startsWith('=') ? '' : cur) + s, caret: (cur.startsWith('=') ? 0 : cur.length) + s.length }); }

Object.assign(commands, {
  tracePrecedents, traceDependents, removeArrows, errorCheck, evaluateFormula,
  insertLink, removeLink, editLink: insertLink, openLink: () => openLink(linkAt(S.sel.r, S.sel.c)),
  calcSheet: () => commands.calcNow?.(),
});
on('selection', () => { const l = linkAt(S.sel.r, S.sel.c); const st = document.getElementById('stMode'); if (st && l) st.title = l.target; });
void A1;
