// Συμπλήρωση με Flash (Ctrl+E), Πίνακας δεδομένων, Διαχείριση σεναρίων.
import { S, $, sheet, toast, emit, on, commands, lastRange } from './state.js';
import { render } from './grid.js';
import { dialog } from './dialogs.js';
import { currentRegion, selectRange } from './sel.js';
import { denied, lockedIn } from './guard.js';
import { learn } from '../core/flashfill.js';
import { computeTables, resultArea, MAX_CELLS } from '../core/datatable.js';
import { format as fmtValue } from '../engine/numfmt.js';
import { colName, parseA1, parseRange, key, quoteSheet } from '../engine/address.js';
import { registerMenu } from './menus.js';
import { refOf } from './whatif.js';
import { workbookToJSON } from '../core/serialize.js';
import { activateSheet } from './sheets.js';

const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
const snapSel = () => ({ ...S.sel, ranges: S.sel.ranges.map((x) => ({ ...x })) });
const text = (si, r, c) => { const v = S.wb.getValue(si, r, c); if (v == null) return null; if (typeof v === 'number') { const cell = S.wb.sheets[si].cell(r, c); return fmtValue(v, S.wb.styles[cell?.s || 0]?.numFmt || 'General').text; } if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE'; return typeof v === 'object' ? null : String(v); };
const ro = () => { if (S.doc.readOnly) { S.doc.onBlocked?.(); return true; } return false; };

/* =================== Συμπλήρωση με Flash =================== */
export function flashFill() {
  if (ro() || S.editing) return; const si = S.si; const c = S.sel.c; const sh = sheet();
  // περιοχή: η τρέχουσα περιοχή γύρω από το ενεργό κελί ή από το διπλανό αριστερά
  let g = currentRegion(S.sel.r, c); if (g.c1 === g.c2 && c > 0) g = currentRegion(S.sel.r, c - 1);
  const u = sh.usedRange(); if (!u) return toast('Δεν υπάρχουν δεδομένα για τη Συμπλήρωση με Flash.');
  g = { r1: Math.max(g.r1, u.r1), c1: Math.max(0, Math.min(g.c1, c - 1)), r2: Math.min(Math.max(g.r2, S.sel.r), u.r2), c2: Math.max(g.c2, c) };
  const srcCols = []; for (let cc = g.c1; cc <= g.c2; cc++) if (cc !== c) srcCols.push(cc);
  if (!srcCols.length) return toast('Η Συμπλήρωση με Flash χρειάζεται δεδομένα σε διπλανή στήλη.');
  // παράλειψη γραμμής κεφαλίδων: αν η πρώτη γραμμή έχει κείμενο και στη στήλη-στόχο και είναι διαφορετικού τύπου
  const rows = []; for (let r = g.r1; r <= g.r2; r++) { const src = srcCols.map((cc) => text(si, r, cc)); if (src.every((x) => x == null || x === '')) continue; rows.push({ r, src, out: text(si, r, c) }); }
  const ex = rows.filter((x) => x.out != null && x.out !== ''); if (!ex.length) return toast('Πληκτρολόγησε πρώτα ένα ή δύο παραδείγματα στη στήλη και πάτησε ξανά Ctrl+E.');
  let res = learn(rows); if (!res && ex.length > 1) { res = learn(rows.slice(1)); if (res) rows.shift(); } // ίσως η πρώτη γραμμή είναι κεφαλίδα
  if (!res) return toast('Η Συμπλήρωση με Flash δεν βρήκε μοτίβο. Δώσε περισσότερα παραδείγματα.', 4000);
  const fill = rows.map((x, i) => [x, res.values[i]]).filter(([x, v]) => (x.out == null || x.out === '') && v != null);
  if (!fill.length) return toast('Δεν υπάρχουν κενά κελιά για συμπλήρωση.');
  if (lockedIn([{ r1: fill[0][0].r, c1: c, r2: fill.at(-1)[0].r, c2: c }])) return;
  S.doc.change('Συμπλήρωση με Flash', () => { for (const [x, v] of fill) S.doc.input(si, x.r, c, /^[=+\-@]/.test(v) || /^\d/.test(v) && /^0\d/.test(v) ? "'" + v : v); }, snapSel());
  emit('changed'); render(); selectRange(fill[0][0].r, c, fill.at(-1)[0].r, c);
  toast(`Η Συμπλήρωση με Flash συμπλήρωσε ${fill.length} ${fill.length === 1 ? 'κελί' : 'κελιά'}. (Ctrl+Z για αναίρεση)`, 3000);
}
document.addEventListener('keydown', (e) => { if ((e.ctrlKey || e.metaKey) && !e.shiftKey && !e.altKey && e.key.toLowerCase() === 'e' && !S.editing && !document.querySelector('dialog[open]') && document.activeElement?.id === 'cellInput') { e.preventDefault(); e.stopImmediatePropagation(); flashFill(); } }, true);

/* =================== Πίνακας δεδομένων =================== */
const absA1 = (t) => { const p = parseA1(String(t || '').trim().replace(/\$/g, '').toUpperCase()); return p ? `$${colName(p.c)}$${p.r + 1}` : null; };
async function dataTableDialog() {
  if (ro() || denied('editObjects')) return; const g = lastRange();
  if (g.r2 - g.r1 < 1 || g.c2 - g.c1 < 1) return toast('Επίλεξε όλη την περιοχή του πίνακα: τις τιμές εισόδου, τους τύπους και τα κελιά των αποτελεσμάτων.');
  if ((g.r2 - g.r1) * (g.c2 - g.c1) > MAX_CELLS) return toast(`Ο πίνακας δεδομένων μπορεί να έχει έως ${MAX_CELLS.toLocaleString('el-GR')} κελιά αποτελεσμάτων.`);
  const r = await dialog({ title: 'Πίνακας δεδομένων', body: '<label class="fld">Κελί εισόδου γραμμής:<input name="row" placeholder="π.χ. $B$1"></label><label class="fld">Κελί εισόδου στήλης:<input name="col" placeholder="π.χ. $B$2"></label><div class="fc-note" style="max-width:340px">Μία είσοδος σε στήλη: οι τιμές είναι στην πρώτη στήλη και οι τύποι στην πρώτη γραμμή. Μία είσοδος σε γραμμή: το αντίστροφο. Δύο είσοδοι: ο τύπος είναι στο πάνω αριστερό κελί.</div>' });
  if (!r) return; const row = r.row.trim() ? absA1(r.row) : null; const col = r.col.trim() ? absA1(r.col) : null;
  if ((r.row.trim() && !row) || (r.col.trim() && !col)) return toast('Το κελί εισόδου πρέπει να είναι αναφορά σε ένα κελί του ίδιου φύλλου.');
  if (!row && !col) return toast('Συμπλήρωσε τουλάχιστον ένα κελί εισόδου.');
  for (const p of [row, col].filter(Boolean).map((x) => parseA1(x.replace(/\$/g, '')))) if (p.r >= g.r1 && p.r <= g.r2 && p.c >= g.c1 && p.c <= g.c2) return toast('Το κελί εισόδου δεν μπορεί να βρίσκεται μέσα στον πίνακα.');
  const t = { id: 'dt' + Date.now().toString(36), r1: g.r1, c1: g.c1, r2: g.r2, c2: g.c2, row, col };
  S.doc.structural('Πίνακας δεδομένων', () => { const sh = sheet(); const A = resultArea(t); sh.props.dataTables = [...(sh.props.dataTables || []).filter((x) => !(x.r1 <= A.r2 && x.r2 >= A.r1 && x.c1 <= A.c2 && x.c2 >= A.c1)), t]; computeTables(S.wb, S.si); }, snapSel());
  emit('changed'); render();
}
// επανυπολογισμός μετά από αλλαγές (αν ο υπολογισμός είναι αυτόματος)
let dtT = 0; let busy = false;
function scheduleTables() { if (busy) return; clearTimeout(dtT); dtT = setTimeout(() => { if (!S.wb || S.wb.props.calcMode === 'manual' || S.wb.props.calcMode === 'autoNoTable') return; busy = true; try { let n = 0; S.wb.sheets.forEach((sh, si) => { if (sh.props.dataTables?.length) n += computeTables(S.wb, si); }); if (n) render(); } finally { busy = false; } }, 250); }
on('changed', scheduleTables); on('sheetChanged', scheduleTables);
// διαγραφή πίνακα δεδομένων όταν διαγράφεται όλη η περιοχή αποτελεσμάτων
export function cleanupTables() { S.wb.sheets.forEach((sh) => { if (!sh.props.dataTables?.length) return; sh.props.dataTables = sh.props.dataTables.filter((t) => { const A = resultArea(t); for (let r = A.r1; r <= A.r2; r++) for (let c = A.c1; c <= A.c2; c++) if (sh.cell(r, c)?.dt === t.id) return true; return false; }); }); }

/* =================== Σενάρια =================== */
// sheet.props.scenarios: [{ name, cells: '$B$1:$B$3,$D$2', values: [..], comment, user, hidden, locked }]
const cellsOfRef = (txt) => { const out = []; for (const part of String(txt).split(/[,;]/).map((x) => x.trim()).filter(Boolean)) { const g = parseRange(part.replace(/\$/g, '').toUpperCase()); if (!g) return null; for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) out.push({ r, c }); } return out; };
const userName = () => { try { return localStorage.getItem('xls.user') || S.osUser || 'Χρήστης'; } catch { return 'Χρήστης'; } };
async function scenarioEdit(cur) {
  const sel = S.sel.ranges.map((g) => `$${colName(g.c1)}$${g.r1 + 1}${g.r1 !== g.r2 || g.c1 !== g.c2 ? `:$${colName(g.c2)}$${g.r2 + 1}` : ''}`).join(',');
  const r = await dialog({ title: cur ? 'Επεξεργασία σεναρίου' : 'Προσθήκη σεναρίου', body: `<label class="fld">Όνομα σεναρίου:<input name="name" value="${esc(cur?.name || '')}"></label><label class="fld">Κελιά μεταβλητών:<input name="cells" value="${esc(cur?.cells || sel)}"></label><label class="fld">Σχόλιο:<textarea name="comment" rows="3">${esc(cur?.comment ?? `Δημιουργήθηκε από ${userName()} στις ${new Date().toLocaleDateString('el-GR')}`)}</textarea></label><label class="rad"><input type="checkbox" name="locked"${cur?.locked !== false ? ' checked' : ''}> Αποτροπή αλλαγών</label><label class="rad"><input type="checkbox" name="hidden"${cur?.hidden ? ' checked' : ''}> Απόκρυψη</label>` });
  if (!r) return null; if (!r.name.trim()) { toast('Δώσε όνομα στο σενάριο.'); return null; }
  const cells = cellsOfRef(r.cells); if (!cells?.length) { toast('Μη έγκυρη αναφορά κελιών μεταβλητών.'); return null; } if (cells.length > 32) { toast('Ένα σενάριο μπορεί να έχει έως 32 κελιά μεταβλητών.'); return null; }
  if (cells.some(({ r: rr, c }) => sheet().cell(rr, c)?.f != null)) toast('Προσοχή: κάποια κελιά μεταβλητών περιέχουν τύπους· θα αντικατασταθούν από σταθερές τιμές όταν εμφανίζεται το σενάριο.', 4500);
  const vals = await dialog({ title: 'Τιμές σεναρίου', body: `<div class="fc-note">Εισαγάγετε τιμές για καθένα από τα κελιά μεταβλητών.</div>${cells.map((p, i) => `<label class="fld">${i + 1}: $${colName(p.c)}$${p.r + 1}<input name="v${i}" value="${esc(cur && cur.cells === r.cells ? cur.values[i] ?? '' : S.wb.getInput(S.si, p.r, p.c))}"></label>`).join('')}` });
  if (!vals) return null;
  return { name: r.name.trim(), cells: r.cells.trim(), values: cells.map((_, i) => vals['v' + i]), comment: r.comment, user: userName(), locked: r.locked, hidden: r.hidden };
}
function showScenario(sc) {
  const cells = cellsOfRef(sc.cells); if (!cells) return toast('Μη έγκυρο σενάριο.');
  S.doc.change(`Εμφάνιση σεναρίου «${sc.name}»`, () => cells.forEach((p, i) => S.doc.input(S.si, p.r, p.c, sc.values[i] ?? '')), snapSel());
  sheet().props.scenarioShown = sc.name; emit('changed'); render();
}
async function scenarioManager() {
  if (ro()) return; const sh = sheet(); const list = () => sh.props.scenarios || [];
  let cur = 0; let action = null;
  const draw = (d) => { const L = d.querySelector('.sc-list'); L.innerHTML = list().length ? list().map((s, i) => `<div data-i="${i}" class="${i === cur ? 'on' : ''}">${esc(s.name)}</div>`).join('') : '<div class="fc-note" style="padding:8px">Δεν υπάρχουν σενάρια. Πατήστε «Προσθήκη» για να δημιουργήσετε ένα.</div>'; const s = list()[cur]; d.querySelector('.sc-info').innerHTML = s ? `<div><b>Κελιά μεταβλητών:</b> ${esc(s.cells)}</div><div><b>Σχόλιο:</b> ${esc(s.comment || '')}</div>` : ''; };
  const r = await dialog({ title: 'Διαχείριση σεναρίων', width: '480px', ok: 'Εμφάνιση', cancel: 'Κλείσιμο', body: `<div class="sc-wrap"><div class="sc-list solver-list"></div><div class="solver-btns"><button type="button" class="pbtn" data-a="add">Προσθήκη…</button><button type="button" class="pbtn" data-a="del">Διαγραφή</button><button type="button" class="pbtn" data-a="edit">Επεξεργασία…</button><button type="button" class="pbtn" data-a="merge">Συγχώνευση…</button><button type="button" class="pbtn" data-a="summary">Σύνοψη…</button></div></div><div class="sc-info fc-note"></div>`,
    onOpen: (d) => {
      draw(d); d.querySelector('.sc-list').addEventListener('mousedown', (e) => { const x = e.target.closest('[data-i]'); if (x) { cur = +x.dataset.i; draw(d); } });
      d.querySelector('.sc-list').addEventListener('dblclick', () => d.querySelector('.pbtn.primary').click());
      d.querySelectorAll('[data-a]').forEach((b) => b.addEventListener('click', async () => {
        const a = b.dataset.a;
        if (a === 'del') { if (!list()[cur]) return; S.doc.part('Διαγραφή σεναρίου', S.si, 'props', () => { sh.props.scenarios = list().filter((_, i) => i !== cur); }); cur = Math.max(0, cur - 1); draw(d); return; }
        if (a === 'merge') { const others = S.wb.sheets.filter((x) => x !== sh && x.props.scenarios?.length); if (!others.length) return toast('Δεν υπάρχουν σενάρια σε άλλα φύλλα.'); const n = others.reduce((s, x) => s + x.props.scenarios.length, 0); S.doc.part('Συγχώνευση σεναρίων', S.si, 'props', () => { const have = new Set(list().map((x) => x.name)); sh.props.scenarios = [...list(), ...others.flatMap((x) => x.props.scenarios.map((s) => ({ ...s, name: have.has(s.name) ? `${s.name} (${x.name})` : s.name })))]; }); toast(`Συγχωνεύτηκαν ${n} σενάρια.`); draw(d); return; }
        action = a; d.close();
      }));
    } });
  if (r) { const s = list()[cur]; if (s) showScenario(s); return; }
  if (action === 'add' || action === 'edit') { const old = action === 'edit' ? list()[cur] : null; if (action === 'edit' && !old) return scenarioManager(); const sc = await scenarioEdit(old); if (sc) { if (list().some((x, i) => x.name === sc.name && (action === 'add' || i !== cur))) { toast('Υπάρχει ήδη σενάριο με αυτό το όνομα.'); } else S.doc.part(action === 'add' ? 'Προσθήκη σεναρίου' : 'Επεξεργασία σεναρίου', S.si, 'props', () => { const L = [...list()]; if (action === 'add') L.push(sc); else L[cur] = sc; sh.props.scenarios = L; }); } return scenarioManager(); }
  if (action === 'summary') return scenarioSummary();
}
async function scenarioSummary() {
  const sh = sheet(); const list = sh.props.scenarios || []; if (!list.length) return toast('Δεν υπάρχουν σενάρια.');
  const r = await dialog({ title: 'Σύνοψη σεναρίων', body: '<label class="fld">Κελιά αποτελέσματος:<input name="res" placeholder="π.χ. $E$10,$E$12"></label>' }); if (!r) return;
  const res = r.res.trim() ? cellsOfRef(r.res) : []; if (res == null) return toast('Μη έγκυρη αναφορά κελιών αποτελέσματος.');
  const si = S.si; const vars = [...new Map(list.flatMap((s) => cellsOfRef(s.cells) || []).map((p) => [key(p.r, p.c), p])).values()];
  // τιμές αποτελεσμάτων για κάθε σενάριο (υπολογισμός χωρίς καταγραφή αναίρεσης)
  const before = vars.map((p) => ({ p, x: S.wb.getInput(si, p.r, p.c) })); const cols = [];
  const current = { name: 'Τρέχουσες τιμές:', vars: vars.map((p) => S.wb.getValue(si, p.r, p.c)), res: res.map((p) => S.wb.getValue(si, p.r, p.c)) };
  for (const sc of list) { const cs = cellsOfRef(sc.cells) || []; S.wb.transact(() => { for (const b of before) S.wb.setInput(si, b.p.r, b.p.c, b.x); cs.forEach((p, i) => S.wb.setInput(si, p.r, p.c, sc.values[i] ?? '')); }); cols.push({ name: sc.name, vars: vars.map((p) => S.wb.getValue(si, p.r, p.c)), res: res.map((p) => S.wb.getValue(si, p.r, p.c)) }); }
  S.wb.transact(() => { for (const b of before) S.wb.setInput(si, b.p.r, b.p.c, b.x); });
  const name = (() => { let n = 'Σύνοψη σεναρίων'; let k = 2; while (S.wb.sheetIndex(n) >= 0) n = `Σύνοψη σεναρίων ${k++}`; return n; })();
  S.doc.structural('Σύνοψη σεναρίων', () => {
    const at = S.wb.sheets.length; S.wb.addSheet(name); const t = at; const put = (rr, c, v) => S.wb.setCell(t, rr, c, { v: v ?? null });
    put(1, 1, 'Σύνοψη σεναρίων'); put(2, 2, current.name); cols.forEach((c, i) => put(2, 3 + i, c.name));
    put(3, 1, 'Κελιά μεταβλητών:'); vars.forEach((p, j) => { put(4 + j, 1, `$${colName(p.c)}$${p.r + 1}`); put(4 + j, 2, current.vars[j]); cols.forEach((c, i) => put(4 + j, 3 + i, c.vars[j])); });
    let rr = 4 + vars.length; if (res.length) { put(rr, 1, 'Κελιά αποτελέσματος:'); rr++; res.forEach((p, j) => { put(rr + j, 1, `$${colName(p.c)}$${p.r + 1}`); put(rr + j, 2, current.res[j]); cols.forEach((c, i) => put(rr + j, 3 + i, c.res[j])); }); rr += res.length; }
    put(rr + 1, 1, 'Σημειώσεις: Η στήλη «Τρέχουσες τιμές» δείχνει τις τιμές των κελιών μεταβλητών τη στιγμή που δημιουργήθηκε η αναφορά.');
    const sh2 = S.wb.sheets[t]; sh2.cols.set(1, { w: 150 }); sh2.cols.set(2, { w: 110 }); cols.forEach((_, i) => sh2.cols.set(3 + i, { w: 110 }));
  }, snapSel());
  activateSheet(S.wb.sheets.length - 1); emit('changed');
}

registerMenu('whatIfMenu', () => [{ label: 'Διαχείριση σεναρίων…', icon: 'layers', fn: scenarioManager }, { label: 'Αναζήτηση στόχου…', icon: 'crosshair', fn: commands.goalSeek }, { label: 'Πίνακας δεδομένων…', icon: 'table', fn: dataTableDialog }, '-', { label: 'Επίλυση (Solver)…', icon: 'sigma-square', fn: commands.solver }]);
Object.assign(commands, { flashFill, dataTable: dataTableDialog, scenarios: scenarioManager, scenarioSummary });
void $; void quoteSheet; void refOf; void workbookToJSON;
