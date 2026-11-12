// Διάρθρωση: ομαδοποίηση/κατάργηση ομαδοποίησης γραμμών και στηλών, επίπεδα, σύμπτυξη/ανάπτυξη, Μερικά σύνολα.
import { S, $, sheet, toast, emit, commands, lastRange } from './state.js';
import { render, invalidateGeom, outlineLevels } from './grid.js';
import { dialog } from './dialogs.js';
import { currentRegion, selectRange } from './sel.js';
import { denied } from './guard.js';
import { MAX_ROWS, MAX_COLS, colName } from '../engine/address.js';
import { intern, merge, styleIndexAt } from '../core/styles.js';
import { registerMenu } from './menus.js';

const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
const snapSel = () => ({ ...S.sel, ranges: S.sel.ranges.map((x) => ({ ...x })) });
const lines = (axis) => (axis === 'row' ? sheet().rows : sheet().cols);
const lv = (axis, i) => lines(axis).get(i)?.level || 0;
const after = () => { invalidateGeom(); emit('geom'); emit('changed'); render(); };
const summaryAfter = (axis) => (axis === 'row' ? sheet().props.summaryBelow !== false : sheet().props.summaryRight !== false);

/** Άξονας της ομαδοποίησης: ολόκληρες γραμμές/στήλες αποφασίζουν μόνες τους· αλλιώς ερώτηση. */
async function pickAxis(title) {
  const g = lastRange();
  if (g.c1 === 0 && g.c2 === MAX_COLS - 1) return 'row'; if (g.r1 === 0 && g.r2 === MAX_ROWS - 1) return 'col';
  const r = await dialog({ title, body: '<label class="rad"><input type="radio" name="a" value="row" checked> Γραμμές</label><label class="rad"><input type="radio" name="a" value="col"> Στήλες</label>' });
  return r ? r.a : null;
}
async function group(axisArg) {
  if (denied('formatRows') || S.doc.readOnly) return S.doc.readOnly && S.doc.onBlocked?.();
  const axis = axisArg || await pickAxis('Ομαδοποίηση'); if (!axis) return; const g = lastRange(); const [a, b] = axis === 'row' ? [g.r1, g.r2] : [g.c1, g.c2];
  if (b - a > 100000) return toast('Η περιοχή είναι πολύ μεγάλη για ομαδοποίηση.');
  for (let i = a; i <= b; i++) if (lv(axis, i) >= 7) return toast('Το μέγιστο επίπεδο διάρθρωσης είναι 7.');
  S.doc.change('Ομαδοποίηση', () => { for (let i = a; i <= b; i++) S.doc.setLine(S.si, axis, i, { level: lv(axis, i) + 1 }); }, snapSel()); after();
}
async function ungroup(axisArg) {
  if (denied('formatRows') || S.doc.readOnly) return S.doc.readOnly && S.doc.onBlocked?.();
  const axis = axisArg || await pickAxis('Κατάργηση ομαδοποίησης'); if (!axis) return; const g = lastRange(); const [a, b] = axis === 'row' ? [g.r1, g.r2] : [g.c1, g.c2];
  let any = false; for (const [i, o] of lines(axis)) if (i >= a && i <= b && o.level) { any = true; break; } if (!any) return toast('Δεν υπάρχει ομάδα στην επιλογή.');
  S.doc.change('Κατάργηση ομαδοποίησης', () => { for (const [i, o] of [...lines(axis)]) if (i >= a && i <= b && o.level) S.doc.setLine(S.si, axis, i, { level: o.level - 1 || null, hidden: o.level - 1 ? o.hidden : null, collapsed: null }); }, snapSel()); after();
}
function clearOutline() {
  if (S.doc.readOnly) return S.doc.onBlocked?.(); const ol = outlineLevels(); if (!ol.r && !ol.c) return toast('Το φύλλο δεν έχει διάρθρωση.');
  S.doc.change('Απαλοιφή διάρθρωσης', () => { for (const axis of ['row', 'col']) for (const [i, o] of [...lines(axis)]) if (o.level || o.collapsed) S.doc.setLine(S.si, axis, i, { level: null, collapsed: null, hidden: o.level && o.hidden && !o.filtered ? null : o.hidden }); }, snapSel()); after();
}
/** Εμφάνιση επιπέδου k: φαίνονται όσα έχουν επίπεδο < k. */
function showLevel(axis, k) {
  S.doc.change('Επίπεδο διάρθρωσης', () => {
    for (const [i, o] of [...lines(axis)]) {
      if (o.filtered) continue;
      if (o.level) S.doc.setLine(S.si, axis, i, { hidden: o.level >= k || null });
    }
    // σήμανση σύμπτυξης στις γραμμές συνόλων
    const below = summaryAfter(axis); const m = lines(axis);
    for (const [i, o] of [...m]) { const prev = m.get(below ? i - 1 : i + 1)?.level || 0; const own = o.level || 0; if (prev > own) S.doc.setLine(S.si, axis, i, { collapsed: prev >= k && own < k || null }); }
    for (const i of summaryLinesWithoutEntry(axis)) { const prev = m.get(below ? i - 1 : i + 1)?.level || 0; S.doc.setLine(S.si, axis, i, { collapsed: prev >= k || null }); }
  }, snapSel()); after();
}
function summaryLinesWithoutEntry(axis) { const m = lines(axis); const below = summaryAfter(axis); const out = []; for (const [i, o] of m) if (o.level) { const j = below ? i + 1 : i - 1; if (j >= 0 && !m.has(j)) out.push(j); } return out; }
/** Σύμπτυξη/ανάπτυξη μιας ομάδας (a..b, επίπεδο L). */
function toggle(axis, a, b, L, collapsed) {
  const below = summaryAfter(axis); const sum = below ? b + 1 : a - 1; const m = lines(axis);
  S.doc.change(collapsed ? 'Εμφάνιση λεπτομερειών' : 'Απόκρυψη λεπτομερειών', () => {
    if (!collapsed) { for (let i = a; i <= b; i++) if (!m.get(i)?.filtered) S.doc.setLine(S.si, axis, i, { hidden: true }); }
    else {
      // ανάπτυξη: εμφανίζονται οι γραμμές επιπέδου L και οι εσωτερικές ομάδες που δεν είναι συμπτυγμένες
      const show = (x, y, lev) => { let i = x; while (i <= y) { const l = m.get(i)?.level || 0; if (l > lev) { let j = i; while (j + 1 <= y && (m.get(j + 1)?.level || 0) > lev) j++; const s2 = below ? j + 1 : i - 1; if (!m.get(s2)?.collapsed) show(i, j, lev + 1); i = j + 1; } else { if (!m.get(i)?.filtered) S.doc.setLine(S.si, axis, i, { hidden: null }); i++; } } };
      show(a, b, L);
    }
    if (sum >= 0) S.doc.setLine(S.si, axis, sum, { collapsed: !collapsed || null });
  }, snapSel()); after();
}
/** Εμφάνιση/απόκρυψη λεπτομερειών για την ομάδα που περιέχει το ενεργό κελί. */
function detail(show) {
  for (const axis of ['row', 'col']) {
    const i = axis === 'row' ? S.sel.r : S.sel.c; const m = lines(axis); const below = summaryAfter(axis);
    let L = m.get(i)?.level || 0; let a; let b;
    if (L) { a = i; b = i; while (a > 0 && (m.get(a - 1)?.level || 0) >= L) a--; while ((m.get(b + 1)?.level || 0) >= L) b++; }
    else { const j = below ? i - 1 : i + 1; L = m.get(j)?.level || 0; if (!L) continue; a = j; b = j; while (a > 0 && (m.get(a - 1)?.level || 0) >= L) a--; while ((m.get(b + 1)?.level || 0) >= L) b++; }
    toggle(axis, a, b, L, show); return;
  }
  toast('Δεν υπάρχει ομάδα στη θέση του ενεργού κελιού.');
}

/* ---------- Αυτόματη διάρθρωση: ομάδες πάνω από γραμμές με SUM/SUBTOTAL που αναφέρονται στις γραμμές από πάνω ---------- */
function autoOutline() {
  const sh = sheet(); const u = sh.usedRange(); if (!u) return toast('Το φύλλο είναι κενό.');
  const groups = [];
  for (let r = u.r1; r <= u.r2; r++) for (let c = u.c1; c <= u.c2; c++) {
    const f = sh.cell(r, c)?.f; if (!f) continue; const m = /^(?:SUM|SUBTOTAL\(\s*\d+\s*,)\s*\(?\s*\$?([A-Z]{1,3})\$?(\d+):\$?\1\$?(\d+)\s*\)/i.exec(f.replace(/^SUM\(/i, 'SUM(')); if (!m) continue;
    const a = +m[2] - 1; const b = +m[3] - 1; if (b === r - 1 && a < b) groups.push([a, b]);
  }
  if (!groups.length) return toast('Δεν είναι δυνατή η δημιουργία διάρθρωσης: δεν βρέθηκαν γραμμές συνόλων (π.χ. =SUM(B2:B9)) κάτω από τα δεδομένα.');
  const uniq = [...new Map(groups.map((g) => [g.join(':'), g])).values()];
  S.doc.change('Αυτόματη διάρθρωση', () => { for (const [a, b] of uniq) for (let i = a; i <= b; i++) S.doc.setLine(S.si, 'row', i, { level: Math.min(7, (sheet().rows.get(i)?.level || 0) + 1) }); }, snapSel()); after();
}

/* =================== Μερικά σύνολα =================== */
const FNS = [[9, 'Άθροισμα', 'Σύνολο'], [3, 'Πλήθος', 'Πλήθος'], [1, 'Μέσος όρος', 'Μέσος όρος'], [4, 'Μέγιστο', 'Μέγιστο'], [5, 'Ελάχιστο', 'Ελάχιστο'], [6, 'Γινόμενο', 'Γινόμενο'], [2, 'Πλήθος αριθμών', 'Πλήθος'], [7, 'Τυπική απόκλιση', 'Τυπ. απόκλιση'], [8, 'Τυπική απόκλιση πληθυσμού', 'Τυπ. απόκλιση'], [10, 'Διακύμανση', 'Διακύμανση'], [11, 'Διακύμανση πληθυσμού', 'Διακύμανση']];
const isSubRow = (si, r, c1, c2) => { for (let c = c1; c <= c2; c++) if (/^SUBTOTAL\(/i.test(S.wb.sheets[si].cell(r, c)?.f || '')) return true; return false; };
function regionForSubtotals() {
  const g0 = lastRange(); let g = g0.r1 === g0.r2 && g0.c1 === g0.c2 ? currentRegion(S.sel.r, S.sel.c) : { ...g0 };
  const u = sheet().usedRange(); if (!u) return null; g = { r1: Math.max(g.r1, u.r1), c1: Math.max(g.c1, u.c1), r2: Math.min(g.r2, u.r2), c2: Math.min(g.c2, u.c2) };
  return g.r2 > g.r1 ? g : null;
}
async function subtotalsDialog() {
  if (denied('insertRows') || S.doc.readOnly) return S.doc.readOnly && S.doc.onBlocked?.();
  const g = regionForSubtotals(); if (!g) return toast('Επίλεξε μια περιοχή με κεφαλίδες στήλης και δεδομένα.');
  const heads = []; for (let c = g.c1; c <= g.c2; c++) { const v = S.wb.getValue(S.si, g.r1, c); heads.push(v == null || v === '' ? `Στήλη ${colName(c)}` : String(v)); }
  let removeAll = false;
  const lastNum = (() => { for (let c = g.c2; c >= g.c1; c--) if (typeof S.wb.getValue(S.si, g.r1 + 1, c) === 'number') return c; return g.c2; })();
  const r = await dialog({ title: 'Μερικά σύνολα', width: '380px', body: `<label class="fld">Σε κάθε αλλαγή στο:<select name="by">${heads.map((h, i) => `<option value="${i}">${esc(h)}</option>`).join('')}</select></label>
    <label class="fld">Χρήση συνάρτησης:<select name="fn">${FNS.map(([n, l]) => `<option value="${n}">${l}</option>`).join('')}</select></label>
    <div class="fc-lbl">Προσθήκη μερικού συνόλου σε:</div><div class="st-cols">${heads.map((h, i) => `<label class="rad"><input type="checkbox" name="c${i}"${g.c1 + i === lastNum ? ' checked' : ''}> ${esc(h)}</label>`).join('')}</div>
    <label class="rad"><input type="checkbox" name="replace" checked> Αντικατάσταση τρεχόντων μερικών συνόλων</label>
    <label class="rad"><input type="checkbox" name="pages"> Αλλαγή σελίδας μεταξύ ομάδων</label>
    <label class="rad"><input type="checkbox" name="below" checked> Σύνοψη κάτω από τα δεδομένα</label>
    <button type="button" class="pbtn" data-a="removeAll" style="align-self:flex-start;margin-top:6px">Κατάργηση όλων</button>`, onOpen: (d) => { d.querySelector('[data-a=removeAll]').onclick = () => { removeAll = true; d.querySelector('form').requestSubmit(); }; } });
  if (!r) return;
  if (removeAll) return removeSubtotals(g);
  const cols = heads.map((_, i) => i).filter((i) => r['c' + i]);
  if (!cols.length) return toast('Επίλεξε τουλάχιστον μία στήλη για τα μερικά σύνολα.');
  applySubtotals(g, { by: +r.by, fn: +r.fn, cols, replace: r.replace, pages: r.pages, below: r.below });
}
function removeSubtotals(g, label = 'Κατάργηση μερικών συνόλων') {
  const si = S.si; const sh = sheet();
  S.doc.structural(label, () => {
    for (let r = g.r2; r > g.r1; r--) if (isSubRow(si, r, g.c1, g.c2)) S.wb.deleteRows(si, r, 1);
    for (const [i, o] of [...sh.rows]) if (i > g.r1 && o.level) { const n = { ...o }; delete n.level; delete n.collapsed; if (!n.filtered) delete n.hidden; if (Object.keys(n).length) sh.rows.set(i, n); else sh.rows.delete(i); }
    sh.props.rowBreaks = (sh.props.rowBreaks || []).filter((r) => r <= g.r1 || r > g.r2);
  }, snapSel()); after(); return true;
}
export function applySubtotals(g0, { by, fn, cols, replace = true, pages = false, below = true }) {
  const si = S.si; const sh = sheet(); let g = { ...g0 };
  const label = FNS.find((x) => x[0] === fn)?.[2] || 'Σύνολο';
  S.doc.structural('Μερικά σύνολα', () => {
    if (replace) { for (let r = g.r2; r > g.r1; r--) if (isSubRow(si, r, g.c1, g.c2)) { S.wb.deleteRows(si, r, 1); g.r2--; } for (const [i, o] of [...sh.rows]) if (i > g.r1 && i <= g.r2 + 1 && o.level) { const n = { ...o }; delete n.level; delete n.collapsed; sh.rows.set(i, n); if (!Object.keys(n).length) sh.rows.delete(i); } }
    const keyCol = g.c1 + by; const bold = (r, c) => { const s = styleIndexAt(sh, r, c); const cell = sh.cell(r, c); const idx = intern(S.wb, merge(S.wb.styles[s] || {}, { font: { b: true } })); if (cell) cell.s = idx; else S.wb.setCell(si, r, c, { s: idx }); };
    const keyOf = (r) => { const v = S.wb.getValue(si, r, keyCol); return v == null ? '' : typeof v === 'string' ? v.toLowerCase() : String(v); };
    // ομάδες
    const groups = []; let start = g.r1 + 1; for (let r = g.r1 + 2; r <= g.r2 + 1; r++) if (r > g.r2 || keyOf(r) !== keyOf(start)) { groups.push([start, r - 1]); start = r; }
    let shift = 0; const subRows = []; const breaks = [];
    for (const [a0, b0] of groups) {
      const a = a0 + shift; const b = b0 + shift; const at = below ? b + 1 : a; S.wb.insertRows(si, at, 1); shift++;
      const da = below ? a : a + 1; const db = below ? b : b + 1; const kv = S.wb.getValue(si, da, keyCol);
      S.wb.setInput(si, at, keyCol, `${kv == null ? '' : typeof kv === 'number' ? +kv.toPrecision(12) : kv} ${label}`); bold(at, keyCol);
      for (const i of cols) { const c = g.c1 + i; S.wb.setInput(si, at, c, `=SUBTOTAL(${fn},${colName(c)}${da + 1}:${colName(c)}${db + 1})`); bold(at, c); }
      for (let r = da; r <= db; r++) sh.rows.set(r, { ...(sh.rows.get(r) || {}), level: 2 });
      sh.rows.set(at, { ...(sh.rows.get(at) || {}), level: 1 }); subRows.push(at); if (pages) breaks.push(below ? at + 1 : at);
    }
    // γενικό σύνολο
    const first = g.r1 + 1; const last = g.r2 + shift; const gt = below ? last + 1 : first; S.wb.insertRows(si, gt, 1);
    const off = below ? 0 : 1; S.wb.setInput(si, gt, keyCol, `Γενικό ${label.toLowerCase() === 'σύνολο' ? 'σύνολο' : label.toLowerCase()}`); bold(gt, keyCol);
    for (const i of cols) { const c = g.c1 + i; S.wb.setInput(si, gt, c, `=SUBTOTAL(${fn},${colName(c)}${first + 1 + off}:${colName(c)}${last + 1 + off})`); bold(gt, c); }
    if (pages) sh.props.rowBreaks = [...new Set([...(sh.props.rowBreaks || []), ...breaks.slice(0, -1).map((x) => x + off)])].sort((x, y) => x - y);
    sh.props.summaryBelow = below ? undefined : false;
    void subRows;
  }, snapSel());
  after(); selectRange(g0.r1, g0.c1, g0.r1, g0.c1);
}

/* =================== εντολές =================== */
Object.assign(commands, {
  groupRows: () => group('row'), groupCols: () => group('col'), group: () => group(), ungroup: () => ungroup(), ungroupRows: () => ungroup('row'), ungroupCols: () => ungroup('col'),
  clearOutline, autoOutline, showDetail: () => detail(true), hideDetail: () => detail(false), subtotals: subtotalsDialog,
  outlineAct: (a) => { if (a.type === 'level') showLevel(a.axis, a.level); else toggle(a.axis, a.a, a.b, a.level, a.collapsed); },
  outlineSettings: async () => { const p = sheet().props; const r = await dialog({ title: 'Ρυθμίσεις διάρθρωσης', body: `<label class="rad"><input type="checkbox" name="below"${p.summaryBelow !== false ? ' checked' : ''}> Γραμμές σύνοψης κάτω από τις λεπτομέρειες</label><label class="rad"><input type="checkbox" name="right"${p.summaryRight !== false ? ' checked' : ''}> Στήλες σύνοψης δεξιά από τις λεπτομέρειες</label><label class="rad"><input type="checkbox" name="show"${S.showOutline !== false ? ' checked' : ''}> Εμφάνιση συμβόλων διάρθρωσης</label>` }); if (!r) return; S.showOutline = r.show; S.doc.part('Ρυθμίσεις διάρθρωσης', S.si, 'props', () => { p.summaryBelow = r.below ? undefined : false; p.summaryRight = r.right ? undefined : false; }); after(); },
});
registerMenu('groupMenu', () => [{ label: 'Ομαδοποίηση…', icon: 'list-indent-increase', cmd: 'group' }, { label: 'Αυτόματη διάρθρωση', icon: 'wand-2', cmd: 'autoOutline' }]);
registerMenu('ungroupMenu', () => [{ label: 'Κατάργηση ομαδοποίησης…', icon: 'list-indent-decrease', cmd: 'ungroup' }, { label: 'Απαλοιφή διάρθρωσης', icon: 'eraser', cmd: 'clearOutline' }]);
document.addEventListener('keydown', (e) => {
  if (!e.altKey || !e.shiftKey || e.ctrlKey || S.editing || document.querySelector('dialog[open]')) return;
  if (e.key === 'ArrowRight') { e.preventDefault(); e.stopImmediatePropagation(); group(); } else if (e.key === 'ArrowLeft') { e.preventDefault(); e.stopImmediatePropagation(); ungroup(); }
}, true);
void $;
