// Δεδομένα → Λήψη και μετασχηματισμός (απλοποιημένο Power Query): εισαγωγή από CSV/πίνακα/περιοχή, επεξεργαστής
// ερωτημάτων με βήματα, φόρτωση ως πίνακας σε φύλλο, ανανέωση, λίστα «Ερωτήματα και συνδέσεις».
import { S, $, sheet, toast, emit, commands } from './state.js';
import { render } from './grid.js';
import { dialog } from './dialogs.js';
import { selectCell } from './sel.js';
import { activateSheet, renderTabs } from './sheets.js';
import { pickFile, readFilePath } from './files.js';
import { decodeText } from '../io/csv.js';
import { runQuery, initialSteps, stepText, TYPES, FILTER_OPS, AGG, compileColumnExpr } from '../core/query.js';
import { sourceRange } from '../core/pivot.js';
import { intern } from '../core/styles.js';
import { colName, quoteSheet } from '../engine/address.js';
import { isErr, ERR_BY_CODE, fromSerial } from '../engine/values.js';
import { keyRow, keyCol } from '../engine/address.js';

const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
const ctx = () => ({ range: (ref) => sourceRange(S.wb, ref) });
const queries = () => (S.wb.queries ||= []);
const uniqQ = (base) => { let n = base.replace(/\.[a-z0-9]{2,4}$/i, '').trim() || 'Ερώτημα'; const b = n; let i = 2; while (queries().some((q) => q.name.toLowerCase() === n.toLowerCase())) n = `${b} (${i++})`; return n; };
const fmtDate = (v) => { const d = fromSerial(v); return `${d.d}/${d.m}/${d.y}`; };
const dateColsOf = (steps, upto = Infinity) => { const set = new Set(); (steps || []).forEach((st, i) => { if (i >= upto) return; if (st.op === 'type') (st.cols || [st.col]).forEach((c, k) => { if ((st.types ? st.types[k] : st.to) === 'date') set.add(c); else set.delete(c); }); if (st.op === 'rename' && set.has(st.col)) { set.delete(st.col); set.add(st.to); } }); return set; };
const fmtCell = (v, date) => { if (date && typeof v === 'number') return esc(fmtDate(v)); if (v == null) return '<span class="pq-null">null</span>'; if (isErr(v) || v?.code) return `<span class="pq-err">${esc(v.code)}</span>`; if (typeof v === 'number') return esc(+v.toPrecision(12)); if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE'; return esc(v); };

/* ---------- εισαγωγή ---------- */
export async function pqFromCsv() {
  const f = await pickFile(['csv', 'txt', 'tsv'], 'Κείμενο/CSV'); if (!f) return;
  const { text } = decodeText(f.bytes); const source = { kind: 'csv', name: f.name, path: f.path || null, text };
  const q = { id: 'q' + Date.now().toString(36), name: uniqQ(f.name), source, steps: [], load: null };
  try { q.steps = initialSteps(S.wb, source, ctx()); } catch (e) { return toast('Το αρχείο δεν διαβάστηκε: ' + e.message, 4000); }
  return editor(q, true);
}
export async function pqFromTable() {
  const t = S.wb.tables.find((x) => x.sheet === S.si && S.sel.r >= x.r1 && S.sel.r <= x.r2 && S.sel.c >= x.c1 && S.sel.c <= x.c2);
  let source;
  if (t) source = { kind: 'table', name: t.name };
  else { const g = S.sel.ranges[0]; if (g.r1 === g.r2 && g.c1 === g.c2) return toast('Επιλέξτε έναν πίνακα ή μια περιοχή με δεδομένα.'); source = { kind: 'range', ref: `=${quoteSheet(sheet().name)}!$${colName(g.c1)}$${g.r1 + 1}:$${colName(g.c2)}$${g.r2 + 1}` }; }
  const q = { id: 'q' + Date.now().toString(36), name: uniqQ(t ? t.name : 'Περιοχή'), source, steps: [], load: null };
  try { q.steps = initialSteps(S.wb, source, ctx()); } catch (e) { return toast(e.message, 4000); }
  return editor(q, true);
}

/* ---------- φόρτωση/ανανέωση ---------- */
const tableNameFor = (n) => { let b = n.replace(/[^\p{L}\p{N}_]/gu, '_').replace(/^(\d)/, '_$1') || 'Ερώτημα'; let x = b; let i = 2; while (S.wb.tables.some((t) => t.name.toLowerCase() === x.toLowerCase()) || S.wb.names.has(x.toLowerCase())) x = `${b}_${i++}`; return x; };
function writeTable(q, t, label) {
  let si = q.load ? S.wb.sheetIndex(q.load.sheet) : -1; let tbl = q.load ? S.wb.tables.find((x) => x.name === q.load.table) : null;
  const dateS = intern(S.wb, { numFmt: 'd/m/yyyy' });
  const dateCols = dateColsOf(q.steps);
  S.doc.structural(label, () => {
    if (si < 0) { let name = q.name.slice(0, 31).replace(/[[\]:*?/\\]/g, '_'); let k = 2; while (S.wb.sheetIndex(name) >= 0) name = `${q.name.slice(0, 27)} (${k++})`; S.wb.addSheet(name, S.wb.sheets.length); si = S.wb.sheetIndex(name); tbl = null; }
    const sh = S.wb.sheets[si]; const r0 = tbl ? tbl.r1 : 0; const c0 = tbl ? tbl.c1 : 0;
    if (tbl) { for (const k of [...sh.cells.keys()]) { const r = keyRow(k); const c = keyCol(k); if (r >= tbl.r1 && r <= tbl.r2 && c >= tbl.c1 && c <= tbl.c2) sh.cells.delete(k); } }
    t.cols.forEach((c, j) => S.wb.setCell(si, r0, c0 + j, { v: c, f: null, s: 0 }));
    t.rows.forEach((row, i) => row.forEach((v, j) => { if (v == null) return; const val = v && typeof v === 'object' && !isErr(v) && v.code ? ERR_BY_CODE[v.code] || ERR_BY_CODE['#VALUE!'] : v; S.wb.setCell(si, r0 + 1 + i, c0 + j, { v: val, f: null, s: dateCols.has(t.cols[j]) && typeof v === 'number' ? dateS : 0 }); }));
    const r2 = r0 + Math.max(1, t.rows.length); const c2 = c0 + Math.max(0, t.cols.length - 1);
    if (tbl) Object.assign(tbl, { r2, c2, columns: t.cols.slice(), filterCols: {} });
    else { tbl = { name: tableNameFor(q.name), sheet: si, r1: r0, c1: c0, r2, c2, header: true, totals: false, columns: t.cols.slice(), style: 'TableStyleMedium2', rowStripes: true, filter: true, filterCols: {} }; S.wb.tables.push(tbl); }
    t.cols.forEach((c, j) => { const w = Math.min(320, Math.max(64, 9 * Math.max(String(c).length, ...t.rows.slice(0, 100).map((r) => (r[j] == null ? 0 : typeof r[j] === 'number' && dateCols.has(c) ? 10 : String(r[j]).length))) + 16)); sh.cols.set(c0 + j, { ...(sh.cols.get(c0 + j) || {}), w }); });
    q.load = { sheet: sh.name, table: tbl.name }; q.refreshed = new Date().toISOString();
    const L = queries(); const i = L.findIndex((x) => x.id === q.id); if (i >= 0) L[i] = q; else L.push(q);
    S.wb.reindexAll(); S.wb.recalcAll();
  });
  return si;
}
export async function refreshQuery(q, quiet = false) {
  if (q.source.kind === 'csv' && q.source.path) { try { const b = await readFilePath(q.source.path); if (b) q.source.text = decodeText(b).text; } catch { if (!quiet) toast(`Το «${q.source.name}» δεν βρέθηκε· χρησιμοποιήθηκαν τα αποθηκευμένα δεδομένα.`, 3500); } }
  let t; try { t = runQuery(S.wb, q, ctx()); } catch (e) { toast(`Ερώτημα «${q.name}»: ${e.message}`, 4500); return false; }
  if (!q.load) { const L = queries(); if (!L.includes(q)) L.push(q); S.doc.touch(); return true; }
  writeTable(q, t, 'Ανανέωση ερωτήματος'); emit('changed'); render(); return true;
}
export async function refreshAllQueries() { let n = 0; for (const q of [...queries()]) if (await refreshQuery(q, true)) n++; if (n) toast(`Ανανεώθηκαν ${n} ερωτήματα.`); return n; }

/* ---------- επεξεργαστής ---------- */
export function editor(q0, isNew = false) {
  const q = JSON.parse(JSON.stringify(q0)); let view = q.steps.length; let sel = []; let lastT = null;
  const d = document.createElement('dialog'); d.className = 'pq-dlg';
  const B = (a, label, icon, title) => `<button type="button" class="pq-b" data-a="${a}" title="${esc(title || label)}"><i data-lucide="${icon}"></i><span>${label}</span></button>`;
  d.innerHTML = `<div class="pq-top"><b>Επεξεργαστής Power Query</b><label>Όνομα: <input class="pq-name" value="${esc(q.name)}"></label><span class="pq-src"></span></div>
    <div class="pq-tools">${B('remove', 'Κατάργηση στηλών', 'columns-3', 'Κατάργηση των επιλεγμένων στηλών')}${B('keep', 'Μόνο αυτές', 'columns-2', 'Διατήρηση μόνο των επιλεγμένων στηλών')}${B('rename', 'Μετονομασία', 'pencil')}${B('type', 'Τύπος', 'binary', 'Αλλαγή τύπου δεδομένων')}${B('filter', 'Φίλτρο', 'filter')}${B('sortAsc', 'Αύξουσα', 'arrow-up-a-z')}${B('sortDesc', 'Φθίνουσα', 'arrow-down-z-a')}${B('distinct', 'Διπλότυπα', 'copy-x', 'Κατάργηση διπλοτύπων')}${B('blank', 'Κενές γραμμές', 'rows-3', 'Κατάργηση κενών γραμμών')}${B('top', 'Πρώτες γραμμές', 'list-start', 'Διατήρηση πρώτων γραμμών')}${B('skip', 'Παράλειψη', 'list-end', 'Κατάργηση πρώτων γραμμών')}${B('promote', 'Κεφαλίδες', 'heading', 'Χρήση πρώτης γραμμής ως κεφαλίδων')}
      ${B('split', 'Διαίρεση', 'split', 'Διαίρεση στήλης με διαχωριστικό')}${B('merge', 'Συγχώνευση', 'merge', 'Συγχώνευση στηλών')}${B('add', 'Νέα στήλη', 'plus-square', 'Προσαρμοσμένη στήλη (τύπος)')}${B('index', 'Ευρετήριο', 'list-ordered', 'Στήλη ευρετηρίου')}${B('replace', 'Αντικατάσταση', 'replace', 'Αντικατάσταση τιμών')}${B('format', 'Μορφή', 'case-sensitive', 'Περικοπή/κεφαλαία/πεζά')}${B('fillDown', 'Συμπλήρωση', 'arrow-down-to-line', 'Συμπλήρωση προς τα κάτω')}${B('group', 'Ομαδοποίηση', 'group', 'Ομαδοποίηση κατά')}${B('unpivot', 'Αποσυγκέντρωση', 'table-2', 'Κατάργηση συγκέντρωσης των επιλεγμένων στηλών')}${B('join', 'Συγχώνευση ερωτ.', 'combine', 'Συγχώνευση με άλλο ερώτημα')}${B('append', 'Προσάρτηση', 'list-plus', 'Προσάρτηση άλλου ερωτήματος')}</div>
    <div class="pq-main"><div class="pq-grid"></div><aside class="pq-steps"><div class="fc-lbl">ΕΦΑΡΜΟΣΜΕΝΑ ΒΗΜΑΤΑ</div><ol></ol></aside></div>
    <div class="pq-status"></div>
    <div class="dlg-f"><button type="button" class="pbtn" data-a="cancel">Άκυρο</button><button type="button" class="pbtn" data-a="saveOnly" title="Αποθήκευση του ερωτήματος χωρίς φόρτωση σε φύλλο">Μόνο σύνδεση</button><button type="button" class="pbtn primary" data-a="load">Κλείσιμο και φόρτωση</button></div>`;
  document.body.appendChild(d); import('./icons.js').then((m) => m.icons(d));
  const srcLabel = () => (q.source.kind === 'csv' ? `Προέλευση: ${q.source.name || 'CSV'}` : q.source.kind === 'table' ? `Προέλευση: πίνακας ${q.source.name}` : q.source.kind === 'query' ? `Προέλευση: ερώτημα ${q.source.name}` : `Προέλευση: ${q.source.ref}`);
  const draw = () => {
    d.querySelector('.pq-src').textContent = srcLabel();
    d.querySelector('.pq-steps ol').innerHTML = `<li class="${view === 0 ? 'on' : ''}" data-i="0">Προέλευση</li>` + q.steps.map((st, i) => `<li class="${view === i + 1 ? 'on' : ''}" data-i="${i + 1}"><span>${esc(stepText(st))}</span><button type="button" data-del="${i}" title="Διαγραφή βήματος">×</button></li>`).join('');
    let t; let err = null; try { t = runQuery(S.wb, q, ctx(), view); } catch (e) { err = e; }
    const G = d.querySelector('.pq-grid');
    if (err) { G.innerHTML = `<div class="pq-error"><b>Σφάλμα${err.step != null ? ` στο βήμα «${esc(stepText(q.steps[err.step]))}»` : ''}:</b> ${esc(err.message)}</div>`; d.querySelector('.pq-status').textContent = ''; lastT = null; return; }
    lastT = t; sel = sel.filter((c) => t.cols.includes(c)); const dc = dateColsOf(q.steps, view);
    G.innerHTML = `<table><thead><tr><th class="rn"></th>${t.cols.map((c) => `<th data-c="${esc(c)}" class="${sel.includes(c) ? 'sel' : ''}">${esc(c)}</th>`).join('')}</tr></thead><tbody>${t.rows.slice(0, 200).map((r, i) => `<tr><td class="rn">${i + 1}</td>${t.cols.map((c, j) => `<td class="${sel.includes(c) ? 'sel' : ''}${typeof r[j] === 'number' ? ' num' : ''}">${fmtCell(r[j], dc.has(c))}</td>`).join('')}</tr>`).join('')}</tbody></table>`;
    d.querySelector('.pq-status').textContent = `${t.cols.length} στήλες, ${t.rows.length} γραμμές${t.rows.length > 200 ? ' (προεπισκόπηση 200 πρώτων)' : ''}${view < q.steps.length ? ' · προβολή ενδιάμεσου βήματος· νέα βήματα προστίθενται μετά από αυτό' : ''}`;
  };
  const need = (n = 1) => { if (sel.length < n) { toast(n > 1 ? `Επιλέξτε τουλάχιστον ${n} στήλες (Ctrl+κλικ στις κεφαλίδες).` : 'Επιλέξτε στήλη κάνοντας κλικ στην κεφαλίδα της.'); return false; } return true; };
  const push = (st) => { q.steps.splice(view, 0, st); view++; draw(); };
  const cols = () => lastT?.cols || [];
  const opt = (list, cur) => list.map((c) => `<option${c === cur ? ' selected' : ''}>${esc(c)}</option>`).join('');
  const act = async (a) => {
    const c = sel[0];
    switch (a) {
      case 'remove': if (need()) push({ op: 'remove', cols: sel.slice() }); break;
      case 'keep': if (need()) push({ op: 'keep', cols: sel.slice() }); break;
      case 'rename': { if (!need()) break; const r = await dialog({ title: 'Μετονομασία στήλης', body: `<label>Νέο όνομα:<input name="to" value="${esc(c)}"></label>` }); if (r?.to?.trim() && r.to.trim() !== c) { push({ op: 'rename', col: c, to: r.to.trim() }); } break; }
      case 'type': { if (!need()) break; const r = await dialog({ title: 'Αλλαγή τύπου', body: `<label>Τύπος για ${esc(sel.join(', '))}:<select name="to">${Object.entries(TYPES).map(([k, l]) => `<option value="${k}">${l}</option>`).join('')}</select></label>` }); if (r) push({ op: 'type', cols: sel.slice(), types: sel.map(() => r.to) }); break; }
      case 'filter': { if (!need()) break; const r = await dialog({ title: `Φιλτράρισμα γραμμών: ${esc(c)}`, body: `<label>Διατήρηση γραμμών όπου η «${esc(c)}»<select name="cmp">${Object.entries(FILTER_OPS).map(([k, l]) => `<option value="${k}">${l}</option>`).join('')}</select></label><label>Τιμή:<input name="value"></label>` }); if (r) { const v = r.value.trim(); const n = Number(v.replace(',', '.')); push({ op: 'filter', col: c, cmp: r.cmp, value: v !== '' && Number.isFinite(n) ? n : v }); } break; }
      case 'sortAsc': case 'sortDesc': if (need()) push({ op: 'sort', keys: sel.map((x) => ({ col: x, desc: a === 'sortDesc' })) }); break;
      case 'distinct': push({ op: 'distinct', ...(sel.length ? { cols: sel.slice() } : {}) }); break;
      case 'blank': push({ op: 'blank' }); break;
      case 'top': case 'skip': { const r = await dialog({ title: a === 'top' ? 'Διατήρηση πρώτων γραμμών' : 'Κατάργηση πρώτων γραμμών', body: '<label>Πλήθος γραμμών:<input name="n" type="number" min="1" value="10"></label>' }); if (r && +r.n > 0) push({ op: a, n: Math.floor(+r.n) }); break; }
      case 'promote': push({ op: 'promote' }); break;
      case 'split': { if (!need()) break; const r = await dialog({ title: `Διαίρεση στήλης: ${esc(c)}`, body: '<label>Διαχωριστικό:<select name="d"><option value=",">Κόμμα</option><option value=";">Ερωτηματικό</option><option value=" ">Κενό</option><option value="\t">Στηλοθέτης</option><option value="-">Παύλα</option><option value="custom">Προσαρμογή…</option></select></label><label>Προσαρμοσμένο:<input name="cu"></label>' }); if (r) push({ op: 'split', col: c, delim: r.d === 'custom' ? r.cu : r.d }); break; }
      case 'merge': { if (!need(2)) break; const r = await dialog({ title: 'Συγχώνευση στηλών', body: `<div class="fc-note">${esc(sel.join(' + '))}</div><label>Διαχωριστικό:<input name="sep" value=" "></label><label>Όνομα νέας στήλης:<input name="name" value="Συγχωνευμένη"></label>` }); if (r) push({ op: 'merge', cols: sel.slice(), sep: r.sep, name: r.name.trim() || 'Συγχωνευμένη' }); break; }
      case 'add': { const r = await dialog({ title: 'Προσαρμοσμένη στήλη', width: '520px', body: `<label>Όνομα νέας στήλης:<input name="name" value="Προσαρμογή"></label><label>Τύπος:<textarea name="f" rows="3" spellcheck="false" placeholder="π.χ. [Ποσό] * 1,24 ή IF([Ποσό] > 100, &quot;Μεγάλο&quot;, &quot;Μικρό&quot;)"></textarea></label><div class="fc-note">Διαθέσιμες στήλες: ${cols().map((x) => `[${esc(x)}]`).join(', ')}<br>Συναρτήσεις: IF, ROUND, UPPER, LOWER, LEN, LEFT, RIGHT, YEAR, MONTH, TEXT, NUMBER· τελεστές + − * / & = &lt;&gt; &lt; &gt;</div>` }); if (!r) break; try { compileColumnExpr(r.f, cols()); push({ op: 'add', name: r.name.trim() || 'Προσαρμογή', formula: r.f }); } catch (e) { toast(e.message, 4000); } break; }
      case 'index': push({ op: 'index', start: 1 }); break;
      case 'replace': { if (!need()) break; const r = await dialog({ title: 'Αντικατάσταση τιμών', body: '<label>Τιμή προς αναζήτηση:<input name="find"></label><label>Αντικατάσταση με:<input name="with"></label><label class="rad"><input type="checkbox" name="whole" checked> Αντιστοίχιση ολόκληρου του περιεχομένου του κελιού</label>' }); if (r) push({ op: 'replace', cols: sel.slice(), find: r.find, with: r.with, whole: r.whole }); break; }
      case 'format': { if (!need()) break; const r = await dialog({ title: 'Μορφή κειμένου', body: '<label class="rad"><input type="radio" name="f" value="trim" checked> Περικοπή κενών</label><label class="rad"><input type="radio" name="f" value="upper"> ΚΕΦΑΛΑΙΑ</label><label class="rad"><input type="radio" name="f" value="lower"> πεζά</label><label class="rad"><input type="radio" name="f" value="proper"> Κεφαλαίο Πρώτο Γράμμα</label>' }); if (r) push({ op: r.f, cols: sel.slice() }); break; }
      case 'fillDown': if (need()) push({ op: 'fillDown', cols: sel.slice() }); break;
      case 'group': { const keys = sel.length ? sel.slice() : [cols()[0]]; const r = await dialog({ title: 'Ομαδοποίηση κατά', width: '460px', body: `<div class="fc-note">Ομαδοποίηση κατά: <b>${esc(keys.join(', '))}</b> (επιλέξτε στήλες πριν για αλλαγή)</div><label>Όνομα νέας στήλης:<input name="name" value="Πλήθος"></label><label>Πράξη:<select name="fn">${Object.entries(AGG).map(([k, l]) => `<option value="${k}"${k === 'count' ? ' selected' : ''}>${l}</option>`).join('')}</select></label><label>Στήλη:<select name="col">${opt(cols().filter((x) => !keys.includes(x)))}</select></label>` }); if (r) push({ op: 'group', keys, aggs: [{ fn: r.fn, col: r.fn === 'count' ? null : r.col, name: r.name.trim() || AGG[r.fn] }] }); break; }
      case 'unpivot': if (need()) push({ op: 'unpivot', cols: sel.slice() }); break;
      case 'join': case 'append': {
        const others = queries().filter((x) => x.id !== q.id).map((x) => x.name); if (!others.length) { toast('Δεν υπάρχει άλλο ερώτημα. Δημιουργήστε πρώτα ένα (π.χ. από πίνακα ή CSV) με «Μόνο σύνδεση».', 4500); break; }
        if (a === 'append') { const r = await dialog({ title: 'Προσάρτηση ερωτημάτων', body: `<label>Ερώτημα προς προσάρτηση:<select name="w">${opt(others)}</select></label>` }); if (r) push({ op: 'append', with: r.w }); break; }
        if (!need()) break;
        const r = await dialog({ title: 'Συγχώνευση ερωτημάτων', width: '460px', body: `<div class="fc-note">Στήλη αντιστοίχισης σε αυτό το ερώτημα: <b>${esc(c)}</b></div><label>Με το ερώτημα:<select name="w">${opt(others)}</select></label><label>Στήλη του άλλου ερωτήματος:<input name="oc" value="${esc(c)}"></label><label>Είδος σύνδεσης:<select name="k"><option value="left">Αριστερή εξωτερική (όλες από την πρώτη)</option><option value="inner">Εσωτερική (μόνο αντιστοιχίσεις)</option></select></label><label>Στήλες προς επέκταση (κενό = όλες):<input name="take" placeholder="π.χ. Όνομα, Πόλη"></label>` });
        if (r) push({ op: 'join', with: r.w, col: c, otherCol: r.oc.trim(), kind: r.k, take: r.take.split(',').map((x) => x.trim()).filter(Boolean) }); break;
      }
      default: break;
    }
  };
  return new Promise((resolve) => {
    d.addEventListener('click', async (e) => {
      const th = e.target.closest('th[data-c]'); if (th) { const c = th.dataset.c; sel = e.ctrlKey || e.metaKey ? (sel.includes(c) ? sel.filter((x) => x !== c) : [...sel, c]) : e.shiftKey && sel.length && lastT ? (() => { const i0 = lastT.cols.indexOf(sel[0]); const i1 = lastT.cols.indexOf(c); return lastT.cols.slice(Math.min(i0, i1), Math.max(i0, i1) + 1); })() : [c]; draw(); return; }
      const del = e.target.closest('[data-del]'); if (del) { const i = +del.dataset.del; q.steps.splice(i, 1); if (view > i) view--; view = Math.min(view, q.steps.length); draw(); return; }
      const li = e.target.closest('.pq-steps li[data-i]'); if (li) { view = +li.dataset.i; draw(); return; }
      const b = e.target.closest('[data-a]'); if (!b) return; const a = b.dataset.a;
      if (a === 'cancel') { d.close(); return; }
      if (a === 'load' || a === 'saveOnly') {
        const nm = d.querySelector('.pq-name').value.trim() || q.name; if (queries().some((x) => x.id !== q.id && x.name.toLowerCase() === nm.toLowerCase())) { toast('Υπάρχει ήδη ερώτημα με αυτό το όνομα.'); return; } q.name = nm;
        let t; try { t = runQuery(S.wb, q, ctx()); } catch (err) { toast('Το ερώτημα έχει σφάλμα: ' + err.message, 4500); return; }
        d.close();
        if (a === 'load' || q.load) { const si = writeTable(q, t, isNew ? 'Φόρτωση ερωτήματος' : 'Επεξεργασία ερωτήματος'); S.si = -1; activateSheet(si); renderTabs(); selectCell(0, 0); toast(`Φορτώθηκαν ${t.rows.length} γραμμές στο φύλλο «${S.wb.sheets[si].name}».`); }
        else { S.doc.structural('Ερώτημα (μόνο σύνδεση)', () => { const L = queries(); const i = L.findIndex((x) => x.id === q.id); if (i >= 0) L[i] = q; else L.push(q); }); toast(`Το ερώτημα «${q.name}» αποθηκεύτηκε ως σύνδεση.`); }
        emit('changed'); render(); resolve(q); return;
      }
      await act(a);
    });
    d.addEventListener('close', () => { d.remove(); $('#cellInput').focus(); resolve(null); });
    d.showModal(); draw();
  });
}

/* ---------- Ερωτήματα και συνδέσεις ---------- */
export async function pqManage() {
  const L = queries(); if (!L.length) return toast('Το βιβλίο δεν έχει ερωτήματα. Δημιουργήστε ένα από «Από κείμενο/CSV» ή «Από πίνακα/περιοχή».', 4000);
  const d = document.createElement('dialog'); d.className = 'pq-list-dlg';
  const draw = () => { d.innerHTML = `<div class="dlg-h">Ερωτήματα και συνδέσεις</div><div class="dlg-b"><ul class="pq-list">${queries().map((q) => `<li data-id="${q.id}"><div><b>${esc(q.name)}</b><small>${q.load ? `Φορτώθηκε στο «${esc(q.load.sheet)}» (πίνακας ${esc(q.load.table)})` : 'Μόνο σύνδεση'}${q.refreshed ? ' · ' + new Date(q.refreshed).toLocaleString('el-GR') : ''}</small></div><span><button type="button" class="pbtn" data-a="edit">Επεξεργασία</button><button type="button" class="pbtn" data-a="refresh">Ανανέωση</button><button type="button" class="pbtn" data-a="dup">Αντίγραφο</button><button type="button" class="pbtn" data-a="del">Διαγραφή</button></span></li>`).join('') || '<li>Δεν υπάρχουν ερωτήματα.</li>'}</ul></div><div class="dlg-f"><button type="button" class="pbtn" data-a="refreshAll">Ανανέωση όλων</button><button type="button" class="pbtn primary" data-a="close">Κλείσιμο</button></div>`; };
  draw(); document.body.appendChild(d);
  d.addEventListener('click', async (e) => {
    const b = e.target.closest('[data-a]'); if (!b) return; const a = b.dataset.a; const q = queries().find((x) => x.id === b.closest('li')?.dataset.id);
    if (a === 'close') return d.close();
    if (a === 'refreshAll') { await refreshAllQueries(); draw(); return; }
    if (!q) return;
    if (a === 'edit') { d.close(); await editor(q); return; }
    if (a === 'refresh') { if (await refreshQuery(q)) toast(`Το ερώτημα «${q.name}» ανανεώθηκε.`); draw(); return; }
    if (a === 'dup') { const c = { ...JSON.parse(JSON.stringify(q)), id: 'q' + Date.now().toString(36), name: uniqQ(q.name + ' (2)'), load: null }; S.doc.structural('Αντίγραφο ερωτήματος', () => queries().push(c)); draw(); return; }
    if (a === 'del') { const r = await dialog({ title: 'Διαγραφή ερωτήματος', body: `<p>Διαγραφή του «${esc(q.name)}»;${q.load ? ' Τα δεδομένα στο φύλλο μένουν, αλλά δεν θα ανανεώνονται.' : ''}</p>`, ok: 'Διαγραφή' }); if (!r) return; S.doc.structural('Διαγραφή ερωτήματος', () => { S.wb.queries = queries().filter((x) => x.id !== q.id); }); draw(); }
  });
  d.addEventListener('close', () => { d.remove(); $('#cellInput').focus(); });
  d.showModal();
}
/** Ανανέωση όλων: ερωτήματα και μετά συγκεντρωτικοί πίνακες (όπως στο Excel). */
export async function refreshAllData() { await refreshAllQueries(); commands.pivotRefreshAll?.(); }
Object.assign(commands, { pqFromCsv, pqFromTable, pqManage, refreshAllData });
