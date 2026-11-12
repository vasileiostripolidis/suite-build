// Δεδομένα → Μοντέλο δεδομένων (απλοποιημένο Power Pivot): πίνακες, σχέσεις, μέτρα και συγκεντρωτικός από το μοντέλο.
import { S, $, toast, emit, commands } from './state.js';
import { render } from './grid.js';
import { dialog } from './dialogs.js';
import { modelOf, tableData, checkRelationship, detectRelationships, parseMeasure, evalMeasure, modelSource, measureMap } from '../core/model.js';
import { newPivotOnSheet } from './pivots.js';

const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
const FMTS = [['', 'Γενική'], ['#,##0', '#.##0'], ['#,##0.00', '#.##0,00'], ['0%', 'Ποσοστό'], ['0.00%', 'Ποσοστό με 2 δεκαδικά'], ['#,##0.00 €', 'Νομισματική (€)']];
/** Αλλαγή του μοντέλου με αναίρεση. */
const change = (label, fn) => { S.doc.structural(label, () => { const M = modelOf(S.wb); fn(M); }); emit('changed'); render(); };

export async function dataModel() {
  if (!S.wb.tables.length) return toast('Το μοντέλο δεδομένων χρησιμοποιεί πίνακες. Μετατρέψτε πρώτα τα δεδομένα σε πίνακα (Ctrl+T).', 4500);
  const d = document.createElement('dialog'); d.className = 'dm-dlg'; let tab = 'tables';
  const draw = () => {
    const M = modelOf(S.wb); const inM = (n) => M.tables.some((x) => x.toLowerCase() === n.toLowerCase());
    const body = tab === 'tables'
      ? `<div class="fc-note">Επιλέξτε τους πίνακες του βιβλίου που μπαίνουν στο μοντέλο δεδομένων.</div><div class="dm-list">${S.wb.tables.map((t) => { const td = tableData(S.wb, t.name); return `<label class="rad"><input type="checkbox" data-t="${esc(t.name)}"${inM(t.name) ? ' checked' : ''}> <b>${esc(t.name)}</b> <small>(${esc(S.wb.sheets[t.sheet]?.name)}, ${td?.rows.length ?? 0} γραμμές: ${esc((td?.cols || []).join(', '))})</small></label>`; }).join('')}</div>`
      : tab === 'rels'
        ? `<div class="fc-note">Σχέση «πολλά-προς-ένα»: κάθε γραμμή του πίνακα «πολλά» (π.χ. Πωλήσεις) αντιστοιχεί σε μία γραμμή του πίνακα «ένα» (π.χ. Πελάτες).</div><ul class="dm-rels">${M.rels.map((r, i) => `<li><span><b>${esc(r.from.table)}</b>[${esc(r.from.col)}] → <b>${esc(r.to.table)}</b>[${esc(r.to.col)}]</span><button type="button" class="pbtn" data-del-rel="${i}">Διαγραφή</button></li>`).join('') || '<li class="empty">Δεν υπάρχουν σχέσεις.</li>'}</ul>
          <div class="dm-row"><button type="button" class="pbtn" data-a="newRel">Νέα σχέση…</button><button type="button" class="pbtn" data-a="detect">Αυτόματος εντοπισμός</button></div>`
        : `<ul class="dm-rels">${M.measures.map((m, i) => `<li><span><b>${esc(m.name)}</b> := <code>${esc(m.formula)}</code></span><span><button type="button" class="pbtn" data-edit-m="${i}">Επεξεργασία</button><button type="button" class="pbtn" data-del-m="${i}">Διαγραφή</button></span></li>`).join('') || '<li class="empty">Δεν υπάρχουν μέτρα.</li>'}</ul><div class="dm-row"><button type="button" class="pbtn" data-a="newM">Νέο μέτρο…</button></div>
          <div class="fc-note">Μέτρα με υποσύνολο της DAX: SUM, AVERAGE, MIN, MAX, COUNT, COUNTA, COUNTROWS, DISTINCTCOUNT, DIVIDE, ABS, ROUND, IF, BLANK, αναφορές <code>Πίνακας[Στήλη]</code> και <code>[Μέτρο]</code>, τελεστές + − * /.</div>`;
    d.innerHTML = `<div class="dlg-h">Μοντέλο δεδομένων</div><div class="dm-tabs">${[['tables', 'Πίνακες'], ['rels', 'Σχέσεις'], ['measures', 'Μέτρα']].map(([k, l]) => `<button type="button" class="${tab === k ? 'on' : ''}" data-tab="${k}">${l}</button>`).join('')}</div><div class="dlg-b">${body}</div>
      <div class="dlg-f"><button type="button" class="pbtn" data-a="pivot"${M.tables.length ? '' : ' disabled'}>Συγκεντρωτικός από το μοντέλο…</button><span style="flex:1"></span><button type="button" class="pbtn primary" data-a="close">Κλείσιμο</button></div>`;
  };
  const relDialog = async () => {
    const M = modelOf(S.wb); if (M.tables.length < 2) return toast('Χρειάζονται τουλάχιστον δύο πίνακες στο μοντέλο.');
    const opts = (sel) => M.tables.map((t) => `<option${t === sel ? ' selected' : ''}>${esc(t)}</option>`).join('');
    const colsOf = (t) => (tableData(S.wb, t)?.cols || []).map((c) => `<option>${esc(c)}</option>`).join('');
    const r = await dialog({ title: 'Δημιουργία σχέσης', width: '480px', body: `<label>Πίνακας («πολλά»):<select name="ft">${opts(M.tables[0])}</select></label><label>Στήλη:<select name="fc">${colsOf(M.tables[0])}</select></label><label>Σχετικός πίνακας («ένα»):<select name="tt">${opts(M.tables[1])}</select></label><label>Σχετική στήλη (μοναδικές τιμές):<select name="tc">${colsOf(M.tables[1])}</select></label>`,
      onOpen: (dd) => { const link = (t, c) => { dd.querySelector(`[name=${t}]`).addEventListener('change', (e) => { dd.querySelector(`[name=${c}]`).innerHTML = colsOf(e.target.value); }); }; link('ft', 'fc'); link('tt', 'tc'); } });
    if (!r) return; const rel = { from: { table: r.ft, col: r.fc }, to: { table: r.tt, col: r.tc } };
    const err = checkRelationship(S.wb, rel); if (err) return toast(err, 5000);
    if (M.rels.some((x) => x.from.table === r.ft && x.to.table === r.tt)) return toast('Υπάρχει ήδη σχέση ανάμεσα σε αυτούς τους πίνακες.');
    change('Σχέση μοντέλου', (m) => m.rels.push(rel));
  };
  const measureDialog = async (i) => {
    const M = modelOf(S.wb); const cur = i != null ? M.measures[i] : { name: '', table: M.tables[0], formula: '' };
    const cols = M.tables.flatMap((t) => (tableData(S.wb, t)?.cols || []).map((c) => `${t}[${c}]`));
    const r = await dialog({ title: i != null ? 'Επεξεργασία μέτρου' : 'Νέο μέτρο', width: '540px', body: `<label>Όνομα μέτρου:<input name="name" value="${esc(cur.name)}"></label><label>Πίνακας:<select name="table">${M.tables.map((t) => `<option${t === cur.table ? ' selected' : ''}>${esc(t)}</option>`).join('')}</select></label><label>Τύπος (DAX):<textarea name="f" rows="3" spellcheck="false" placeholder="π.χ. SUM(Πωλήσεις[Ποσό])">${esc(cur.formula)}</textarea></label><label>Μορφή:<select name="fmt">${FMTS.map(([k, l]) => `<option value="${esc(k)}"${k === (cur.numFmt || '') ? ' selected' : ''}>${l}</option>`).join('')}</select></label><div class="fc-note">Στήλες: ${cols.slice(0, 40).map(esc).join(', ')}${cols.length > 40 ? '…' : ''}</div>` });
    if (!r) return; const name = r.name.trim(); if (!name) return toast('Δώστε όνομα στο μέτρο.');
    if (M.measures.some((m, k) => k !== i && m.name.toLowerCase() === name.toLowerCase())) return toast('Υπάρχει ήδη μέτρο με αυτό το όνομα.');
    let ast; try { ast = parseMeasure(r.f); } catch (e) { return toast('Σφάλμα στον τύπο: ' + e.message, 5000); }
    // δοκιμή πάνω σε όλα τα δεδομένα του πίνακα
    const src = modelSource(S.wb, r.table); const ms = measureMap(S.wb); ms.set(name.toLowerCase(), ast);
    let v; try { v = evalMeasure(ast, src?.recs || [], { fields: src?.fields || [], measures: ms }); } catch (e) { return toast('Σφάλμα στον τύπο: ' + e.message, 5000); }
    const m = { name, table: r.table, formula: r.f.trim(), ...(r.fmt ? { numFmt: r.fmt } : {}) };
    change(i != null ? 'Επεξεργασία μέτρου' : 'Νέο μέτρο', (mm) => { if (i != null) { const old = mm.measures[i].name; mm.measures[i] = m; if (old !== name) for (const sh of S.wb.sheets) for (const pv of sh.pivots || []) for (const x of pv.values || []) if (x.field === old) { x.field = name; x.name = name; } } else mm.measures.push(m); });
    toast(`Μέτρο «${name}» = ${typeof v === 'number' ? +v.toPrecision(10) : v ?? '(κενό)'} για όλο τον πίνακα.`, 3500);
    if (i != null) commands.pivotRefreshAll?.();
  };
  draw(); document.body.appendChild(d);
  d.addEventListener('change', (e) => { const cb = e.target.closest('[data-t]'); if (!cb) return; const n = cb.dataset.t; change(cb.checked ? 'Προσθήκη στο μοντέλο δεδομένων' : 'Αφαίρεση από το μοντέλο δεδομένων', (M) => { M.tables = cb.checked ? [...M.tables, n] : M.tables.filter((x) => x !== n); if (!cb.checked) M.rels = M.rels.filter((r) => r.from.table !== n && r.to.table !== n); }); draw(); });
  d.addEventListener('click', async (e) => {
    const t = e.target.closest('[data-tab]'); if (t) { tab = t.dataset.tab; draw(); return; }
    const dr = e.target.closest('[data-del-rel]'); if (dr) { change('Διαγραφή σχέσης', (M) => M.rels.splice(+dr.dataset.delRel, 1)); draw(); return; }
    const dm = e.target.closest('[data-del-m]'); if (dm) { change('Διαγραφή μέτρου', (M) => M.measures.splice(+dm.dataset.delM, 1)); draw(); return; }
    const em = e.target.closest('[data-edit-m]'); if (em) { await measureDialog(+em.dataset.editM); draw(); return; }
    const b = e.target.closest('[data-a]'); if (!b) return;
    switch (b.dataset.a) {
      case 'close': d.close(); break;
      case 'newRel': await relDialog(); draw(); break;
      case 'detect': { const found = detectRelationships(S.wb); if (!found.length) toast('Δεν εντοπίστηκαν νέες σχέσεις (χρειάζονται στήλες με ίδιο όνομα και μοναδικές τιμές στην πλευρά «ένα»).', 4500); else { change('Αυτόματες σχέσεις', (M) => M.rels.push(...found)); toast(`Δημιουργήθηκαν ${found.length} σχέσεις.`); } draw(); break; }
      case 'newM': await measureDialog(); draw(); break;
      case 'pivot': d.close(); await modelPivot(); break;
      default: break;
    }
  });
  d.addEventListener('close', () => { d.remove(); $('#cellInput').focus(); });
  d.showModal();
}
/** Συγκεντρωτικός από το μοντέλο: η βάση είναι ο πίνακας «πολλά» με τις περισσότερες σχέσεις. */
export async function modelPivot() {
  const M = modelOf(S.wb); if (!M.tables.length) { toast('Προσθέστε πρώτα πίνακες στο μοντέλο δεδομένων.'); return dataModel(); }
  const score = (t) => M.rels.filter((r) => r.from.table === t).length * 10 - M.rels.filter((r) => r.to.table === t).length;
  const best = [...M.tables].sort((a, b) => score(b) - score(a))[0];
  let base = best;
  if (M.tables.length > 1) { const r = await dialog({ title: 'Συγκεντρωτικός από το μοντέλο δεδομένων', body: `<label>Βασικός πίνακας (γεγονότων):<select name="b">${M.tables.map((t) => `<option${t === best ? ' selected' : ''}>${esc(t)}</option>`).join('')}</select></label><div class="fc-note">Τα πεδία των σχετικών πινάκων και τα μέτρα εμφανίζονται στη λίστα πεδίων.</div>` }); if (!r) return; base = r.b; }
  newPivotOnSheet('=ΜΟΝΤΕΛΟ:' + base);
}
Object.assign(commands, { dataModel, modelPivot });
