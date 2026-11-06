// Στοιχεία αλληλογραφίας: συγχώνευση, φάκελοι, ετικέτες.
import { $, $$, ch, commands, defaultPage, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, setDirty, setDocName, toast } from '../app/ui.js';
import { mergeCtx } from '../editor/fields.js';
import { layoutPageBreaks } from '../editor/layout.js';
import { confirmDiscard } from './file.js';
import { applyPage } from './page.js';

/* ---------- Στοιχεία αλληλογραφίας ---------- */
export const merge = { type: 'letters', fields: ['Τίτλος', 'Όνομα', 'Επώνυμο', 'Εταιρεία', 'Διεύθυνση', 'Πόλη', 'ΤΚ', 'Email'], rows: [], idx: 0, preview: false };
export function mergeInfo() {
  $('#recInfo').textContent = merge.rows.length ? `Παραλήπτης ${merge.idx + 1} από ${merge.rows.length}${merge.rows.some((r) => r._off) ? ` (${merge.rows.filter((r) => !r._off).length} επιλεγμένοι)` : ''}` : 'Χωρίς παραλήπτες';
  $('#recNum').value = merge.rows.length ? merge.idx + 1 : '';
  mergeCtx.preview = merge.preview; mergeCtx.record = merge.rows[merge.idx] || null;
  document.body.classList.toggle('merge-preview', merge.preview);
  $$('[data-cmd="previewResults"]').forEach((b) => b.classList.toggle('on', merge.preview));
  editor.emit('mergePreview');
}
export function parseCsv(text) {
  text = text.replace(/^﻿/, '');
  const delim = (text.split('\n')[0].match(/;/g) || []).length > (text.split('\n')[0].match(/,/g) || []).length ? ';' : (text.includes('\t') ? '\t' : ',');
  const rows = []; let row = []; let cur = ''; let q = false;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (q) { if (c === '"') { if (text[i + 1] === '"') { cur += '"'; i++; } else q = false; } else cur += c; }
    else if (c === '"') q = true;
    else if (c === delim) { row.push(cur); cur = ''; }
    else if (c === '\n' || c === '\r') { if (c === '\r' && text[i + 1] === '\n') i++; row.push(cur); cur = ''; if (row.some((x) => x.trim())) rows.push(row); row = []; }
    else cur += c;
  }
  row.push(cur); if (row.some((x) => x.trim())) rows.push(row);
  return rows;
}
async function recipientsDialog() {
  const r = await dialog('Λίστα παραληπτών', `<p class="muted small">Συμπλήρωσε τον πίνακα (μία γραμμή ανά παραλήπτη). Πρώτη γραμμή: ονόματα πεδίων, χωρισμένα με ;</p>
    <textarea id="rcpT" style="height:240px;font-family:Consolas,monospace;font-size:12px">${escHtml([merge.fields.join(';'), ...merge.rows.map((x) => merge.fields.map((f) => x[f] ?? '').join(';'))].join('\n'))}</textarea>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r !== 'ok') return;
  setRecipients(parseCsv($('#rcpT').value));
}
export function setRecipients(rows) {
  if (!rows.length) return;
  merge.fields = rows[0].map((x) => x.trim()).filter(Boolean);
  merge.rows = rows.slice(1).map((r) => Object.fromEntries(merge.fields.map((f, i) => [f, (r[i] ?? '').trim()])));
  merge.idx = 0; mergeInfo();
  toast(`Φορτώθηκαν ${merge.rows.length} παραλήπτες με πεδία: ${escHtml(merge.fields.join(', '))}.`);
}
export function renderMergeFieldMenu() {
  $('#mergeFieldMenu').innerHTML = merge.fields.map((f) => `<button data-mfield="${escHtml(f)}">${escHtml(f)}</button>`).join('');
  $$('#mergeFieldMenu [data-mfield]').forEach((b) => b.addEventListener('click', () => { closeMenus(); ch().insertContent({ type: 'mergeField', attrs: { name: b.dataset.mfield } }).run(); }));
}
const mf = (n) => ({ type: 'mergeField', attrs: { name: n } });
const hasF = (n) => merge.fields.includes(n);
function mergedJson(rec) {
  const json = editor.getJSON();
  const walk = (n) => {
    if (n.type === 'mergeField') return { type: 'text', text: String(rec[n.attrs.name] ?? '') || ' ' };
    if (n.content) n.content = n.content.map(walk).filter((x) => !(x.type === 'text' && !x.text));
    return n;
  };
  return walk(JSON.parse(JSON.stringify(json)));
}
async function buildMerged() {
  if (!merge.rows.length) { toast('Επίλεξε πρώτα παραλήπτες.', null, true); return null; }
  const content = [];
  merge.rows.forEach((rec, i) => { if (i) content.push({ type: 'pageBreak' }); content.push(...(mergedJson(rec).content || [])); });
  return { type: 'doc', content };
}
async function envelopeDialog() {
  const r = await dialog('Φάκελοι', `<label>Διεύθυνση παράδοσης</label><textarea id="evTo" style="height:80px">${merge.rows.length ? '(θα χρησιμοποιηθούν οι παραλήπτες της λίστας)' : ''}</textarea>
    <label>Διεύθυνση αποστολέα</label><textarea id="evFrom" style="height:70px">${escHtml(store.get('user', ''))}</textarea>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Δημιουργία φακέλου', value: 'ok', primary: true }]);
  if (r !== 'ok' || !(await confirmDiscard())) return;
  const from = $('#evFrom').value.split('\n'); const to = $('#evTo').value;
  const para = (lines, attrs = {}) => ({ type: 'paragraph', attrs, content: lines.flatMap((l, i) => (i ? [{ type: 'hardBreak' }] : []).concat(typeof l === 'string' ? (l ? [{ type: 'text', text: l }] : []) : l)) });
  const one = (toLines) => [para(from), { type: 'paragraph' }, { type: 'paragraph' }, para(toLines, { indent: 9 })];
  let content;
  if (merge.rows.length && to.startsWith('(')) {
    content = []; merge.rows.forEach((rec, i) => { if (i) content.push({ type: 'pageBreak' }); content.push(...one([[merge.fields.slice(0, 3).map((f) => rec[f]).filter(Boolean).join(' ')], ...merge.fields.slice(3, 7).map((f) => rec[f]).filter(Boolean)].map((x) => (Array.isArray(x) ? x[0] : x)))); });
  } else content = one(to.split('\n'));
  state.page = { ...defaultPage(), size: 'DL', orientation: 'portrait', margins: 'narrow' };
  editor.commands.setContent({ type: 'doc', content }); applyPage(); setDocName('Φάκελος.docx', null); setDirty(true);
}
async function labelsDialog() {
  const r = await dialog('Ετικέτες', `<div class="grid2"><div><label>Στήλες</label><input type="number" id="lbC" min="1" max="4" value="3"></div><div><label>Γραμμές ανά σελίδα</label><input type="number" id="lbR" min="1" max="12" value="8"></div></div>
    <label>Κείμενο ετικέτας ${merge.rows.length ? '(κενό = διευθύνσεις από τη λίστα παραληπτών)' : ''}</label><textarea id="lbT" style="height:80px"></textarea>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Δημιουργία ετικετών', value: 'ok', primary: true }]);
  if (r !== 'ok' || !(await confirmDiscard())) return;
  const C = Math.max(1, +$('#lbC').value); const R = Math.max(1, +$('#lbR').value); const txt = $('#lbT').value.trim();
  const items = txt || !merge.rows.length ? Array(C * R).fill(txt || 'Ετικέτα') : merge.rows.map((rec) => merge.fields.slice(0, 7).map((f) => rec[f]).filter(Boolean).join('\n'));
  const rows = []; for (let i = 0; i < items.length; i += C) rows.push(items.slice(i, i + C));
  const cell = (t) => ({ type: 'tableCell', content: [{ type: 'paragraph', content: String(t || '').split('\n').flatMap((l, i) => (i ? [{ type: 'hardBreak' }] : []).concat(l ? [{ type: 'text', text: l }] : [])) }] });
  const table = { type: 'table', attrs: { tstyle: 'plain' }, content: rows.map((r2) => ({ type: 'tableRow', content: Array.from({ length: C }, (_, i) => cell(r2[i])) })) };
  state.page = { ...defaultPage(), margins: 'narrow' };
  editor.commands.setContent({ type: 'doc', content: [table] }); applyPage(); setDocName('Ετικέτες.docx', null); setDirty(true);
}

/** Συνδέει τα στοιχεία της διεπαφής (καλείται μία φορά στην εκκίνηση). */
export function init() {
  Object.assign(commands, {
    typeRecipients: () => { closeMenus(); recipientsDialog(); },
    editRecipients: () => recipientsDialog(),
    importRecipients: async () => {
      closeMenus();
      const inp = document.createElement('input'); inp.type = 'file'; inp.accept = '.csv,.txt,.tsv';
      inp.onchange = async () => { const f = inp.files[0]; if (!f) return; let t = new TextDecoder('utf-8').decode(await f.arrayBuffer()); if (t.includes('�')) t = new TextDecoder('windows-1253').decode(await f.arrayBuffer()); setRecipients(parseCsv(t)); };
      inp.click();
    },
    highlightFields: () => { document.body.classList.toggle('hl-fields'); $$('[data-cmd="highlightFields"]').forEach((b) => b.classList.toggle('on', document.body.classList.contains('hl-fields'))); },
    addressBlock: () => {
      const lines = [[hasF('Τίτλος') && 'Τίτλος', hasF('Όνομα') && 'Όνομα', hasF('Επώνυμο') && 'Επώνυμο'].filter(Boolean), [hasF('Εταιρεία') && 'Εταιρεία'].filter(Boolean), [hasF('Διεύθυνση') && 'Διεύθυνση'].filter(Boolean), [hasF('ΤΚ') && 'ΤΚ', hasF('Πόλη') && 'Πόλη'].filter(Boolean)].filter((l) => l.length);
      if (!lines.length) lines.push([merge.fields[0]]);
      const content = []; lines.forEach((l, i) => { l.forEach((f, j) => { if (j) content.push({ type: 'text', text: ' ' }); content.push(mf(f)); }); if (i < lines.length - 1) content.push({ type: 'hardBreak' }); });
      ch().insertContent({ type: 'paragraph', content }).run();
    },
    greetingLine: () => ch().insertContent({ type: 'paragraph', content: [{ type: 'text', text: 'Αγαπητέ/ή ' }, ...(hasF('Τίτλος') ? [mf('Τίτλος'), { type: 'text', text: ' ' }] : []), mf(hasF('Επώνυμο') ? 'Επώνυμο' : merge.fields[0]), { type: 'text', text: ',' }] }).run(),
    previewResults: () => { if (!merge.rows.length) return toast('Επίλεξε πρώτα παραλήπτες.'); merge.preview = !merge.preview; mergeInfo(); },
    recFirst: () => { merge.idx = 0; mergeInfo(); }, recLast: () => { merge.idx = Math.max(0, merge.rows.length - 1); mergeInfo(); },
    recPrev: () => { merge.idx = Math.max(0, merge.idx - 1); mergeInfo(); }, recNext: () => { merge.idx = Math.min(merge.rows.length - 1, merge.idx + 1); mergeInfo(); },
    mergeToDoc: async () => { closeMenus(); const doc = await buildMerged(); if (!doc) return; if (!(await confirmDiscard())) return; editor.commands.setContent(doc); setDocName('Συγχώνευση.docx', null); setDirty(true); merge.preview = false; mergeInfo(); layoutPageBreaks(editor); toast(`Δημιουργήθηκαν ${merge.rows.length} έγγραφα σε ένα αρχείο.`); },
    mergePrint: async () => { closeMenus(); const doc = await buildMerged(); if (!doc) return; const keep = editor.getJSON(); editor.commands.setContent(doc, { emitUpdate: false }); layoutPageBreaks(editor); setTimeout(() => { window.print(); editor.commands.setContent(keep, { emitUpdate: false }); layoutPageBreaks(editor); }, 400); },
    envelopes: () => envelopeDialog(), labels: () => labelsDialog(),
  });
  $('#recNum').addEventListener('change', (e) => { merge.idx = Math.max(0, Math.min(merge.rows.length - 1, (+e.target.value || 1) - 1)); mergeInfo(); });
  document.addEventListener('click', (e) => {
    const b = e.target.closest('[data-merge-type]'); if (!b) return;
    closeMenus(); merge.type = b.dataset.mergeType;
    if (merge.type === 'envelopes') return envelopeDialog();
    if (merge.type === 'labels') return labelsDialog();
    if (merge.type === 'normal') { merge.preview = false; mergeInfo(); return toast('Το έγγραφο επανήλθε σε κανονικό.'); }
    toast('Έναρξη συγχώνευσης: ' + b.textContent + '. Επόμενο βήμα: «Επιλογή παραληπτών».');
  });
}
