// Στοιχεία αλληλογραφίας (συμπληρώματα): πηγές δεδομένων (CSV, Excel .xlsx, πίνακας Word/HTML, vCard, JSON), επεξεργασία λίστας
// (επιλογή/ταξινόμηση/φίλτρο/διπλότυπα/εύρεση), αντιστοίχιση πεδίων, μπλοκ διεύθυνσης/χαιρετισμός με επιλογές, κανόνες
// (Ask, Fill-in, If…Then…Else, Merge Record #, Merge Sequence #, Next Record (If), Set Bookmark, Skip Record If),
// διακόπτες πεδίων συγχώνευσης, έλεγχος σφαλμάτων, συγχώνευση σε email, ενημέρωση ετικετών, οδηγός 6 βημάτων.
import { $, $$, ch, commands, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, setDirty, setDocName, toast, toggleMenu } from '../app/ui.js';
import { evaluateField, formatDate, formatGeneral, formatNumber, parseDateLoose, parseField, parseNum } from '../editor/fieldengine.js';
import { fieldCtx, mergeCtx } from '../editor/fields.js';
import { layoutPageBreaks } from '../editor/layout.js';
import { confirmDiscard } from './file.js';
import { merge, mergeInfo, parseCsv, setRecipients } from './mailings.js';
import * as P from '../core/platform.js';
import { DOMSerializer } from '@tiptap/pm/model';

const STD = ['Τίτλος', 'Όνομα', 'Επώνυμο', 'Επίθημα', 'Εταιρεία', 'Διεύθυνση 1', 'Διεύθυνση 2', 'Πόλη', 'Νομός', 'ΤΚ', 'Χώρα', 'Email', 'Τηλέφωνο'];
const GUESS = { 'Τίτλος': /^(τίτλος|προσφώνηση|title|salutation)$/i, 'Όνομα': /^(όνομα|first ?name|given)/i, 'Επώνυμο': /^(επώνυμο|last ?name|surname|family)/i, 'Εταιρεία': /^(εταιρεία|company|οργανισμός)/i, 'Διεύθυνση 1': /^(διεύθυνση|οδός|address)( ?1)?$/i, 'Διεύθυνση 2': /^(διεύθυνση|address) ?2$/i, 'Πόλη': /^(πόλη|city|town)/i, 'Νομός': /^(νομός|περιφέρεια|state|region)/i, 'ΤΚ': /^(τκ|τ\.κ\.|ταχ.*κώδ.*|zip|postal)/i, 'Χώρα': /^(χώρα|country)/i, 'Email': /^(e-?mail|ηλ.*ταχ)/i, 'Τηλέφωνο': /^(τηλέφωνο|τηλ|phone|mobile|κινητό)/i, 'Επίθημα': /^(επίθημα|suffix)/i };
const map = () => { merge.map = merge.map || {}; for (const k of STD) if (!(k in merge.map)) merge.map[k] = merge.fields.find((f) => GUESS[k]?.test(f.trim())) || (merge.fields.includes(k) ? k : ''); return merge.map; };
const val = (rec, std) => { const f = map()[std]; return f ? String(rec[f] ?? '') : ''; };
const active = () => merge.rows.filter((r) => !r._off);

/* ---------- Μορφοποίηση τιμών με διακόπτες (\b \f \# \@ \*) ---------- */
function formatMerge(v, sw) {
  let s = String(v ?? '');
  if (!sw) return s;
  if (s && sw.date) { const d = parseDateLoose(s); if (d) s = formatDate(d, sw.date); }
  if (s && sw.num) { const n = parseNum(s); if (!isNaN(n)) s = formatNumber(n, sw.num); }
  if (s && sw.fmt) s = formatGeneral(s, sw.fmt);
  return s ? (sw.before || '') + s + (sw.after || '') : '';
}
mergeCtx.format = formatMerge;

/* ---------- Πηγές δεδομένων ---------- */
async function xlsxRows(data) {
  const { default: JSZip } = await import('jszip'); const z = await JSZip.loadAsync(data);
  const ss = z.file('xl/sharedStrings.xml') ? [...new DOMParser().parseFromString(await z.file('xl/sharedStrings.xml').async('string'), 'application/xml').getElementsByTagName('si')].map((si) => [...si.getElementsByTagName('t')].map((t) => t.textContent).join('')) : [];
  const wb = new DOMParser().parseFromString(await z.file('xl/workbook.xml').async('string'), 'application/xml');
  const sheets = [...wb.getElementsByTagName('sheet')].map((s) => s.getAttribute('name'));
  const rels = new DOMParser().parseFromString(await z.file('xl/_rels/workbook.xml.rels').async('string'), 'application/xml');
  const relMap = Object.fromEntries([...rels.getElementsByTagName('Relationship')].map((r) => [r.getAttribute('Id'), r.getAttribute('Target')]));
  let pick = 0;
  if (sheets.length > 1) {
    const r = await dialog('Επιλογή πίνακα', `<label>Φύλλο εργασίας</label><select id="xsSheet">${sheets.map((s, i) => `<option value="${i}">${escHtml(s)}</option>`).join('')}</select><label class="tg"><input type="checkbox" id="xsHead" checked> Η πρώτη γραμμή περιέχει κεφαλίδες στηλών</label>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
    if (r !== 'ok') return null; pick = +$('#xsSheet').value;
  }
  const rid = [...wb.getElementsByTagName('sheet')][pick].getAttribute('r:id') || [...wb.getElementsByTagName('sheet')][pick].getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
  const path = 'xl/' + (relMap[rid] || `worksheets/sheet${pick + 1}.xml`).replace(/^\/?xl\//, '');
  const sh = new DOMParser().parseFromString(await z.file(path).async('string'), 'application/xml');
  const col = (ref) => ref.replace(/\d+/g, '').split('').reduce((a, c) => a * 26 + c.charCodeAt(0) - 64, 0) - 1;
  const out = [];
  for (const row of sh.getElementsByTagName('row')) {
    const arr = [];
    for (const c of row.getElementsByTagName('c')) {
      const t = c.getAttribute('t'); const v = c.getElementsByTagName('v')[0]?.textContent ?? c.getElementsByTagName('t')[0]?.textContent ?? '';
      let x = t === 's' ? ss[+v] ?? '' : v;
      const st = c.getAttribute('s'); if (!t && /^\d{5}(\.\d+)?$/.test(x) && st) { const d = new Date(Math.round((+x - 25569) * 86400000)); if (d.getFullYear() > 1950 && d.getFullYear() < 2100) x = d.toLocaleDateString('el-GR'); }
      arr[col(c.getAttribute('r') || 'A')] = x;
    }
    out.push(Array.from(arr, (x) => x ?? ''));
  }
  return out.filter((r) => r.some((x) => String(x).trim()));
}
function tableRows(html) { const d = new DOMParser().parseFromString(html, 'text/html'); const t = d.querySelector('table'); return t ? [...t.querySelectorAll('tr')].map((tr) => [...tr.querySelectorAll('td,th')].map((c) => c.textContent.trim())) : []; }
function vcfRows(text) {
  const cards = text.split(/BEGIN:VCARD/i).slice(1); const rows = [['Τίτλος', 'Όνομα', 'Επώνυμο', 'Εταιρεία', 'Διεύθυνση 1', 'Πόλη', 'Νομός', 'ΤΚ', 'Χώρα', 'Email', 'Τηλέφωνο']];
  for (const c of cards) {
    const g = (k) => (c.match(new RegExp(`^${k}(?:;[^:]*)?:(.*)$`, 'im'))?.[1] || '').trim();
    const n = g('N').split(';'); const adr = g('ADR').split(';');
    rows.push([n[3] || '', n[1] || '', n[0] || '', g('ORG').split(';')[0], adr[2] || '', adr[3] || '', adr[4] || '', adr[5] || '', adr[6] || '', g('EMAIL'), g('TEL')]);
  }
  return rows;
}
async function importRecipients() {
  closeMenus();
  const f = await P.openFile(); if (!f) return;
  const ext = f.name.split('.').pop().toLowerCase(); let rows = null;
  try {
    if (ext === 'xlsx' || ext === 'xlsm') rows = await xlsxRows(f.data);
    else if (['docx', 'docm', 'dotx'].includes(ext)) { const { docxToHtml } = await import('../io/docx-import.js'); rows = tableRows((await docxToHtml(f.data)).html); }
    else {
      let t = new TextDecoder('utf-8').decode(f.data); if (t.includes('�')) t = new TextDecoder('windows-1253').decode(f.data);
      if (ext === 'html' || ext === 'htm') rows = tableRows(t);
      else if (ext === 'vcf') rows = vcfRows(t);
      else if (ext === 'json') { const arr = JSON.parse(t); const keys = [...new Set(arr.flatMap((o) => Object.keys(o)))]; rows = [keys, ...arr.map((o) => keys.map((k) => String(o[k] ?? '')))]; }
      else if (ext === 'xls' || ext === 'mdb' || ext === 'accdb') return toast('Τα παλιά αρχεία Excel (.xls) και Access δεν υποστηρίζονται. Αποθήκευσέ τα ως .xlsx ή .csv.', null, true);
      else rows = parseCsv(t);
    }
  } catch (e) { return toast('Δεν διαβάστηκε η λίστα: ' + escHtml(e.message || ''), null, true); }
  if (!rows?.length) return toast('Δεν βρέθηκαν δεδομένα (για Word/HTML χρειάζεται πίνακας).', null, true);
  setRecipients(rows); merge.map = null; map(); merge.source = f.name; mergeInfo();
}

/* ---------- Επεξεργασία λίστας παραληπτών ---------- */
async function editRecipients() {
  closeMenus();
  if (!merge.rows.length) return commands.typeRecipients();
  let sortK = null; let asc = true; let q = '';
  await dialog('Παραλήπτες συγχώνευσης αλληλογραφίας', `<p class="muted small">Αυτή είναι η λίστα παραληπτών${merge.source ? ` (${escHtml(merge.source)})` : ''}. Χρησιμοποίησε τα πλαίσια ελέγχου για να προσθέσεις ή να αφαιρέσεις παραλήπτες. Κλικ στην κεφαλίδα για ταξινόμηση, διπλό κλικ σε κελί για αλλαγή.</p>
    <div class="ms-row"><input type="text" id="erQ" placeholder="Φίλτρο / εύρεση παραλήπτη" style="flex:1"><button type="button" class="pill sm" id="erAll">Όλοι</button><button type="button" class="pill sm" id="erNone">Κανένας</button><button type="button" class="pill sm" id="erDup">Εύρεση διπλοτύπων</button><button type="button" class="pill sm" id="erAdd">+ Νέος</button><button type="button" class="pill sm" id="erExport">Εξαγωγή CSV</button></div>
    <div class="er-wrap"><table class="src er-table"><thead id="erHead"></thead><tbody id="erBody"></tbody></table></div>`,
  [{ label: 'OK', value: 'ok', primary: true }], (d) => {
    const draw = () => {
      d.querySelector('#erHead').innerHTML = `<tr><th></th>${merge.fields.map((f) => `<th data-k="${escHtml(f)}">${escHtml(f)}${sortK === f ? (asc ? ' ▲' : ' ▼') : ''}</th>`).join('')}</tr>`;
      const idx = merge.rows.map((r, i) => i).filter((i) => !q || merge.fields.some((f) => String(merge.rows[i][f] ?? '').toLowerCase().includes(q)));
      d.querySelector('#erBody').innerHTML = idx.map((i) => `<tr data-i="${i}" class="${merge.rows[i]._dup ? 'dup' : ''}"><td><input type="checkbox" data-on="${i}" ${merge.rows[i]._off ? '' : 'checked'}></td>${merge.fields.map((f) => `<td data-f="${escHtml(f)}">${escHtml(merge.rows[i][f] ?? '')}</td>`).join('')}</tr>`).join('');
    };
    d.querySelector('#erHead').addEventListener('click', (e) => { const th = e.target.closest('[data-k]'); if (!th) return; if (sortK === th.dataset.k) asc = !asc; else { sortK = th.dataset.k; asc = true; } merge.rows.sort((a, b) => String(a[sortK] ?? '').localeCompare(String(b[sortK] ?? ''), 'el', { numeric: true }) * (asc ? 1 : -1)); draw(); });
    d.querySelector('#erBody').addEventListener('change', (e) => { const c = e.target.closest('[data-on]'); if (c) merge.rows[+c.dataset.on]._off = !c.checked; });
    d.querySelector('#erBody').addEventListener('dblclick', (e) => { const td = e.target.closest('td[data-f]'); if (!td) return; const i = +td.parentElement.dataset.i; const v = prompt(td.dataset.f, merge.rows[i][td.dataset.f] ?? ''); if (v != null) { merge.rows[i][td.dataset.f] = v; draw(); } });
    d.querySelector('#erBody').addEventListener('click', (e) => { const tr = e.target.closest('tr[data-i]'); if (tr && !e.target.closest('input')) { merge.idx = +tr.dataset.i; mergeInfo(); } });
    d.querySelector('#erQ').addEventListener('input', (e) => { q = e.target.value.toLowerCase(); draw(); });
    d.querySelector('#erAll').addEventListener('click', () => { merge.rows.forEach((r) => { r._off = false; }); draw(); });
    d.querySelector('#erNone').addEventListener('click', () => { merge.rows.forEach((r) => { r._off = true; }); draw(); });
    d.querySelector('#erDup').addEventListener('click', () => { const seen = new Map(); let n = 0; merge.rows.forEach((r) => { const k = merge.fields.map((f) => String(r[f] ?? '').trim().toLowerCase()).join('|'); r._dup = seen.has(k); if (r._dup) { n++; r._off = true; } seen.set(k, true); }); draw(); toast(n ? `Βρέθηκαν ${n} διπλότυπα (επισημάνθηκαν και αποεπιλέχθηκαν).` : 'Δεν βρέθηκαν διπλότυπα.'); });
    d.querySelector('#erAdd').addEventListener('click', () => { merge.rows.push(Object.fromEntries(merge.fields.map((f) => [f, '']))); draw(); d.querySelector('.er-wrap').scrollTop = 1e6; });
    d.querySelector('#erExport').addEventListener('click', async () => { const csv = [merge.fields, ...merge.rows.map((r) => merge.fields.map((f) => r[f] ?? ''))].map((r) => r.map((x) => /[;"\n]/.test(String(x)) ? `"${String(x).replace(/"/g, '""')}"` : x).join(';')).join('\r\n'); await P.saveFile(new TextEncoder().encode('﻿' + csv), { suggestedName: 'Παραλήπτες.csv' }); });
    draw();
  });
  mergeInfo();
}
async function findRecipient() {
  closeMenus();
  if (!merge.rows.length) return toast('Επίλεξε πρώτα παραλήπτες.');
  const r = await dialog('Εύρεση καταχώρισης', `<label>Εύρεση</label><input type="text" id="frQ"><label>Αναζήτηση σε</label><select id="frF"><option value="">Όλα τα πεδία</option>${merge.fields.map((f) => `<option>${escHtml(f)}</option>`).join('')}</select>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Εύρεση επόμενου', value: 'ok', primary: true }]);
  if (r !== 'ok') return; const q = $('#frQ').value.toLowerCase(); const f = $('#frF').value; if (!q) return;
  const n = merge.rows.length;
  for (let k = 1; k <= n; k++) { const i = (merge.idx + k) % n; const rec = merge.rows[i]; if ((f ? [f] : merge.fields).some((x) => String(rec[x] ?? '').toLowerCase().includes(q))) { merge.idx = i; merge.preview = true; mergeInfo(); return; } }
  toast('Δεν βρέθηκε.');
}

/* ---------- Αντιστοίχιση πεδίων ---------- */
async function matchFields() {
  closeMenus(); if (!merge.fields.length) return toast('Επίλεξε πρώτα παραλήπτες.');
  const m = map();
  const r = await dialog('Αντιστοίχιση πεδίων', `<p class="muted small">Για να χρησιμοποιήσεις τα ειδικά χαρακτηριστικά (Μπλοκ διεύθυνσης, Γραμμή χαιρετισμού), πες στο DOC ποια στήλη της λίστας σου αντιστοιχεί σε κάθε πεδίο.</p><div class="mf-grid">${STD.map((k) => `<label>${k}</label><select data-mf="${k}"><option value="">(χωρίς αντιστοίχιση)</option>${merge.fields.map((f) => `<option ${m[k] === f ? 'selected' : ''}>${escHtml(f)}</option>`).join('')}</select>`).join('')}</div>`,
    [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r !== 'ok') return; $$('[data-mf]').forEach((s) => { merge.map[s.dataset.mf] = s.value; }); toast('Η αντιστοίχιση αποθηκεύτηκε.');
}

/* ---------- Μπλοκ διεύθυνσης & χαιρετισμός ---------- */
const field = (name, sw = null) => ({ type: 'mergeField', attrs: { name, sw } });
async function addressBlock() {
  closeMenus(); if (!merge.fields.length) return toast('Επίλεξε πρώτα παραλήπτες.');
  const FMTS = [['full', 'κ. Γιάννης Παπαδόπουλος'], ['name', 'Γιάννης Παπαδόπουλος'], ['formal', 'κ. Παπαδόπουλος'], ['rev', 'Παπαδόπουλος Γιάννης']];
  const r = await dialog('Εισαγωγή μπλοκ διεύθυνσης', `<div class="grid2"><div><label>Μορφή ονόματος παραλήπτη</label><select id="abF" size="4">${FMTS.map(([k, l], i) => `<option value="${k}" ${i === 1 ? 'selected' : ''}>${l}</option>`).join('')}</select>
    <label class="tg"><input type="checkbox" id="abCo" checked> Εισαγωγή ονόματος εταιρείας</label><label class="tg"><input type="checkbox" id="abAd" checked> Εισαγωγή ταχυδρομικής διεύθυνσης</label><label class="tg"><input type="checkbox" id="abCt"> Χώρα στη διεύθυνση</label></div>
    <div><label>Προεπισκόπηση</label><div class="preview" id="abPrev" style="display:block;text-align:left;white-space:pre-line;font-size:13px"></div><button type="button" class="pill sm" id="abMatch">Αντιστοίχιση πεδίων…</button></div></div>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => {
    const prev = () => { const rec = merge.rows[merge.idx] || {}; d.querySelector('#abPrev').textContent = buildAddress(d.querySelector('#abF').value, d.querySelector('#abCo').checked, d.querySelector('#abAd').checked, d.querySelector('#abCt').checked).map((line) => line.map((x) => (typeof x === 'string' ? x : formatMerge(val(rec, x.std), x.sw))).join('').trim()).filter(Boolean).join('\n'); };
    d.querySelectorAll('input,select').forEach((x) => x.addEventListener('change', prev)); prev();
    d.querySelector('#abMatch').addEventListener('click', () => d.close('match'));
  });
  if (r === 'match') { await matchFields(); return addressBlock(); }
  if (r !== 'ok') return;
  const lines = buildAddress($('#abF').value, $('#abCo').checked, $('#abAd').checked, $('#abCt').checked);
  const content = []; lines.forEach((l, i) => { for (const x of l) { if (typeof x === 'string') content.push({ type: 'text', text: x }); else if (map()[x.std]) content.push(field(map()[x.std], x.sw)); } if (i < lines.length - 1) content.push({ type: 'hardBreak' }); });
  ch().insertContent({ type: 'paragraph', content: content.filter((x) => x.type !== 'text' || x.text) }).run();
}
function buildAddress(fmt, co, ad, country) {
  const S = (std, sw) => ({ std, sw });
  const name = { full: [S('Τίτλος', { after: ' ' }), S('Όνομα', { after: ' ' }), S('Επώνυμο')], name: [S('Όνομα', { after: ' ' }), S('Επώνυμο')], formal: [S('Τίτλος', { after: ' ' }), S('Επώνυμο')], rev: [S('Επώνυμο', { after: ' ' }), S('Όνομα')] }[fmt];
  const lines = [name];
  if (co) lines.push([S('Εταιρεία')]);
  if (ad) { lines.push([S('Διεύθυνση 1')]); lines.push([S('Διεύθυνση 2')]); lines.push([S('ΤΚ', { after: ' ' }), S('Πόλη')]); }
  if (country) lines.push([S('Χώρα')]);
  return lines.filter((l) => l.some((x) => typeof x === 'string' || map()[x.std]));
}
async function greetingLine() {
  closeMenus(); if (!merge.fields.length) return toast('Επίλεξε πρώτα παραλήπτες.');
  const r = await dialog('Εισαγωγή γραμμής χαιρετισμού', `<label>Μορφή γραμμής χαιρετισμού</label><div class="ms-row"><select id="glA"><option>Αγαπητέ/ή</option><option>Αξιότιμε/η</option><option>Προς</option><option>Γεια σου</option><option>(κανένα)</option></select>
    <select id="glN"><option value="full">κ. Γιάννη Παπαδόπουλε (Τίτλος Όνομα Επώνυμο)</option><option value="formal">κ. Παπαδόπουλε (Τίτλος Επώνυμο)</option><option value="first">Γιάννη (Όνομα)</option><option value="name">Γιάννη Παπαδόπουλε (Όνομα Επώνυμο)</option></select><select id="glP"><option>,</option><option>:</option><option>!</option><option value="">(κανένα)</option></select></div>
    <label>Γραμμή χαιρετισμού για μη έγκυρα ονόματα παραληπτών</label><input type="text" id="glDef" value="Αγαπητέ/ή κύριε/κυρία,">`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r !== 'ok') return;
  const a = $('#glA').value === '(κανένα)' ? '' : $('#glA').value + ' '; const p = $('#glP').value; const nf = $('#glN').value;
  const seq = { full: ['Τίτλος', 'Όνομα', 'Επώνυμο'], formal: ['Τίτλος', 'Επώνυμο'], first: ['Όνομα'], name: ['Όνομα', 'Επώνυμο'] }[nf].filter((k) => map()[k]);
  if (!seq.length) return ch().insertContent({ type: 'paragraph', content: [{ type: 'text', text: $('#glDef').value }] }).run();
  const lastStd = seq[seq.length - 1];
  const content = [{ type: 'text', text: a }, ...seq.map((k) => field(map()[k], k === lastStd ? null : { after: ' ' })), ...(p ? [{ type: 'text', text: p }] : [])].filter((x) => x.type !== 'text' || x.text);
  ch().insertContent({ type: 'paragraph', content }).run();
  store.set('greetingDefault', $('#glDef').value);
}

/* ---------- Κανόνες ---------- */
async function rule(kind) {
  closeMenus();
  const fsel = (id) => `<select id="${id}">${merge.fields.map((f) => `<option>${escHtml(f)}</option>`).join('')}</select>`;
  const ops = '<select id="ruOp"><option value="=">Ίσο με</option><option value="<>">Όχι ίσο με</option><option value="<">Μικρότερο από</option><option value=">">Μεγαλύτερο από</option><option value="<=">Μικρότερο ή ίσο</option><option value=">=">Μεγαλύτερο ή ίσο</option></select>';
  const q = (s) => `"${String(s).replace(/"/g, '\'')}"`;
  let code = null;
  if (kind === 'rec') code = 'MERGEREC'; else if (kind === 'seq') code = 'MERGESEQ'; else if (kind === 'next') code = 'NEXT';
  else if (kind === 'if' || kind === 'nextif' || kind === 'skipif') {
    if (!merge.fields.length) return toast('Επίλεξε πρώτα παραλήπτες.');
    const r = await dialog({ if: 'Εισαγωγή πεδίου λέξης: IF', nextif: 'Επόμενη εγγραφή εάν', skipif: 'Παράβλεψη εγγραφής εάν' }[kind], `<div class="grid2"><div><label>Όνομα πεδίου</label>${fsel('ruF')}</div><div><label>Σύγκριση</label>${ops}</div></div><label>Σύγκριση με</label><input type="text" id="ruV">${kind === 'if' ? '<label>Εισαγωγή αυτού του κειμένου</label><textarea id="ruT"></textarea><label>Διαφορετικά, εισαγωγή αυτού του κειμένου</label><textarea id="ruE"></textarea>' : ''}`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
    if (r !== 'ok') return;
    const head = `{ MERGEFIELD ${q($('#ruF').value)} } ${$('#ruOp').value} ${q($('#ruV').value)}`;
    code = kind === 'if' ? `IF ${head} ${q($('#ruT').value)} ${q($('#ruE').value)}` : `${kind === 'nextif' ? 'NEXTIF' : 'SKIPIF'} ${head}`;
  } else if (kind === 'ask' || kind === 'fillin' || kind === 'set') {
    const r = await dialog({ ask: 'Εισαγωγή πεδίου λέξης: Ask', fillin: 'Εισαγωγή πεδίου λέξης: Fill-in', set: 'Εισαγωγή πεδίου λέξης: Set' }[kind], `${kind !== 'fillin' ? '<label>Σελιδοδείκτης</label><input type="text" id="ruB" value="Σημείωση">' : ''}${kind !== 'set' ? '<label>Ερώτηση</label><input type="text" id="ruQ" value="Πληκτρολόγησε κείμενο:">' : ''}<label>${kind === 'set' ? 'Τιμή' : 'Προεπιλεγμένο κείμενο'}</label><input type="text" id="ruD">${kind !== 'set' ? '<label class="tg"><input type="checkbox" id="ruOnce"> Ερώτηση μία φορά (όχι σε κάθε εγγραφή)</label>' : ''}`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
    if (r !== 'ok') return;
    const once = $('#ruOnce')?.checked ? ' \\o' : '';
    code = kind === 'ask' ? `ASK ${$('#ruB').value.replace(/\s+/g, '_')} ${q($('#ruQ').value)} \\d ${q($('#ruD').value)}${once}` : kind === 'fillin' ? `FILLIN ${q($('#ruQ').value)} \\d ${q($('#ruD').value)}${once}` : `SET ${$('#ruB').value.replace(/\s+/g, '_')} ${q($('#ruD').value)}`;
    if (kind === 'ask') toast(`Για να εμφανίσεις την απάντηση, εισήγαγε πεδίο REF ${escHtml($('#ruB').value.replace(/\s+/g, '_'))} (Εισαγωγή → Γρήγορα τμήματα → Πεδίο).`);
  }
  if (code) commands.insertField(code);
}

/* ---------- Διακόπτες πεδίου συγχώνευσης ---------- */
async function mergeFieldOptions(pos) {
  const n = editor.state.doc.nodeAt(pos); if (n?.type.name !== 'mergeField') return;
  const sw = n.attrs.sw || {};
  const r = await dialog(`Πεδίο συγχώνευσης «${escHtml(n.attrs.name)}»`, `<div class="grid2"><div><label>Πεδίο</label><select id="msN">${(merge.fields.length ? merge.fields : [n.attrs.name]).map((f) => `<option ${f === n.attrs.name ? 'selected' : ''}>${escHtml(f)}</option>`).join('')}</select></div><div></div>
    <div><label>Κείμενο πριν (\\b)</label><input type="text" id="msB" value="${escHtml(sw.before || '')}"></div><div><label>Κείμενο μετά (\\f)</label><input type="text" id="msF" value="${escHtml(sw.after || '')}"></div>
    <div><label>Μορφή αριθμού (\\#)</label><input type="text" id="msNum" list="msNumL" value="${escHtml(sw.num || '')}"><datalist id="msNumL"><option value="0"><option value="#,##0"><option value="#,##0.00"><option value="#,##0.00 €"><option value="0%"></datalist></div>
    <div><label>Μορφή ημερομηνίας (\\@)</label><input type="text" id="msDate" list="msDateL" value="${escHtml(sw.date || '')}"><datalist id="msDateL"><option value="d/M/yyyy"><option value="d MMMM yyyy"><option value="dddd, d MMMM yyyy"><option value="MMMM yyyy"></datalist></div>
    <div><label>Πεζά/κεφαλαία (\\*)</label><select id="msFmt"><option value="">(καμία)</option><option value="Upper">ΚΕΦΑΛΑΙΑ</option><option value="Lower">πεζά</option><option value="Caps">Κάθε Λέξη Κεφαλαίο</option><option value="FirstCap">Πρώτο κεφαλαίο</option><option value="CardText">Αριθμός ολογράφως</option></select></div></div>
    <p class="muted small">Το κείμενο πριν/μετά εμφανίζεται μόνο όταν το πεδίο δεν είναι κενό.</p>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => { d.querySelector('#msFmt').value = sw.fmt || ''; });
  if (r !== 'ok') return;
  const nsw = { before: $('#msB').value, after: $('#msF').value, num: $('#msNum').value.trim(), date: $('#msDate').value.trim(), fmt: $('#msFmt').value };
  for (const k of Object.keys(nsw)) if (!nsw[k]) delete nsw[k];
  editor.chain().focus().command(({ tr }) => { tr.setNodeMarkup(pos, undefined, { name: $('#msN').value, sw: Object.keys(nsw).length ? nsw : null }); return true; }).run();
}

/* ---------- Εκτέλεση συγχώνευσης (με κανόνες) ---------- */
const MERGE_CODES = /^(MERGEFIELD|MERGEREC|MERGESEQ|NEXT|NEXTIF|SKIPIF|SET|ASK|FILLIN|IF|REF|COMPARE|=)\b/i;
async function runMerge({ from = 1, to = Infinity, onRecord } = {}) {
  const list = active().filter((_, i) => i + 1 >= from && i + 1 <= to);
  if (!list.length) { toast('Δεν υπάρχουν επιλεγμένοι παραλήπτες.', null, true); return null; }
  const base = editor.getJSON(); const vars = {}; const fillins = {}; const askedOnce = {};
  // ερωτήσεις Ask/Fill-in
  const prompts = []; (function walk(n) { if (n.type === 'docField') { const c = n.attrs.code || ''; if (/^(ASK|FILLIN)\b/i.test(c)) prompts.push(c); } (n.content || []).forEach(walk); })(base);
  const docs = []; let seq = 0; const errors = [];
  for (let i = 0; i < list.length; i++) {
    const rec = list[i]; const recNo = merge.rows.indexOf(rec) + 1;
    for (const c of prompts) {
      const f = parseField(c); const key = f.name === 'ASK' ? f.args[0] : f.args[0] || '';
      if (f.sw['\\o'] && askedOnce[c] != null) continue;
      const r = await dialog(f.name === 'ASK' ? 'Ερώτηση' : 'Συμπλήρωση', `<p class="muted small">Παραλήπτης ${recNo}: ${escHtml(Object.values(rec).filter((x) => typeof x === 'string').slice(0, 3).join(' '))}</p><label>${escHtml(f.name === 'ASK' ? f.args[1] || '' : f.args[0] || '')}</label><input type="text" id="mfAsk" value="${escHtml(f.sw['\\d'] || '')}">`, [{ label: 'Άκυρο συγχώνευσης', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
      if (r !== 'ok') return null;
      const v = $('#mfAsk').value; if (f.name === 'ASK') vars[key] = v; else fillins[key] = v; askedOnce[c] = v;
    }
    let curRec = rec; let j = i; let skip = false;
    const ctxBase = () => ({ props: state.page.props || {}, custom: {}, user: store.get('user', ''), filename: state.name, numpages: 1, numwords: 0, numchars: 0, seq: {}, pageAt: () => 1, bookmarkPos: () => null, bookmarkText: () => null, footnoteAt: () => 1, styleRef: () => null, headingCount: () => 0, vars, fillins });
    const evalCode = (code) => { const ctx = { ...ctxBase(), record: curRec, mergeRec: merge.rows.indexOf(curRec) + 1, mergeSeq: seq + 1, onNext: () => { if (j + 1 < list.length) { j++; curRec = list[j]; } } }; const v = evaluateField(code, ctx); if (ctx.skip) skip = true; return v; };
    const walk = (n) => {
      if (n.type === 'mergeField') { if (!merge.fields.includes(n.attrs.name)) errors.push(`Το πεδίο «${n.attrs.name}» δεν υπάρχει στη λίστα παραληπτών.`); const t = formatMerge(curRec[n.attrs.name] ?? '', n.attrs.sw); return t ? { type: 'text', text: t, ...(n.marks ? { marks: n.marks } : {}) } : null; }
      if (n.type === 'docField' && MERGE_CODES.test(n.attrs.code || '')) { const v = evalCode(n.attrs.code); if (v && typeof v === 'object') return null; return v ? { type: 'text', text: String(v), ...(n.marks ? { marks: n.marks } : {}) } : null; }
      if (n.content) { n.content = n.content.map(walk).filter(Boolean); if (n.type === 'paragraph' && !n.content.length) delete n.content; }
      return n;
    };
    const out = walk(JSON.parse(JSON.stringify(base)));
    i = j; // οι κανόνες NEXT προχώρησαν στη λίστα
    if (skip) continue;
    seq++; docs.push({ rec, content: out.content || [] });
    onRecord?.(rec, out);
  }
  return { docs, errors: [...new Set(errors)] };
}
async function mergeToNewDoc(range) {
  const res = await runMerge(range); if (!res) return;
  if (!(await confirmDiscard())) return;
  const content = []; res.docs.forEach((d, i) => { if (i && merge.type !== 'catalog' && merge.type !== 'directory') content.push({ type: 'pageBreak' }); content.push(...d.content); });
  editor.commands.setContent({ type: 'doc', content: content.length ? content : [{ type: 'paragraph' }] }); setDocName('Συγχώνευση.docx', null); setDirty(true); layoutPageBreaks(editor);
  toast(`Δημιουργήθηκαν ${res.docs.length} έγγραφα.${res.errors.length ? ' Σφάλματα: ' + escHtml(res.errors.join(' ')) : ''}`);
}
async function rangeDialog(title) {
  const n = active().length;
  const r = await dialog(title, `<label class="tg"><input type="radio" name="mrR" value="all" checked> Όλες</label><br><label class="tg"><input type="radio" name="mrR" value="cur"> Τρέχουσα εγγραφή</label><br><label class="tg"><input type="radio" name="mrR" value="range"> Από: <input type="number" id="mrF" min="1" max="${n}" value="1" style="width:70px"> Έως: <input type="number" id="mrT" min="1" max="${n}" value="${n}" style="width:70px"></label>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r !== 'ok') return null;
  const v = document.querySelector('input[name="mrR"]:checked').value;
  if (v === 'cur') { const k = active().indexOf(merge.rows[merge.idx]) + 1 || 1; return { from: k, to: k }; }
  if (v === 'range') return { from: +$('#mrF').value || 1, to: +$('#mrT').value || n };
  return {};
}
async function checkErrors() {
  closeMenus(); if (!merge.rows.length) return toast('Επίλεξε πρώτα παραλήπτες.');
  const r = await dialog('Έλεγχος και αναφορά σφαλμάτων', '<label class="tg"><input type="radio" name="ce" value="sim" checked> Προσομοίωση της συγχώνευσης και αναφορά σφαλμάτων σε νέο έγγραφο</label><br><label class="tg"><input type="radio" name="ce" value="pause"> Ολοκλήρωση της συγχώνευσης με παύση για αναφορά κάθε σφάλματος</label><br><label class="tg"><input type="radio" name="ce" value="report"> Ολοκλήρωση χωρίς παύση· αναφορά σφαλμάτων σε νέο έγγραφο</label>', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r !== 'ok') return; const mode = document.querySelector('input[name="ce"]:checked').value;
  const used = new Set(); editor.state.doc.descendants((n) => { if (n.type.name === 'mergeField') used.add(n.attrs.name); if (n.type.name === 'docField') { for (const m of (fieldCtx.codeOf(n) || '').matchAll(/MERGEFIELD\s+"?([^"}\s]+)"?/g)) used.add(m[1]); } return true; });
  const errs = []; for (const u of used) if (!merge.fields.includes(u)) errs.push(`Το πεδίο «${u}» χρησιμοποιείται στο έγγραφο αλλά δεν υπάρχει στην πηγή δεδομένων.`);
  active().forEach((rec) => { const empty = [...used].filter((u) => merge.fields.includes(u) && !String(rec[u] ?? '').trim()); if (empty.length) errs.push(`Εγγραφή ${merge.rows.indexOf(rec) + 1}: κενά πεδία ${empty.join(', ')}.`); });
  if (mode === 'pause') { for (const e of errs) { const x = await dialog('Σφάλμα συγχώνευσης', `<p>${escHtml(e)}</p>`, [{ label: 'Διακοπή', value: 'stop' }, { label: 'Συνέχεια', value: 'ok', primary: true }]); if (x !== 'ok') return; } return mergeToNewDoc({}); }
  if (mode === 'report') await mergeToNewDoc({});
  if (!errs.length) return toast('Δεν βρέθηκαν σφάλματα συγχώνευσης.');
  if (mode === 'sim') await dialog('Αναφορά σφαλμάτων συγχώνευσης', `<ul class="ce-list">${errs.map((e) => `<li>${escHtml(e)}</li>`).join('')}</ul>`, [{ label: 'OK', value: 'ok', primary: true }]);
  else toast(`Αναφέρθηκαν ${errs.length} σφάλματα: ` + escHtml(errs.slice(0, 3).join(' ')));
}

/* ---------- Συγχώνευση σε email ---------- */
async function mergeEmail() {
  closeMenus(); if (!merge.rows.length) return toast('Επίλεξε πρώτα παραλήπτες.');
  const emailF = map()['Email'] || merge.fields.find((f) => /mail/i.test(f)) || merge.fields[0];
  const r = await dialog('Συγχώνευση σε ηλεκτρονικό ταχυδρομείο', `<label>Προς</label><select id="meTo">${merge.fields.map((f) => `<option ${f === emailF ? 'selected' : ''}>${escHtml(f)}</option>`).join('')}</select><label>Γραμμή θέματος</label><input type="text" id="meSub" value="${escHtml(state.page.props?.title || state.name.replace(/\.[^.]+$/, ''))}">
    <label>Μορφή αλληλογραφίας</label><select id="meFmt"><option value="plain">Απλό κείμενο</option><option value="html">HTML (ως σώμα κειμένου + συνημμένο .htm)</option><option value="docx">Συνημμένο (Word .docx)</option><option value="pdf">Συνημμένο (PDF)</option></select>
    <label class="tg"><input type="checkbox" id="meShow"> Εμφάνιση κάθε μηνύματος πριν από την αποστολή</label>
    <p class="muted small">Τα μηνύματα στέλνονται από το προεπιλεγμένο πρόγραμμα email των Windows (π.χ. Outlook). Το Outlook μπορεί να ζητήσει επιβεβαίωση.</p>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r !== 'ok') return;
  const toF = $('#meTo').value; const subj = $('#meSub').value; const fmt = $('#meFmt').value; const show = $('#meShow').checked;
  const range = await rangeDialog('Συγχώνευση σε ηλεκτρονικό ταχυδρομείο'); if (!range) return;
  const res = await runMerge(range); if (!res) return;
  if (!P.isDesktop) {
    const first = res.docs[0]; const text = jsonText(first.content);
    P.openUrl(`mailto:${encodeURIComponent(first.rec[toF] || '')}?subject=${encodeURIComponent(subj)}&body=${encodeURIComponent(text)}`);
    return toast('Στην έκδοση web ανοίγει μόνο το πρώτο μήνυμα. Στην εφαρμογή υπολογιστή αποστέλλονται όλα.');
  }
  const { invoke } = await import('@tauri-apps/api/core'); const dir = (await invoke('temp_dir')).replace(/[\\/]$/, '');
  let ok = 0; let fail = 0; const prog = toast(`Αποστολή 0 / ${res.docs.length}…`);
  for (const [k, d] of res.docs.entries()) {
    const to = String(d.rec[toF] || '').trim(); if (!to.includes('@')) { fail++; continue; }
    let attachment = null; const body = jsonText(d.content);
    try {
      if (fmt !== 'plain') {
        const { htmlDocToDocx } = await import('../io/docx-export.js'); const { pageForExport } = await import('./file.js');
        if (fmt === 'docx') { const blob = await htmlDocToDocx({ type: 'doc', content: d.content }, pageForExport()); attachment = `${dir}/${safe(subj)}_${k + 1}.docx`; await invoke('write_file', new Uint8Array(await blob.arrayBuffer()), { headers: { 'x-path': encodeURIComponent(attachment) } }); }
        if (fmt === 'html') { const h = `<!DOCTYPE html><meta charset="utf-8"><body>${jsonHtml(d.content)}</body>`; attachment = `${dir}/${safe(subj)}_${k + 1}.htm`; await invoke('write_file', new TextEncoder().encode(h), { headers: { 'x-path': encodeURIComponent(attachment) } }); }
        if (fmt === 'pdf') { const tmp = `${dir}/${safe(subj)}_${k + 1}.html`; await invoke('write_file', new TextEncoder().encode(`<!DOCTYPE html><meta charset="utf-8"><body style="font-family:Calibri">${jsonHtml(d.content)}</body>`), { headers: { 'x-path': encodeURIComponent(tmp) } }); attachment = `${dir}/${safe(subj)}_${k + 1}.pdf`; try { await invoke('print_to_pdf', { path: attachment }); } catch { attachment = tmp; } }
      }
      await invoke('send_mail_to', { to, subject: subj, body, attachment, show }); ok++;
    } catch (e) { fail++; if (fail === 1) toast(escHtml(String(e)), null, true); }
    if (prog?.querySelector) prog.querySelector('span, div')?.replaceChildren(document.createTextNode(`Αποστολή ${k + 1} / ${res.docs.length}…`));
  }
  toast(`Στάλθηκαν ${ok} μηνύματα${fail ? `, ${fail} απέτυχαν (λείπει ή είναι άκυρη η διεύθυνση)` : ''}.`);
}
const safe = (s) => String(s || 'Μήνυμα').replace(/[\\/:*?"<>|]+/g, '_').slice(0, 40);
function jsonText(content) { const out = []; const walk = (n) => { if (n.type === 'text') out.push(n.text); if (n.type === 'hardBreak') out.push('\n'); (n.content || []).forEach(walk); if (['paragraph', 'heading', 'listItem', 'tableRow'].includes(n.type)) out.push('\n'); }; content.forEach(walk); return out.join('').replace(/\n{3,}/g, '\n\n').trim(); }
function jsonHtml(content) {
  const node = editor.schema.nodeFromJSON({ type: 'doc', content: content.length ? content : [{ type: 'paragraph' }] });
  const div = document.createElement('div'); div.appendChild(DOMSerializer.fromSchema(editor.schema).serializeFragment(node.content));
  return div.innerHTML;
}

/* ---------- Ενημέρωση ετικετών ---------- */
function updateLabels() {
  closeMenus();
  let tbl = null; editor.state.doc.descendants((n, pos) => { if (!tbl && n.type.name === 'table') tbl = { n, pos }; return !tbl; });
  if (!tbl) return toast('Δεν βρέθηκε πίνακας ετικετών. Δημιούργησε πρώτα ετικέτες (Στοιχεία αλληλογραφίας → Ετικέτες).');
  const firstCell = tbl.n.firstChild.firstChild; const content = firstCell.content.toJSON();
  const nextF = { type: 'docField', attrs: { kind: 'next', code: 'NEXT' } };
  const cells = []; tbl.n.descendants((n, p) => { if (n.type.name === 'tableCell' || n.type.name === 'tableHeader') { cells.push({ n, pos: tbl.pos + 1 + p }); return false; } return true; });
  const tr = editor.state.tr;
  for (const c of cells.slice(1).reverse()) {
    const json = JSON.parse(JSON.stringify(content)); if (json[0]) json[0].content = [nextF, ...(json[0].content || [])];
    const node = editor.schema.nodeFromJSON({ type: c.n.type.name, attrs: c.n.attrs, content: json });
    tr.replaceWith(c.pos, c.pos + c.n.nodeSize, node);
  }
  editor.view.dispatch(tr); toast(`Ενημερώθηκαν ${cells.length - 1} ετικέτες με τη διάταξη της πρώτης.`);
}

/* ---------- Οδηγός βήμα-βήμα ---------- */
let step = 1;
function wizard() {
  closeMenus();
  let p = $('#wizPane');
  if (!p) {
    p = document.createElement('aside'); p.id = 'wizPane'; p.className = 'side wiz-pane'; p.hidden = true;
    p.innerHTML = '<div class="side-h">Συγχώνευση αλληλογραφίας <button class="btn sm" data-wz="close">×</button></div><div class="wz-body" id="wzBody"></div><div class="wz-foot"><div class="muted small" id="wzStep"></div><div class="ms-row"><button class="pill sm" data-wz="prev">← Προηγούμενο</button><button class="pill sm primary" data-wz="next">Επόμενο →</button></div></div>';
    $('.workspace').appendChild(p);
    p.addEventListener('click', (e) => {
      const b = e.target.closest('[data-wz]'); if (!b) return; const k = b.dataset.wz;
      if (k === 'close') { p.hidden = true; return; }
      if (k === 'next') step = Math.min(6, step + 1); else if (k === 'prev') step = Math.max(1, step - 1); else commands[k]?.();
      render();
    });
    p.addEventListener('change', (e) => { const r = e.target.closest('[name="wzType"]'); if (r) merge.type = r.value; });
  }
  const render = () => {
    const T = { letters: 'Επιστολές', emails: 'Μηνύματα email', envelopes: 'Φάκελοι', labels: 'Ετικέτες', directory: 'Κατάλογος' };
    const body = {
      1: `<b>Επιλογή τύπου εγγράφου</b><p class="muted small">Σε τι είδους έγγραφο εργάζεσαι;</p>${Object.entries(T).map(([k, l]) => `<label class="tg"><input type="radio" name="wzType" value="${k}" ${merge.type === k ? 'checked' : ''}> ${l}</label><br>`).join('')}`,
      2: `<b>Επιλογή εγγράφου έναρξης</b><p class="muted small">Πώς θέλεις να ρυθμίσεις τις επιστολές σου;</p><label class="tg"><input type="radio" checked> Χρήση του τρέχοντος εγγράφου</label><br>${merge.type === 'envelopes' ? '<button class="pill sm" data-wz="envelopes">Επιλογές φακέλου…</button>' : merge.type === 'labels' ? '<button class="pill sm" data-wz="labels">Επιλογές ετικετών…</button>' : ''}`,
      3: `<b>Επιλογή παραληπτών</b><p class="muted small">${merge.rows.length ? `Τρέχουσα λίστα: ${active().length} από ${merge.rows.length} παραλήπτες${merge.source ? ' (' + escHtml(merge.source) + ')' : ''}.` : 'Δεν έχεις επιλέξει λίστα.'}</p><button class="pill sm" data-wz="importRecipients">Χρήση υπάρχουσας λίστας…</button> <button class="pill sm" data-wz="typeRecipients">Πληκτρολόγηση νέας λίστας…</button>${merge.rows.length ? ' <button class="pill sm" data-wz="editRecipients">Επεξεργασία λίστας παραληπτών…</button>' : ''}`,
      4: `<b>Σύνταξη ${merge.type === 'emails' ? 'μηνύματος' : 'επιστολής'}</b><p class="muted small">Γράψε το κείμενο και πρόσθεσε στοιχεία από τη λίστα στη θέση του δρομέα.</p><button class="pill sm" data-wz="addressBlock">Μπλοκ διεύθυνσης…</button> <button class="pill sm" data-wz="greetingLine">Γραμμή χαιρετισμού…</button> <button class="pill sm" data-wz="mergeFieldMenu">Περισσότερα στοιχεία…</button>${merge.type === 'labels' ? ' <button class="pill sm" data-wz="updateLabels">Ενημέρωση όλων των ετικετών</button>' : ''}`,
      5: `<b>Προεπισκόπηση ${merge.type === 'emails' ? 'μηνυμάτων' : 'επιστολών'}</b><p class="muted small">${merge.rows.length ? `Παραλήπτης ${merge.idx + 1} από ${merge.rows.length}` : ''}</p><button class="pill sm" data-wz="recPrev">«</button> <button class="pill sm" data-wz="recNext">»</button> <button class="pill sm" data-wz="findRecipient">Εύρεση παραλήπτη…</button><br><br><button class="pill sm" data-wz="editRecipients">Επεξεργασία λίστας παραληπτών…</button>`,
      6: `<b>Ολοκλήρωση της συγχώνευσης</b><p class="muted small">Η συγχώνευση είναι έτοιμη.</p>${merge.type === 'emails' ? '<button class="pill sm primary" data-wz="mergeEmail">Ηλεκτρονικό ταχυδρομείο…</button>' : '<button class="pill sm" data-wz="mergePrint">Εκτύπωση…</button> <button class="pill sm" data-wz="mergeToDoc">Επεξεργασία μεμονωμένων επιστολών…</button>'}`,
    }[step];
    $('#wzBody').innerHTML = body; $('#wzStep').textContent = `Βήμα ${step} από 6`;
    if (step === 5 && merge.rows.length && !merge.preview) { merge.preview = true; mergeInfo(); }
  };
  p.hidden = !p.hidden; if (!p.hidden) { step = 1; render(); }
}

export function init() {
  // κουμπιά/μενού στην κορδέλα
  $('#recipientsMenu')?.insertAdjacentHTML('beforeend', '<div class="menu-sep"></div><button data-cmd="importRecipients"><b>Excel, Word, HTML, vCard, JSON…</b><small>.xlsx, πίνακας .docx/.html, επαφές .vcf</small></button>');
  $('#mergeStartMenu')?.insertAdjacentHTML('beforeend', '<div class="menu-sep"></div><button data-cmd="mergeWizard">Οδηγός συγχώνευσης αλληλογραφίας βήμα-βήμα…</button>');
  $('#finishMenu')?.insertAdjacentHTML('beforeend', '<button data-cmd="mergeEmail"><b>Αποστολή μηνυμάτων email…</b></button>');
  const wf = $('[data-panel="mailings"] [data-cmd="mergeFieldMenu"]')?.closest('.dropdown');
  wf?.insertAdjacentHTML('afterend', `<div class="dropdown"><button class="btn lbl" data-cmd="rulesMenu"><i data-lucide="list-checks"></i><span>Κανόνες</span><i data-lucide="chevron-down" class="mini"></i></button><div class="menu list-menu" id="rulesMenu">
    <button data-rule="ask">Ask…</button><button data-rule="fillin">Fill-in…</button><button data-rule="if">If…Then…Else…</button><button data-rule="rec">Merge Record #</button><button data-rule="seq">Merge Sequence #</button><button data-rule="next">Next Record</button><button data-rule="nextif">Next Record If…</button><button data-rule="set">Set Bookmark…</button><button data-rule="skipif">Skip Record If…</button></div></div>
    <button class="btn lbl" data-cmd="matchFields"><i data-lucide="arrow-right-left"></i><span>Αντιστοίχιση πεδίων</span></button><button class="btn lbl" data-cmd="updateLabels"><i data-lucide="refresh-cw"></i><span>Ενημέρωση ετικετών</span></button>`);
  $('#recInfo')?.insertAdjacentHTML('beforebegin', '<button class="btn lbl" data-cmd="findRecipient"><i data-lucide="search"></i><span>Εύρεση παραλήπτη</span></button><button class="btn lbl" data-cmd="checkErrors"><i data-lucide="shield-check"></i><span>Έλεγχος σφαλμάτων</span></button>');
  document.addEventListener('click', (e) => { const b = e.target.closest('[data-rule]'); if (b) rule(b.dataset.rule); });
  editor.view.dom.addEventListener('dblclick', (e) => { const el = e.target.closest('.merge-field'); if (el) { e.preventDefault(); mergeFieldOptions(editor.view.posAtDOM(el, 0)); } });
  // στην προεπισκόπηση τα πεδία κανόνων υπολογίζονται με την τρέχουσα εγγραφή
  Object.assign(commands, {
    importRecipients, editRecipients, findRecipient, matchFields, addressBlock, greetingLine, checkErrors, mergeEmail, updateLabels, mergeWizard: wizard,
    rulesMenu: () => toggleMenu('#rulesMenu'),
    mergeToDoc: async () => { closeMenus(); const r = await rangeDialog('Συγχώνευση σε νέο έγγραφο'); if (r) mergeToNewDoc(r); },
    mergePrint: async () => {
      closeMenus(); const range = await rangeDialog('Συγχώνευση στον εκτυπωτή'); if (!range) return;
      const res = await runMerge(range); if (!res) return;
      const keep = editor.getJSON(); const content = []; res.docs.forEach((d, i) => { if (i) content.push({ type: 'pageBreak' }); content.push(...d.content); });
      editor.commands.setContent({ type: 'doc', content }, { emitUpdate: false }); layoutPageBreaks(editor);
      setTimeout(() => { window.print(); editor.commands.setContent(keep, { emitUpdate: false }); layoutPageBreaks(editor); }, 400);
    },
  });
  void setRecipients;
  if (import.meta.env.VITE_SELFTEST) Object.assign(window, { __xlsxRows: xlsxRows, __vcfRows: vcfRows });
}
