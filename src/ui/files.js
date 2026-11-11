// Αρχεία: άνοιγμα, αποθήκευση, αποθήκευση ως, πρόσφατα, μεταφορά-απόθεση, άνοιγμα από τον Explorer, ερώτηση στο κλείσιμο.
// Στην εφαρμογή (Tauri) τα αρχεία διαβάζονται/γράφονται απευθείας· στον browser γίνεται επιλογή αρχείου και λήψη.
import { S, $, toast } from './state.js';
import { dialog } from './dialogs.js';

export const isDesktop = typeof window !== 'undefined' && !!window.__TAURI_INTERNALS__;
const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
export const baseName = (p) => (p || '').split(/[\\/]/).pop();
const extOf = (n) => (/\.([^.\\/]+)$/.exec(n || '')?.[1] || '').toLowerCase();
const stem = (n) => baseName(n).replace(/\.[^.]+$/, '');

/** Μορφές αποθήκευσης. Η .xls διαβάζεται μόνο (όπως και στο Excel, η σύγχρονη μορφή είναι η .xlsx). */
export const SAVE_FORMATS = [
  { id: 'xlsx', ext: 'xlsx', label: 'Βιβλίο εργασίας Excel (.xlsx)' },
  { id: 'xlsm', ext: 'xlsm', label: 'Βιβλίο εργασίας Excel με δυνατότητα μακροεντολών (.xlsm)' },
  { id: 'xls', ext: 'xls', label: 'Βιβλίο εργασίας Excel 97–2003 (.xls)' },
  { id: 'xltx', ext: 'xltx', label: 'Πρότυπο Excel (.xltx)' },
  { id: 'xltm', ext: 'xltm', label: 'Πρότυπο Excel με δυνατότητα μακροεντολών (.xltm)' },
  { id: 'ods', ext: 'ods', label: 'Υπολογιστικό φύλλο OpenDocument (.ods)' },
  { id: 'csv', ext: 'csv', label: 'CSV UTF-8, διαχωρισμός με κόμμα (.csv)', sep: ',' },
  { id: 'csv-semi', ext: 'csv', label: 'CSV UTF-8, διαχωρισμός με ελληνικό ερωτηματικό «;» (.csv)', sep: ';', decimalComma: true },
  { id: 'tsv', ext: 'tsv', label: 'Κείμενο με στηλοθέτες (.tsv)', sep: '\t' },
];
const OPEN_EXT = ['xlsx', 'xlsm', 'xltx', 'xltm', 'xls', 'ods', 'csv', 'tsv', 'txt'];
const OPEN_FILTERS = [
  { name: 'Όλα τα υπολογιστικά φύλλα', extensions: OPEN_EXT },
  { name: 'Βιβλίο εργασίας Excel (.xlsx)', extensions: ['xlsx', 'xlsm'] },
  { name: 'Πρότυπο Excel (.xltx, .xltm)', extensions: ['xltx', 'xltm'] },
  { name: 'Βιβλίο εργασίας Excel 97–2003 (.xls)', extensions: ['xls'] },
  { name: 'OpenDocument (.ods)', extensions: ['ods'] },
  { name: 'Κείμενο (.csv, .tsv, .txt)', extensions: ['csv', 'tsv', 'txt'] },
  { name: 'Όλα τα αρχεία', extensions: ['*'] },
];

/* ---------- Tauri ---------- */
let T = null;
async function tauri() {
  if (!T) { const [core, dlg, win, ev] = await Promise.all([import('@tauri-apps/api/core'), import('@tauri-apps/plugin-dialog'), import('@tauri-apps/api/window'), import('@tauri-apps/api/event')]); T = { core, dlg, win, ev }; }
  return T;
}
async function readPath(path) { const { core } = await tauri(); const buf = await core.invoke('read_file', { path }); return new Uint8Array(buf instanceof ArrayBuffer ? buf : buf); }
async function writePath(path, bytes) { const { core } = await tauri(); await core.invoke('write_file', bytes, { headers: { 'x-path': encodeURIComponent(path) } }); }
function download(bytes, name) { const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([bytes])); a.download = name; document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 10000); }

/* ---------- ανάγνωση / εγγραφή (οι μονάδες φορτώνονται όταν χρειαστούν) ---------- */
/** bytes → { wb, warnings, format, info } */
export async function parseFile(bytes, name) {
  const ext = extOf(name);
  const sig = bytes.subarray(0, 8);
  const isZip = sig[0] === 0x50 && sig[1] === 0x4b; const isCfb = sig[0] === 0xd0 && sig[1] === 0xcf;
  if (isZip) {
    const txt = new TextDecoder().decode(bytes.subarray(30, 120));
    if (ext === 'ods' || /mimetypeapplication\/vnd\.oasis/.test(txt)) { const { readODS } = await import('../io/ods.js'); return { ...readODS(bytes), format: 'ods' }; }
    const { readXLSX } = await import('../io/xlsx.js'); const r = readXLSX(bytes); const macro = !!r.wb.vba && ext !== 'xlsx' && ext !== 'xltx'; return { ...r, format: r.template || /^xlt/.test(ext) ? (macro ? 'xltm' : 'xltx') : macro ? 'xlsm' : 'xlsx' };
  }
  if (isCfb) { const { readXLS } = await import('../io/xls.js'); return { ...readXLS(bytes), format: 'xls' }; }
  if (['xlsx', 'xlsm', 'xltx', 'xltm', 'xls', 'ods'].includes(ext)) throw new Error('Το αρχείο είναι κατεστραμμένο ή δεν είναι υπολογιστικό φύλλο.');
  const { readCSV } = await import('../io/csv.js');
  const r = readCSV(bytes, { name: stem(name).slice(0, 31) || 'Φύλλο1', sep: ext === 'tsv' ? '\t' : undefined });
  return { wb: r.wb, warnings: [], info: r.info, format: ext === 'tsv' ? 'tsv' : r.info.sep === ';' ? 'csv-semi' : r.info.sep === '\t' ? 'tsv' : 'csv' };
}
/** βιβλίο → bytes στη μορφή που ζητήθηκε */
export async function serialize(wb, fmtId, si) {
  const f = SAVE_FORMATS.find((x) => x.id === fmtId) || SAVE_FORMATS[0];
  if (['xlsx', 'xlsm', 'xltx', 'xltm'].includes(f.id)) { const { writeXLSX } = await import('../io/xlsx.js'); return writeXLSX(wb, { title: stem(S.file?.name || ''), macros: f.id === 'xlsm' || f.id === 'xltm', template: f.id[2] === 't' }); }
  if (f.id === 'xls') { const { writeXLS } = await import('../io/xlswrite.js'); return writeXLS(wb); }
  if (f.id === 'ods') { const { writeODS } = await import('../io/ods.js'); return writeODS(wb); }
  const { writeCSV } = await import('../io/csv.js'); return writeCSV(wb, si, { sep: f.sep, decimalComma: !!f.decimalComma });
}

/* ---------- κατάσταση αρχείου ---------- */
let hooks = { attach: null, after: null, title: null };
/** Σύνδεση με την εφαρμογή: attach(wb) αντικαθιστά το βιβλίο, after() ανανεώνει τη διεπαφή, title(name) ορίζει τον τίτλο. */
export function initFiles(h) {
  hooks = h;
  // μεταφορά αρχείου από τον Explorer πάνω στο παράθυρο
  const stop = (e) => { if ([...(e.dataTransfer?.types || [])].includes('Files')) { e.preventDefault(); e.dataTransfer.dropEffect = 'copy'; } };
  document.addEventListener('dragover', stop); document.addEventListener('dragenter', stop);
  document.addEventListener('drop', async (e) => { const f = e.dataTransfer?.files?.[0]; if (!f) return; e.preventDefault(); if (!(await confirmDiscard())) return; openBytes(new Uint8Array(await f.arrayBuffer()), f.name, null); });
  if (isDesktop) initDesktop();
  else window.addEventListener('beforeunload', (e) => { if (S.dirty && S.file) { e.preventDefault(); e.returnValue = ''; } }); // ένα νέο βιβλίο χωρίς αρχείο κρατείται έτσι κι αλλιώς στην αυτόματη ανάκτηση
}
async function initDesktop() {
  const { core, win, ev } = await tauri();
  // κλείσιμο παραθύρου: ερώτηση για μη αποθηκευμένες αλλαγές
  const w = win.getCurrentWindow();
  w.onCloseRequested(async (e) => { e.preventDefault(); if (await confirmDiscard('κλείσιμο')) await w.destroy(); });
  // άνοιγμα με διπλό κλικ σε αρχείο (εκκίνηση ή ενώ ήδη τρέχει)
  ev.listen('open-file', async (e) => { if (await confirmDiscard()) openPath(e.payload); });
  try { const p = await core.invoke('startup_file'); if (p && (await confirmDiscard())) openPath(p, { startup: true }); } catch (e) { console.warn(e); }
}

export function markDirty() { if (!S.dirty) { S.dirty = true; hooks.title?.(); } }
export function markClean() { S.dirty = false; hooks.title?.(); }

/** Ρωτά τι να γίνει με τις μη αποθηκευμένες αλλαγές. true → να συνεχίσει. */
export async function confirmDiscard(action = 'συνέχεια') {
  if (!S.dirty) return true;
  const name = S.file?.name || $('#docName').textContent;
  const r = await choice({ title: 'XLS', body: `Θέλετε να αποθηκεύσετε τις αλλαγές στο «${esc(name)}»;`, buttons: [['save', 'Αποθήκευση', true], ['discard', 'Χωρίς αποθήκευση'], ['cancel', 'Άκυρο']] });
  void action;
  if (r === 'save') return save();
  return r === 'discard';
}
/** Παράθυρο με πολλά κουμπιά. buttons: [[τιμή, ετικέτα, κύριο]] */
function choice({ title, body, buttons }) {
  return new Promise((resolve) => {
    const d = document.createElement('dialog');
    d.innerHTML = `<form method="dialog"><div class="dlg-h">${title}</div><div class="dlg-b" style="max-width:460px">${body}</div><div class="dlg-f">${buttons.map(([v, l, p]) => `<button class="pbtn${p ? ' primary' : ''}" value="${v}">${l}</button>`).join('')}</div></form>`;
    document.body.appendChild(d);
    d.addEventListener('close', () => { const v = d.returnValue || 'cancel'; d.remove(); resolve(v); $('#cellInput')?.focus(); });
    d.showModal(); d.querySelector('.primary')?.focus();
  });
}

/* ---------- Άνοιγμα ---------- */
/** Επιλογή αρχείου για εισαγωγή (χωρίς άνοιγμα ως βιβλίο): { name, path, bytes } ή null. */
export async function pickFile(exts, label = 'Αρχεία') {
  if (isDesktop) {
    const { dlg } = await tauri(); const path = await dlg.open({ multiple: false, filters: [{ name: label, extensions: exts }, { name: 'Όλα τα αρχεία', extensions: ['*'] }] });
    if (!path) return null; return { name: baseName(path), path, bytes: await readPath(path) };
  }
  return new Promise((resolve) => { const inp = document.createElement('input'); inp.type = 'file'; inp.accept = exts.map((e) => '.' + e).join(','); inp.onchange = async () => { const f = inp.files[0]; resolve(f ? { name: f.name, path: null, bytes: new Uint8Array(await f.arrayBuffer()) } : null); }; inp.addEventListener('cancel', () => resolve(null)); inp.click(); });
}
/** Ανάγνωση αρχείου από διαδρομή (μόνο στην εφαρμογή). */
export async function readFilePath(path) { return isDesktop && path ? readPath(path) : null; }
export async function openDialog() {
  if (!(await confirmDiscard())) return;
  if (isDesktop) {
    const { dlg } = await tauri();
    const path = await dlg.open({ multiple: false, filters: OPEN_FILTERS, ...(S.file?.path ? { defaultPath: S.file.path.replace(/[\\/][^\\/]*$/, '') } : {}) });
    if (path) await openPath(path);
    return;
  }
  const inp = document.createElement('input'); inp.type = 'file'; inp.accept = OPEN_EXT.map((e) => '.' + e).join(',');
  inp.onchange = async () => { const f = inp.files[0]; if (f) openBytes(new Uint8Array(await f.arrayBuffer()), f.name, null); };
  inp.click();
}
export async function openPath(path, { startup } = {}) {
  let bytes; try { bytes = await readPath(path); } catch (e) { removeRecent(path); toast(String(e.message || e)); return false; }
  return openBytes(bytes, baseName(path), path, { startup });
}
/* ---------- κωδικός αρχείου (μόνο στη μνήμη, δεν αποθηκεύεται πουθενά) ---------- */
const passwords = new WeakMap();
export const filePassword = () => (S.wb ? passwords.get(S.wb) || null : null);
export function setFilePassword(pw) { if (S.wb) { if (pw) passwords.set(S.wb, pw); else passwords.delete(S.wb); } }
/** Αρχείο με κωδικό: ζητά τον κωδικό (με επανάληψη) και επιστρέφει { bytes, password } ή null. */
async function unlock(bytes, name) {
  const E = await import('../io/encrypt.js'); if (!E.isEncrypted(bytes)) return { bytes, password: null };
  let msg = '';
  for (;;) {
    const r = await dialog({ title: 'Κωδικός πρόσβασης', body: `<p style="max-width:380px">Το «${esc(name)}» προστατεύεται με κωδικό.</p>${msg ? `<p style="color:#c00">${msg}</p>` : ''}<label>Κωδικός πρόσβασης:<input type="password" name="pw" autocomplete="off" style="width:260px"></label>` });
    if (!r) return null;
    try { await new Promise((res) => setTimeout(res, 20)); return { bytes: E.decryptOffice(bytes, r.pw), password: r.pw }; }
    catch (e) { if (e.password) { msg = 'Ο κωδικός πρόσβασης δεν είναι σωστός. Το Excel/XLS κάνει διάκριση πεζών-κεφαλαίων.'; continue; } throw e; }
  }
}
export async function openBytes(bytes, name, path) {
  const busy = toastBusy(`Άνοιγμα «${name}»…`);
  try {
    await new Promise((r) => setTimeout(r, 30)); // να εμφανιστεί η ένδειξη πριν από μεγάλα αρχεία
    const un = await unlock(bytes, name); if (!un) { busy(); return false; } bytes = un.bytes;
    const { wb, warnings = [], format, info } = await parseFile(bytes, name);
    if (un.password) passwords.set(wb, un.password);
    if (!wb.props.lossy && warnings.length) wb.props.lossy = warnings.filter((w) => !/σύστημα ημερομηνιών|κρατήθηκαν οι τιμές/.test(w));
    S.file = { path, name, format, sourceFormat: format };
    hooks.attach(wb, stem(name)); markClean();
    if (path) addRecent(path);
    busy();
    hooks.after?.();
    const notes = [...warnings];
    if (info) notes.unshift(`Κωδικοποίηση ${info.encoding}, διαχωριστικό «${info.sep === '\t' ? 'στηλοθέτης' : info.sep}»${info.decimalComma ? ', δεκαδικά με κόμμα' : ''}.`);
    if (format === 'xls') notes.push('Λειτουργία συμβατότητας: το αρχείο είναι σε μορφή Excel 97–2003 (.xls). Για όλες τις δυνατότητες αποθήκευσέ το ως .xlsx (Αρχείο → Αποθήκευση ως).');
    if (notes.length) showNotes(name, notes);
    return true;
  } catch (e) {
    busy(); console.error(e);
    await dialog({ title: 'Δεν ήταν δυνατό το άνοιγμα', body: `<div style="max-width:460px">Το «${esc(name)}» δεν άνοιξε.<br><br>${esc(e.message || e)}</div>`, cancel: null });
    return false;
  }
}
function toastBusy(msg) { const t = document.createElement('div'); t.className = 'toast'; t.textContent = msg; $('#toasts').appendChild(t); return () => t.remove(); }
/** Ενημερωτική γραμμή κάτω από την κορδέλα (όπως η κίτρινη γραμμή του Excel). */
function showNotes(name, notes) {
  $('#fileNotes')?.remove();
  const bar = document.createElement('div'); bar.id = 'fileNotes'; bar.className = 'file-notes';
  bar.innerHTML = `<b>${esc(name)}</b><ul>${notes.map((n) => `<li>${esc(n)}</li>`).join('')}</ul><button class="pbtn" type="button">Κλείσιμο</button>`;
  bar.querySelector('button').onclick = () => { bar.remove(); $('#cellInput')?.focus(); };
  $('#fbar').before(bar);
}

/* ---------- Αποθήκευση ---------- */
let saving = false;
export async function save() {
  if (!S.file?.format || !S.file.path) return saveAs(); // στον browser δεν υπάρχει διαδρομή: «Αποθήκευση ως» (λήψη)
  return writeAs(S.file.path, S.file.format);
}
/** Αυτόματη αποθήκευση στο αρχείο (μόνο αν δεν χρειάζεται καμία ερώτηση προς τον χρήστη). */
export async function autoSave() {
  if (!isDesktop || saving || !S.dirty || !S.file?.path || !['xlsx', 'xlsm'].includes(S.file.format)) return false;
  if ((S.wb.props.lossy || []).length && !S.lossyOk) return false;
  if (S.file.format === 'xlsx' && S.wb.vba?.modules?.length && !S.vbaWarned) return false;
  return writeAs(S.file.path, S.file.format, null, true);
}
/** Επιλογή ονόματος/μορφής. Στην εφαρμογή: διάλογος των Windows· στον browser: δική μας φόρμα και λήψη. */
export async function saveAs(fmtId) {
  const cur = fmtId || S.file?.format || 'xlsx';
  const base = stem(S.file?.name || $('#docName').textContent) || 'Βιβλίο1';
  if (isDesktop) {
    const { dlg } = await tauri();
    const f0 = SAVE_FORMATS.find((x) => x.id === cur) || SAVE_FORMATS[0];
    const dir = S.file?.path ? S.file.path.replace(/[\\/][^\\/]*$/, '') : null;
    const filters = [f0, ...SAVE_FORMATS.filter((x) => x !== f0)].map((x) => ({ name: x.label, extensions: [x.ext] }));
    let path = await dlg.save({ defaultPath: (dir ? dir + '/' : '') + base + '.' + f0.ext, filters });
    if (!path) return false;
    const ext = extOf(path); let fmt = ext === f0.ext ? f0.id : SAVE_FORMATS.find((x) => x.ext === ext)?.id;
    if (!fmt) { path += '.' + f0.ext; fmt = f0.id; }
    return writeAs(path, fmt);
  }
  const r = await dialog({ title: 'Αποθήκευση ως', ok: 'Λήψη', body: `<label class="fld">Όνομα αρχείου<input name="name" value="${esc(base)}" style="width:320px"></label><label class="fld">Τύπος<select name="fmt">${SAVE_FORMATS.map((x) => `<option value="${x.id}"${x.id === cur ? ' selected' : ''}>${x.label}</option>`).join('')}</select></label>` });
  if (!r) return false; const f = SAVE_FORMATS.find((x) => x.id === r.fmt);
  return writeAs(null, f.id, (r.name.trim() || base).replace(/\.[a-z]{3,4}$/i, '') + '.' + f.ext);
}
async function writeAs(path, fmtId, dlName, quiet = false) {
  if (saving) return false; saving = true;
  try {
    const f = SAVE_FORMATS.find((x) => x.id === fmtId);
    // στοιχεία του αρχικού αρχείου που δεν υποστηρίζονται ακόμα: ρωτάμε πριν τα χάσουμε
    const lossy = S.wb.props.lossy || [];
    if (lossy.length && !S.lossyOk && path && path === S.file?.path) {
      const r = await choice({ title: 'Προσοχή: πιθανή απώλεια', body: `Το αρχικό αρχείο περιέχει στοιχεία που δεν υποστηρίζονται ακόμα και <b>δεν θα διατηρηθούν</b> αν το αντικαταστήσετε:<ul>${lossy.map((x) => `<li>${esc(x)}</li>`).join('')}</ul>Προτείνεται αποθήκευση με άλλο όνομα, ώστε το αρχικό να μείνει ανέπαφο.`, buttons: [['as', 'Αποθήκευση ως…', true], ['over', 'Αντικατάσταση'], ['cancel', 'Άκυρο']] });
      if (r === 'cancel') return false;
      if (r === 'as') { saving = false; return saveAs(fmtId); }
      S.lossyOk = true;
    }
    if ((fmtId === 'xlsx' || fmtId === 'xltx') && S.wb.vba?.modules?.some((m) => /^\s*(Public\s+|Private\s+)?(Sub|Function)\s/im.test(m.code || '')) && !S.vbaWarned) {
      const r = await choice({ title: 'Μακροεντολές', body: 'Οι παρακάτω δυνατότητες δεν μπορούν να αποθηκευτούν σε βιβλίο εργασίας χωρίς μακροεντολές: <b>έργο VBA</b>.<br>Για να διατηρηθούν, επιλέξτε τον τύπο «Βιβλίο εργασίας Excel με δυνατότητα μακροεντολών (.xlsm)».', buttons: [['xlsm', 'Αποθήκευση ως .xlsm', true], ['ok', 'Συνέχεια χωρίς μακροεντολές'], ['cancel', 'Άκυρο']] });
      if (r === 'cancel') return false; if (r === 'xlsm') { saving = false; return saveAs('xlsm'); } S.vbaWarned = true;
    }
    if (fmtId === 'xls' && !S.xlsWarned) {
      const { xlsLosses } = await import('../io/xlswrite.js'); const lost = xlsLosses(S.wb);
      if (lost.length) {
        const r = await choice({ title: 'Έλεγχος συμβατότητας', body: `Τα παρακάτω στοιχεία <b>δεν υποστηρίζονται</b> από τις παλαιότερες εκδόσεις του Excel (.xls) και θα χαθούν ή θα αλλάξουν:<ul>${lost.map((x) => `<li>${esc(x)}</li>`).join('')}</ul>`, buttons: [['ok', 'Συνέχεια'], ['xlsx', 'Αποθήκευση ως .xlsx'], ['cancel', 'Άκυρο']] });
        if (r === 'cancel' || !r) return false; if (r === 'xlsx') { saving = false; return saveAs('xlsx'); }
      }
      S.xlsWarned = true;
    }
    const multi = S.wb.sheets.filter((s) => !s.hidden).length > 1;
    if (f.sep && multi && !S.csvWarned) {
      const r = await choice({ title: 'Αποθήκευση ως κείμενο', body: `Η μορφή ${f.id === 'tsv' ? 'TSV' : 'CSV'} κρατά <b>μόνο το ενεργό φύλλο</b> («${esc(S.wb.sheets[S.si].name)}»), χωρίς μορφοποίηση και χωρίς τύπους (αποθηκεύονται οι τιμές).`, buttons: [['ok', 'Αποθήκευση', true], ['cancel', 'Άκυρο']] });
      if (r !== 'ok') return false; S.csvWarned = true;
    }
    const odsLost = f.id === 'ods' ? [S.wb.sheets.some((s) => s.cf?.length) && 'η μορφοποίηση υπό όρους', S.wb.sheets.some((s) => s.validations?.length) && 'οι κανόνες επικύρωσης δεδομένων', S.wb.tables.length && 'οι πίνακες (τα δεδομένα και οι τύποι διατηρούνται, με κανονικές αναφορές κελιών)', S.wb.sheets.some((s) => s.props.autoFilter) && 'τα αυτόματα φίλτρα', S.wb.sheets.some((s) => s.sparklines?.length) && 'τα γραφήματα sparkline', S.wb.sheets.some((s) => s.pivots?.some((p) => p.calcFields?.length || p.groups && Object.keys(p.groups).length || p.values?.some((v) => v.show && v.show !== 'normal'))) && 'οι ομαδοποιήσεις, τα υπολογιζόμενα πεδία και οι «εμφάνιση τιμών ως» των συγκεντρωτικών πινάκων', S.wb.sheets.some((s) => s.slicers?.length) && 'οι αναλυτές και τα χρονολόγια', S.wb.sheets.some((s) => s.shapes?.length) && 'οι εικόνες, τα σχήματα και τα στοιχεία ελέγχου', (S.wb.queries?.length || S.wb.model?.tables?.length) && 'τα ερωτήματα (Power Query) και το μοντέλο δεδομένων (μένουν τα δεδομένα)'].filter(Boolean) : [];
    if (odsLost.length && !S.odsWarned) {
      const r = await choice({ title: 'Αποθήκευση ως .ods', body: `Σε αρχεία .ods <b>δεν αποθηκεύονται ακόμα</b>: ${odsLost.join(', ')}. Σε .xlsx αποθηκεύονται κανονικά.`, buttons: [['ok', 'Αποθήκευση', true], ['cancel', 'Άκυρο']] });
      if (r !== 'ok') return false; S.odsWarned = true;
    }
    S.wb.active = S.si;
    let bytes = await serialize(S.wb, fmtId, S.si);
    const pw = filePassword();
    if (pw && (fmtId === 'xlsx' || fmtId === 'xlsm')) { const E = await import('../io/encrypt.js'); bytes = E.encryptOffice(bytes, pw); }
    else if (pw) toast('Ο κωδικός πρόσβασης εφαρμόζεται μόνο σε αρχεία .xlsx· το αρχείο αποθηκεύτηκε χωρίς κωδικό.', 4000);
    const name = path ? baseName(path) : dlName;
    if (path) await writePath(path, bytes); else download(bytes, name);
    if (fmtId === 'xltx' || fmtId === 'xltm') { const P = await import('./personal.js'); await P.addTemplate(stem(name), bytes, fmtId === 'xltm'); }
    S.file = { path, name, format: fmtId, sourceFormat: fmtId };
    if (path) addRecent(path);
    hooks.rename?.(stem(name)); markClean();
    if (!quiet) toast(path ? `Αποθηκεύτηκε: ${name}` : `Έγινε λήψη: ${name}`, 2200);
    return true;
  } catch (e) {
    console.error(e);
    await dialog({ title: 'Η αποθήκευση απέτυχε', body: `<div style="max-width:460px">${esc(e.message || e)}</div>`, cancel: null });
    return false;
  } finally { saving = false; }
}

/** Αποθήκευση άλλων αρχείων (π.χ. PDF): διάλογος των Windows ή λήψη στον browser. Επιστρέφει το όνομα ή null. */
export async function saveFile(bytes, name, filter) {
  if (isDesktop) {
    const { dlg } = await tauri(); const dir = S.file?.path ? S.file.path.replace(/[\\/][^\\/]*$/, '') : null;
    let path = await dlg.save({ defaultPath: (dir ? dir + '/' : '') + name, filters: [filter] }); if (!path) return null;
    if (!filter.extensions.includes(extOf(path))) path += '.' + filter.extensions[0];
    await writePath(path, bytes); return baseName(path);
  }
  download(bytes, name); return name;
}
/** Γραμματοσειρά του συστήματος (μόνο στην εφαρμογή). */
export async function systemFont(name) { if (!isDesktop) return null; const { core } = await tauri(); const buf = await core.invoke('system_font', { name }); return new Uint8Array(buf); }

/* ---------- Πρόσφατα ---------- */
const RKEY = 'xls.recent';
export function recent() { try { return JSON.parse(localStorage.getItem(RKEY) || '[]'); } catch { return []; } }
function addRecent(path) { const list = recent().filter((x) => x.path !== path); list.unshift({ path, name: baseName(path), t: Date.now() }); localStorage.setItem(RKEY, JSON.stringify(list.slice(0, 20))); }
export function removeRecent(path) { localStorage.setItem(RKEY, JSON.stringify(recent().filter((x) => x.path !== path))); }
