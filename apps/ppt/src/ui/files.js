// Αρχεία: άνοιγμα, αποθήκευση (.pptx/.ppsx/.potx), εξαγωγή σε PDF και εικόνες, εκτύπωση, πρόσφατα,
// μεταφορά-απόθεση, άνοιγμα από τον Explorer, ερώτηση στο κλείσιμο.
import { S, $, toast, esc } from './state.js';
import { dialog } from './dialogs.js';
import { drawSlide } from '../core/render.js';
import { imageGetter, preloadAll, addImageFile } from './images.js';

export const isDesktop = typeof window !== 'undefined' && !!window.__TAURI_INTERNALS__;
export const baseName = (p) => (p || '').split(/[\\/]/).pop();
const extOf = (n) => (/\.([^.\\/]+)$/.exec(n || '')?.[1] || '').toLowerCase();
export const stem = (n) => baseName(n).replace(/\.[^.]+$/, '');
let T = null; let hooks = {}; let saving = false;
async function tauri() {
  if (!T) { const [core, dlg, win, ev] = await Promise.all([import('@tauri-apps/api/core'), import('@tauri-apps/plugin-dialog'), import('@tauri-apps/api/window'), import('@tauri-apps/api/event')]); T = { core, dlg, win, ev }; }
  return T;
}
async function readPath(path) { const { core } = await tauri(); const buf = await core.invoke('read_file', { path }); return new Uint8Array(buf); }
async function writePath(path, bytes) { const { core } = await tauri(); await core.invoke('write_file', bytes, { headers: { 'x-path': encodeURIComponent(path) } }); }
function download(bytes, name) { const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([bytes])); a.download = name; document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 10000); }

export const SAVE_FORMATS = [
  { id: 'pptx', ext: 'pptx', label: 'Παρουσίαση PowerPoint (*.pptx)' },
  { id: 'ppsx', ext: 'ppsx', label: 'Προβολή PowerPoint (*.ppsx)' },
  { id: 'potx', ext: 'potx', label: 'Πρότυπο PowerPoint (*.potx)' },
  { id: 'pdf', ext: 'pdf', label: 'PDF (*.pdf)' },
  { id: 'png', ext: 'png', label: 'Εικόνα PNG της τρέχουσας διαφάνειας (*.png)' },
];
const OPEN_EXT = ['pptx', 'pptm', 'ppsx', 'ppsm', 'potx', 'potm'];

export function initFiles(h) {
  hooks = h;
  const isFiles = (e) => [...(e.dataTransfer?.types || [])].includes('Files');
  document.addEventListener('dragover', (e) => { if (isFiles(e)) { e.preventDefault(); e.dataTransfer.dropEffect = 'copy'; document.body.classList.add('file-drop'); } });
  document.addEventListener('dragleave', (e) => { if (!e.relatedTarget) document.body.classList.remove('file-drop'); });
  document.addEventListener('drop', async (e) => {
    document.body.classList.remove('file-drop'); const files = [...(e.dataTransfer?.files || [])]; if (!files.length) return; e.preventDefault();
    const imgs = files.filter((f) => f.type.startsWith('image/')); const pres = files.find((f) => OPEN_EXT.includes(extOf(f.name)));
    if (pres) { if (await confirmDiscard()) openBytes(new Uint8Array(await pres.arrayBuffer()), pres.name, null); return; }
    for (const f of imgs) await hooks.insertImage?.(f, e);
  });
  if (isDesktop) initDesktop();
  else window.addEventListener('beforeunload', (e) => { if (S.dirty && S.file) { e.preventDefault(); e.returnValue = ''; } });
}
async function initDesktop() {
  const { core, win, ev } = await tauri();
  const w = win.getCurrentWindow();
  w.onCloseRequested(async (e) => { e.preventDefault(); if (await confirmDiscard()) await w.destroy(); });
  ev.listen('open-file', async (e) => { if (await confirmDiscard()) openPath(e.payload); });
  try { const p = await core.invoke('startup_file'); if (p && (await confirmDiscard())) openPath(p, { startup: true }); } catch (e) { console.warn(e); }
}
export function markDirty() { if (!S.dirty) { S.dirty = true; hooks.title?.(); } }
export function markClean() { S.dirty = false; hooks.title?.(); }

/** Παράθυρο με πολλά κουμπιά: [[τιμή, ετικέτα, κύριο]] */
export function choice({ title, body, buttons }) {
  return new Promise((resolve) => {
    const d = document.createElement('dialog');
    d.innerHTML = `<form method="dialog"><div class="dlg-h">${title}</div><div class="dlg-b" style="max-width:480px">${body}</div><div class="dlg-f">${buttons.map(([v, l, p]) => `<button class="pbtn${p ? ' primary' : ''}" value="${v}">${l}</button>`).join('')}</div></form>`;
    document.body.appendChild(d);
    d.addEventListener('close', () => { const v = d.returnValue || 'cancel'; d.remove(); resolve(v); });
    d.showModal(); d.querySelector('.primary')?.focus();
  });
}
export async function confirmDiscard() {
  if (!S.dirty) return true;
  const name = S.file?.name || $('#docName').textContent;
  const r = await choice({ title: 'PPT', body: `Θέλετε να αποθηκεύσετε τις αλλαγές στο «${esc(name)}»;`, buttons: [['save', 'Αποθήκευση', true], ['discard', 'Χωρίς αποθήκευση'], ['cancel', 'Άκυρο']] });
  if (r === 'save') return save();
  return r === 'discard';
}

/* ---------- άνοιγμα ---------- */
export async function openDialog() {
  if (!(await confirmDiscard())) return;
  if (isDesktop) {
    const { dlg } = await tauri();
    const path = await dlg.open({ multiple: false, filters: [{ name: 'Παρουσιάσεις PowerPoint', extensions: OPEN_EXT }, { name: 'Όλα τα αρχεία', extensions: ['*'] }], ...(S.file?.path ? { defaultPath: S.file.path.replace(/[\\/][^\\/]*$/, '') } : {}) });
    if (path) await openPath(path); return;
  }
  const inp = document.createElement('input'); inp.type = 'file'; inp.accept = OPEN_EXT.map((e) => '.' + e).join(',');
  inp.onchange = async () => { const f = inp.files[0]; if (f) openBytes(new Uint8Array(await f.arrayBuffer()), f.name, null); };
  inp.click();
}
export async function openPath(path, { startup } = {}) {
  let bytes; try { bytes = await readPath(path); } catch (e) { removeRecent(path); toast(String(e.message || e)); return false; }
  return openBytes(bytes, baseName(path), path, { startup });
}
/** Επιλογή αρχείου εικόνας: File ή null. */
export async function pickImage() {
  if (isDesktop) {
    const { dlg } = await tauri(); const path = await dlg.open({ multiple: false, filters: [{ name: 'Εικόνες', extensions: ['png', 'jpg', 'jpeg', 'gif', 'bmp', 'webp', 'svg'] }] });
    if (!path) return null; const bytes = await readPath(path); const ext = extOf(path);
    return new File([bytes], baseName(path), { type: { jpg: 'image/jpeg', jpeg: 'image/jpeg', png: 'image/png', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp', svg: 'image/svg+xml' }[ext] || 'image/png' });
  }
  return new Promise((resolve) => { const inp = document.createElement('input'); inp.type = 'file'; inp.accept = 'image/*'; inp.onchange = () => resolve(inp.files[0] || null); inp.click(); });
}
export async function openBytes(bytes, name, path) {
  const busy = toast(`Άνοιγμα «${name}»…`, 1500);
  void busy;
  try {
    const { readPptx } = await import('../io/pptx-read.js');
    const sig = bytes.subarray(0, 4); if (sig[0] === 0xd0 && sig[1] === 0xcf) throw new Error('Οι παρουσιάσεις παλιάς μορφής (.ppt, PowerPoint 97–2003) δεν υποστηρίζονται ακόμα. Ανοίξτε τις στο PowerPoint και αποθηκεύστε τες ως .pptx.');
    if (sig[0] !== 0x50 || sig[1] !== 0x4b) throw new Error('Το αρχείο δεν είναι παρουσίαση PowerPoint (.pptx).');
    const { pres, losses } = readPptx(bytes);
    if (!pres.slides.length) pres.slides.push((await import('../core/model.js')).newSlide(pres));
    const ext = extOf(name); const fmt = ext === 'ppsx' || ext === 'ppsm' ? 'ppsx' : ext === 'potx' || ext === 'potm' ? 'pptx' : 'pptx';
    S.file = ext === 'potx' || ext === 'potm' ? null : { path, name, format: fmt };
    S.lossy = losses; S.lossyOk = false;
    hooks.load(pres, ext === 'potx' || ext === 'potm' ? 'Παρουσίαση1' : stem(name));
    if (path && S.file) addRecent(path);
    if (losses.length) showNotes(name, [`Δεν υποστηρίζονται ακόμα και εμφανίζονται ως απλά πλαίσια: ${losses.join(', ')}. Αν αποθηκεύσετε, δεν θα διατηρηθούν.`]);
    if (ext === 'ppsx' || ext === 'ppsm') setTimeout(() => hooks.show?.(), 50);
    return true;
  } catch (e) {
    console.error(e); await dialog({ title: 'Δεν ήταν δυνατό το άνοιγμα', body: `<div style="max-width:460px">${esc(e.message || e)}</div>`, cancel: null }); return false;
  }
}
function showNotes(name, notes) {
  $('#fileNotes')?.remove();
  const bar = document.createElement('div'); bar.id = 'fileNotes'; bar.className = 'file-notes';
  bar.innerHTML = `<b>${esc(name)}</b><ul>${notes.map((n) => `<li>${esc(n)}</li>`).join('')}</ul><button class="pbtn" type="button">Κλείσιμο</button>`;
  bar.querySelector('button').onclick = () => bar.remove();
  $('#ribbon').after(bar);
}

/* ---------- αποθήκευση ---------- */
export async function save() {
  if (!S.file?.format || !S.file.path || !['pptx', 'ppsx'].includes(S.file.format)) return saveAs();
  return writeAs(S.file.path, S.file.format);
}
export async function autoSave() {
  if (!isDesktop || saving || !S.dirty || !S.file?.path || !['pptx', 'ppsx'].includes(S.file.format) || (S.lossy?.length && !S.lossyOk)) return false;
  return writeAs(S.file.path, S.file.format, null, true);
}
export async function saveAs(fmtId) {
  const cur = fmtId || S.file?.format || 'pptx';
  const base = stem(S.file?.name || $('#docName').textContent) || 'Παρουσίαση1';
  if (isDesktop) {
    const { dlg } = await tauri();
    const f0 = SAVE_FORMATS.find((x) => x.id === cur) || SAVE_FORMATS[0];
    const dir = S.file?.path ? S.file.path.replace(/[\\/][^\\/]*$/, '') : null;
    const filters = [f0, ...SAVE_FORMATS.filter((x) => x !== f0)].map((x) => ({ name: x.label, extensions: [x.ext] }));
    let path = await dlg.save({ defaultPath: (dir ? dir + '/' : '') + base + '.' + f0.ext, filters }); if (!path) return false;
    const ext = extOf(path); let fmt = ext === f0.ext ? f0.id : SAVE_FORMATS.find((x) => x.ext === ext)?.id; if (!fmt) { path += '.' + f0.ext; fmt = f0.id; }
    return writeAs(path, fmt);
  }
  const r = await dialog({ title: 'Αποθήκευση ως', ok: 'Λήψη', body: `<label class="fld">Όνομα αρχείου<input name="name" value="${esc(base)}" style="width:320px"></label><label class="fld">Τύπος<select name="fmt">${SAVE_FORMATS.map((f) => `<option value="${f.id}"${f.id === cur ? ' selected' : ''}>${f.label}</option>`).join('')}</select></label>` });
  if (!r) return false; const f = SAVE_FORMATS.find((x) => x.id === r.fmt);
  return writeAs(null, f.id, (r.name.trim() || base).replace(/\.[a-z]{3,4}$/i, '') + '.' + f.ext);
}
async function writeAs(path, fmtId, dlName, quiet = false) {
  if (saving) return false; saving = true;
  try {
    hooks.beforeSave?.();
    if (S.lossy?.length && !S.lossyOk && path && path === S.file?.path && (fmtId === 'pptx' || fmtId === 'ppsx')) {
      const r = await choice({ title: 'Προσοχή: πιθανή απώλεια', body: `Το αρχικό αρχείο περιέχει στοιχεία που δεν υποστηρίζονται ακόμα και <b>δεν θα διατηρηθούν</b>: ${esc(S.lossy.join(', '))}.<br><br>Για να κρατήσετε το αρχικό, χρησιμοποιήστε «Αποθήκευση ως» με άλλο όνομα.`, buttons: [['as', 'Αποθήκευση ως…', true], ['ok', 'Αποθήκευση'], ['cancel', 'Άκυρο']] });
      if (r === 'cancel') return false; if (r === 'as') { saving = false; return saveAs(fmtId); } S.lossyOk = true;
    }
    let bytes; const name = path ? baseName(path) : dlName;
    if (fmtId === 'pdf') bytes = await pdfBytes();
    else if (fmtId === 'png') bytes = await pngBytes(S.cur);
    else { const { writePptx } = await import('../io/pptx-write.js'); const S2 = { ...S.pres, props: { ...S.pres.props, title: S.pres.props?.title || stem(name) } }; bytes = writePptx(S2, { kind: fmtId }).bytes; }
    if (path) await writePath(path, bytes); else download(bytes, name);
    if (fmtId === 'pptx' || fmtId === 'ppsx') { S.file = { path, name, format: fmtId }; if (path) addRecent(path); hooks.rename?.(stem(name)); markClean(); }
    if (!quiet) toast(path ? `Αποθηκεύτηκε: ${name}` : `Έγινε λήψη: ${name}`, 2200);
    return true;
  } catch (e) {
    console.error(e); await dialog({ title: 'Η αποθήκευση απέτυχε', body: `<div style="max-width:460px">${esc(e.message || e)}</div>`, cancel: null }); return false;
  } finally { saving = false; }
}
export async function exportAs(fmtId) { const base = stem(S.file?.name || $('#docName').textContent) || 'Παρουσίαση1'; if (isDesktop) return saveAs(fmtId); return writeAs(null, fmtId, `${base}.${fmtId}`); }

/* ---------- PDF, εικόνες, εκτύπωση ---------- */
async function systemFont(name) { if (!isDesktop) return null; const { core } = await tauri(); try { return new Uint8Array(await core.invoke('system_font', { name })); } catch { return null; } }
/** Οι γραμματοσειρές που χρησιμοποιούνται (για την ενσωμάτωση στο PDF). */
function fontFamilies() {
  const set = new Set([S.pres.theme.fonts.major, S.pres.theme.fonts.minor, 'Calibri', 'Arial']);
  const walk = (o) => { if (!o || typeof o !== 'object') return; if (typeof o.font === 'string' && o.font !== 'major' && o.font !== 'minor') set.add(o.font); for (const v of Object.values(o)) walk(v); };
  walk(S.pres.slides); return set;
}
export async function pdfBytes(slides = S.pres.slides.filter((s) => !s.hidden)) {
  await preloadAll();
  const [{ PdfDoc, setDeflate }, { prepareFonts, configureFonts }, { zlibSync }] = await Promise.all([import('../../../../shared/pdf/pdf.js'), import('../../../../shared/pdf/fonts.js'), import('fflate')]);
  setDeflate(zlibSync); configureFonts({ system: systemFont, base: '' });
  const fonts = await prepareFonts(fontFamilies());
  const doc = new PdfDoc({ fonts, title: S.pres.props?.title || $('#docName').textContent, author: 'PPT' });
  const k = 4 / 3; const imgs = imageGetter(true);
  for (const sl of slides) { const ctx = doc.addPage(S.pres.size.w * k, S.pres.size.h * k); drawSlide(ctx, S.pres, sl, { scale: k, images: imgs }); }
  return doc.build();
}
export async function slideImage(i, width = 1920, type = 'image/png') {
  await preloadAll(); const sl = S.pres.slides[i]; const k = width / S.pres.size.w; const cv = document.createElement('canvas'); cv.width = width; cv.height = Math.round(S.pres.size.h * k);
  drawSlide(cv.getContext('2d'), S.pres, sl, { scale: k, images: imageGetter() });
  return new Promise((r) => cv.toBlob(r, type, 0.92));
}
async function pngBytes(i) { return new Uint8Array(await (await slideImage(i)).arrayBuffer()); }
/** Εκτύπωση: μία διαφάνεια ανά σελίδα, στο μέγεθος της διαφάνειας. */
export async function printSlides(which = 'all') {
  const list = which === 'current' ? [S.pres.slides[S.cur]] : S.pres.slides.filter((s) => !s.hidden);
  $('#stMode').textContent = 'Προετοιμασία εκτύπωσης…';
  const urls = []; for (const sl of list) urls.push(URL.createObjectURL(await slideImage(S.pres.slides.indexOf(sl), 2200)));
  $('#stMode').textContent = 'Έτοιμο';
  const host = document.createElement('div'); host.id = 'printHost'; const style = document.createElement('style');
  const w = S.pres.size.w; const h = S.pres.size.h;
  style.textContent = `@media print { body > *:not(#printHost) { display: none !important; } #printHost { display: block !important; } body { overflow: visible !important; display: block !important; } }
    #printHost img { display: block; width: ${w}pt; height: ${h}pt; break-after: page; page-break-after: always; } @page { size: ${w}pt ${h}pt; margin: 0; }`;
  host.innerHTML = urls.map((u) => `<img src="${u}">`).join('');
  document.head.appendChild(style); document.body.appendChild(host);
  await Promise.all([...host.querySelectorAll('img')].map((im) => (im.complete ? 0 : new Promise((r) => { im.onload = im.onerror = r; }))));
  const cleanup = () => { host.remove(); style.remove(); urls.forEach((u) => URL.revokeObjectURL(u)); removeEventListener('afterprint', cleanup); };
  addEventListener('afterprint', cleanup);
  setTimeout(() => { window.print(); setTimeout(() => { if (document.getElementById('printHost')) cleanup(); }, 60000); }, 50);
}
export { addImageFile };

/* ---------- πρόσφατα ---------- */
const RKEY = 'ppt.recent';
export function recent() { try { return JSON.parse(localStorage.getItem(RKEY) || '[]'); } catch { return []; } }
function addRecent(path) { const list = recent().filter((x) => x.path !== path); list.unshift({ path, name: baseName(path), t: Date.now() }); localStorage.setItem(RKEY, JSON.stringify(list.slice(0, 20))); }
export function removeRecent(path) { localStorage.setItem(RKEY, JSON.stringify(recent().filter((x) => x.path !== path))); }
