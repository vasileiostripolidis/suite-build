// Αποθήκευση σημειωματαρίων. Στην εφαρμογή: ένα αρχείο .onb (JSON) ανά σημειωματάριο, στον φάκελο Έγγραφα\ONE
// ή όπου το άνοιξε ο χρήστης. Στον browser (δοκιμές): IndexedDB. Η αποθήκευση γίνεται πάντα αυτόματα.
import { normalizeNotebook, newNotebook } from './model.js';
import { forStorage } from './protect.js';

export const isDesktop = typeof window !== 'undefined' && !!window.__TAURI_INTERNALS__;
let T = null;
async function tauri() {
  if (!T) { const [core, dlg] = await Promise.all([import('@tauri-apps/api/core'), import('@tauri-apps/plugin-dialog')]); T = { core, dlg }; }
  return T;
}
const enc = new TextEncoder(); const dec = new TextDecoder();
async function readPath(path) { const { core } = await tauri(); return new Uint8Array(await core.invoke('read_file', { path })); }
async function writePath(path, bytes) { const { core } = await tauri(); await core.invoke('write_file', bytes, { headers: { 'x-path': encodeURIComponent(path) } }); }
export const baseName = (p) => (p || '').split(/[\\/]/).pop();
const safeName = (n) => (n.replace(/[\\/:*?"<>|]+/g, ' ').trim() || 'Σημειωματάριο').slice(0, 80);

/* ---------- IndexedDB (browser) ---------- */
const idb = () => new Promise((res, rej) => { const r = indexedDB.open('one-notebooks', 1); r.onupgradeneeded = () => r.result.createObjectStore('nb'); r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); });
async function idbAll() { const db = await idb(); return new Promise((res) => { const q = db.transaction('nb').objectStore('nb').getAll(); q.onsuccess = () => res(q.result || []); q.onerror = () => res([]); }); }
async function idbPut(nb) { const db = await idb(); return new Promise((res, rej) => { const tx = db.transaction('nb', 'readwrite'); tx.objectStore('nb').put(JSON.stringify(nb), nb.id); tx.oncomplete = res; tx.onerror = () => rej(tx.error); }); }
async function idbDel(id) { const db = await idb(); return new Promise((res) => { const tx = db.transaction('nb', 'readwrite'); tx.objectStore('nb').delete(id); tx.oncomplete = res; tx.onerror = res; }); }

/* ---------- λίστα ανοιχτών (εφαρμογή) ---------- */
const REG = 'one.books';
const reg = () => { try { return JSON.parse(localStorage.getItem(REG) || '[]'); } catch { return []; } };
const setReg = (list) => localStorage.setItem(REG, JSON.stringify([...new Set(list)]));
const closedKey = 'one.closed';
const closed = () => { try { return new Set(JSON.parse(localStorage.getItem(closedKey) || '[]')); } catch { return new Set(); } };
let dirCache = null;
export async function notebooksDir() { if (!dirCache) { const { core } = await tauri(); dirCache = await core.invoke('notebooks_dir'); } return dirCache; }

/** Όλα τα ανοιχτά σημειωματάρια: [{ nb, path }]. */
export async function loadAll() {
  if (!isDesktop) return (await idbAll()).map((s) => { try { return { nb: normalizeNotebook(JSON.parse(s)), path: null }; } catch { return null; } }).filter(Boolean);
  const { core } = await tauri(); const dir = await notebooksDir();
  const cl = closed(); const found = (await core.invoke('list_notebooks', { dir })).filter((p) => !cl.has(p));
  const paths = [...new Set([...reg(), ...found])]; const out = [];
  for (const path of paths) { try { out.push({ nb: normalizeNotebook(JSON.parse(dec.decode(await readPath(path)))), path }); } catch (e) { console.warn(path, e); } }
  setReg(out.map((e) => e.path));
  return out;
}
/** Αποθήκευση (ολόκληρο το σημειωματάριο). */
export async function save(entry) {
  const data = await forStorage(entry.nb); // οι προστατευμένες ενότητες μόνο κρυπτογραφημένες
  if (!isDesktop) return idbPut(data);
  if (!entry.path) entry.path = await freePath(entry.nb.name);
  await writePath(entry.path, enc.encode(JSON.stringify(data)));
  setReg([...reg(), entry.path]);
}
async function freePath(name) {
  const { core } = await tauri(); const dir = await notebooksDir(); const sep = dir.includes('\\') ? '\\' : '/';
  const have = new Set((await core.invoke('list_notebooks', { dir })).map((p) => baseName(p).toLowerCase()));
  let n = safeName(name); let f = `${n}.onb`; let i = 2; while (have.has(f.toLowerCase())) f = `${n} (${i++}).onb`;
  return dir + sep + f;
}
/** Νέο σημειωματάριο (αποθηκεύεται αμέσως). */
export async function create(name, color) {
  const entry = { nb: newNotebook(name, color), path: null };
  if (isDesktop) { const cl = closed(); entry.path = await freePath(name); cl.delete(entry.path); localStorage.setItem(closedKey, JSON.stringify([...cl])); }
  await save(entry); return entry;
}
/** Κλείσιμο: φεύγει από τη λίστα (το αρχείο μένει στον δίσκο· στον browser διαγράφεται). */
export async function close(entry) {
  if (!isDesktop) return idbDel(entry.nb.id);
  setReg(reg().filter((p) => p !== entry.path)); const cl = closed(); cl.add(entry.path); localStorage.setItem(closedKey, JSON.stringify([...cl]));
}
/** Άνοιγμα αρχείου .onb. */
export async function openFile(path) {
  if (isDesktop) {
    if (!path) { const { dlg } = await tauri(); path = await dlg.open({ multiple: false, filters: [{ name: 'Σημειωματάρια ONE', extensions: ['onb'] }], defaultPath: await notebooksDir() }); if (!path) return null; }
    const nb = normalizeNotebook(JSON.parse(dec.decode(await readPath(path))));
    const cl = closed(); cl.delete(path); localStorage.setItem(closedKey, JSON.stringify([...cl])); setReg([...reg(), path]);
    return { nb, path };
  }
  const file = await pickFile('.onb,application/json'); if (!file) return null;
  const nb = normalizeNotebook(JSON.parse(await file.text())); await idbPut(nb); return { nb, path: null };
}
export function pickFile(accept, multiple = false) {
  return new Promise((res) => { const i = document.createElement('input'); i.type = 'file'; i.accept = accept; i.multiple = multiple; i.onchange = () => res(multiple ? [...i.files] : i.files[0] || null); i.addEventListener('cancel', () => res(null)); i.click(); });
}
/** Αποθήκευση αρχείου εξαγωγής (διάλογος «Αποθήκευση ως» ή λήψη στον browser). Επιστρέφει τη διαδρομή ή true. */
export async function saveAs(defaultName, bytes, filters) {
  if (typeof bytes === 'string') bytes = enc.encode(bytes);
  if (isDesktop) {
    const { dlg } = await tauri(); let dir = ''; try { dir = await notebooksDir(); } catch { /* */ }
    const path = await dlg.save({ defaultPath: dir ? `${dir}${dir.includes('\\') ? '\\' : '/'}${defaultName}` : defaultName, filters });
    if (!path) return null; await writePath(path, bytes); return path;
  }
  const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([bytes])); a.download = defaultName; document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 10000); return true;
}
