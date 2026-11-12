// Προσωπικά πρότυπα: κάθε βιβλίο που αποθηκεύεται ως .xltx/.xltm κρατιέται και εδώ (IndexedDB) ώστε να εμφανίζεται
// στο Αρχείο → Νέο → Προσωπικά, όπως ο φάκελος «Προσωπικά πρότυπα του Office».
const DB = 'xls-templates';
const db = () => new Promise((res, rej) => { const r = indexedDB.open(DB, 1); r.onupgradeneeded = () => r.result.createObjectStore('tpl', { keyPath: 'name' }); r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); });
const tx = async (mode, fn) => { const d = await db(); return new Promise((res, rej) => { const t = d.transaction('tpl', mode); const st = t.objectStore('tpl'); const q = fn(st); t.oncomplete = () => res(q?.result); t.onerror = () => rej(t.error); }); };
export async function listTemplates() { try { const all = await tx('readonly', (s) => s.getAll()); return (all || []).sort((a, b) => b.date - a.date); } catch { return []; } }
export async function addTemplate(name, bytes, macro = false) { try { await tx('readwrite', (s) => s.put({ name, bytes, macro, date: Date.now() })); return true; } catch { return false; } }
export async function removeTemplate(name) { try { await tx('readwrite', (s) => s.delete(name)); } catch { /* */ } }
export async function getTemplate(name) { try { return await tx('readonly', (s) => s.get(name)); } catch { return null; } }
