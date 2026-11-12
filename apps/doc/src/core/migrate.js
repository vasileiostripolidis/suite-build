// Μετάβαση από το παλιό εσωτερικό όνομα της εφαρμογής: οι ρυθμίσεις, η ανάκτηση εγγράφων και το θέμα
// των παλιών εγγράφων μεταφέρονται αυτόματα στα νέα ονόματα «doc». Είναι το μόνο σημείο του κώδικα
// που γνωρίζει τα παλιά ονόματα· χρειάζεται για να μη χαθεί τίποτα στις εγκαταστάσεις που ενημερώνονται.
const LEGACY = 'grafida';
const OLD_PREFIX = LEGACY + '.';
export const PREFIX = 'doc.';

// ρυθμίσεις (localStorage): αντιγραφή στα νέα κλειδιά και διαγραφή των παλιών
try {
  const old = []; for (let i = 0; i < localStorage.length; i++) { const k = localStorage.key(i); if (k && k.startsWith(OLD_PREFIX)) old.push(k); }
  for (const k of old) { const nk = PREFIX + k.slice(OLD_PREFIX.length); if (localStorage.getItem(nk) == null) localStorage.setItem(nk, localStorage.getItem(k)); localStorage.removeItem(k); }
} catch { /* χωρίς πρόσβαση στη μνήμη */ }

/** Θέμα εγγράφου που αποθηκεύτηκε με το παλιό όνομα → «doc». */
export const normalizeTheme = (t) => (t === LEGACY ? 'doc' : t);

/** Αντίγραφα ανάκτησης (IndexedDB): μεταφορά από την παλιά βάση στη νέα, μία φορά. */
export async function migrateDb(openNew) {
  const oldName = LEGACY + '-recovery';
  try {
    if (!indexedDB.databases) return; const list = await indexedDB.databases(); if (!list.some((d) => d.name === oldName)) return;
    const src = await new Promise((res, rej) => { const r = indexedDB.open(oldName); r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); }); const stores = [...src.objectStoreNames];
    const dst = await openNew();
    for (const s of stores) {
      if (!dst.objectStoreNames.contains(s)) continue;
      const rows = await new Promise((res) => { const out = []; const c = src.transaction(s).objectStore(s).openCursor(); c.onsuccess = () => { const cur = c.result; if (cur) { out.push([cur.key, cur.value]); cur.continue(); } else res(out); }; c.onerror = () => res(out); });
      await new Promise((res) => { const t = dst.transaction(s, 'readwrite'); const st = t.objectStore(s); for (const [k, v] of rows) { try { if (st.keyPath) st.put(v); else st.put(v, k); } catch { /* */ } } t.oncomplete = res; t.onerror = res; });
    }
    src.close(); indexedDB.deleteDatabase(oldName);
  } catch { /* */ }
}
