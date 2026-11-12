// Κοινή ενημέρωση της σουίτας: όταν ενημερώνεται μία εφαρμογή (DOC, XLS, PPT), ενημερώνονται μαζί και οι άλλες
// εγκατεστημένες. Ο έλεγχος, η λήψη, ο έλεγχος υπογραφής και η σιωπηλή εγκατάσταση γίνονται στη Rust
// (crate suite-update). Μια εφαρμογή που είναι ανοιχτή ενημερώνεται μόλις κλείσει, ώστε να μη χαθεί δουλειά.

const scheduled = new Set(); // όσες προγραμματίστηκαν σε αυτή τη συνεδρία (να μη γίνει διπλή λήψη)

// απευθείας στο Tauri (ό,τι κάνει και το @tauri-apps/api/core), ώστε ο κοινός κώδικας να μην έχει εξαρτήσεις
const invoke = (cmd, args) => window.__TAURI_INTERNALS__.invoke(cmd, args);

/** Οι άλλες εφαρμογές της σουίτας που είναι εγκατεστημένες και έχουν νεότερη έκδοση. */
export async function outdatedSiblings() {
  try { return (await invoke('suite_siblings')).filter((s) => !scheduled.has(s.id)); } catch (e) { console.warn(e); return []; }
}

/** Κατεβάζει, ελέγχει και προγραμματίζει την ενημέρωση. Επιστρέφει { ok: [ονόματα], error }. */
export async function updateSiblings(list) {
  const ids = list.map((s) => s.id).filter((id) => !scheduled.has(id));
  if (!ids.length) return { ok: [] };
  ids.forEach((id) => scheduled.add(id));
  try { return { ok: await invoke('suite_update_siblings', { ids }) }; }
  catch (e) { ids.forEach((id) => scheduled.delete(id)); console.warn(e); return { ok: [], error: String(e) }; }
}

const join = (a) => (a.length < 2 ? a.join('') : `${a.slice(0, -1).join(', ')} και ${a[a.length - 1]}`);

/** «το XLS (0.14.1 → 0.14.2)» / «το XLS και το PPT» για τα μηνύματα. */
export function siblingsText(list, versions = true) {
  return join(list.map((s) => `το ${s.name}${versions ? ` (${s.installed} → ${s.latest})` : ''}`));
}

/** Σημείωση για όσες είναι ανοιχτές τώρα. */
export function runningNote(list) {
  const r = list.filter((s) => s.running).map((s) => s.name);
  if (!r.length) return '';
  return r.length === 1 ? `Το ${r[0]} είναι ανοιχτό· θα ενημερωθεί μόλις το κλείσεις.` : `Τα ${join(r)} είναι ανοιχτά· θα ενημερωθούν μόλις τα κλείσεις.`;
}
