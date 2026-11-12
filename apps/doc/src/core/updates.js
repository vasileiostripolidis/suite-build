// Αυτόματες ενημερώσεις: ελέγχει σύμφωνα με τη συχνότητα που διάλεξε ο χρήστης.
import { isDesktop } from './platform.js';
import { outdatedSiblings, updateSiblings, siblingsText, runningNote } from '../../../../shared/js/siblings.js';

const KEY = 'doc.updates';
const DAY = 86400000;

export function getUpdateSettings() {
  if (window.__docPolicies?.DisableUpdates) return { freq: 'manual', auto: false, last: Date.now(), locked: true };
  try {
    return { freq: 'monthly', auto: true, last: 0, ...JSON.parse(localStorage.getItem(KEY) || '{}') };
  } catch { return { freq: 'monthly', auto: true, last: 0 }; }
}
export function setUpdateSettings(patch) {
  const s = { ...getUpdateSettings(), ...patch };
  try { localStorage.setItem(KEY, JSON.stringify(s)); } catch {}
  return s;
}

/** Αν πρέπει να γίνει έλεγχος τώρα, με βάση τη συχνότητα και τον τελευταίο έλεγχο. */
export function isDue(s = getUpdateSettings(), now = new Date()) {
  const last = s.last || 0;
  switch (s.freq) {
    case 'manual': return false;
    case 'launch': return true;
    case 'daily': return now - last >= DAY;
    case 'weekly': return now - last >= 7 * DAY;
    case 'monthly':
    default: {
      // κάθε 1η του μήνα: αν ο τελευταίος έλεγχος έγινε πριν την 1η του τρέχοντος μήνα
      const firstOfMonth = new Date(now.getFullYear(), now.getMonth(), 1).getTime();
      return last < firstOfMonth;
    }
  }
}

let pending = null; // ενημέρωση που κατέβηκε και περιμένει εγκατάσταση

/**
 * Ελέγχει για ενημέρωση. ui: { notify(msg, actions), status(text), isDirty() }
 * manual = true όταν ο χρήστης πάτησε «Έλεγχος τώρα».
 */
export async function checkForUpdates(ui, manual = false) {
  if (window.__docPolicies?.DisableUpdates) { if (manual) ui.notify('Οι ενημερώσεις διαχειρίζονται από τον οργανισμό σας.'); return; }
  if (!isDesktop) {
    if (manual) ui.notify('Οι ενημερώσεις λειτουργούν στην εγκατεστημένη εφαρμογή Windows.');
    return;
  }
  const { check } = await import('@tauri-apps/plugin-updater');
  const s = getUpdateSettings();
  let update;
  try {
    // κανάλι Insider: ξεχωριστή εγγραφή «windows-x86_64-insider» στο latest.json
    let channel = 'stable'; try { channel = JSON.parse(localStorage.getItem('doc.updChannel') || '"stable"'); } catch { /* */ }
    update = await check(channel === 'insider' ? { target: 'windows-x86_64-insider' } : undefined);
    setUpdateSettings({ last: Date.now() });
  } catch (e) {
    if (manual) ui.notify('Δεν ήταν δυνατός ο έλεγχος για ενημερώσεις. Έλεγξε τη σύνδεση στο διαδίκτυο.', null, true);
    console.warn(e);
    return;
  }
  if (!update) {
    // το DOC είναι ενημερωμένο: μένουν οι άλλες εφαρμογές της σουίτας
    const sibs = await outdatedSiblings();
    if (!sibs.length) { if (manual) ui.notify('Έχεις την πιο πρόσφατη έκδοση ✓ (και οι άλλες εφαρμογές της σουίτας είναι ενημερωμένες)'); return; }
    const go = async () => {
      ui.status(`Λήψη ενημέρωσης για ${siblingsText(sibs, false)}…`);
      const r = await updateSiblings(sibs); ui.status('');
      if (r.ok.length) ui.notify(`Ενημερώνεται ${siblingsText(sibs)}. ${runningNote(sibs) || 'Θα είναι έτοιμο σε λίγα δευτερόλεπτα.'}`);
      else ui.notify(`Η ενημέρωση για ${siblingsText(sibs, false)} απέτυχε. Δοκίμασε ξανά αργότερα.`, null, true);
    };
    if (manual || s.auto) {
      if (manual) ui.notify(`Το DOC είναι ενημερωμένο ✓. Υπάρχει νέα έκδοση για ${siblingsText(sibs)}.`, [
        { label: 'Ενημέρωση τώρα', primary: true, run: go },
        { label: 'Αργότερα' },
      ]);
      else await go();
    }
    return;
  }
  const download = async () => {
    ui.status(`Λήψη έκδοσης ${update.version}…`);
    const sibsP = outdatedSiblings(); // παράλληλα: ποιες άλλες εφαρμογές της σουίτας θέλουν ενημέρωση
    let total = 0; let got = 0;
    await update.download((ev) => {
      if (ev.event === 'Started') total = ev.data.contentLength || 0;
      if (ev.event === 'Progress') { got += ev.data.chunkLength; if (total) ui.status(`Λήψη ενημέρωσης ${Math.round((got / total) * 100)}%`); }
    });
    pending = update;
    ui.status(`Έκδοση ${update.version} έτοιμη — κάνε κλικ για επανεκκίνηση`, installNow);
    const sibs = await sibsP;
    let also = '';
    if (sibs.length) {
      ui.status(`Λήψη ενημέρωσης για ${siblingsText(sibs, false)}…`);
      const r = await updateSiblings(sibs);
      if (r.ok.length) also = ` Μαζί ενημερώνεται και ${siblingsText(sibs)}. ${runningNote(sibs)}`;
      ui.status(`Έκδοση ${update.version} έτοιμη — κάνε κλικ για επανεκκίνηση`, installNow);
    }
    ui.notify(`Η έκδοση ${update.version} του DOC κατέβηκε και θα εγκατασταθεί όταν κλείσεις το DOC.${also}`, [
      { label: 'Επανεκκίνηση τώρα', primary: true, run: installNow },
      { label: 'Αργότερα' },
    ]);
  };
  async function installNow() {
    if (ui.isDirty() && !(await ui.confirm('Υπάρχουν μη αποθηκευμένες αλλαγές. Να γίνει επανεκκίνηση χωρίς αποθήκευση;'))) return;
    await installPending(true);
  }
  if (s.auto) {
    download().catch((e) => { console.warn(e); ui.status(''); });
  } else {
    ui.notify(`Νέα έκδοση ${update.version} διαθέσιμη.`, [
      { label: 'Λήψη & εγκατάσταση', primary: true, run: () => download() },
      { label: 'Αργότερα' },
    ]);
  }
}

export function hasPendingUpdate() { return !!pending; }

/** Εγκαθιστά την ενημέρωση που έχει κατέβει (καλείται και κατά το κλείσιμο). */
export async function installPending(relaunchAfter = false) {
  if (!pending) return;
  await pending.install();
  if (relaunchAfter) {
    const { relaunch } = await import('@tauri-apps/plugin-process');
    await relaunch();
  }
}

/** Ξεκινά τον προγραμματισμένο έλεγχο: στην εκκίνηση και ξανά κάθε 6 ώρες όσο είναι ανοιχτή η εφαρμογή. */
export function scheduleUpdates(ui) {
  const tick = () => { if (!pending && isDue()) checkForUpdates(ui, false); };
  setTimeout(tick, 5000);
  setInterval(tick, 6 * 3600 * 1000);
}
