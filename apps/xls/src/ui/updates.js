// Αυτόματες ενημερώσεις (μόνο στην εγκατεστημένη εφαρμογή): έλεγχος με τη συχνότητα που διάλεξε ο χρήστης,
// λήψη στο παρασκήνιο και εγκατάσταση με επανεκκίνηση. Η υπογραφή κάθε έκδοσης ελέγχεται από την εφαρμογή.
import { S, toast } from './state.js';
import { dialog } from './dialogs.js';
import { outdatedSiblings, updateSiblings, siblingsText, runningNote } from '../../../../shared/js/siblings.js';

const KEY = 'xls.updates'; const DAY = 86400000;
const isDesktop = typeof window !== 'undefined' && !!window.__TAURI_INTERNALS__;
export function getUpdateSettings() { try { return { freq: 'weekly', auto: true, last: 0, ...JSON.parse(localStorage.getItem(KEY) || '{}') }; } catch { return { freq: 'weekly', auto: true, last: 0 }; } }
export function setUpdateSettings(patch) { const s = { ...getUpdateSettings(), ...patch }; try { localStorage.setItem(KEY, JSON.stringify(s)); } catch { /* */ } return s; }
export function isDue(s = getUpdateSettings(), now = Date.now()) { return s.freq === 'manual' ? false : s.freq === 'launch' ? true : now - (s.last || 0) >= (s.freq === 'daily' ? DAY : s.freq === 'monthly' ? 30 * DAY : 7 * DAY); }
let pending = null;
const esc = (t) => String(t).replace(/[<&]/g, (c) => ({ '<': '&lt;', '&': '&amp;' })[c]);
const note = (sibs) => { const n = runningNote(sibs); return n ? `<p class="fc-note" style="max-width:420px">${esc(n)}</p>` : ''; };
const status = (t) => { const el = document.getElementById('stMode'); if (el) el.textContent = t || 'Έτοιμο'; };
export async function checkForUpdates(manual = false) {
  if (!isDesktop) { if (manual) toast('Οι ενημερώσεις λειτουργούν στην εγκατεστημένη εφαρμογή για Windows.'); return; }
  const { check } = await import('@tauri-apps/plugin-updater'); let update;
  try { update = await check(); setUpdateSettings({ last: Date.now() }); }
  catch (e) { console.warn(e); if (manual) toast('Δεν ήταν δυνατός ο έλεγχος για ενημερώσεις. Ελέγξτε τη σύνδεση στο διαδίκτυο.', 4000); return; }
  if (!update) {
    // το XLS είναι ενημερωμένο: μένουν οι άλλες εφαρμογές της σουίτας
    const sibs = await outdatedSiblings();
    if (!sibs.length) { if (manual) toast('Έχετε την πιο πρόσφατη έκδοση ✓ (και οι άλλες εφαρμογές της σουίτας είναι ενημερωμένες)'); return; }
    if (manual && !(await dialog({ title: 'Ενημέρωση σουίτας', body: `<p style="max-width:420px">Το XLS είναι ενημερωμένο ✓.</p><p style="max-width:420px">Υπάρχει νέα έκδοση για ${esc(siblingsText(sibs))}.</p>${note(sibs)}`, ok: 'Ενημέρωση τώρα', cancel: 'Αργότερα' }))) return;
    if (!manual && !getUpdateSettings().auto) return;
    status(`Λήψη ενημέρωσης για ${siblingsText(sibs, false)}…`);
    const r = await updateSiblings(sibs); status('');
    if (r.ok.length) toast(`Ενημερώνεται ${siblingsText(sibs, false)}. ${runningNote(sibs)}`, 5000);
    else toast(`Η ενημέρωση για ${siblingsText(sibs, false)} απέτυχε.`, 4000);
    return;
  }
  const download = async () => {
    let total = 0; let got = 0; status(`Λήψη έκδοσης ${update.version}…`);
    const sibsP = outdatedSiblings(); // παράλληλα: ποιες άλλες εφαρμογές της σουίτας θέλουν ενημέρωση
    await update.download((ev) => { if (ev.event === 'Started') total = ev.data.contentLength || 0; if (ev.event === 'Progress') { got += ev.data.chunkLength; if (total) status(`Λήψη ενημέρωσης ${Math.round((got / total) * 100)}%`); } });
    pending = update;
    const sibs = await sibsP; let also = '';
    if (sibs.length) {
      status(`Λήψη ενημέρωσης για ${siblingsText(sibs, false)}…`);
      const u = await updateSiblings(sibs);
      if (u.ok.length) also = `<p style="max-width:420px">Μαζί ενημερώνεται και ${esc(siblingsText(sibs))}.</p>${note(sibs)}`;
    }
    status('');
    const r = await dialog({ title: sibs.length ? 'Ενημέρωση σουίτας' : 'Ενημέρωση XLS', body: `<p style="max-width:420px">Η έκδοση <b>${update.version}</b> του XLS κατέβηκε. Θα εγκατασταθεί με επανεκκίνηση του XLS.</p>${also}${update.body ? `<div class="fc-note" style="max-height:200px;overflow:auto;white-space:pre-wrap">${String(update.body).replace(/[<&]/g, (c) => ({ '<': '&lt;', '&': '&amp;' })[c])}</div>` : ''}`, ok: 'Επανεκκίνηση τώρα', cancel: 'Αργότερα' });
    if (r) await installNow();
  };
  if (getUpdateSettings().auto || manual) await download().catch((e) => { console.warn(e); status(''); toast('Η λήψη της ενημέρωσης απέτυχε.'); });
  else toast(`Νέα έκδοση ${update.version} διαθέσιμη (Αρχείο → Επιλογές → Ενημερώσεις).`, 5000);
}
export async function installNow() {
  if (!pending) return;
  if (S.dirty && !(await dialog({ title: 'Ενημέρωση XLS', body: '<p>Υπάρχουν μη αποθηκευμένες αλλαγές. Να γίνει επανεκκίνηση χωρίς αποθήκευση;</p>', ok: 'Επανεκκίνηση' }))) return;
  await pending.install(); const { relaunch } = await import('@tauri-apps/plugin-process'); await relaunch();
}
export function scheduleUpdates() { if (!isDesktop) return; const tick = () => { if (!pending && isDue()) checkForUpdates(false); }; setTimeout(tick, 8000); setInterval(tick, 6 * 3600 * 1000); }
