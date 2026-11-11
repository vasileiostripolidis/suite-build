// Αυτόματες ενημερώσεις (μόνο στην εγκατεστημένη εφαρμογή): έλεγχος με τη συχνότητα που διάλεξε ο χρήστης,
// λήψη στο παρασκήνιο και εγκατάσταση με επανεκκίνηση. Η υπογραφή κάθε έκδοσης ελέγχεται από την εφαρμογή.
import { S, toast } from './state.js';
import { dialog } from './dialogs.js';

const KEY = 'xls.updates'; const DAY = 86400000;
const isDesktop = typeof window !== 'undefined' && !!window.__TAURI_INTERNALS__;
export function getUpdateSettings() { try { return { freq: 'weekly', auto: true, last: 0, ...JSON.parse(localStorage.getItem(KEY) || '{}') }; } catch { return { freq: 'weekly', auto: true, last: 0 }; } }
export function setUpdateSettings(patch) { const s = { ...getUpdateSettings(), ...patch }; try { localStorage.setItem(KEY, JSON.stringify(s)); } catch { /* */ } return s; }
export function isDue(s = getUpdateSettings(), now = Date.now()) { return s.freq === 'manual' ? false : s.freq === 'launch' ? true : now - (s.last || 0) >= (s.freq === 'daily' ? DAY : s.freq === 'monthly' ? 30 * DAY : 7 * DAY); }
let pending = null;
const status = (t) => { const el = document.getElementById('stMode'); if (el) el.textContent = t || 'Έτοιμο'; };
export async function checkForUpdates(manual = false) {
  if (!isDesktop) { if (manual) toast('Οι ενημερώσεις λειτουργούν στην εγκατεστημένη εφαρμογή για Windows.'); return; }
  const { check } = await import('@tauri-apps/plugin-updater'); let update;
  try { update = await check(); setUpdateSettings({ last: Date.now() }); }
  catch (e) { console.warn(e); if (manual) toast('Δεν ήταν δυνατός ο έλεγχος για ενημερώσεις. Ελέγξτε τη σύνδεση στο διαδίκτυο.', 4000); return; }
  if (!update) { if (manual) toast('Έχετε την πιο πρόσφατη έκδοση ✓'); return; }
  const download = async () => {
    let total = 0; let got = 0; status(`Λήψη έκδοσης ${update.version}…`);
    await update.download((ev) => { if (ev.event === 'Started') total = ev.data.contentLength || 0; if (ev.event === 'Progress') { got += ev.data.chunkLength; if (total) status(`Λήψη ενημέρωσης ${Math.round((got / total) * 100)}%`); } });
    pending = update; status('');
    const r = await dialog({ title: 'Ενημέρωση XLS', body: `<p style="max-width:420px">Η έκδοση <b>${update.version}</b> κατέβηκε. Θα εγκατασταθεί με επανεκκίνηση του XLS.</p>${update.body ? `<div class="fc-note" style="max-height:200px;overflow:auto;white-space:pre-wrap">${String(update.body).replace(/[<&]/g, (c) => ({ '<': '&lt;', '&': '&amp;' })[c])}</div>` : ''}`, ok: 'Επανεκκίνηση τώρα', cancel: 'Αργότερα' });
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
