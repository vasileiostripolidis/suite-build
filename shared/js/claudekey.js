// Κλειδί API του Claude, κοινό για όλη τη σουίτα: μία σύνδεση (σε οποιαδήποτε εφαρμογή) ισχύει σε όλες.
// Στην εφαρμογή αποθηκεύεται κρυπτογραφημένο στο %LOCALAPPDATA%\Suite (εντολές suite_secret_*). Στον browser: localStorage.
// Η κάρτα σύνδεσης καθαρίζει ό,τι επικολλήσει ο χρήστης, ελέγχει το κλειδί στην Anthropic πριν το αποθηκεύσει
// και δείχνει πάντα ποιο κλειδί είναι συνδεδεμένο, με «Αλλαγή» και «Αποσύνδεση».
const NAME = 'claude';
const LS = 'suite.claudeKey';
const tauri = () => window.__TAURI_INTERNALS__;
const invoke = (cmd, args) => tauri().invoke(cmd, args);
let cache = ''; let loaded = false; const subs = new Set();

/** Το κλειδί που ισχύει τώρα (συγχρονισμένα, από τη μνήμη). */
export const claudeKeyNow = () => cache;
/** Ειδοποίηση όταν αλλάξει το κλειδί (σε αυτή ή σε άλλη εφαρμογή της σουίτας). */
export const onClaudeKey = (fn) => { subs.add(fn); return () => subs.delete(fn); };
const notify = () => { for (const f of subs) try { f(cache); } catch (e) { console.warn(e); } };

async function readStored() {
  if (tauri()) { try { return (await invoke('suite_secret_get', { name: NAME })) || ''; } catch { /* παλιά έκδοση χωρίς την εντολή */ } }
  try { return localStorage.getItem(LS) || ''; } catch { return ''; }
}
async function writeStored(v) {
  if (tauri()) { try { await invoke('suite_secret_set', { name: NAME, value: v }); return; } catch (e) { if (!/not found|unknown command/i.test(String(e))) throw e; } }
  try { if (v) localStorage.setItem(LS, v); else localStorage.removeItem(LS); } catch { /* */ }
}
/**
 * Φόρτωση στην εκκίνηση. legacy: το κλειδί που είχε αποθηκεύσει η εφαρμογή με τον παλιό τρόπο (μόνο για εκείνη)·
 * αν δεν υπάρχει κοινό κλειδί, μεταφέρεται εκεί ώστε να ισχύσει για όλη τη σουίτα, και καθαρίζεται.
 */
export async function initClaudeKey({ legacy = '', clearLegacy = () => {} } = {}) {
  cache = await readStored();
  const old = cleanKey(legacy);
  if (!cache && old) { cache = old; try { await writeStored(old); } catch { /* */ } }
  if (legacy) clearLegacy();
  loaded = true; notify();
  // όταν η εφαρμογή ξαναπάρει την εστίαση, ίσως άλλαξε το κλειδί σε άλλη εφαρμογή της σουίτας
  window.addEventListener('focus', async () => { const v = await readStored(); if (v !== cache) { cache = v; notify(); } });
  return cache;
}
export const claudeKeyLoaded = () => loaded;

/** Βρίσκει το κλειδί μέσα σε ό,τι επικολλήθηκε (κενά, εισαγωγικά, «ANTHROPIC_API_KEY=…», ολόκληρο μήνυμα). */
export function cleanKey(raw) {
  const m = String(raw || '').match(/sk-ant-[A-Za-z0-9_-]{20,}/);
  return m ? m[0] : '';
}
export const maskKey = (k) => (k ? `${k.slice(0, 10)}…${k.slice(-4)}` : '');

/** Έλεγχος στην Anthropic: { ok, reason } — reason: 'invalid' | 'forbidden' | 'offline' | 'other'. */
export async function checkKey(key) {
  try {
    const res = await fetch('https://api.anthropic.com/v1/models?limit=1', { headers: { 'x-api-key': key, 'anthropic-version': '2023-06-01', 'anthropic-dangerous-direct-browser-access': 'true' } });
    if (res.ok) return { ok: true };
    if (res.status === 401) return { ok: false, reason: 'invalid' };
    if (res.status === 403) return { ok: false, reason: 'forbidden' };
    return { ok: true, reason: 'other' }; // π.χ. 429/5xx: το κλειδί δεν απορρίφθηκε
  } catch { return { ok: false, reason: 'offline' }; }
}
export async function saveClaudeKey(key) { cache = key; await writeStored(key); notify(); }
export async function removeClaudeKey() { cache = ''; await writeStored(''); notify(); }

const esc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
const KEYS_URL = 'https://console.anthropic.com/settings/keys';

/**
 * Κάρτα σύνδεσης/διαχείρισης κλειδιού μέσα στο στοιχείο host.
 * opts: { openUrl(url), toast(msg), onDone() — μετά από επιτυχή σύνδεση, compact — μόνο η γραμμή κατάστασης όταν υπάρχει κλειδί }
 */
export function mountClaudeKey(host, opts = {}) {
  const { openUrl = (u) => window.open(u, '_blank', 'noopener'), toast = () => {}, onDone = () => {} } = opts;
  let editing = false;
  const render = () => {
    const k = cache;
    if (k && !editing) {
      host.innerHTML = `<div class="ck-card ck-on"><div class="ck-status"><span class="ck-dot"></span><div><b>Συνδέθηκε με το Claude</b><small>Κλειδί <code>${esc(maskKey(k))}</code> · ισχύει σε όλες τις εφαρμογές της σουίτας</small></div></div>
        <div class="ck-acts"><button type="button" class="ck-btn" data-ck="change">Αλλαγή κλειδιού</button><button type="button" class="ck-btn" data-ck="test">Έλεγχος</button><button type="button" class="ck-btn ck-danger" data-ck="remove">Αποσύνδεση</button></div><div class="ck-msg" aria-live="polite"></div></div>`;
      return;
    }
    host.innerHTML = `<div class="ck-card"><b class="ck-title">${k ? 'Αλλαγή κλειδιού API' : 'Σύνδεση με το Claude'}</b>
      <ol class="ck-steps"><li>Πάτα <a href="#" data-ck="get">Απόκτηση κλειδιού</a> και συνδέσου στον λογαριασμό σου στην Anthropic.</li><li>Πάτα <b>Create Key</b> και αντέγραψε το κλειδί (ξεκινά με <code>sk-ant-</code>).</li><li>Επικόλλησέ το εδώ:</li></ol>
      <div class="ck-row"><input type="password" class="ck-in" placeholder="sk-ant-…" autocomplete="off" spellcheck="false"><button type="button" class="ck-ic" data-ck="eye" title="Εμφάνιση/απόκρυψη">👁</button><button type="button" class="ck-ic" data-ck="paste" title="Επικόλληση">📋</button></div>
      <div class="ck-acts"><button type="button" class="ck-btn ck-primary" data-ck="save">Σύνδεση</button>${k ? '<button type="button" class="ck-btn" data-ck="cancel">Άκυρο</button>' : ''}</div>
      <div class="ck-msg" aria-live="polite"></div>
      <small class="ck-note">Το κλειδί αποθηκεύεται κρυπτογραφημένο μόνο σε αυτόν τον υπολογιστή και ισχύει για όλες τις εφαρμογές της σουίτας. Η χρέωση γίνεται από την Anthropic ανάλογα με τη χρήση.</small></div>`;
    const inp = host.querySelector('.ck-in');
    inp.addEventListener('keydown', (e) => { e.stopPropagation(); if (e.key === 'Enter') { e.preventDefault(); save(); } });
    inp.addEventListener('input', () => { const c = cleanKey(inp.value); msg(inp.value.trim() && !c ? 'Αυτό δεν μοιάζει με κλειδί API: πρέπει να ξεκινά με «sk-ant-».' : c && c !== inp.value.trim() ? 'Βρέθηκε το κλειδί μέσα σε ό,τι επικολλήθηκε· θα κρατηθεί μόνο αυτό.' : '', c ? '' : 'warn'); });
  };
  const msg = (t, cls = '') => { const m = host.querySelector('.ck-msg'); if (m) { m.textContent = t; m.className = 'ck-msg ' + cls; } };
  const busy = (on) => host.querySelectorAll('button, input').forEach((b) => { b.disabled = on; });
  async function save() {
    const inp = host.querySelector('.ck-in'); const k = cleanKey(inp.value);
    if (!k) { msg('Δεν βρέθηκε κλειδί. Αντέγραψε το κλειδί από τη σελίδα της Anthropic (ξεκινά με «sk-ant-»).', 'err'); inp.focus(); return; }
    busy(true); msg('Έλεγχος του κλειδιού…');
    const r = await checkKey(k); busy(false);
    if (!r.ok && r.reason === 'invalid') { msg('Η Anthropic δεν δέχτηκε αυτό το κλειδί. Έλεγξε ότι το αντέγραψες ολόκληρο ή φτιάξε νέο.', 'err'); inp.select(); return; }
    if (!r.ok && r.reason === 'forbidden') { msg('Το κλειδί δεν έχει δικαίωμα χρήσης του Claude (έλεγξε τον λογαριασμό ή το workspace στην Anthropic).', 'err'); return; }
    await saveClaudeKey(k); editing = false; render();
    msg(r.reason === 'offline' ? 'Αποθηκεύτηκε. Δεν υπάρχει σύνδεση τώρα, οπότε θα ελεγχθεί όταν το χρησιμοποιήσεις.' : 'Η σύνδεση πέτυχε.', r.reason === 'offline' ? 'warn' : 'ok');
    toast('Συνδέθηκε με το Claude· ισχύει σε όλη τη σουίτα.'); onDone();
  }
  host.addEventListener('click', async (e) => {
    const a = e.target.closest('[data-ck]')?.dataset.ck; if (!a) return; e.preventDefault();
    const inp = host.querySelector('.ck-in');
    if (a === 'get') openUrl(KEYS_URL);
    if (a === 'eye') inp.type = inp.type === 'password' ? 'text' : 'password';
    if (a === 'paste') { try { inp.value = await navigator.clipboard.readText(); inp.dispatchEvent(new Event('input')); } catch { inp.focus(); msg('Πάτα Ctrl+V στο πεδίο.'); } }
    if (a === 'save') save();
    if (a === 'change') { editing = true; render(); host.querySelector('.ck-in')?.focus(); }
    if (a === 'cancel') { editing = false; render(); }
    if (a === 'test') { busy(true); msg('Έλεγχος…'); const r = await checkKey(cache); busy(false); msg(r.ok ? 'Το κλειδί λειτουργεί.' : r.reason === 'offline' ? 'Δεν υπάρχει σύνδεση στο internet.' : 'Το κλειδί δεν γίνεται δεκτό. Πάτα «Αλλαγή κλειδιού».', r.ok ? 'ok' : 'err'); }
    if (a === 'remove') { if (!confirm('Να αποσυνδεθεί το Claude από όλες τις εφαρμογές της σουίτας;')) return; await removeClaudeKey(); render(); toast('Το Claude αποσυνδέθηκε.'); }
  });
  const off = onClaudeKey(() => { if (!editing) render(); });
  render();
  return { render, edit: () => { editing = true; render(); host.querySelector('.ck-in')?.focus(); }, destroy: off };
}

/** Στυλ της κάρτας (μία φορά ανά σελίδα). */
export function claudeKeyStyles() {
  if (document.getElementById('ckStyles')) return;
  const s = document.createElement('style'); s.id = 'ckStyles';
  s.textContent = `.ck-card{display:flex;flex-direction:column;gap:8px;padding:12px;border:1px solid var(--border,#ddd);border-radius:10px;background:var(--surface,#fff);font-size:13px}
.ck-title{font-size:14px}.ck-steps{margin:0;padding-left:20px;line-height:1.55}.ck-steps a{font-weight:600}
.ck-row{display:flex;gap:4px}.ck-in{flex:1;min-width:0;height:32px;border:1px solid var(--border-2,#ccc);border-radius:7px;padding:0 9px;font:inherit;background:var(--surface,#fff);color:inherit}
.ck-in:focus{outline:none;border-color:var(--accent,#2b579a)}.ck-ic{width:32px;height:32px;border:1px solid var(--border-2,#ccc);border-radius:7px;background:none;cursor:pointer;font-size:14px}
.ck-acts{display:flex;flex-wrap:wrap;gap:6px}.ck-btn{height:30px;padding:0 12px;border:1px solid var(--border-2,#ccc);border-radius:7px;background:var(--surface,#fff);color:inherit;cursor:pointer;font:inherit;font-weight:600}
.ck-btn:hover{border-color:var(--accent,#2b579a)}.ck-primary{background:var(--accent,#2b579a);border-color:var(--accent,#2b579a);color:#fff}.ck-danger{color:#c4373c}
.ck-btn:disabled,.ck-ic:disabled{opacity:.55;cursor:default}.ck-msg{min-height:16px;font-size:12px;color:var(--muted,#666)}.ck-msg.ok{color:#1e7a4c}.ck-msg.err{color:#c4373c}.ck-msg.warn{color:#a6781f}
.ck-note{color:var(--muted,#666);font-size:11.5px;line-height:1.45}.ck-status{display:flex;gap:10px;align-items:center}.ck-status small{display:block;color:var(--muted,#666);margin-top:2px}
.ck-dot{width:10px;height:10px;border-radius:50%;background:#2e9e5b;box-shadow:0 0 0 3px rgba(46,158,91,.18);flex:none}.ck-card code{font-size:11.5px}`;
  document.head.appendChild(s);
}
