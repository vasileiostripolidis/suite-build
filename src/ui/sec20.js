// Ασφάλεια: σήμανση ως τελικού, «Συνιστάται μόνο για ανάγνωση», κωδικός τροποποίησης (w:writeProtection), κρυπτογράφηση με κωδικό
// (AES-256, ECMA-376 Agile), κατάργηση προσωπικών πληροφοριών κατά την αποθήκευση, προειδοποίηση για αλλαγές/σχόλια πριν από
// εκτύπωση/αποθήκευση/αποστολή, Αποκλεισμός αρχείων, Προστατευμένη προβολή, Αξιόπιστες θέσεις.
// η βιβλιοθήκη zip φορτώνεται μόνο όταν χρειαστεί (όχι στην εκκίνηση)
const zipLib = () => import('jszip').then((m) => m.default);
import { $, $$, commands, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, setDirty, toast } from '../app/ui.js';
import { icons } from '../core/icons.js';
import * as P from '../core/platform.js';
import { listChanges } from '../editor/track-changes.js';
import { listComments } from '../editor/comments.js';

let opened = null; // πληροφορίες από το τελευταίο άνοιγμα (writeProtection κ.λπ.)
const BLOCKABLE = { doc: 'Έγγραφα Word 97-2003 (.doc, .dot)', rtf: 'RTF', odt: 'OpenDocument (.odt)', html: 'Ιστοσελίδες (.htm, .html, .mht)', xml: 'Αρχεία XML', txt: 'Απλό κείμενο', docm: 'Έγγραφα με μακροεντολές (.docm, .dotm)' };
const groupOf = (ext) => ({ dot: 'doc', htm: 'html', mht: 'html', mhtml: 'html', dotm: 'docm' }[ext] || ext);

/* =================== άνοιγμα: αποκλεισμός, προστατευμένη προβολή, κρυπτογράφηση =================== */
async function zoneOf(path) { if (!path || !P.isDesktop) return 0; try { const f = await P.readPath(path + ':Zone.Identifier'); const m = new TextDecoder().decode(f.data).match(/ZoneId=(\d)/); return m ? +m[1] : 0; } catch { return 0; } }
const trusted = (path) => !!path && store.get('trustedLocations', []).some((t) => path.toLowerCase().startsWith(t.toLowerCase()));
const unsafeLoc = (path) => !!path && /[\\/](Downloads|Λήψεις|Temp|INetCache|Content\.Outlook|Temporary Internet Files)[\\/]/i.test(path);
/** Καλείται πριν από το άνοιγμα. Επιστρέφει {data} (π.χ. αποκρυπτογραφημένο), false για ακύρωση ή null. */
export async function beforeOpen(f, ext) {
  opened = { path: f.path || null, protectedView: false };
  const rule = store.get('fileBlock', {})[groupOf(ext)] || 'open';
  if (rule === 'block') { await dialog('Αποκλεισμένο αρχείο', `<p>Οι ρυθμίσεις του Κέντρου αξιοπιστίας αποκλείουν το άνοιγμα αρχείων τύπου <b>${escHtml(BLOCKABLE[groupOf(ext)] || ext)}</b>.</p><p class="muted small">Αρχείο → Επιλογές → Κέντρο αξιοπιστίας → Αποκλεισμός αρχείων.</p>`, [{ label: 'OK', value: 'ok', primary: true }]); return false; }
  if (!trusted(f.path)) {
    const pv = store.get('protectedView', { internet: true, unsafe: true, attachments: true });
    const zone = await zoneOf(f.path);
    if (rule === 'protected' || (pv.internet && zone >= 3) || (pv.unsafe && unsafeLoc(f.path))) opened.protectedView = zone >= 3 ? 'Αυτό το αρχείο προέρχεται από το Internet και μπορεί να είναι μη ασφαλές.' : rule === 'protected' ? 'Οι ρυθμίσεις αποκλεισμού αρχείων ανοίγουν αυτόν τον τύπο σε Προστατευμένη προβολή.' : 'Αυτό το αρχείο βρίσκεται σε θέση που μπορεί να είναι μη ασφαλής.';
  }
  // κρυπτογραφημένο .docx (Compound File με EncryptionInfo)
  const u = new Uint8Array(f.data.slice(0, 8));
  if (['docx', 'docm', 'dotx', 'dotm', 'doc', 'xlsx'].includes(ext) && u[0] === 0xd0 && u[1] === 0xcf) {
    const C = await import('../io/crypto.js'); if (!C.hasEncryptionInfo(f.data)) return null;
    for (let tries = 0; tries < 5; tries++) {
      const r = await dialog('Κωδικός πρόσβασης', `<p>Το «${escHtml(f.name)}» προστατεύεται με κωδικό.</p><label>Πληκτρολογήστε κωδικό για άνοιγμα</label><input type="password" id="pwOpen" autocomplete="off">${tries ? '<p class="err small">Λάθος κωδικός. Δοκιμάστε ξανά.</p>' : ''}`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
      if (r !== 'ok') return false;
      try { toast('Αποκρυπτογράφηση…'); const data = await C.decryptDocx(f.data, $('#pwOpen').value); opened.password = $('#pwOpen').value; return { data, ext: 'docx' }; } catch (e) { if (!e.wrongPassword) { toast(escHtml(e.message), null, true); return false; } }
    }
    return false;
  }
  // ρυθμίσεις προστασίας μέσα στο .docx
  if (['docx', 'docm', 'dotx', 'dotm'].includes(ext)) {
    try {
      const zip = await (await zipLib()).loadAsync(f.data); const st = await zip.file('word/settings.xml')?.async('string') || '';
      const wp = st.match(/<w:writeProtection\b[^>]*\/>/)?.[0];
      if (wp) { const a = (n) => (wp.match(new RegExp(`w:${n}="([^"]*)"`)) || [])[1]; opened.writeProt = { recommended: a('recommended') === '1' || a('recommended') === 'true', hash: a('hashValue'), salt: a('saltValue'), spin: a('spinCount'), alg: a('algorithmName') }; }
      opened.removePI = /<w:removePersonalInformation\b/.test(st);
      const cp = await zip.file('docProps/custom.xml')?.async('string') || ''; opened.final = /name="_MarkAsFinal"[^>]*>\s*<vt:bool>(true|1)</i.test(cp);
    } catch { /* */ }
  }
  return null;
}
function banner(kind, text, actions) {
  $('#secBar')?.remove();
  $('.workspace')?.insertAdjacentHTML('beforebegin', `<div id="secBar" class="sec-bar ${kind}"><i data-lucide="${kind === 'final' ? 'award' : 'shield-check'}"></i><b>${kind === 'final' ? 'ΣΗΜΕΙΩΘΗΚΕ ΩΣ ΤΕΛΙΚΟ' : kind === 'ro' ? 'ΜΟΝΟ ΓΙΑ ΑΝΑΓΝΩΣΗ' : 'ΠΡΟΣΤΑΤΕΥΜΕΝΗ ΠΡΟΒΟΛΗ'}</b><span>${escHtml(text)}</span>${actions.map((a, i) => `<button class="pill sm" data-sb="${i}">${escHtml(a.label)}</button>`).join('')}<button class="btn sm sb-x" title="Κλείσιμο">×</button></div>`);
  $$('#secBar [data-sb]').forEach((b) => b.addEventListener('click', () => { actions[+b.dataset.sb].run(); }));
  $('#secBar .sb-x').addEventListener('click', () => $('#secBar').remove()); icons();
}
async function readOnlyMode(on) { const { setMode } = await import('./review.js'); setMode(on ? 'view' : 'edit'); state.readOnly = !!on && state.readOnlyFile; }
async function afterOpen() {
  $('#secBar')?.remove(); const o = opened || {}; opened = null;
  state.page.password = o.password || null;
  if (o.writeProt) state.page.writeProt = { recommended: o.writeProt.recommended, hash: o.writeProt.hash, salt: o.writeProt.salt, spin: o.writeProt.spin };
  if (o.removePI) state.page.removePI = true;
  if (o.protectedView) { await readOnlyMode(true); banner('pv', o.protectedView + ' Αν δεν χρειάζεται να το επεξεργαστείς, είναι ασφαλέστερο να μείνει σε Προστατευμένη προβολή.', [{ label: 'Ενεργοποίηση επεξεργασίας', run: async () => { $('#secBar').remove(); await readOnlyMode(false); afterOpenProtection(o); } }]); return; }
  afterOpenProtection(o);
}
async function afterOpenProtection(o) {
  const wp = o.writeProt;
  if (wp?.hash) {
    const r = await dialog('Κωδικός πρόσβασης', `<p>Το έγγραφο προστατεύεται με κωδικό για τροποποίηση.</p><label>Πληκτρολογήστε κωδικό για εγγραφή ή ανοίξτε μόνο για ανάγνωση</label><input type="password" id="pwMod" autocomplete="off"><p class="err small" id="pwModErr" hidden>Λάθος κωδικός.</p>`, [{ label: 'Μόνο για ανάγνωση', value: 'ro' }, { label: 'OK', value: 'ok', primary: true }]);
    let ok = false; if (r === 'ok') { const C = await import('../io/crypto.js'); ok = /SHA-?512/i.test(wp.alg || 'SHA-512') && await C.checkWriteProtection($('#pwMod').value, wp).catch(() => false); if (!ok) toast('Λάθος κωδικός — το έγγραφο άνοιξε μόνο για ανάγνωση.', null, true); }
    if (!ok) { await readOnlyMode(true); banner('ro', 'Το έγγραφο προστατεύεται με κωδικό για τροποποίηση. Αποθήκευσε αντίγραφο με άλλο όνομα για να το αλλάξεις.', [{ label: 'Αποθήκευση ως…', run: () => commands.saveAs?.() }]); return; }
  } else if (wp?.recommended) {
    const r = await dialog('Μόνο για ανάγνωση', '<p>Ο συντάκτης θα ήθελε να ανοίξεις αυτό το έγγραφο μόνο για ανάγνωση, εκτός αν χρειάζεται να κάνεις αλλαγές.</p><p>Να ανοίξει μόνο για ανάγνωση;</p>', [{ label: 'Όχι', value: 'no' }, { label: 'Ναι', value: 'ok', primary: true }]);
    if (r === 'ok') { await readOnlyMode(true); banner('ro', 'Το έγγραφο άνοιξε μόνο για ανάγνωση, όπως συνιστά ο συντάκτης.', [{ label: 'Επεξεργασία', run: async () => { $('#secBar').remove(); await readOnlyMode(false); } }]); return; }
  }
  if (o.final || state.page.customProps?.some((p) => p.name === '_MarkAsFinal' && (p.value === true || p.value === 'true'))) showFinal();
}
async function showFinal() { await readOnlyMode(true); banner('final', 'Ο συντάκτης σημείωσε αυτό το έγγραφο ως τελικό για να αποθαρρύνει την επεξεργασία.', [{ label: 'Επεξεργασία ούτως ή άλλως', run: () => markFinal(false) }]); }
async function markFinal(on = true) {
  closeMenus();
  if (on) { const r = await dialog('Σήμανση ως τελικού', '<p>Το έγγραφο θα σημειωθεί ως τελικό και θα αποθηκευτεί.</p><p class="muted small">Όταν ανοίγει, οι αναγνώστες βλέπουν ότι είναι τελικό και η επεξεργασία είναι απενεργοποιημένη (μπορούν όμως να την ενεργοποιήσουν).</p>', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]); if (r !== 'ok') return; }
  const cp = (state.page.customProps || []).filter((p) => p.name !== '_MarkAsFinal'); if (on) cp.push({ name: '_MarkAsFinal', type: 'bool', value: true }); state.page.customProps = cp; setDirty(true);
  if (on) { await commands.save?.(); showFinal(); } else { $('#secBar')?.remove(); await readOnlyMode(false); }
}

/* =================== γενικές επιλογές (κωδικοί) =================== */
async function generalOptions() {
  closeMenus(); const wp = state.page.writeProt || {};
  const r = await dialog('Γενικές επιλογές', `<h4>Επιλογές κοινής χρήσης αρχείου για αυτό το έγγραφο</h4>
    <div class="grid2"><div><label>Κωδικός πρόσβασης για άνοιγμα</label><input type="password" id="goOpen" autocomplete="new-password" placeholder="${state.page.password ? '•••••• (ορισμένος)' : ''}"></div><div><label>Κωδικός πρόσβασης για τροποποίηση</label><input type="password" id="goMod" autocomplete="new-password" placeholder="${wp.hash ? '•••••• (ορισμένος)' : ''}"></div></div>
    <label class="tg"><input type="checkbox" id="goRec" ${wp.recommended ? 'checked' : ''}> Συνιστάται μόνο για ανάγνωση</label><br>
    <label class="tg"><input type="checkbox" id="goClear"> Κατάργηση κωδικών πρόσβασης</label>
    <h4>Προστασία προσωπικών δεδομένων</h4><label class="tg"><input type="checkbox" id="goPI" ${state.page.removePI ? 'checked' : ''}> Κατάργηση προσωπικών πληροφοριών από τις ιδιότητες του αρχείου κατά την αποθήκευση</label>
    <p class="muted small">Η κρυπτογράφηση χρησιμοποιεί AES-256 (όπως το Word 2013 και νεότερα). Αν ξεχάσεις τον κωδικό, το έγγραφο δεν μπορεί να ανακτηθεί.</p>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r !== 'ok') return;
  const C = await import('../io/crypto.js');
  if ($('#goClear').checked) { state.page.password = null; state.page.writeProt = null; }
  const po = $('#goOpen').value; const pm = $('#goMod').value; const rec = $('#goRec').checked; state.page.removePI = $('#goPI').checked;
  if (po) { const c = await dialog('Επιβεβαίωση κωδικού', '<label>Πληκτρολογήστε ξανά τον κωδικό για άνοιγμα</label><input type="password" id="goOpen2">', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]); if (c !== 'ok' || $('#goOpen2').value !== po) return toast('Οι κωδικοί δεν ταιριάζουν.', null, true); state.page.password = po; }
  if (pm) { const c = await dialog('Επιβεβαίωση κωδικού', '<label>Πληκτρολογήστε ξανά τον κωδικό για τροποποίηση</label><input type="password" id="goMod2">', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]); if (c !== 'ok' || $('#goMod2').value !== pm) return toast('Οι κωδικοί δεν ταιριάζουν.', null, true); toast('Υπολογισμός…'); state.page.writeProt = { ...(await C.writeProtectionHash(pm)), recommended: rec }; }
  else if (!$('#goClear').checked) state.page.writeProt = { ...(state.page.writeProt || {}), recommended: rec };
  setDirty(true); toast('Οι ρυθμίσεις θα εφαρμοστούν στην επόμενη αποθήκευση.');
}
async function encryptDialog() {
  closeMenus();
  const r = await dialog('Κρυπτογράφηση εγγράφου', `<p>Κρυπτογράφηση των περιεχομένων αυτού του αρχείου</p><label>Κωδικός πρόσβασης</label><input type="password" id="enc1" autocomplete="new-password"><label>Επιβεβαίωση κωδικού</label><input type="password" id="enc2" autocomplete="new-password"><p class="muted small">Προσοχή: Αν χάσεις ή ξεχάσεις τον κωδικό, δεν μπορεί να ανακτηθεί. Κενός κωδικός = κατάργηση κρυπτογράφησης.</p>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r !== 'ok') return; if ($('#enc1').value !== $('#enc2').value) return toast('Οι κωδικοί δεν ταιριάζουν.', null, true);
  state.page.password = $('#enc1').value || null; setDirty(true); toast(state.page.password ? 'Το έγγραφο θα αποθηκεύεται κρυπτογραφημένο.' : 'Η κρυπτογράφηση καταργήθηκε.');
}

/* =================== αποθήκευση: writeProtection, προσωπικές πληροφορίες, κρυπτογράφηση =================== */
export async function postDocx(bytes) {
  let out = bytes; const wp = state.page.writeProt;
  if (wp?.hash || wp?.recommended || state.page.removePI) {
    const zip = await (await zipLib()).loadAsync(out); let st = await zip.file('word/settings.xml')?.async('string');
    if (st) {
      st = st.replace(/<w:writeProtection\b[^>]*\/>/g, '').replace(/<w:removePersonalInformation\/>/g, '');
      const tag = wp?.hash || wp?.recommended ? `<w:writeProtection${wp.recommended ? ' w:recommended="1"' : ''}${wp.hash ? ` w:algorithmName="SHA-512" w:hashValue="${wp.hash}" w:saltValue="${wp.salt}" w:spinCount="${wp.spin}"` : ''}/>` : '';
      st = st.replace(/(<w:settings\b[^>]*>)/, `$1${tag}${state.page.removePI ? '<w:removePersonalInformation/><w:removeDateAndTime/>' : ''}`);
      zip.file('word/settings.xml', st);
    }
    if (state.page.removePI) {
      for (const n of Object.keys(zip.files)) { if (!/^word\/.*\.xml$/.test(n)) continue; let t = await zip.file(n).async('string'); const o = t; t = t.replace(/w:author="[^"]*"/g, 'w:author="Συντάκτης"').replace(/w:initials="[^"]*"/g, 'w:initials="Σ"').replace(/\sw:date="[^"]*"/g, ''); if (t !== o) zip.file(n, t); }
      let core = await zip.file('docProps/core.xml')?.async('string'); if (core) { core = core.replace(/<dc:creator>[^<]*<\/dc:creator>/, '<dc:creator></dc:creator>').replace(/<cp:lastModifiedBy>[^<]*<\/cp:lastModifiedBy>/, '<cp:lastModifiedBy></cp:lastModifiedBy>'); zip.file('docProps/core.xml', core); }
      let app = await zip.file('docProps/app.xml')?.async('string'); if (app) { app = app.replace(/<Company>[^<]*<\/Company>/, '').replace(/<Manager>[^<]*<\/Manager>/, ''); zip.file('docProps/app.xml', app); }
    }
    out = await zip.generateAsync({ type: 'uint8array' });
  }
  return out;
}
export async function encryptIfNeeded(bytes) { if (!state.page.password) return bytes; const C = await import('../io/crypto.js'); return C.encryptDocx(bytes, state.page.password); }

/* =================== προειδοποιήσεις =================== */
async function warnMarkup(action) {
  if (!store.get('warnMarkup', false)) return true;
  const ch = listChanges(editor.state.doc).length; const cm = listComments(editor.state.doc).length; if (!ch && !cm) return true;
  const r = await dialog('Προειδοποίηση', `<p>Αυτό το έγγραφο περιέχει ${ch ? `<b>${ch}</b> παρακολουθούμενες αλλαγές` : ''}${ch && cm ? ' και ' : ''}${cm ? `<b>${cm}</b> σχόλια` : ''}.</p><p>Να συνεχιστεί ${action};</p>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Συνέχεια', value: 'ok', primary: true }]);
  return r === 'ok';
}

/* =================== Κέντρο αξιοπιστίας =================== */
function trustOptions() {
  const sec = $('[data-opt-page="trust"]'); if (!sec || $('#tcBlock')) return;
  const fb = store.get('fileBlock', {}); const pv = store.get('protectedView', { internet: true, unsafe: true, attachments: true });
  sec.insertAdjacentHTML('beforeend', `<h3>Προστατευμένη προβολή</h3>
    <div class="setting"><div><b>Ενεργοποίηση για αρχεία από το Internet</b></div><label class="switch"><input type="checkbox" id="pvNet" ${pv.internet ? 'checked' : ''}><span></span></label></div>
    <div class="setting"><div><b>Ενεργοποίηση για αρχεία σε μη ασφαλείς θέσεις</b><small>Λήψεις, προσωρινοί φάκελοι, συνημμένα του Outlook.</small></div><label class="switch"><input type="checkbox" id="pvUnsafe" ${pv.unsafe ? 'checked' : ''}><span></span></label></div>
    <h3>Αξιόπιστες θέσεις</h3><div id="tcTrusted" class="tc-list"></div><div class="ms-row"><button class="pill sm" id="tcAddLoc">Προσθήκη νέας θέσης…</button></div>
    <h3>Αποκλεισμός αρχείων</h3><table class="src" id="tcBlock"><thead><tr><th>Τύπος αρχείου</th><th>Άνοιγμα</th></tr></thead><tbody>${Object.entries(BLOCKABLE).map(([k, l]) => `<tr><td>${l}</td><td><select data-fb="${k}" class="select"><option value="open">Κανονικά</option><option value="protected">Σε Προστατευμένη προβολή</option><option value="block">Αποκλεισμός</option></select></td></tr>`).join('')}</tbody></table>
    <h3>Προστασία προσωπικών δεδομένων</h3><div class="setting"><div><b>Προειδοποίηση πριν από εκτύπωση, αποθήκευση ή αποστολή αρχείου με παρακολουθούμενες αλλαγές ή σχόλια</b></div><label class="switch"><input type="checkbox" id="tcWarn" ${store.get('warnMarkup', false) ? 'checked' : ''}><span></span></label></div>`);
  $$('[data-fb]').forEach((s) => { s.value = fb[s.dataset.fb] || 'open'; s.addEventListener('change', () => { const all = store.get('fileBlock', {}); all[s.dataset.fb] = s.value; store.set('fileBlock', all); }); });
  const savePv = () => store.set('protectedView', { internet: $('#pvNet').checked, unsafe: $('#pvUnsafe').checked, attachments: $('#pvUnsafe').checked }); $('#pvNet').onchange = savePv; $('#pvUnsafe').onchange = savePv;
  $('#tcWarn').onchange = (e) => store.set('warnMarkup', e.target.checked);
  const renderT = () => { $('#tcTrusted').innerHTML = store.get('trustedLocations', []).map((t, i) => `<div class="ms-row"><code>${escHtml(t)}</code><button class="btn sm" data-trm="${i}">×</button></div>`).join('') || '<p class="muted small">Καμία.</p>'; $$('[data-trm]').forEach((b) => { b.onclick = () => { store.set('trustedLocations', store.get('trustedLocations', []).filter((_, k) => k !== +b.dataset.trm)); renderT(); }; }); };
  renderT();
  $('#tcAddLoc').onclick = async () => { if (!P.isDesktop) return toast('Χρειάζεται η εφαρμογή υπολογιστή.'); const { open } = await import('@tauri-apps/plugin-dialog'); const p = await open({ directory: true }); if (p) { store.set('trustedLocations', [...new Set([...store.get('trustedLocations', []), p])]); renderT(); } };
}

export function init() {
  window.addEventListener('doc-opened', () => afterOpen());
  trustOptions();
  // κάρτα «Προστασία εγγράφου» στις Πληροφορίες: μενού με επιλογές
  const card = $('[data-bs-page="info"] .info-card[data-cmd="protect"]');
  if (card) { card.removeAttribute('data-cmd'); card.dataset.cmd = 'protectMenu'; card.insertAdjacentHTML('afterend', '<div class="menu list-menu" id="protectMenu"><button data-cmd="markFinal"><b>Σήμανση ως τελικού</b><br><small>Ενημέρωση των αναγνωστών ότι το έγγραφο είναι τελικό.</small></button><button data-cmd="encryptDoc"><b>Κρυπτογράφηση με κωδικό πρόσβασης</b><br><small>Απαιτείται κωδικός για το άνοιγμα.</small></button><button data-cmd="protect"><b>Περιορισμός επεξεργασίας</b><br><small>Μόνο ανάγνωση / φόρμες.</small></button><button data-cmd="generalOptions"><b>Κωδικός για τροποποίηση…</b><br><small>Και «Συνιστάται μόνο για ανάγνωση».</small></button></div>'); }
  $('[data-bs-page="saveas"]')?.insertAdjacentHTML('beforeend', '<div class="ms-row" style="margin-top:6px"><button class="pill sm" data-cmd="generalOptions">Εργαλεία → Γενικές επιλογές…</button></div>');
  // προειδοποιήσεις πριν από εκτύπωση/αποθήκευση/αποστολή
  for (const [name, what] of [['printNow', 'η εκτύπωση'], ['save', 'η αποθήκευση'], ['saveAs', 'η αποθήκευση'], ['mailDocx', 'η αποστολή'], ['mailPdf', 'η αποστολή']]) {
    const orig = commands[name]; if (!orig) continue;
    commands[name] = async (...a) => { if (!(await warnMarkup(what))) return false; return orig(...a); };
  }
  Object.assign(commands, { markFinal: () => markFinal(true), encryptDoc: encryptDialog, generalOptions, protectMenu: () => { const m = $('#protectMenu'); const r = $('[data-cmd="protectMenu"]').getBoundingClientRect(); m.classList.toggle('open'); Object.assign(m.style, { position: 'fixed', left: r.left + 'px', top: r.bottom + 4 + 'px', zIndex: 3000, maxWidth: '380px' }); } });
  icons();
}
