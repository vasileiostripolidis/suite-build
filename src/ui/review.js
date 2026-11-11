// Καρτέλα «Αναθεώρηση»: προστασία φύλλου/βιβλίου, κρυπτογράφηση αρχείου με κωδικό (τα σχόλια είναι στο comments.js).
import { S, $, sheet, toast, on, emit, commands } from './state.js';
import { render } from './grid.js';
import { dialog } from './dialogs.js';
import { ALLOW, defaultAllow, hashPassword, checkPassword } from '../core/protect.js';
import { styleAt } from '../core/styles.js';

const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
const snapSel = () => ({ ...S.sel, ranges: S.sel.ranges.map((x) => ({ ...x })) });
const busy = async (fn) => { const st = $('#stMode'); if (st) st.textContent = 'Επεξεργασία κωδικού…'; await new Promise((r) => setTimeout(r, 30)); try { return fn(); } finally { if (st) st.textContent = 'Έτοιμο'; } };
async function askPassword(title, label = 'Κωδικός πρόσβασης:') { const r = await dialog({ title, body: `<label>${label}<input type="password" name="pw" autocomplete="off" style="width:260px"></label>` }); return r ? r.pw : null; }
async function confirmPassword(pw) { if (!pw) return true; const again = await askPassword('Επιβεβαίωση κωδικού πρόσβασης', 'Πληκτρολογήστε ξανά τον κωδικό:<div class="fc-note">Προσοχή: αν χάσετε τον κωδικό, δεν ανακτάται. Οι κωδικοί κάνουν διάκριση πεζών-κεφαλαίων.</div>'); if (again == null) return false; if (again !== pw) { toast('Οι κωδικοί δεν ταιριάζουν.'); return false; } return true; }

/* ---------- προστασία φύλλου ---------- */
export async function protectSheet() {
  const sh = sheet(); if (sh.props.protection?.on) return unprotectSheet();
  const allow = { ...defaultAllow(), ...(sh.props.protection?.allow || {}) };
  const r = await dialog({
    title: 'Προστασία φύλλου', width: '420px',
    body: `<label class="rad"><input type="checkbox" name="on" checked> Προστασία φύλλου εργασίας και περιεχομένων κλειδωμένων κελιών</label>
      <label>Κωδικός για κατάργηση προστασίας φύλλου (προαιρετικός):<input type="password" name="pw" autocomplete="off"></label>
      <div class="fc-lbl">Να επιτρέπεται σε όλους τους χρήστες του φύλλου:</div>
      <div class="prot-list">${ALLOW.map(([k, l]) => `<label class="rad"><input type="checkbox" name="a_${k}"${allow[k] ? ' checked' : ''}> ${l}</label>`).join('')}</div>`,
  });
  if (!r || !r.on) return; if (!(await confirmPassword(r.pw))) return;
  const pw = r.pw ? await busy(() => hashPassword(r.pw)) : null; const al = Object.fromEntries(ALLOW.map(([k]) => [k, !!r['a_' + k]]));
  S.doc.part('Προστασία φύλλου', S.si, 'props', () => { sh.props.protection = { on: true, pw, allow: al }; }, snapSel());
  refresh(); toast('Το φύλλο προστατεύεται. Τα κλειδωμένα κελιά δεν αλλάζουν.');
}
export async function unprotectSheet() {
  const sh = sheet(); const p = sh.props.protection; if (!p?.on) return;
  if (p.pw) { const pw = await askPassword('Κατάργηση προστασίας φύλλου'); if (pw == null) return; const ok = await busy(() => checkPassword(pw, p.pw)); if (!ok) { await dialog({ title: 'Κατάργηση προστασίας φύλλου', body: '<p>Ο κωδικός πρόσβασης που δώσατε δεν είναι σωστός. Βεβαιωθείτε ότι το CAPS LOCK είναι απενεργοποιημένο και ότι χρησιμοποιείτε τα σωστά κεφαλαία.</p>', cancel: null }); return; } }
  S.doc.part('Κατάργηση προστασίας φύλλου', S.si, 'props', () => { sh.props.protection = { ...p, on: false, pw: null }; }, snapSel());
  refresh(); toast('Η προστασία του φύλλου καταργήθηκε.');
}
/* ---------- προστασία δομής βιβλίου ---------- */
export async function protectWorkbook() {
  const p = S.wb.props.protection;
  if (p?.structure) {
    if (p.pw) { const pw = await askPassword('Κατάργηση προστασίας βιβλίου εργασίας'); if (pw == null) return; if (!(await busy(() => checkPassword(pw, p.pw)))) { toast('Ο κωδικός πρόσβασης δεν είναι σωστός.'); return; } }
    S.doc.part('Κατάργηση προστασίας βιβλίου', S.si, 'wbprops', () => { delete S.wb.props.protection; }, snapSel()); refresh(); toast('Η προστασία της δομής του βιβλίου καταργήθηκε.'); return;
  }
  const r = await dialog({ title: 'Προστασία δομής και παραθύρων', body: `<label class="rad"><input type="checkbox" name="st" checked> Δομή (φύλλα: προσθήκη, διαγραφή, μετονομασία, μετακίνηση, απόκρυψη)</label><label>Κωδικός πρόσβασης (προαιρετικός):<input type="password" name="pw" autocomplete="off"></label>` });
  if (!r || !r.st) return; if (!(await confirmPassword(r.pw))) return;
  const pw = r.pw ? await busy(() => hashPassword(r.pw)) : null;
  S.doc.part('Προστασία βιβλίου', S.si, 'wbprops', () => { S.wb.props.protection = { structure: true, pw }; }, snapSel()); refresh(); toast('Η δομή του βιβλίου εργασίας προστατεύεται.');
}
/* ---------- κρυπτογράφηση αρχείου ---------- */
export async function encryptDialog() {
  const F = await import('./files.js'); const cur = F.filePassword();
  const r = await dialog({ title: 'Κρυπτογράφηση εγγράφου', body: `<p style="max-width:380px">Κρυπτογράφηση των περιεχομένων αυτού του αρχείου (AES-256, όπως στο Excel). Αφήστε το πεδίο κενό για κατάργηση του κωδικού.</p><label>Κωδικός πρόσβασης:<input type="password" name="pw" autocomplete="off" value="${cur ? esc(cur) : ''}"></label><div class="fc-note">Προσοχή: αν χάσετε ή ξεχάσετε τον κωδικό, το αρχείο δεν ανακτάται.</div>` });
  if (!r) return; if (r.pw && r.pw !== cur && !(await confirmPassword(r.pw))) return;
  F.setFilePassword(r.pw || null); F.markDirty?.();
  toast(r.pw ? 'Ο κωδικός θα εφαρμοστεί την επόμενη φορά που θα αποθηκευτεί το αρχείο (.xlsx).' : 'Ο κωδικός πρόσβασης καταργήθηκε· αποθηκεύστε το αρχείο.', 3500); emit('fileProtection');
}
/* ---------- κλείδωμα κελιών (Μορφή → Κλείδωμα κελιού) ---------- */
export function toggleLock() { const st = styleAt(S.wb, sheet(), S.sel.r, S.sel.c); const lock = st.locked === false; emit('applyStyle', { patch: { locked: lock ? null : false } }); toast(lock ? 'Τα κελιά κλειδώθηκαν (ισχύει όταν το φύλλο προστατεύεται).' : 'Τα κελιά ξεκλειδώθηκαν.'); }

export function refresh() {
  if (!S.wb) return; const on2 = !!sheet().props.protection?.on; const b = $('#revProtSheet'); if (b) { b.querySelector('span').innerHTML = on2 ? 'Κατάργηση προστασίας<br>φύλλου' : 'Προστασία<br>φύλλου'; b.classList.toggle('on', on2); }
  const w = $('#revProtBook'); if (w) { w.querySelector('span').innerHTML = S.wb.props.protection?.structure ? 'Κατάργηση προστασίας<br>βιβλίου' : 'Προστασία<br>βιβλίου'; w.classList.toggle('on', !!S.wb.props.protection?.structure); }
  $('#revShowAll')?.classList.toggle('on', !!S.showComments);
  const st = $('#stProt'); if (st) st.textContent = on2 ? '🔒 Προστατευμένο φύλλο' : '';
  render();
}
on('sheetChanged', refresh); on('changed', () => setTimeout(refresh)); on('showComments', refresh);
Object.assign(commands, { protectSheet, unprotectSheet, protectWorkbook, encryptFile: encryptDialog, toggleLock });
