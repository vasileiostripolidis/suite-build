// Σύνδεση με Outlook και Teams (πέρα από το «Αποστολή» του Word):
// • Αποστολή του εγγράφου ως σώμα μηνύματος στο Outlook (με τις εικόνες), ή ως συνημμένο Word/PDF.
// • Επαφές του Outlook ως λίστα παραληπτών στη συγχώνευση αλληλογραφίας.
// • Κοινή χρήση στο Teams: ανοίγει συνομιλία με τους παραλήπτες και το αρχείο είναι έτοιμο στο πρόχειρο (Ctrl+V).
// • Συνάντηση Teams ή πρόσκληση Outlook (.ics) για αναθεώρηση του εγγράφου, με το έγγραφο συνημμένο.
import { $, commands, escHtml, state } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, toast } from '../app/ui.js';
import * as P from '../core/platform.js';
import { icons } from '../core/icons.js';

const base = () => (state.name || 'Έγγραφο').replace(/\.[^.]+$/, '') || 'Έγγραφο';
const invoke = async (cmd, args) => (await import('@tauri-apps/api/core')).invoke(cmd, args);
async function tempPath(name) { const dir = await invoke('temp_dir'); const sep = dir.includes('\\') ? '\\' : '/'; return `${dir}${sep}${name.replace(/[\\/:*?"<>|]/g, '_')}`; }
const writeBytes = async (path, bytes) => (await import('@tauri-apps/api/core')).invoke('write_file', bytes, { headers: { 'x-path': encodeURIComponent(path) } });
const b64 = (bytes) => { let s = ''; for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000)); return btoa(s); };
const wrap76 = (s) => s.replace(/.{1,76}/g, '$&\r\n');
const encHeader = (t) => (/^[\x20-\x7e]*$/.test(t) ? t : `=?UTF-8?B?${b64(new TextEncoder().encode(t))}?=`);
async function docBytes(kind) {
  const { serialize } = await import('./file.js');
  if (kind === 'pdf') { const path = await tempPath(base() + '.pdf'); await invoke('print_to_pdf', { path }); return { path }; }
  const bytes = await serialize(base() + '.docx', 'docx'); return { bytes };
}

/** HTML του εγγράφου κατάλληλο για email (στυλ ενσωματωμένα, εικόνες χωριστά). */
function mailHtml() {
  const root = editor.view.dom.cloneNode(true);
  root.querySelectorAll('.ProseMirror-widget, [data-rm-pagination], .pl-widow, .gram-err-widget, .hd-tri').forEach((n) => n.remove());
  root.querySelectorAll('.gram-err, .proof-dup, .proof-excl').forEach((n) => n.replaceWith(...n.childNodes));
  root.querySelectorAll('[contenteditable]').forEach((n) => n.removeAttribute('contenteditable'));
  const imgs = [];
  root.querySelectorAll('img').forEach((im, i) => { const src = im.getAttribute('src') || ''; const m = src.match(/^data:(image\/[\w+.-]+);base64,(.*)$/); if (m) { imgs.push({ cid: `img${i}@doc`, type: m[1], data: m[2], ext: m[1].split('/')[1].replace('jpeg', 'jpg').replace('svg+xml', 'svg') }); im.setAttribute('src', 'cid:' + imgs[imgs.length - 1].cid); } im.style.maxWidth = '100%'; });
  root.querySelectorAll('table').forEach((t) => { t.setAttribute('cellspacing', '0'); t.style.borderCollapse = 'collapse'; t.querySelectorAll('td,th').forEach((c) => { if (!c.style.border) c.style.border = '1px solid #bfbfbf'; c.style.padding = '4px 7px'; c.style.verticalAlign = 'top'; }); });
  const font = state.page.design?.bodyFont || 'Calibri'; const size = state.page.design?.bodySize || 11;
  const html = `<!DOCTYPE html><html><head><meta charset="utf-8"><style>body{font-family:'${font}',Calibri,Arial,sans-serif;font-size:${size}pt;color:#222}p{margin:0 0 8pt}h1{font-size:16pt;color:#1f3864}h2{font-size:13pt;color:#2f5496}h3{font-size:12pt;color:#1f3763}</style></head><body>${root.innerHTML}</body></html>`;
  return { html, imgs };
}
function emlFile(to, subject, html, imgs, attach) {
  const B1 = 'doc_mixed_' + Date.now(); const B2 = 'doc_rel_' + Date.now();
  let m = `To: ${to}\r\nSubject: ${encHeader(subject)}\r\nX-Unsent: 1\r\nMIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary="${B1}"\r\n\r\n--${B1}\r\nContent-Type: multipart/related; boundary="${B2}"\r\n\r\n--${B2}\r\nContent-Type: text/html; charset=utf-8\r\nContent-Transfer-Encoding: base64\r\n\r\n${wrap76(b64(new TextEncoder().encode(html)))}`;
  for (const im of imgs) m += `--${B2}\r\nContent-Type: ${im.type}\r\nContent-Transfer-Encoding: base64\r\nContent-ID: <${im.cid}>\r\nContent-Disposition: inline; filename="${im.cid}.${im.ext}"\r\n\r\n${wrap76(im.data)}`;
  m += `--${B2}--\r\n`;
  if (attach) m += `--${B1}\r\nContent-Type: application/octet-stream; name="${encHeader(attach.name)}"\r\nContent-Transfer-Encoding: base64\r\nContent-Disposition: attachment; filename="${encHeader(attach.name)}"\r\n\r\n${wrap76(b64(attach.bytes))}`;
  return m + `--${B1}--\r\n`;
}

/** Αποστολή ως σώμα μηνύματος (Outlook). */
async function mailAsBody() {
  closeMenus();
  const r = await dialog('Αποστολή ως σώμα μηνύματος', `<label>Προς</label><input id="obTo" placeholder="διεύθυνση@παράδειγμα.gr; …"><label>Θέμα</label><input id="obSubj" value="${escHtml(base())}">
    <label class="tg"><input type="checkbox" id="obAtt"> Επισύναψη και του εγγράφου (.docx)</label><p class="muted small">Το περιεχόμενο του εγγράφου, με τη μορφοποίηση, τους πίνακες και τις εικόνες, μπαίνει μέσα στο μήνυμα. Το μήνυμα ανοίγει στο Outlook για έλεγχο πριν από την αποστολή.</p>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Δημιουργία μηνύματος', value: 'ok', primary: true }]);
  if (r !== 'ok') return;
  const to = $('#obTo').value.trim(); const subject = $('#obSubj').value.trim() || base(); const withAtt = $('#obAtt').checked;
  const { html, imgs } = mailHtml(); const att = withAtt ? { name: base() + '.docx', bytes: (await docBytes('docx')).bytes } : null;
  if (!P.isDesktop) { const blob = new Blob([emlFile(to, subject, html, imgs, att)], { type: 'message/rfc822' }); const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = base() + '.eml'; a.click(); return toast('Δημιουργήθηκε μήνυμα .eml· άνοιξέ το για αποστολή.'); }
  try {
    // κλασικό Outlook (COM): εικόνες ως αρχεία δίπλα στο HTML (το Outlook τις ενσωματώνει)
    let h = html; const files = [];
    for (const im of imgs) { const p = await tempPath(`doc_${Date.now()}_${im.cid.split('@')[0]}.${im.ext}`); await writeBytes(p, Uint8Array.from(atob(im.data), (c) => c.charCodeAt(0))); files.push(p); h = h.replace(`cid:${im.cid}`, 'file:///' + p.replace(/\\/g, '/')); }
    const hp = await tempPath(`doc_${Date.now()}.html`); await writeBytes(hp, new TextEncoder().encode(h));
    const atts = []; if (att) { const ap = await tempPath(att.name); await writeBytes(ap, att.bytes); atts.push(ap); }
    await invoke('outlook_draft', { to, subject, htmlPath: hp, attachments: atts });
    toast('Το μήνυμα άνοιξε στο Outlook.');
  } catch {
    // νέο Outlook ή άλλο πρόγραμμα email: μήνυμα .eml σε κατάσταση πρόχειρου
    const p = await tempPath(base() + '.eml'); await writeBytes(p, new TextEncoder().encode(emlFile(to, subject, html, imgs, att)));
    const { openPath } = await import('@tauri-apps/plugin-opener'); await openPath(p).catch(() => {});
    toast('Το μήνυμα άνοιξε στο πρόγραμμα email σου.');
  }
}

/** Επαφές Outlook → παραλήπτες συγχώνευσης. */
async function outlookContacts() {
  closeMenus();
  if (!P.isDesktop) return toast('Οι επαφές του Outlook είναι διαθέσιμες στην εφαρμογή Windows.');
  toast('Ανάγνωση επαφών του Outlook…');
  let list;
  try { list = JSON.parse((await invoke('outlook_contacts')) || '[]'); if (!Array.isArray(list)) list = [list]; }
  catch (e) { return toast('Δεν ήταν δυνατή η ανάγνωση των επαφών. Χρειάζεται το κλασικό Outlook για Windows. ' + escHtml(String(e).slice(0, 160)), null, true); }
  if (!list.length) return toast('Δεν βρέθηκαν επαφές στο Outlook.');
  const F = [['Τίτλος', 'title'], ['Όνομα', 'first'], ['Επώνυμο', 'last'], ['Εταιρεία', 'company'], ['Διεύθυνση', 'address'], ['Πόλη', 'city'], ['ΤΚ', 'zip'], ['Χώρα', 'country'], ['Email', 'email'], ['Τηλέφωνο', 'phone'], ['Κινητό', 'mobile']];
  const rows = [F.map((f) => f[0]), ...list.map((c) => F.map(([, k]) => String(c[k] ?? '')))];
  const { setRecipients, merge } = await import('./mailings.js'); setRecipients(rows); merge.source = 'Επαφές Outlook';
}

/** Κοινή χρήση στο Teams. */
async function teamsShare() {
  closeMenus();
  const r = await dialog('Κοινή χρήση στο Microsoft Teams', `<label>Σε (email, χωρισμένα με κόμμα· κενό για επιλογή στο Teams)</label><input id="tmTo" placeholder="maria@εταιρεία.gr, nikos@εταιρεία.gr">
    <label>Μήνυμα</label><textarea id="tmMsg" rows="3" style="width:100%">Σας στέλνω το έγγραφο «${escHtml(base())}».</textarea>
    <label>Μορφή αρχείου</label><select id="tmKind"><option value="docx">Έγγραφο Word (.docx)</option><option value="pdf">PDF</option></select>
    <p class="muted small">Ανοίγει η συνομιλία στο Teams με το μήνυμα και το αρχείο είναι ήδη στο πρόχειρο: πάτησε <b>Ctrl+V</b> στη συνομιλία για να το επισυνάψεις.</p>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Άνοιγμα στο Teams', value: 'ok', primary: true }]);
  if (r !== 'ok') return;
  const users = $('#tmTo').value.split(/[,;\s]+/).filter((x) => /@/.test(x)).join(','); const msg = $('#tmMsg').value; const kind = $('#tmKind').value;
  if (P.isDesktop) {
    try {
      const d = await docBytes(kind); let path = d.path; if (!path) { path = await tempPath(base() + '.' + kind); await writeBytes(path, d.bytes); }
      await invoke('clipboard_file', { path });
    } catch (e) { toast('Δεν ήταν δυνατή η αντιγραφή του αρχείου: ' + escHtml(String(e).slice(0, 120)), null, true); }
  }
  await P.openUrl(`https://teams.microsoft.com/l/chat/0/0?${users ? 'users=' + encodeURIComponent(users) + '&' : ''}message=${encodeURIComponent(msg)}`);
  toast('Στο Teams πάτησε Ctrl+V για να επισυνάψεις το αρχείο.');
}

/** Συνάντηση (Teams ή Outlook) για αναθεώρηση του εγγράφου. */
async function meeting() {
  closeMenus();
  const now = new Date(Date.now() + 86400000); now.setHours(10, 0, 0, 0);
  const local = (d) => new Date(d.getTime() - d.getTimezoneOffset() * 60000).toISOString().slice(0, 16);
  const r = await dialog('Συνάντηση για το έγγραφο', `<label>Θέμα</label><input id="mtSubj" value="Αναθεώρηση: ${escHtml(base())}"><label>Συμμετέχοντες (email)</label><input id="mtTo" placeholder="maria@εταιρεία.gr, nikos@εταιρεία.gr">
    <div class="grid2"><div><label>Έναρξη</label><input type="datetime-local" id="mtStart" value="${local(now)}"></div><div><label>Διάρκεια (λεπτά)</label><input type="number" id="mtDur" value="30" min="5" step="5"></div></div>
    <label>Πού</label><select id="mtWhere"><option value="teams">Συνάντηση Microsoft Teams</option><option value="outlook">Πρόσκληση Outlook (με το έγγραφο συνημμένο)</option></select>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Δημιουργία', value: 'ok', primary: true }]);
  if (r !== 'ok') return;
  const subj = $('#mtSubj').value; const att = $('#mtTo').value.split(/[,;\s]+/).filter((x) => /@/.test(x)); const start = new Date($('#mtStart').value); const end = new Date(start.getTime() + (+$('#mtDur').value || 30) * 60000);
  if ($('#mtWhere').value === 'teams') { await P.openUrl(`https://teams.microsoft.com/l/meeting/new?subject=${encodeURIComponent(subj)}&attendees=${encodeURIComponent(att.join(','))}&startTime=${encodeURIComponent(start.toISOString())}&endTime=${encodeURIComponent(end.toISOString())}&content=${encodeURIComponent('Έγγραφο: ' + base())}`); return toast('Άνοιξε το Teams για τη δημιουργία της συνάντησης.'); }
  const z = (d) => d.toISOString().replace(/[-:]/g, '').replace(/\.\d+/, '');
  const bytes = (await docBytes('docx')).bytes;
  const fold = (l) => l.replace(/(.{74})/g, '$1\r\n ');
  const ics = ['BEGIN:VCALENDAR', 'PRODID:-//DOC//EL', 'VERSION:2.0', 'METHOD:REQUEST', 'BEGIN:VEVENT', `UID:${Date.now()}@doc`, `DTSTAMP:${z(new Date())}`, `DTSTART:${z(start)}`, `DTEND:${z(end)}`, `SUMMARY:${subj.replace(/[,;]/g, '\\$&')}`, `DESCRIPTION:Αναθεώρηση του εγγράφου «${base()}».`, ...att.map((a) => `ATTENDEE;ROLE=REQ-PARTICIPANT;RSVP=TRUE:mailto:${a}`), fold(`ATTACH;FMTTYPE=application/vnd.openxmlformats-officedocument.wordprocessingml.document;ENCODING=BASE64;VALUE=BINARY;X-FILENAME=${base()}.docx:${b64(bytes)}`), 'END:VEVENT', 'END:VCALENDAR'].join('\r\n');
  const data = new TextEncoder().encode(ics);
  if (P.isDesktop) { const p = await tempPath(base() + '.ics'); await writeBytes(p, data); const { openPath } = await import('@tauri-apps/plugin-opener'); await openPath(p).catch(() => {}); toast('Η πρόσκληση άνοιξε στο Outlook.'); }
  else { const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([data], { type: 'text/calendar' })); a.download = base() + '.ics'; a.click(); }
}

export function init() {
  Object.assign(commands, { mailAsBody, outlookContacts, teamsShare, docMeeting: meeting });
  $('[data-cmd="mailPdf"]')?.insertAdjacentHTML('afterend', `
    <button class="setting exp" data-cmd="mailAsBody"><i data-lucide="mail-open"></i><div><b>Αποστολή ως σώμα μηνύματος (Outlook)</b><small>Το έγγραφο, με μορφοποίηση και εικόνες, μέσα στο μήνυμα.</small></div></button>
    <button class="setting exp" data-cmd="teamsShare"><i data-lucide="users"></i><div><b>Κοινή χρήση στο Microsoft Teams</b><small>Συνομιλία με τους παραλήπτες· το αρχείο επικολλάται με Ctrl+V.</small></div></button>
    <button class="setting exp" data-cmd="docMeeting"><i data-lucide="calendar-plus"></i><div><b>Συνάντηση για το έγγραφο</b><small>Συνάντηση Teams ή πρόσκληση Outlook με το έγγραφο συνημμένο.</small></div></button>`);
  $('#recipientsMenu')?.insertAdjacentHTML('beforeend', '<button data-cmd="outlookContacts"><b>Επιλογή από τις Επαφές του Outlook…</b><small>Οι επαφές του κλασικού Outlook για Windows</small></button>');
  icons();
}
