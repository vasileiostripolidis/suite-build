// Επιπλέον λειτουργίες του OneNote: ενότητες με κωδικό (κρυπτογράφηση), συνημμένα αρχεία, ηχογράφηση,
// εκδόσεις σελίδας, καταμέτρηση λέξεων.
import { S, $, on, emit, commands, toast, esc } from './state.js';
import { uid, pageTitle, pageText } from '../core/model.js';
import { isProtected, isLocked, setPassword, unlock, lock, removePassword } from '../core/protect.js';
import { dialog, confirmBox } from './dialogs.js';
import { activeBody, addBlock, freeSpot, touch, renderPage, pushUndo } from './page.js';
import { renderNav, openSection, openPage } from './nav.js';
import * as store from '../core/store.js';
import { icons } from './icons.js';

let touchBook = () => {};
export function initExtras({ onBookChange }) { touchBook = onBookChange; wire(); }

/* ---------- προστασία ενότητας ---------- */
const pwField = (n, label) => `<label class="fld">${label}<input name="${n}" type="password" class="sel" style="width:300px;height:30px" autocomplete="new-password"></label>`;
export async function protectSection(sec = S.sec) {
  if (!sec) return;
  if (isLocked(sec)) { toast('Ξεκλειδώστε πρώτα την ενότητα.'); return; }
  const had = isProtected(sec);
  const r = await dialog({ title: had ? 'Αλλαγή κωδικού πρόσβασης' : 'Προστασία ενότητας με κωδικό', width: '440px',
    body: `${had ? '' : '<p>Οι σελίδες της ενότητας θα αποθηκεύονται κρυπτογραφημένες. <b>Αν ξεχάσετε τον κωδικό, δεν υπάρχει τρόπος να ανακτηθούν.</b></p>'}${pwField('p1', 'Νέος κωδικός')}${pwField('p2', 'Επιβεβαίωση κωδικού')}` });
  if (!r) return;
  if (!r.p1 || r.p1.length < 4) { toast('Ο κωδικός πρέπει να έχει τουλάχιστον 4 χαρακτήρες.'); return; }
  if (r.p1 !== r.p2) { toast('Οι κωδικοί δεν ταιριάζουν.'); return; }
  // οι σελίδες της ενότητας που είναι στον κάδο φεύγουν οριστικά (δεν πρέπει να μείνουν χωρίς κρυπτογράφηση)
  const nb = S.book.nb; nb.trash = nb.trash.filter((t) => !(t.kind === 'page' && t.sec === sec.id));
  await setPassword(sec, r.p1); touchBook(); renderNav();
  toast(had ? 'Ο κωδικός άλλαξε.' : 'Η ενότητα προστατεύεται πλέον με κωδικό.');
}
async function removeProtection(sec = S.sec) {
  if (!isProtected(sec)) return; if (isLocked(sec)) { toast('Ξεκλειδώστε πρώτα την ενότητα.'); return; }
  if (!(await confirmBox(`Να καταργηθεί ο κωδικός της ενότητας «${esc(sec.name)}»; Οι σελίδες της θα αποθηκεύονται χωρίς κρυπτογράφηση.`, 'Κατάργηση', 'Κατάργηση κωδικού'))) return;
  removePassword(sec); touchBook(); renderNav(); toast('Ο κωδικός καταργήθηκε.');
}
export async function lockAll() {
  let n = 0; for (const e of S.books) for (const s of e.nb.sections) if (isProtected(s) && !isLocked(s)) { await lock(s); n++; touchBook(e); }
  if (S.sec && isLocked(S.sec)) { S.page = null; emit('page'); }
  renderNav(); showLock(); if (n) toast('Οι προστατευμένες ενότητες κλείδωσαν.');
}
/** Πάνελ ξεκλειδώματος στη θέση της σελίδας, όταν η τρέχουσα ενότητα είναι κλειδωμένη. */
export function showLock() {
  const panel = $('#lockPanel'); const locked = isLocked(S.sec); panel.hidden = !locked; $('#pageScroll').hidden = locked;
  if (!locked) return;
  panel.querySelector('.lk-name').textContent = S.sec.name; const i = panel.querySelector('input'); i.value = ''; panel.querySelector('.lk-err').textContent = '';
  setTimeout(() => i.focus(), 0);
}
async function tryUnlock() {
  const panel = $('#lockPanel'); const i = panel.querySelector('input'); const sec = S.sec; if (!sec || !i.value) return;
  panel.querySelector('button').disabled = true;
  const ok = await unlock(sec, i.value); panel.querySelector('button').disabled = false;
  if (!ok) { panel.querySelector('.lk-err').textContent = 'Λάθος κωδικός. Δοκιμάστε ξανά.'; i.select(); return; }
  showLock(); openSection(sec); armAutoLock();
}
// αυτόματο κλείδωμα μετά από 10 λεπτά χωρίς δραστηριότητα (όπως στο OneNote)
let idleT = 0;
function armAutoLock() { clearTimeout(idleT); const any = S.books.some((e) => e.nb.sections.some((s) => isProtected(s) && !isLocked(s))); if (any) idleT = setTimeout(lockAll, 10 * 60 * 1000); }
for (const ev of ['keydown', 'pointerdown']) document.addEventListener(ev, () => { if (idleT) armAutoLock(); }, { passive: true });

/* ---------- συνημμένα αρχεία και ηχογράφηση ---------- */
const MAX = 25 * 1024 * 1024;
const fileB64 = (blob) => new Promise((res) => { const r = new FileReader(); r.onload = () => res(String(r.result).split(',')[1] || ''); r.readAsDataURL(blob); });
const fmtSize = (n) => (n < 1024 ? `${n} B` : n < 1048576 ? `${Math.round(n / 1024)} KB` : `${(n / 1048576).toFixed(1)} MB`);
function chipHtml(id, f) { const audio = f.mime.startsWith('audio/'); return `<span class="att${audio ? ' att-audio' : ''}" data-att="${id}" contenteditable="false">${esc(f.name)}</span>&nbsp;`; }
export async function attach(file) {
  if (!S.page) return;
  if (file.size > MAX) { toast(`Το αρχείο είναι πολύ μεγάλο (${fmtSize(file.size)}). Όριο: 25 MB.`, 5000); return; }
  const id = uid(); const f = { name: file.name || 'αρχείο', mime: file.type || 'application/octet-stream', size: file.size, data: await fileB64(file) };
  (S.page.files ||= {})[id] = f;
  const b = activeBody(); const html = chipHtml(id, f);
  if (b) { document.execCommand('insertHTML', false, html); b.dispatchEvent(new Event('input', { bubbles: true })); }
  else { const p = freeSpot(); addBlock(p.x, p.y, `<p>${html}</p>`, { focus: false, w: 360 }); }
  touch();
}
async function openAttachment(id) {
  const f = S.page?.files?.[id]; if (!f) { toast('Το συνημμένο δεν βρέθηκε.'); return; }
  if (f.mime.startsWith('audio/')) { playAudio(id, f); return; }
  const bytes = Uint8Array.from(atob(f.data), (c) => c.charCodeAt(0));
  const r = await store.saveAs(f.name, bytes, [{ name: 'Αρχείο', extensions: [f.name.split('.').pop() || '*'] }]); if (r) toast('Το αρχείο αποθηκεύτηκε.');
}
let player = null;
function playAudio(id, f) {
  if (player?.id === id) { player.a.pause(); player = null; document.querySelectorAll('.att-audio.playing').forEach((x) => x.classList.remove('playing')); return; }
  player?.a.pause(); const a = new Audio(`data:${f.mime};base64,${f.data}`); player = { id, a };
  const els = document.querySelectorAll(`.att[data-att="${id}"]`); els.forEach((x) => x.classList.add('playing'));
  a.onended = () => { els.forEach((x) => x.classList.remove('playing')); player = null; }; a.play().catch(() => toast('Η αναπαραγωγή δεν ήταν δυνατή.'));
}
let rec = null;
export async function toggleRecording() {
  if (rec) { rec.r.stop(); return; }
  if (!S.page) return;
  let stream; try { stream = await navigator.mediaDevices.getUserMedia({ audio: true }); } catch { toast('Δεν υπάρχει πρόσβαση στο μικρόφωνο.', 5000); return; }
  const chunks = []; const r = new MediaRecorder(stream); const t0 = Date.now(); const bodyAt = activeBody();
  rec = { r, t0 }; document.body.classList.add('recording'); $$rec(true);
  r.ondataavailable = (e) => { if (e.data.size) chunks.push(e.data); };
  r.onstop = async () => {
    stream.getTracks().forEach((t) => t.stop()); document.body.classList.remove('recording'); $$rec(false); rec = null;
    const blob = new Blob(chunks, { type: r.mimeType || 'audio/webm' }); const sec = Math.round((Date.now() - t0) / 1000);
    const d = new Date(); const name = `Ηχογράφηση ${d.toLocaleDateString('el-GR')} ${d.toLocaleTimeString('el-GR', { hour: '2-digit', minute: '2-digit' })} (${Math.floor(sec / 60)}:${String(sec % 60).padStart(2, '0')}).${(r.mimeType || 'audio/webm').includes('ogg') ? 'ogg' : 'webm'}`;
    if (bodyAt?.isConnected) bodyAt.focus();
    await attach(new File([blob], name, { type: blob.type }));
  };
  r.start(1000);
}
function $$rec(on) { document.querySelectorAll('[data-cmd="recordAudio"]').forEach((b) => { b.classList.toggle('on', on); const s = b.querySelector('span'); if (s) s.textContent = on ? 'Διακοπή' : 'Ηχογράφηση'; }); }

/* ---------- εκδόσεις σελίδας ---------- */
const VER_GAP = 5 * 60 * 1000;
let lastPage = null; let lastMod = 0;
on('page', () => {
  const p = lastPage;
  if (p && p.modified > lastMod) { // η σελίδα άλλαξε όσο ήταν ανοιχτή: κρατάμε την κατάσταση που είχε όταν ανοίχτηκε
    const v = p._snap; if (v && (!p.versions?.length || p.modified - (p.versions.at(-1).at || 0) > VER_GAP)) { (p.versions ||= []).push(v); if (p.versions.length > 15) p.versions.shift(); touchBook(); }
  }
  lastPage = S.page; lastMod = S.page?.modified || 0;
  if (S.page) Object.defineProperty(S.page, '_snap', { value: { at: S.page.modified, title: S.page.title, blocks: JSON.parse(JSON.stringify(S.page.blocks)), ink: JSON.parse(JSON.stringify(S.page.ink)) }, configurable: true, writable: true, enumerable: false });
  showLock();
});
export async function pageVersions() {
  const p = S.page; if (!p) return; const list = [...(p.versions || [])].reverse();
  const txt = (v) => pageText({ blocks: v.blocks }).replace(/\s+/g, ' ').slice(0, 90);
  const body = list.length ? `<div class="tg-sum">${list.map((v, i) => `<div class="rc-row ver" data-i="${i}"><span class="sw-l" style="background:var(--accent-3)"></span><b>${new Date(v.at).toLocaleString('el-GR', { dateStyle: 'medium', timeStyle: 'short' })}</b><small>${esc(v.title || pageTitle(p))} · ${esc(txt(v)) || '(κενή)'}</small></div>`).join('')}</div><p class="fc-note">Κάντε κλικ σε μια έκδοση για να την επαναφέρετε. Η τρέχουσα μορφή κρατιέται ως νέα έκδοση.</p>` : '<p>Δεν υπάρχουν ακόμα παλαιότερες εκδόσεις. Δημιουργούνται αυτόματα όταν αλλάζετε τη σελίδα.</p>';
  dialog({ title: `Εκδόσεις σελίδας — ${esc(pageTitle(p))}`, body, ok: null, cancel: 'Κλείσιμο', width: '620px', onOpen: (d, close) => {
    d.querySelectorAll('.ver').forEach((el) => { el.onclick = async () => {
      const v = list[+el.dataset.i]; close(null);
      pushUndo('Επαναφορά έκδοσης'); (p.versions ||= []).push({ at: Date.now(), title: p.title, blocks: p.blocks, ink: p.ink });
      p.title = v.title; p.blocks = JSON.parse(JSON.stringify(v.blocks)); p.ink = JSON.parse(JSON.stringify(v.ink)); renderPage(); touch(); renderNav(); toast('Έγινε επαναφορά της έκδοσης.');
    }; });
  } });
}

/* ---------- καταμέτρηση λέξεων ---------- */
function wordCount() {
  const p = S.page; if (!p) return; const t = `${p.title}\n${pageText(p)}`; const words = (t.match(/[\p{L}\p{N}]+(?:['’-][\p{L}\p{N}]+)*/gu) || []).length;
  const sec = S.sec?.pages.reduce((n, x) => n + ((`${x.title}\n${pageText(x)}`).match(/[\p{L}\p{N}]+(?:['’-][\p{L}\p{N}]+)*/gu) || []).length, 0) || 0;
  dialog({ title: 'Καταμέτρηση λέξεων', body: `<table class="names-tbl"><tr><td>Λέξεις στη σελίδα</td><td><b>${words}</b></td></tr><tr><td>Χαρακτήρες (χωρίς κενά)</td><td><b>${t.replace(/\s/g, '').length}</b></td></tr><tr><td>Χαρακτήρες (με κενά)</td><td><b>${t.trim().length}</b></td></tr><tr><td>Λέξεις σε όλη την ενότητα</td><td><b>${sec}</b></td></tr></table>`, ok: 'OK', cancel: null });
}

function wire() {
  Object.assign(commands, {
    protectSection: (s) => protectSection(s || S.sec), removeProtection: (s) => removeProtection(s || S.sec), lockAll,
    insertFile: () => store.pickFile('*/*', true).then(async (fs) => { for (const f of fs || []) await attach(f); }),
    recordAudio: toggleRecording, pageVersions, wordCount,
    toggleSpell: () => { localStorage.setItem('one.spell', localStorage.getItem('one.spell') === '0' ? '1' : '0'); commands.applySpell(); toast(localStorage.getItem('one.spell') === '0' ? 'Ο ορθογραφικός έλεγχος απενεργοποιήθηκε.' : 'Ο ορθογραφικός έλεγχος ενεργοποιήθηκε.'); },
  });
  const panel = $('#lockPanel'); panel.querySelector('button').onclick = tryUnlock; panel.querySelector('input').addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); tryUnlock(); } });
  $('#canvas').addEventListener('dblclick', (e) => { const a = e.target.closest('.att[data-att]'); if (a) { e.preventDefault(); openAttachment(a.dataset.att); } });
  $('#canvas').addEventListener('click', (e) => { const a = e.target.closest('.att-audio[data-att]'); if (a && e.offsetX < 26) { e.preventDefault(); openAttachment(a.dataset.att); } });
  $('#canvas').addEventListener('drop', async (e) => { const fs = [...(e.dataTransfer?.files || [])].filter((f) => !f.type.startsWith('image/')); if (!fs.length) return; e.preventDefault(); e.stopPropagation(); for (const f of fs) await attach(f); }, true);
  on('sectionChanged', showLock);
  icons(panel);
}
export { openPage, isLocked, isProtected };
