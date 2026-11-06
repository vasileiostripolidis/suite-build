// Πρόχειρο Office (έως 24 στοιχεία), Ειδική επικόλληση (Ctrl+Alt+V), επιλογές επικόλλησης και προεπιλογές επικόλλησης.
import { $, ch, commands, escHtml, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, toast, toggleMenu } from '../app/ui.js';

const items = []; // {text, html, img, t}
const MAX = 24;
function push(it) {
  if (!it.text && !it.img) return;
  const i = items.findIndex((x) => x.text === it.text && x.img === it.img); if (i >= 0) items.splice(i, 1);
  items.unshift({ ...it, t: Date.now() }); if (items.length > MAX) items.length = MAX;
  if (!$('#clipPane').hidden) render();
}
function render() {
  const list = $('#clipList');
  list.innerHTML = items.length ? items.map((it, i) => `<div class="clip-item" data-ci="${i}" title="Κλικ για επικόλληση">${it.img ? `<img src="${it.img}" alt="">` : escHtml(it.text.slice(0, 160))}<button class="clip-x" data-cdel="${i}" title="Διαγραφή">×</button></div>`).join('') : '<p class="muted small" style="padding:10px">Το Πρόχειρο είναι κενό. Αντίγραψε ή αποκόψε κάτι για να το συλλέξεις εδώ.</p>';
  $('#clipCount').textContent = `${items.length} από ${MAX}`;
}
function pasteItem(it, mode = 'keep') {
  if (it.img) return ch().setImage({ src: it.img }).run();
  if (mode === 'text' || !it.html) return insertPlain(it.text);
  ch().insertContent(mode === 'merge' ? mergeHtml(it.html) : it.html).run();
}
export function insertPlain(t) { ch().insertContent(t.split(/\r?\n/).map((l) => ({ type: 'paragraph', content: l ? [{ type: 'text', text: l }] : [] }))).run(); }
/** «Συγχώνευση μορφοποίησης»: κρατά δομή και έντονα/πλάγια, πετά γραμματοσειρές, χρώματα, μεγέθη. */
export function mergeHtml(html) {
  const d = document.createElement('div'); d.innerHTML = html;
  d.querySelectorAll('[style]').forEach((e) => e.removeAttribute('style'));
  d.querySelectorAll('font,span').forEach((e) => e.replaceWith(...e.childNodes));
  d.querySelectorAll('[class]').forEach((e) => e.removeAttribute('class'));
  return d.innerHTML;
}
async function readClip() {
  const out = { text: '', html: '', img: null };
  try {
    if (navigator.clipboard.read) {
      for (const it of await navigator.clipboard.read()) {
        if (it.types.includes('text/html')) out.html = await (await it.getType('text/html')).text();
        if (it.types.includes('text/plain')) out.text = await (await it.getType('text/plain')).text();
        const im = it.types.find((t) => t.startsWith('image/'));
        if (im) { const blob = await it.getType(im); out.img = await new Promise((r) => { const fr = new FileReader(); fr.onload = () => r(fr.result); fr.readAsDataURL(blob); }); }
      }
    } else out.text = await navigator.clipboard.readText();
  } catch { return null; }
  return out;
}
async function pasteSpecial() {
  closeMenus();
  const c = await readClip(); if (!c) return toast('Δεν επιτράπηκε η ανάγνωση του Προχείρου. Χρησιμοποίησε Ctrl+V.');
  const opts = [c.html && ['html', 'Μορφή HTML'], c.html && ['merge', 'Κείμενο με απλή μορφοποίηση (RTF)'], c.text && ['text', 'Κείμενο χωρίς μορφοποίηση'], c.text && ['unicode', 'Κείμενο Unicode χωρίς μορφοποίηση'], c.img && ['img', 'Εικόνα (PNG)'], (c.html || c.text) && ['pic', 'Εικόνα (απόδοση του κειμένου)'], c.text && /^https?:\/\//.test(c.text.trim()) && ['link', 'Επικόλληση ως υπερ-σύνδεση']].filter(Boolean);
  if (!opts.length) return toast('Το Πρόχειρο είναι κενό.');
  const r = await dialog('Ειδική επικόλληση', `<p class="muted small">Προέλευση: ${c.img ? 'Εικόνα' : c.html ? 'Μορφοποιημένο κείμενο' : 'Απλό κείμενο'}</p><label class="tg"><input type="radio" name="psMode" value="paste" checked> Επικόλληση</label> <label class="tg"><input type="radio" name="psMode" value="link" ${c.text && /^https?:\/\//.test(c.text.trim()) ? '' : 'disabled'}> Επικόλληση σύνδεσης</label>
    <label>Ως:</label><select id="psAs" size="${Math.min(7, opts.length)}" style="width:100%">${opts.map(([v, l], i) => `<option value="${v}" ${i === 0 ? 'selected' : ''}>${l}</option>`).join('')}</select>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r !== 'ok') return;
  const as = document.querySelector('input[name="psMode"]:checked')?.value === 'link' ? 'link' : $('#psAs').value;
  if (as === 'html') ch().insertContent(c.html).run();
  else if (as === 'merge') ch().insertContent(mergeHtml(c.html)).run();
  else if (as === 'text' || as === 'unicode') insertPlain(c.text);
  else if (as === 'img') ch().setImage({ src: c.img }).run();
  else if (as === 'link') { const u = c.text.trim(); ch().insertContent({ type: 'text', text: u, marks: [{ type: 'link', attrs: { href: u } }] }).run(); }
  else if (as === 'pic') ch().setImage({ src: textToImage(c.text) }).run();
}
export function textToImage(text) {
  const lines = text.split(/\r?\n/).slice(0, 60); const cv = document.createElement('canvas'); const x = cv.getContext('2d');
  x.font = '15px Calibri, Arial, sans-serif'; const w = Math.min(1400, Math.max(40, ...lines.map((l) => x.measureText(l).width)) + 16);
  cv.width = w; cv.height = lines.length * 20 + 12; x.fillStyle = '#fff'; x.fillRect(0, 0, cv.width, cv.height); x.fillStyle = '#000'; x.font = '15px Calibri, Arial, sans-serif';
  lines.forEach((l, i) => x.fillText(l, 8, 20 + i * 20)); return cv.toDataURL('image/png');
}
async function pasteAs(mode) {
  closeMenus();
  const c = await readClip(); if (!c) return toast('Χρησιμοποίησε Ctrl+V (ή Ctrl+Shift+V για μόνο κείμενο).');
  if (c.img && !c.html) return ch().setImage({ src: c.img }).run();
  if (mode === 'pic') return ch().setImage({ src: c.img || textToImage(c.text) }).run();
  pasteItem({ text: c.text, html: c.html }, mode);
}

export function init() {
  $('.workspace').insertAdjacentHTML('afterbegin', `<aside class="side clip-pane" id="clipPane" hidden><div class="side-h">Πρόχειρο <span class="muted small" id="clipCount"></span><button class="btn sm" id="clipClose" title="Κλείσιμο"><i data-lucide="x"></i></button></div>
    <div class="ms-row" style="padding:0 12px 8px"><button class="pill sm" id="clipAll">Επικόλληση όλων</button><button class="pill sm" id="clipClear">Απαλοιφή όλων</button></div>
    <div class="muted small" style="padding:0 12px 6px">Κάνε κλικ σε ένα στοιχείο για επικόλληση:</div>
    <div class="clip-list" id="clipList"></div>
    <div class="clip-foot"><label class="tg small"><input type="checkbox" id="clipAuto"> Αυτόματη εμφάνιση όταν αντιγράφεις δύο φορές</label></div></aside>`);
  $('#clipClose').addEventListener('click', () => { $('#clipPane').hidden = true; });
  $('#clipAll').addEventListener('click', () => [...items].reverse().forEach((it) => pasteItem(it)));
  $('#clipClear').addEventListener('click', () => { items.length = 0; render(); });
  $('#clipAuto').checked = !!store.get('clipAuto', false); $('#clipAuto').addEventListener('change', (e) => store.set('clipAuto', e.target.checked));
  $('#clipList').addEventListener('click', (e) => {
    const del = e.target.closest('[data-cdel]'); if (del) { items.splice(+del.dataset.cdel, 1); render(); return; }
    const it = e.target.closest('[data-ci]'); if (it) pasteItem(items[+it.dataset.ci]);
  });
  let lastCopy = 0;
  const onCopy = (e) => {
    const sel = e.clipboardData; setTimeout(() => {
      const text = sel?.getData('text/plain') || window.getSelection()?.toString() || ''; const html = sel?.getData('text/html') || '';
      if (text) push({ text, html });
      if (store.get('clipAuto', false) && Date.now() - lastCopy < 1500) { $('#clipPane').hidden = false; render(); }
      lastCopy = Date.now();
    }, 0);
  };
  document.addEventListener('copy', onCopy); document.addEventListener('cut', onCopy);
  // Προεπιλογές επικόλλησης (Επιλογές → Για προχωρημένους): μέσα στο ίδιο έγγραφο / από άλλα έγγραφα / από άλλες εφαρμογές
  editor.view.dom.addEventListener('paste', (e) => {
    const html = e.clipboardData?.getData('text/html') || ''; const text = e.clipboardData?.getData('text/plain') || '';
    if (!html) return;
    const internal = html.includes('data-pm-slice');
    const mode = store.get(internal ? 'pasteWithin' : /urn:schemas-microsoft-com|mso-/i.test(html) ? 'pasteOtherDocs' : 'pasteOtherApps', 'keep');
    if (mode === 'keep') return;
    e.preventDefault(); e.stopPropagation();
    if (mode === 'text') insertPlain(text); else ch().insertContent(mergeHtml(html)).run();
  }, true);
  Object.assign(commands, {
    officeClipboard: () => { const p = $('#clipPane'); p.hidden = !p.hidden; if (!p.hidden) render(); },
    pasteSpecial, pasteKeep: () => pasteAs('keep'), pasteMerge: () => pasteAs('merge'), pasteText: () => pasteAs('text'), pastePicture: () => pasteAs('pic'),
    pasteMenu: () => toggleMenu('#pasteMenu'),
    setDefaultPaste: async () => {
      closeMenus();
      const sel = (id, v) => `<select id="${id}">${[['keep', 'Διατήρηση μορφοποίησης προέλευσης'], ['merge', 'Συγχώνευση μορφοποίησης'], ['text', 'Διατήρηση μόνο του κειμένου']].map(([k, l]) => `<option value="${k}" ${k === v ? 'selected' : ''}>${l}</option>`).join('')}</select>`;
      const r = await dialog('Ορισμός προεπιλεγμένης επικόλλησης', `<label>Επικόλληση μέσα στο ίδιο έγγραφο</label>${sel('pdW', store.get('pasteWithin', 'keep'))}<label>Επικόλληση μεταξύ εγγράφων (Word κ.λπ.)</label>${sel('pdD', store.get('pasteOtherDocs', 'keep'))}<label>Επικόλληση από άλλα προγράμματα (web κ.λπ.)</label>${sel('pdA', store.get('pasteOtherApps', 'keep'))}`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
      if (r === 'ok') { store.set('pasteWithin', $('#pdW').value); store.set('pasteOtherDocs', $('#pdD').value); store.set('pasteOtherApps', $('#pdA').value); }
    },
  });
}
