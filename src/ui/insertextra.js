// Εισαγωγή (συμπληρώματα): κατάργηση εξωφύλλου, γρήγοροι πίνακες, κείμενο από αρχείο, online βίντεο, στιγμιότυπο/αποκοπή
// οθόνης, εικόνες αρχείου (εικονίδια/αυτοκόλλητα), online εικόνες (Openverse, Creative Commons), αντικείμενο από αρχείο,
// οργανωτής δομικών στοιχείων και συλλογές, Αυτόματο κείμενο (F3) και αυτόματη συμπλήρωση, σχεδίαση πίνακα και γόμα.
import { $, $$, ch, commands, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, setDirty, toast } from '../app/ui.js';
import { layoutPageBreaks } from '../editor/layout.js';
import { videoEmbedUrl, fileIcon } from '../editor/media.js';
import { svgToDataUrl } from '../graphics/svg.js';
import { pageDims } from './page.js';
import * as P from '../core/platform.js';
import { DOMSerializer } from '@tiptap/pm/model';

const blobToDataUrl = (blob) => new Promise((r) => { const fr = new FileReader(); fr.onload = () => r(fr.result); fr.readAsDataURL(blob); });
const contentW = () => { const d = pageDims(); return d.w - d.ml - d.mr; };

/* ---------- Δομικά στοιχεία (Building Blocks) ---------- */
export const GALLERIES = { quick: 'Γρήγορα τμήματα', autotext: 'Αυτόματο κείμενο', cover: 'Σελίδες εξωφύλλου', textbox: 'Πλαίσια κειμένου', tables: 'Πίνακες', toc: 'Πίνακες περιεχομένων', equations: 'Εξισώσεις', custom1: 'Προσαρμοσμένη 1', custom2: 'Προσαρμοσμένη 2', custom3: 'Προσαρμοσμένη 3', custom4: 'Προσαρμοσμένη 4', custom5: 'Προσαρμοσμένη 5' };
export const blocks = () => store.get('quickParts', []).map((b) => ({ gallery: 'quick', category: 'Γενικά', ...b }));
const saveBlocks = (list) => store.set('quickParts', list);
function selectionHtml() {
  const { from, to, empty } = editor.state.selection; if (empty) return null;
  const div = document.createElement('div'); div.appendChild(DOMSerializer.fromSchema(editor.schema).serializeFragment(editor.state.doc.slice(from, to).content));
  return { html: div.innerHTML, preview: editor.state.doc.textBetween(from, to, ' ').slice(0, 80) };
}
export async function saveToGallery(gallery = 'quick') {
  closeMenus();
  const sel = selectionHtml(); if (!sel) return toast('Επίλεξε πρώτα το περιεχόμενο που θέλεις να αποθηκεύσεις.');
  const cats = [...new Set(blocks().map((b) => b.category))];
  const r = await dialog('Δημιουργία νέου δομικού στοιχείου', `<div class="grid2"><div><label>Όνομα</label><input type="text" id="bbName" value="${escHtml(sel.preview.split(/\s+/).slice(0, 3).join(' '))}"></div>
    <div><label>Συλλογή</label><select id="bbGal">${Object.entries(GALLERIES).map(([k, v]) => `<option value="${k}" ${k === gallery ? 'selected' : ''}>${v}</option>`).join('')}</select></div>
    <div><label>Κατηγορία</label><input type="text" id="bbCat" list="bbCats" value="Γενικά"><datalist id="bbCats">${cats.map((c) => `<option value="${escHtml(c)}">`).join('')}</datalist></div>
    <div><label>Επιλογές</label><select id="bbOpt"><option value="content">Εισαγωγή μόνο περιεχομένου</option><option value="para">Εισαγωγή περιεχομένου στη δική του παράγραφο</option><option value="page">Εισαγωγή περιεχομένου στη δική του σελίδα</option></select></div></div>
    <label>Περιγραφή</label><input type="text" id="bbDesc">`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  const name = $('#bbName')?.value.trim(); if (r !== 'ok' || !name) return;
  saveBlocks([...blocks().filter((b) => !(b.name === name && b.gallery === $('#bbGal').value)), { name, html: sel.html, preview: sel.preview, gallery: $('#bbGal').value, category: $('#bbCat').value.trim() || 'Γενικά', description: $('#bbDesc').value.trim(), option: $('#bbOpt').value }]);
  toast(`Το «${escHtml(name)}» αποθηκεύτηκε στη συλλογή «${GALLERIES[$('#bbGal').value]}».`); renderGalleries();
}
export function insertBlock(b) {
  closeMenus();
  if (b.gallery === 'cover') { editor.chain().focus().insertContentAt(0, b.html + '<div class="page-break"></div>').run(); state.page.design.cover = true; layoutPageBreaks(editor); return; }
  if (b.option === 'page') ch().insertContent([{ type: 'pageBreak' }]).insertContent(b.html).insertContent([{ type: 'pageBreak' }]).run();
  else if (b.option === 'para') ch().splitBlock().insertContent(b.html).run();
  else ch().insertContent(b.html).run();
}
async function organizer() {
  closeMenus();
  let list = blocks(); let sel = 0; let sort = 'name';
  const r = await dialog('Οργανωτής δομικών στοιχείων', `<div class="bbo"><div class="bbo-list"><table class="src"><thead><tr><th data-s="name">Όνομα</th><th data-s="gallery">Συλλογή</th><th data-s="category">Κατηγορία</th></tr></thead><tbody id="bboRows"></tbody></table></div>
    <div class="bbo-prev"><div class="preview" id="bboPrev" style="min-height:160px;display:block;text-align:left;font-size:12px;overflow:auto;max-height:240px"></div><p class="muted small" id="bboDesc"></p></div></div>
    <div class="ms-row"><button type="button" class="pill sm" id="bboEdit">Επεξεργασία ιδιοτήτων…</button><button type="button" class="pill sm" id="bboDel">Διαγραφή</button><button type="button" class="pill sm" id="bboExport">Εξαγωγή…</button><button type="button" class="pill sm" id="bboImport">Εισαγωγή…</button></div>`,
  [{ label: 'Κλείσιμο', value: 'cancel' }, { label: 'Εισαγωγή', value: 'ok', primary: true }], (d) => {
    const draw = () => {
      list.sort((a, b) => String(a[sort]).localeCompare(String(b[sort]), 'el'));
      d.querySelector('#bboRows').innerHTML = list.map((b, i) => `<tr data-i="${i}" class="${i === sel ? 'on' : ''}"><td>${escHtml(b.name)}</td><td>${escHtml(GALLERIES[b.gallery] || b.gallery)}</td><td>${escHtml(b.category)}</td></tr>`).join('') || '<tr><td colspan="3" class="muted">Δεν υπάρχουν δομικά στοιχεία ακόμη. Επίλεξε κείμενο και Εισαγωγή → Γρήγορα τμήματα → Αποθήκευση επιλογής.</td></tr>';
      const b = list[sel]; d.querySelector('#bboPrev').innerHTML = b ? b.html : ''; d.querySelector('#bboDesc').textContent = b?.description || '';
    };
    d.querySelector('#bboRows').addEventListener('click', (e) => { const tr = e.target.closest('[data-i]'); if (tr) { sel = +tr.dataset.i; draw(); } });
    d.querySelector('#bboRows').addEventListener('dblclick', () => d.close('ok'));
    d.querySelectorAll('[data-s]').forEach((th) => th.addEventListener('click', () => { sort = th.dataset.s; draw(); }));
    d.querySelector('#bboDel').addEventListener('click', () => { if (!list[sel]) return; list.splice(sel, 1); saveBlocks(list); sel = 0; draw(); renderGalleries(); });
    d.querySelector('#bboEdit').addEventListener('click', () => {
      const b = list[sel]; if (!b) return;
      const n = prompt('Όνομα', b.name); if (n == null) return; const c = prompt('Κατηγορία', b.category) ?? b.category; const g = prompt('Συλλογή (' + Object.keys(GALLERIES).join(', ') + ')', b.gallery) ?? b.gallery;
      Object.assign(b, { name: n.trim() || b.name, category: c.trim() || b.category, gallery: GALLERIES[g] ? g : b.gallery }); saveBlocks(list); draw(); renderGalleries();
    });
    d.querySelector('#bboExport').addEventListener('click', async () => { await P.saveFile(new TextEncoder().encode(JSON.stringify(list, null, 1)), { suggestedName: 'Δομικά στοιχεία.json' }); });
    d.querySelector('#bboImport').addEventListener('click', async () => { const f = await P.openFile(); if (!f) return; try { const arr = JSON.parse(new TextDecoder().decode(f.data)); if (Array.isArray(arr)) { list = [...list, ...arr.filter((x) => x && x.name && x.html)]; saveBlocks(list); draw(); renderGalleries(); } } catch { toast('Μη έγκυρο αρχείο δομικών στοιχείων.'); } });
    draw();
  });
  if (r === 'ok' && list[sel]) insertBlock(list[sel]);
}
export function renderGalleries() {
  const all = blocks();
  const put = (menuSel, gallery, label) => {
    const m = $(menuSel); if (!m) return; m.querySelectorAll('.bb-custom').forEach((x) => x.remove());
    const items = all.filter((b) => b.gallery === gallery);
    const html = `<div class="bb-custom menu-sep"></div>${items.length ? `<div class="bb-custom menu-h">${label}</div>` + items.map((b) => `<button class="bb-custom" data-bb="${escHtml(gallery)}|${escHtml(b.name)}">${escHtml(b.name)}</button>`).join('') : ''}<button class="bb-custom" data-cmd="saveToGallery_${gallery}">Αποθήκευση επιλογής στη συλλογή ${GALLERIES[gallery].toLowerCase()}…</button>`;
    m.insertAdjacentHTML('beforeend', html);
  };
  put('#coverMenu', 'cover', 'Από τη συλλογή σου');
  put('#textBoxMenu', 'textbox', 'Από τη συλλογή σου');
  put('#tocMenu', 'toc', 'Από τη συλλογή σου');
  $('#coverMenu')?.insertAdjacentHTML('beforeend', '<button class="bb-custom" data-cmd="removeCover">Κατάργηση τρέχουσας σελίδας εξωφύλλου</button>');
}

/* ---------- Σελίδα εξωφύλλου ---------- */
function removeCover() {
  closeMenus();
  const doc = editor.state.doc; let brk = null;
  doc.forEach((n, off) => { if (brk == null && n.type.name === 'pageBreak') brk = off + n.nodeSize; });
  if (!state.page.design?.cover || brk == null) return toast('Δεν βρέθηκε σελίδα εξωφύλλου που να έχει εισαχθεί από το DOC.');
  editor.chain().focus().deleteRange({ from: 0, to: brk }).run(); state.page.design.cover = false; setDirty(true); layoutPageBreaks(editor);
}

/* ---------- Γρήγοροι πίνακες ---------- */
function calendarHtml(date = new Date()) {
  const y = date.getFullYear(); const m = date.getMonth();
  const days = ['Δε', 'Τρ', 'Τε', 'Πε', 'Πα', 'Σα', 'Κυ']; const first = (new Date(y, m, 1).getDay() + 6) % 7; const n = new Date(y, m + 1, 0).getDate();
  const cells = Array(first).fill('').concat(Array.from({ length: n }, (_, i) => i + 1)); while (cells.length % 7) cells.push('');
  const month = date.toLocaleDateString('el-GR', { month: 'long', year: 'numeric' });
  return `<p style="text-align:center"><strong><span style="font-size:20pt">${month.charAt(0).toUpperCase() + month.slice(1)}</span></strong></p><table data-tstyle="header"><tbody><tr>${days.map((d) => `<th><p style="text-align:center">${d}</p></th>`).join('')}</tr>${Array.from({ length: cells.length / 7 }, (_, r) => `<tr>${cells.slice(r * 7, r * 7 + 7).map((c) => `<td><p style="text-align:center">${c}</p></td>`).join('')}</tr>`).join('')}</tbody></table><p></p>`;
}
const QUICK_TABLES = {
  calendar: ['Ημερολόγιο (τρέχων μήνας)', () => calendarHtml()],
  calendarNext: ['Ημερολόγιο (επόμενος μήνας)', () => { const d = new Date(); d.setMonth(d.getMonth() + 1, 1); return calendarHtml(d); }],
  list: ['Λίστα σε μορφή πίνακα', () => '<table data-tstyle="banded"><tbody><tr><th><p>Είδος</p></th><th><p>Απαιτούμενα</p></th></tr><tr><td><p>Βιβλία</p></td><td><p>1</p></td></tr><tr><td><p>Περιοδικά</p></td><td><p>3</p></td></tr><tr><td><p>Σημειωματάρια</p></td><td><p>1</p></td></tr><tr><td><p>Σημειώσεις</p></td><td><p>1</p></td></tr></tbody></table><p></p>'],
  double: ['Διπλός πίνακας', () => '<table data-tstyle="minimal"><tbody><tr><th><p>Πόλη</p></th><th><p>Πληθυσμός</p></th><th><p>Πόλη</p></th><th><p>Πληθυσμός</p></th></tr><tr><td><p>Αθήνα</p></td><td><p>3.150.000</p></td><td><p>Πάτρα</p></td><td><p>215.000</p></td></tr><tr><td><p>Θεσσαλονίκη</p></td><td><p>1.090.000</p></td><td><p>Ηράκλειο</p></td><td><p>212.000</p></td></tr></tbody></table><p></p>'],
  matrix: ['Πίνακας μήτρας', () => '<table data-tstyle="grid"><tbody><tr><th><p>Πόλη ή Κωμόπολη</p></th><th><p>Σημείο Α</p></th><th><p>Σημείο Β</p></th><th><p>Σημείο Γ</p></th></tr>' + ['Σημείο Α', 'Σημείο Β', 'Σημείο Γ'].map((r, i) => `<tr><td><p><strong>${r}</strong></p></td>${[0, 1, 2].map((c) => `<td><p style="text-align:center">${c === i ? '—' : (i + 1) * (c + 2) * 7}</p></td>`).join('')}</tr>`).join('') + '</tbody></table><p></p>'],
  subheads: ['Πίνακας με υποκεφαλίδες', () => '<table data-tstyle="header"><tbody><tr><th><p>Πτυχίο</p></th><th><p>Εγγεγραμμένοι</p></th><th><p>Αποφοίτησαν</p></th></tr><tr><td colspan="3"><p><strong>Προπτυχιακά</strong></p></td></tr><tr><td><p>Μηχανικών</p></td><td><p>210</p></td><td><p>180</p></td></tr><tr><td><p>Οικονομικών</p></td><td><p>340</p></td><td><p>290</p></td></tr><tr><td colspan="3"><p><strong>Μεταπτυχιακά</strong></p></td></tr><tr><td><p>Πληροφορικής</p></td><td><p>45</p></td><td><p>38</p></td></tr></tbody></table><p></p>'],
  invoice: ['Τιμολόγιο (με αυτόματα σύνολα)', () => '<table data-tstyle="banded"><tbody><tr><th><p>Περιγραφή</p></th><th><p>Ποσότητα</p></th><th><p>Τιμή</p></th><th><p>Σύνολο</p></th></tr><tr><td><p>Προϊόν Α</p></td><td><p>2</p></td><td><p>10</p></td><td><p><span data-field="formula" data-code="=B2*C2 \\# &quot;#,##0.00&quot;"></span></p></td></tr><tr><td><p>Προϊόν Β</p></td><td><p>1</p></td><td><p>25</p></td><td><p><span data-field="formula" data-code="=B3*C3 \\# &quot;#,##0.00&quot;"></span></p></td></tr><tr><td><p><strong>Σύνολο</strong></p></td><td><p></p></td><td><p></p></td><td><p><strong><span data-field="formula" data-code="=SUM(ABOVE) \\# &quot;#,##0.00 €&quot;"></span></strong></p></td></tr></tbody></table><p></p>'],
};

/* ---------- Κείμενο από αρχείο ---------- */
async function textFromFile() {
  closeMenus();
  const f = await P.openFile(); if (!f) return;
  const ext = f.name.split('.').pop().toLowerCase();
  try {
    let html;
    if (['docx', 'docm', 'dotx', 'dotm'].includes(ext)) html = (await (await import('../io/docx-import.js')).docxToHtml(f.data)).html;
    else if (ext === 'doc') { const m = await import('../io/doc-import.js'); const r = await (m.docToHtml || m.default)(f.data); html = typeof r === 'string' ? r : r.html; }
    else if (ext === 'odt' || ext === 'rtf') { const m = await import('../io/formats.js'); const fn = ext === 'odt' ? m.odtToHtml : m.rtfToHtml; if (!fn) throw new Error('Δεν υποστηρίζεται'); const r = await fn(f.data); html = typeof r === 'string' ? r : r.html; }
    else {
      const text = new TextDecoder('utf-8').decode(f.data);
      if (ext === 'html' || ext === 'htm') { const d = new DOMParser().parseFromString(text, 'text/html'); d.querySelectorAll('script,style,iframe,object,embed,link,meta').forEach((n) => n.remove()); d.querySelectorAll('*').forEach((n) => [...n.attributes].forEach((a) => { if (/^on/i.test(a.name)) n.removeAttribute(a.name); })); html = d.body.innerHTML; }
      else html = text.split(/\r?\n/).map((l) => `<p>${escHtml(l)}</p>`).join('');
    }
    ch().insertContent(html).run(); toast(`Εισήχθη το κείμενο από «${escHtml(f.name)}».`);
  } catch (e) { toast('Δεν ήταν δυνατή η εισαγωγή: ' + escHtml(e.message || ''), null, true); }
}

/* ---------- Online βίντεο ---------- */
async function onlineVideo() {
  closeMenus();
  const r = await dialog('Εισαγωγή βίντεο', `<label>Επικόλλησε τη διεύθυνση ενός online βίντεο (YouTube, Vimeo, Dailymotion)</label><input type="text" id="ovUrl" placeholder="https://www.youtube.com/watch?v=…"><label>Τίτλος (προαιρετικός)</label><input type="text" id="ovTitle"><p class="muted small" id="ovMsg">Το βίντεο παίζει μέσα στο έγγραφο όταν υπάρχει σύνδεση στο διαδίκτυο. Στην εκτύπωση και στο .docx εμφανίζεται ως σύνδεσμος.</p>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Εισαγωγή', value: 'ok', primary: true }]);
  if (r !== 'ok') return; const url = $('#ovUrl').value.trim();
  if (!videoEmbedUrl(url)) return toast('Δεν αναγνωρίστηκε η διεύθυνση. Υποστηρίζονται YouTube, Vimeo και Dailymotion.', null, true);
  ch().insertContent({ type: 'onlineVideo', attrs: { url, title: $('#ovTitle').value.trim(), width: Math.min(560, contentW()) } }).run();
}

/* ---------- Στιγμιότυπο οθόνης ---------- */
async function grabScreen() {
  if (!navigator.mediaDevices?.getDisplayMedia) throw new Error('Η καταγραφή οθόνης δεν υποστηρίζεται εδώ.');
  const stream = await navigator.mediaDevices.getDisplayMedia({ video: { cursor: 'never' }, audio: false });
  try {
    const v = document.createElement('video'); v.srcObject = stream; v.muted = true; await v.play(); await new Promise((r) => setTimeout(r, 250));
    const c = document.createElement('canvas'); c.width = v.videoWidth; c.height = v.videoHeight; c.getContext('2d').drawImage(v, 0, 0); return c;
  } finally { stream.getTracks().forEach((t) => t.stop()); }
}
async function screenshot(clip) {
  closeMenus();
  let canvas; try { canvas = await grabScreen(); } catch (e) { if (e.name !== 'NotAllowedError') toast(escHtml(e.message || 'Δεν ήταν δυνατή η λήψη.'), null, true); return; }
  const insert = (c) => ch().setImage({ src: c.toDataURL('image/png'), width: Math.min(contentW(), c.width) }).run();
  if (!clip) return insert(canvas);
  // Αποκοπή οθόνης: σύρε για να επιλέξεις περιοχή
  const ov = document.createElement('div'); ov.className = 'clip-overlay'; ov.innerHTML = '<div class="clip-hint">Σύρε για να επιλέξεις περιοχή — Esc για ακύρωση</div><div class="clip-rect" hidden></div>';
  const img = new Image(); img.src = canvas.toDataURL(); ov.prepend(img); document.body.appendChild(ov);
  const rect = ov.querySelector('.clip-rect'); let s = null;
  const done = () => { ov.remove(); document.removeEventListener('keydown', esc, true); };
  const esc = (e) => { if (e.key === 'Escape') { e.preventDefault(); done(); } }; document.addEventListener('keydown', esc, true);
  ov.addEventListener('mousedown', (e) => { s = { x: e.clientX, y: e.clientY }; rect.hidden = false; });
  ov.addEventListener('mousemove', (e) => { if (!s) return; Object.assign(rect.style, { left: Math.min(s.x, e.clientX) + 'px', top: Math.min(s.y, e.clientY) + 'px', width: Math.abs(e.clientX - s.x) + 'px', height: Math.abs(e.clientY - s.y) + 'px' }); });
  ov.addEventListener('mouseup', (e) => {
    if (!s) return; const b = img.getBoundingClientRect(); const k = canvas.width / b.width;
    const x = (Math.min(s.x, e.clientX) - b.left) * k; const y = (Math.min(s.y, e.clientY) - b.top) * k; const w = Math.abs(e.clientX - s.x) * k; const h = Math.abs(e.clientY - s.y) * k;
    done(); if (w < 4 || h < 4) return;
    const c = document.createElement('canvas'); c.width = w; c.height = h; c.getContext('2d').drawImage(canvas, x, y, w, h, 0, 0, w, h); insert(c);
  });
}

/* ---------- Εικόνες αρχείου: εικονίδια (όλο το Lucide) και αυτοκόλλητα ---------- */
const STICKERS = '😀 😂 😍 🥳 😎 🤔 😴 😭 😡 👍 👎 👏 🙌 🙏 💪 ✌️ 👋 ❤️ 💔 ⭐ 🌟 ✨ 🔥 💡 🎉 🎂 🎁 🎈 🏆 🥇 📌 📎 📝 📚 🎓 💼 📅 ⏰ ✅ ❌ ⚠️ ❓ ❗ 💬 📣 🔔 🚀 ✈️ 🚗 🏠 🌍 ☀️ 🌧️ ❄️ 🌈 🌸 🌳 🍀 🍎 ☕ 🍕 🐶 🐱 🦋 ⚽ 🏀 🎵 🎨 📷 💻 📱 🔒 🔑 💰 📈 📉 🧩 🛠️ ⚙️ 🧪 🩺 🇬🇷'.split(' ');
function emojiPng(e, size = 128) { const c = document.createElement('canvas'); c.width = c.height = size; const x = c.getContext('2d'); x.font = `${size * 0.82}px "Segoe UI Emoji","Apple Color Emoji","Noto Color Emoji",sans-serif`; x.textAlign = 'center'; x.textBaseline = 'middle'; x.fillText(e, size / 2, size / 2 + size * 0.05); return c.toDataURL('image/png'); }
async function stockImages(tab = 'icons') {
  closeMenus();
  let lucide = null; let color = store.get('stockColor', '#1b5cb8');
  const r = await dialog('Εικόνες αρχείου', `<div class="tabs-row"><button type="button" data-st="icons" class="${tab === 'icons' ? 'on' : ''}">Εικονίδια</button><button type="button" data-st="stickers" class="${tab === 'stickers' ? 'on' : ''}">Αυτοκόλλητα</button><button type="button" data-st="photos" class="${tab === 'photos' ? 'on' : ''}">Εικόνες (online)</button></div>
    <div class="ms-row"><input type="text" id="stQ" placeholder="Αναζήτηση (στα αγγλικά για εικονίδια, π.χ. heart, car)" style="flex:1"><input type="color" id="stColor" value="${color}" title="Χρώμα εικονιδίων"></div>
    <div class="stock-grid" id="stGrid"></div><p class="muted small" id="stInfo"></p>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Εισαγωγή', value: 'ok', primary: true }], async (d) => {
    const grid = d.querySelector('#stGrid'); const sel = new Set();
    d._sel = sel;
    const draw = async () => {
      const q = d.querySelector('#stQ').value.trim().toLowerCase(); sel.clear();
      if (tab === 'photos') { d.close('photos'); return; }
      if (tab === 'stickers') { grid.innerHTML = STICKERS.map((e) => `<button type="button" data-k="${e}" class="stk">${e}</button>`).join(''); d.querySelector('#stInfo').textContent = 'Τα αυτοκόλλητα εισάγονται ως εικόνες PNG.'; return; }
      if (!lucide) { grid.innerHTML = '<p class="muted">Φόρτωση…</p>'; lucide = (await import('lucide')).icons; }
      const names = Object.keys(lucide).filter((n) => !q || n.toLowerCase().includes(q.replace(/[\s-]/g, ''))).slice(0, 240);
      grid.innerHTML = names.map((n) => `<button type="button" data-k="${n}" title="${n}">${iconSvg(lucide[n], color, 28)}</button>`).join('');
      d.querySelector('#stInfo').textContent = `${Object.keys(lucide).length.toLocaleString('el-GR')} εικονίδια (Lucide, άδεια ISC). Επίλεξε ένα ή περισσότερα.`;
    };
    grid.addEventListener('click', (e) => { const b = e.target.closest('[data-k]'); if (!b) return; if (sel.has(b.dataset.k)) sel.delete(b.dataset.k); else sel.add(b.dataset.k); b.classList.toggle('on'); });
    grid.addEventListener('dblclick', () => d.close('ok'));
    d.querySelectorAll('[data-st]').forEach((b) => b.addEventListener('click', () => { tab = b.dataset.st; d.querySelectorAll('[data-st]').forEach((x) => x.classList.toggle('on', x === b)); draw(); }));
    let t; d.querySelector('#stQ').addEventListener('input', () => { clearTimeout(t); t = setTimeout(draw, 200); });
    d.querySelector('#stColor').addEventListener('input', (e) => { color = e.target.value; store.set('stockColor', color); draw(); });
    draw();
  });
  if (r === 'photos') return onlinePictures();
  if (r !== 'ok') return;
  const sel = [...($('#dlg')._sel || [])];
  for (const k of sel) {
    if (tab === 'stickers') ch().setImage({ src: emojiPng(k), width: 96, alt: k }).run();
    else if (lucide?.[k]) ch().setImage({ src: svgToDataUrl(iconSvg(lucide[k], color, 96)), width: 96, alt: k }).run();
  }
}
function iconSvg(node, color, size) {
  const kids = (node[0] === 'svg' ? node[2] : node).filter(Array.isArray);
  const inner = kids.map(([tag, attrs]) => `<${tag} ${Object.entries(attrs || {}).map(([k, v]) => `${k}="${v}"`).join(' ')}/>`).join('');
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${size}" height="${size}" viewBox="0 0 24 24" fill="none" stroke="${color}" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">${inner}</svg>`;
}

/* ---------- Online εικόνες (Openverse, Creative Commons) ---------- */
async function onlinePictures() {
  closeMenus();
  let results = [];
  const r = await dialog('Online εικόνες', `<div class="ms-row"><input type="text" id="opQ" placeholder="Αναζήτηση εικόνων (π.χ. θάλασσα, office, cat)" style="flex:1"><select id="opLic"><option value="">Όλες οι άδειες Creative Commons</option><option value="commercial">Επιτρέπεται εμπορική χρήση</option><option value="modification">Επιτρέπεται τροποποίηση</option></select><button type="button" class="pill sm primary" id="opGo">Αναζήτηση</button></div>
    <div class="stock-grid photos" id="opGrid"><p class="muted">Οι εικόνες προέρχονται από το Openverse (Creative Commons). Θυμήσου να αναφέρεις τον δημιουργό.</p></div><label class="tg"><input type="checkbox" id="opCredit" checked> Προσθήκη λεζάντας με δημιουργό και άδεια</label>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Εισαγωγή', value: 'ok', primary: true }], (d) => {
    const grid = d.querySelector('#opGrid'); d._sel = new Set();
    const go = async () => {
      const q = d.querySelector('#opQ').value.trim(); if (!q) return; grid.innerHTML = '<p class="muted">Αναζήτηση…</p>'; d._sel.clear();
      try {
        const lic = d.querySelector('#opLic').value;
        const res = await fetch(`https://api.openverse.org/v1/images/?q=${encodeURIComponent(q)}&page_size=30&mature=false${lic ? '&license_type=' + lic : ''}`);
        if (!res.ok) throw new Error('HTTP ' + res.status);
        results = (await res.json()).results || [];
        grid.innerHTML = results.length ? results.map((x, i) => `<button type="button" data-k="${i}" title="${escHtml(x.title || '')} — ${escHtml(x.creator || '')} (CC ${escHtml(String(x.license || '').toUpperCase())} ${escHtml(x.license_version || '')})"><img src="${escHtml(x.thumbnail || x.url)}" loading="lazy" alt=""></button>`).join('') : '<p class="muted">Δεν βρέθηκαν εικόνες.</p>';
      } catch (e) { grid.innerHTML = `<p class="muted">Δεν ήταν δυνατή η αναζήτηση (${escHtml(e.message)}). Έλεγξε τη σύνδεση στο διαδίκτυο.</p>`; }
    };
    d.querySelector('#opGo').addEventListener('click', go); d.querySelector('#opQ').addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); go(); } });
    grid.addEventListener('click', (e) => { const b = e.target.closest('[data-k]'); if (!b) return; const k = +b.dataset.k; if (d._sel.has(k)) d._sel.delete(k); else d._sel.add(k); b.classList.toggle('on'); });
    grid.addEventListener('dblclick', () => d.close('ok'));
  });
  if (r !== 'ok') return;
  const credit = $('#opCredit').checked;
  for (const k of $('#dlg')._sel || []) {
    const x = results[k]; if (!x) continue;
    try {
      const blob = await (await fetch(x.thumbnail || x.url)).blob(); const src = await blobToDataUrl(blob);
      ch().setImage({ src, alt: x.title || '', width: Math.min(contentW(), 480) }).run();
      if (credit) ch().insertContent(`<p><span style="font-size:8pt;color:#666">«${escHtml(x.title || 'Εικόνα')}» — ${escHtml(x.creator || 'άγνωστος δημιουργός')}, άδεια CC ${escHtml(String(x.license || '').toUpperCase())} ${escHtml(x.license_version || '')} (${escHtml(x.foreign_landing_url || '')})</span></p>`).run();
    } catch { toast('Μία εικόνα δεν κατέβηκε.', null, true); }
  }
}

/* ---------- Αντικείμενο από αρχείο ---------- */
async function objectFromFile() {
  closeMenus();
  const r = await dialog('Αντικείμενο', `<div class="tabs-row"><button type="button" class="on">Δημιουργία από αρχείο</button></div><p class="muted small">Το αρχείο ενσωματώνεται στο έγγραφο και εμφανίζεται ως εικονίδιο· με διπλό κλικ το ανοίγεις ή το αποθηκεύεις. (Η δημιουργία νέων αντικειμένων OLE άλλων εφαρμογών δεν υποστηρίζεται.)</p>
    <label class="tg"><input type="checkbox" id="obLink"> Σύνδεση με το αρχείο (αποθηκεύεται μόνο η διαδρομή)</label><label>Λεζάντα εικονιδίου (προαιρετική)</label><input type="text" id="obCap">`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Αναζήτηση…', value: 'ok', primary: true }]);
  if (r !== 'ok') return;
  const link = $('#obLink').checked; const cap = $('#obCap').value.trim();
  const f = await P.openFile(); if (!f) return;
  if (!link && (await import('./ole.js')).insertOle(f)) return;
  if (!link && f.data.byteLength > 25 * 1048576) return toast('Το αρχείο είναι πολύ μεγάλο για ενσωμάτωση (έως 25 MB). Χρησιμοποίησε «Σύνδεση με το αρχείο».', null, true);
  const data = link ? null : await blobToDataUrl(new Blob([f.data]));
  ch().insertContent({ type: 'fileObject', attrs: { name: f.name, data, size: f.data.byteLength, path: f.path || null, linked: link, caption: cap || null } }).run();
}
async function openFileObject(pos) {
  const n = editor.state.doc.nodeAt(pos); if (!n) return;
  const a = n.attrs;
  const r = await dialog(fileIcon(a.name) + ' ' + a.name, `<p>${a.linked ? 'Συνδεδεμένο αρχείο: ' + escHtml(a.path || '') : `Ενσωματωμένο αρχείο, ${(a.size / 1024).toFixed(1).replace('.', ',')} KB`}</p>`, [{ label: 'Κλείσιμο', value: 'cancel' }, ...(a.data ? [{ label: 'Αποθήκευση ως…', value: 'save' }] : []), { label: 'Άνοιγμα', value: 'open', primary: true }]);
  if (r === 'save' && a.data) { const bytes = Uint8Array.from(atob(a.data.split(',')[1]), (c) => c.charCodeAt(0)); await P.saveFile(bytes, { suggestedName: a.name }); }
  if (r === 'open') {
    if (a.linked && a.path) return P.openUrl(a.path);
    if (a.data) { const bytes = Uint8Array.from(atob(a.data.split(',')[1]), (c) => c.charCodeAt(0)); try { const { invoke } = await import('@tauri-apps/api/core'); const dir = await invoke('temp_dir'); const p = dir.replace(/[\\/]$/, '') + '/' + a.name; await invoke('write_file', bytes, { headers: { 'x-path': encodeURIComponent(p) } }); P.openUrl(p); } catch { const url = URL.createObjectURL(new Blob([bytes])); const l = document.createElement('a'); l.href = url; l.download = a.name; l.click(); } }
  }
}

/* ---------- Αυτόματο κείμενο (F3) και αυτόματη συμπλήρωση ---------- */
function wordBefore() {
  const { $from, empty } = editor.state.selection; if (!empty) return null;
  const text = $from.parent.textBetween(0, $from.parentOffset, '\0', '\0'); const m = text.match(/[\p{L}\p{N}_-]+$/u);
  return m ? { word: m[0], from: editor.state.selection.from - m[0].length, to: editor.state.selection.from } : null;
}
function autoTextF3() {
  const w = wordBefore(); if (!w) return false;
  const list = blocks().filter((b) => b.gallery === 'autotext' || b.gallery === 'quick');
  const hit = list.find((b) => b.name.toLowerCase() === w.word.toLowerCase()) || list.filter((b) => b.name.toLowerCase().startsWith(w.word.toLowerCase()))[0];
  if (!hit) { toast(`Δεν υπάρχει καταχώρηση Αυτόματου κειμένου για «${escHtml(w.word)}».`); return true; }
  editor.chain().focus().deleteRange({ from: w.from, to: w.to }).insertContent(hit.html).run(); return true;
}
let tip = null; let tipValue = null;
function hideTip() { tip?.remove(); tip = null; tipValue = null; }
// ονόματα μηνών/ημερών: υπολογίζονται μία φορά (η «σήμερα» μία φορά την ημέρα) — όχι σε κάθε πλήκτρο
let dw = null;
function dateWords() {
  const now = new Date(); const key = now.toDateString();
  if (dw?.key === key) return dw;
  const months = dw?.months || Array.from({ length: 12 }, (_, i) => new Date(2000, i, 1).toLocaleDateString('el-GR', { month: 'long' }));
  const days = dw?.days || Array.from({ length: 7 }, (_, i) => new Date(2000, 0, 2 + i).toLocaleDateString('el-GR', { weekday: 'long' }));
  dw = { key, months, days, today: now.toLocaleDateString('el-GR', { day: 'numeric', month: 'long', year: 'numeric' }) };
  return dw;
}
function autoComplete() {
  if (!store.get('autoComplete', true)) return hideTip();
  const w = wordBefore(); if (!w || w.word.length < 4) return hideTip();
  const lw = w.word.toLocaleLowerCase('el-GR');
  const { months, days, today } = dateWords();
  const cands = [...blocks().filter((b) => b.gallery === 'autotext').map((b) => ({ label: b.name, html: b.html })), ...months.map((m) => ({ label: m })), ...days.map((d) => ({ label: d })), { label: 'σήμερα', insert: today, show: today }];
  const hit = cands.find((c) => c.label.toLocaleLowerCase('el-GR').startsWith(lw) && c.label.length > w.word.length);
  if (!hit) return hideTip();
  tipValue = { ...hit, from: w.from, to: w.to };
  if (!tip) { tip = document.createElement('div'); tip.className = 'ac-tip'; document.body.appendChild(tip); }
  tip.innerHTML = `${escHtml(hit.show || hit.label)} <small>(Πάτησε Enter για εισαγωγή)</small>`;
  const c = editor.view.coordsAtPos(w.from); tip.style.left = c.left + 'px'; tip.style.top = (c.top - 30) + 'px';
}

/* ---------- Σχεδίαση πίνακα και Γόμα ---------- */
let drawMode = null; // 'pen' | 'eraser'
function setDrawMode(m) {
  drawMode = drawMode === m ? null : m;
  document.body.classList.toggle('draw-table', drawMode === 'pen'); document.body.classList.toggle('erase-table', drawMode === 'eraser');
  $$('[data-cmd="drawTable"],[data-cmd="tableEraser"]').forEach((b) => b.classList.toggle('on', (b.dataset.cmd === 'drawTable' && drawMode === 'pen') || (b.dataset.cmd === 'tableEraser' && drawMode === 'eraser')));
  if (drawMode) toast(drawMode === 'pen' ? 'Σχεδίαση πίνακα: σύρε ένα ορθογώνιο για νέο πίνακα ή μια γραμμή μέσα σε κελί για να το χωρίσεις. Esc για τέλος.' : 'Γόμα: κάνε κλικ σε ένα κελί για να συγχωνευτεί με το διπλανό του. Esc για τέλος.');
}
function initDrawTable() {
  const dom = editor.view.dom; let start = null; let ghost = null;
  dom.addEventListener('mousedown', (e) => {
    if (!drawMode || e.button !== 0) return;
    e.preventDefault(); e.stopPropagation();
    const cell = e.target.closest('td,th');
    if (drawMode === 'eraser') {
      if (!cell) return;
      const pos = editor.view.posAtDOM(cell, 0); const next = cell.nextElementSibling || cell.parentElement.nextElementSibling?.children[[...cell.parentElement.children].indexOf(cell)];
      if (!next) return toast('Δεν υπάρχει διπλανό κελί για συγχώνευση.');
      const pos2 = editor.view.posAtDOM(next, 0);
      editor.chain().focus().setCellSelection({ anchorCell: editor.state.doc.resolve(pos).before(), headCell: editor.state.doc.resolve(pos2).before() }).mergeCells().run();
      return;
    }
    start = { x: e.clientX, y: e.clientY, cell };
    ghost = document.createElement('div'); ghost.className = 'draw-ghost'; document.body.appendChild(ghost);
  }, true);
  window.addEventListener('mousemove', (e) => { if (!start || !ghost) return; Object.assign(ghost.style, { left: Math.min(start.x, e.clientX) + 'px', top: Math.min(start.y, e.clientY) + 'px', width: Math.abs(e.clientX - start.x) + 'px', height: Math.abs(e.clientY - start.y) + 'px' }); });
  window.addEventListener('mouseup', (e) => {
    if (!start) return; ghost?.remove(); ghost = null; const s = start; start = null;
    const dx = Math.abs(e.clientX - s.x); const dy = Math.abs(e.clientY - s.y);
    if (s.cell) {
      const pos = editor.view.posAtDOM(s.cell, 0); editor.chain().focus().setTextSelection(pos).run();
      if (dx > dy && dx > 15) { if (editor.can().splitCell()) editor.chain().focus().splitCell().run(); else editor.chain().focus().addRowAfter().run(); }
      else if (dy > 15) { if (editor.can().splitCell()) editor.chain().focus().splitCell().run(); else editor.chain().focus().addColumnAfter().run(); }
      return;
    }
    if (dx < 20 || dy < 12) return;
    const k = 100 / state.zoom; const cols = Math.max(1, Math.round((dx * k) / 120)); const rows = Math.max(1, Math.round((dy * k) / 26));
    const hit = editor.view.posAtCoords({ left: s.x, top: s.y }); if (hit) editor.chain().focus().setTextSelection(hit.pos).run();
    editor.chain().focus().insertTable({ rows: Math.min(rows, 30), cols: Math.min(cols, 12), withHeaderRow: false }).run();
  });
  document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && drawMode) setDrawMode(drawMode); });
}

export function init() {
  initDrawTable(); renderGalleries();
  // Μενού πίνακα: γρήγοροι πίνακες, σχεδίαση, γόμα
  $('#tablePicker')?.insertAdjacentHTML('beforeend', `<button class="menu-item" data-cmd="drawTable"><i data-lucide="pencil"></i> Σχεδίαση πίνακα</button><button class="menu-item" data-cmd="tableEraser"><i data-lucide="eraser"></i> Γόμα πίνακα</button><button class="menu-item" data-cmd="spreadsheet"><i data-lucide="sheet"></i> Υπολογιστικό φύλλο</button>
    <div class="menu-sep"></div><div class="tp-label">Γρήγοροι πίνακες</div>${Object.entries(QUICK_TABLES).map(([k, [l]]) => `<button class="menu-item" data-qt="${k}"><i data-lucide="table-properties"></i> ${l}</button>`).join('')}<button class="menu-item" data-cmd="saveToGallery_tables"><i data-lucide="save"></i> Αποθήκευση επιλογής στη συλλογή πινάκων…</button>`);
  document.addEventListener('click', (e) => {
    const q = e.target.closest('[data-qt]'); if (q) { closeMenus(); ch().insertContent(QUICK_TABLES[q.dataset.qt][1]()).run(); return; }
    const bb = e.target.closest('[data-bb]'); if (bb) { const [g, ...n] = bb.dataset.bb.split('|'); const b = blocks().find((x) => x.gallery === g && x.name === n.join('|')); if (b) insertBlock(b); }
  });
  editor.view.dom.addEventListener('dblclick', (e) => { const el = e.target.closest('.file-object'); if (el) { e.preventDefault(); openFileObject(editor.view.posAtDOM(el, 0)); } });
  // Αυτόματο κείμενο / αυτόματη συμπλήρωση
  editor.on('update', () => setTimeout(autoComplete, 0));
  editor.on('selectionUpdate', () => { if (tipValue && editor.state.selection.from !== tipValue.to) hideTip(); });
  editor.view.dom.addEventListener('keydown', (e) => {
    if (e.key === 'F3' && !e.ctrlKey && !e.altKey && !e.shiftKey) { if (autoTextF3()) e.preventDefault(); return; }
    if (tipValue && (e.key === 'Enter' || e.key === 'Tab') && !e.shiftKey) {
      e.preventDefault(); e.stopPropagation(); const t = tipValue; hideTip();
      const c = editor.chain().focus().deleteRange({ from: t.from, to: t.to });
      const typed = editor.state.doc.textBetween(t.from, t.to); const cap = typed.charAt(0) !== typed.charAt(0).toLocaleLowerCase('el-GR');
      if (t.html) c.insertContent(t.html).run(); else c.insertContent(t.insert || (cap ? t.label.charAt(0).toLocaleUpperCase('el-GR') + t.label.slice(1) : t.label)).run();
      return;
    }
    if (e.key === 'Escape') hideTip();
  }, true);
  const g = {}; for (const k of Object.keys(GALLERIES)) g['saveToGallery_' + k] = () => saveToGallery(k);
  Object.assign(commands, g, {
    insertBlock, removeCover, textFromFile, onlineVideo, screenshot: () => screenshot(false), screenClipping: () => screenshot(true),
    stockImages: () => stockImages('icons'), stickers: () => stockImages('stickers'), onlinePictures, objectFromFile,
    buildingBlocks: organizer, saveToGallery: () => saveToGallery('quick'), saveAutoText: () => saveToGallery('autotext'),
    drawTable: () => { closeMenus(); setDrawMode('pen'); }, tableEraser: () => { closeMenus(); setDrawMode('eraser'); },
    autoTextMenu: () => {},
    spreadsheet: async () => {
      closeMenus();
      const r = await dialog('Υπολογιστικό φύλλο', '<div class="grid2"><div><label>Στήλες</label><input type="number" id="ssC" min="1" max="26" value="4"></div><div><label>Γραμμές</label><input type="number" id="ssR" min="1" max="100" value="5"></div></div><p class="muted small">Γράψε αριθμούς στα κελιά και τύπους που αρχίζουν με = (π.χ. <code>=A1+B1</code>, <code>=SUM(A1:A4)</code>, <code>=AVERAGE(B1:B4)</code>, <code>=IF(A1>10;1;0)</code>). Οι στήλες είναι A, B, C… και οι γραμμές 1, 2, 3… Στο .docx αποθηκεύονται οι τιμές.</p>', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Εισαγωγή', value: 'ok', primary: true }]);
      if (r !== 'ok') return;
      const R = Math.max(1, +$('#ssR').value); const C = Math.max(1, Math.min(26, +$('#ssC').value));
      ch().insertContent(`<table data-sheet="" data-tstyle="grid"><tbody>${Array.from({ length: R }, () => `<tr>${'<td><p></p></td>'.repeat(C)}</tr>`).join('')}</tbody></table><p></p>`).run();
    },
  });
}
