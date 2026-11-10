// Μορφές αρχείων: προεπεξεργασία κατά το άνοιγμα (XML/2003 XML/MHT/RTF/ODT/Strict/κείμενο με κωδικοποίηση), επιβεβαίωση μετατροπής,
// ανάκτηση κειμένου, επιλογές αποθήκευσης (κείμενο, web, μικρογραφία, ενσωμάτωση γραμματοσειρών).
import { $, $$, commands, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, toast } from '../app/ui.js';
import * as P from '../core/platform.js';

const KIND = { xml: 'Έγγραφο XML του Word', mht: 'Ιστοσελίδα μονού αρχείου', mhtml: 'Ιστοσελίδα μονού αρχείου', rtf: 'Μορφή εμπλουτισμένου κειμένου (RTF)', odt: 'Κείμενο OpenDocument', txt: 'Απλό κείμενο', html: 'Ιστοσελίδα', htm: 'Ιστοσελίδα', md: 'Markdown', doc: 'Έγγραφο Word 97-2003', docx: 'Έγγραφο Word', strict: 'Strict Open XML' };
const esc = escHtml;

async function confirmConversion(ext) {
  if (!store.get('confirmConversion', false)) return ext;
  const opts = Object.entries({ auto: 'Αυτόματα (' + (KIND[ext] || ext) + ')', docx: 'Έγγραφο Word', xml: 'Έγγραφο XML του Word', rtf: 'RTF', odt: 'OpenDocument', mht: 'Ιστοσελίδα μονού αρχείου', html: 'Ιστοσελίδα', txt: 'Απλό κείμενο', recover: 'Ανάκτηση κειμένου από οποιοδήποτε αρχείο' });
  const r = await dialog('Μετατροπή αρχείου', `<label>Μετατροπή αρχείου από:</label><select id="cvFrom" size="9" style="width:100%">${opts.map(([k, l]) => `<option value="${k}" ${k === 'auto' ? 'selected' : ''}>${l}</option>`).join('')}</select>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r !== 'ok') return false; const v = $('#cvFrom').value; return v === 'auto' ? ext : v;
}
async function textDialog(buf) {
  const F = await import('../io/formats2.js'); const det = F.detectEncoding(buf);
  if (det === 'utf-8' && !store.get('confirmConversion', false)) return F.decodeText(buf, det);
  let chosen = det;
  const r = await dialog('Μετατροπή αρχείου κειμένου', `<label>Κωδικοποίηση κειμένου:</label><div class="ms-row"><label class="tg"><input type="radio" name="tEnc" value="win" ${det.startsWith('windows') ? 'checked' : ''}> Windows (προεπιλογή)</label><label class="tg"><input type="radio" name="tEnc" value="dos" ${det.startsWith('cp') ? 'checked' : ''}> MS-DOS</label><label class="tg"><input type="radio" name="tEnc" value="other" ${!det.startsWith('windows') && !det.startsWith('cp') ? 'checked' : ''}> Άλλη κωδικοποίηση:</label></div>
    <select id="tEncSel" size="6" style="width:100%">${Object.entries(F.ENCODINGS).map(([k, l]) => `<option value="${k}" ${k === det ? 'selected' : ''}>${l}</option>`).join('')}</select>
    <label>Προεπισκόπηση:</label><pre id="tPrev" class="enc-prev"></pre>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => {
    const sel = d.querySelector('#tEncSel'); const upd = () => { chosen = sel.value; d.querySelector('#tPrev').textContent = F.decodeText(buf.slice(0, 1500), chosen).slice(0, 700); };
    d.querySelectorAll('input[name="tEnc"]').forEach((x) => x.addEventListener('change', () => { if (x.value === 'win') sel.value = 'windows-1253'; if (x.value === 'dos') sel.value = 'cp737'; upd(); }));
    sel.addEventListener('change', () => { d.querySelector('input[value="other"]').checked = true; upd(); }); upd();
  });
  if (r !== 'ok') return null; return F.decodeText(buf, chosen);
}
const textToHtml = (t) => t.split(/\r\n|\r|\n/).map((l) => `<p>${l.replace(/&/g, '&amp;').replace(/</g, '&lt;') || ''}</p>`).join('');

/** Επιστρέφει {docx} για άνοιγμα ως .docx, {html} για άμεσο περιεχόμενο, false για ακύρωση ή null για την κανονική ροή. */
export async function preOpen(f, ext) {
  const F = await import('../io/formats2.js');
  const S = await import('./sec20.js'); const sb = await S.beforeOpen(f, ext); if (sb === false) return false; if (sb?.data) return { docx: sb.data };
  if (f.recover) return { html: textToHtml(F.recoverText(f.data)) };
  if (ext === 'pdf') return null;
  const known = ['docx', 'docm', 'dotx', 'dotm', 'doc', 'dot', 'txt', 'html', 'htm', 'md', 'rtf', 'odt', 'xml', 'mht', 'mhtml'];
  let kind = known.includes(ext) ? ext : 'recover';
  if (!['docx', 'docm', 'dotx', 'dotm'].includes(ext) || store.get('confirmConversion', false)) { const k = await confirmConversion(kind); if (k === false) return false; kind = k; }
  if (kind === 'recover') { toast('Ανάκτηση κειμένου από το αρχείο: η μορφοποίηση και οι εικόνες δεν διατηρούνται.'); return { html: textToHtml(F.recoverText(f.data)) }; }
  if (['docx', 'docm', 'dotx', 'dotm'].includes(kind)) { const t = await F.strictToTransitional(f.data).catch(() => null); if (t) { toast('Το έγγραφο είναι σε μορφή Strict Open XML· άνοιξε κανονικά.'); return { docx: t }; } return null; }
  if (kind === 'xml') {
    const text = new TextDecoder('utf-8').decode(f.data);
    if (/xmlPackage|pkg:package/.test(text.slice(0, 4000))) { const d = await F.flatOpcToDocx(text); if (d) return { docx: d }; }
    if (/schemas\.microsoft\.com\/office\/word\/2003\/wordml/.test(text.slice(0, 4000))) { const h = F.word2003ToHtml(text); if (h != null) return { html: h }; }
    toast('Το αρχείο XML δεν είναι έγγραφο του Word· άνοιξε ως κείμενο.'); return { html: textToHtml(text) };
  }
  if (kind === 'mht' || kind === 'mhtml') { const h = F.mhtToHtml(f.data); if (h == null) return null; const d = new DOMParser().parseFromString(h, 'text/html'); d.querySelectorAll('script,style,iframe,object,embed,link,meta').forEach((n) => n.remove()); d.querySelectorAll('*').forEach((n) => [...n.attributes].forEach((a) => { if (/^on/i.test(a.name)) n.removeAttribute(a.name); })); return { html: d.body.innerHTML }; }
  if (kind === 'rtf') return { html: F.rtfToHtml(f.data) };
  if (kind === 'odt') { const h = await F.odtToHtml(f.data); return h != null ? { html: h } : null; }
  if (kind === 'txt') { const t = await textDialog(f.data); if (t == null) return false; return { html: textToHtml(t) }; }
  if (kind === 'html' || kind === 'htm') { const F2 = await import('../io/formats2.js'); const enc = (new TextDecoder('latin1').decode(f.data.slice(0, 2000)).match(/charset=["']?([\w-]+)/i) || [])[1]; if (enc && !/utf-?8/i.test(enc)) { try { const t = F2.decodeText(f.data, enc.toLowerCase()); return { html: (() => { const d = new DOMParser().parseFromString(t, 'text/html'); d.querySelectorAll('script,style,iframe,object,embed,link,meta').forEach((n) => n.remove()); d.querySelectorAll('*').forEach((n) => [...n.attributes].forEach((a) => { if (/^on/i.test(a.name)) n.removeAttribute(a.name); })); return d.body.innerHTML; })() }; } catch { /* */ } } }
  return null;
}

/** Μετά την παραγωγή του .docx: μικρογραφία και ενσωμάτωση γραμματοσειρών (αν έχουν ενεργοποιηθεί). */
export async function postDocx(bytes) {
  const F = await import('../io/formats2.js'); let out = await (await import('./sec20.js')).postDocx(bytes);
  if (store.get('saveThumb', false) || state.page.saveThumb) out = await F.addThumbnail(out, await F.makeThumbnail(state.page.props?.title || state.name.replace(/\.[^.]+$/, ''), editor.getText().slice(0, 2000)));
  const compat = { word2019: '15', word2010: '14', word2007: '12', word2003: '11' }[store.get('layoutCompat', 'word2019')] || '15';
  if (compat !== '15') { const JSZip = (await import('jszip')).default; const z = await JSZip.loadAsync(out); let st = await z.file('word/settings.xml')?.async('string'); if (st) { st = /compatibilityMode/.test(st) ? st.replace(/(w:name="compatibilityMode"[^>]*w:val=")\d+/, `$1${compat}`) : st.replace(/<\/w:settings>/, `<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${compat}"/></w:compat></w:settings>`); z.file('word/settings.xml', st); out = await z.generateAsync({ type: 'uint8array' }); } }
  if ((state.page.embedFonts || store.get('embedFonts', false)) && P.isDesktop) {
    const fams = new Set([store.get('defaultFont', 'Calibri')]); editor.state.doc.descendants((n) => { if (n.isText) for (const m of n.marks) if (m.type.name === 'textStyle' && m.attrs.fontFamily) fams.add(m.attrs.fontFamily.replace(/["']/g, '').split(',')[0].trim()); return true; });
    if (state.page.design?.bodyFont) fams.add(state.page.design.bodyFont); if (state.page.design?.headFont) fams.add(state.page.design.headFont);
    const r = await F.embedFonts(out, [...fams], async (path) => (await P.readPath(path)).data);
    out = r.bytes;
  }
  return out;
}

async function saveOptions() {
  closeMenus(); const F = await import('../io/formats2.js');
  const r = await dialog('Επιλογές αποθήκευσης', `<h4>Διατήρηση πιστότητας κατά την κοινή χρήση αυτού του εγγράφου</h4>
    <label class="tg"><input type="checkbox" id="soEmbed" ${state.page.embedFonts || store.get('embedFonts', false) ? 'checked' : ''}> Ενσωμάτωση γραμματοσειρών στο αρχείο (μόνο στην εφαρμογή Windows)</label><br>
    <label class="tg"><input type="checkbox" id="soThumb" ${store.get('saveThumb', false) ? 'checked' : ''}> Αποθήκευση μικρογραφίας για όλα τα έγγραφα</label><br>
    <label class="tg"><input type="checkbox" id="soConfirm" ${store.get('confirmConversion', false) ? 'checked' : ''}> Επιβεβαίωση μετατροπής μορφής αρχείου κατά το άνοιγμα</label>
    <h4>Απλό κείμενο (.txt)</h4><div class="grid3"><div><label>Κωδικοποίηση</label><select id="soEnc">${Object.entries(F.ENCODINGS).map(([k, l]) => `<option value="${k}">${l}</option>`).join('')}</select></div><div><label>Τέλος γραμμών</label><select id="soEol"><option value="crlf">CR/LF (Windows)</option><option value="lf">Μόνο LF (Unix/Mac)</option><option value="cr">Μόνο CR</option></select></div><div><label class="tg" style="margin-top:22px"><input type="checkbox" id="soBom" ${store.get('txtBom', false) ? 'checked' : ''}> Με BOM (UTF-8)</label></div></div>
    <h4>Επιλογές web (.htm, .html)</h4><div class="grid2"><div><label>Κωδικοποίηση σελίδας</label><select id="soWeb"><option value="utf-8">Unicode (UTF-8)</option><option value="windows-1253">Ελληνικά (Windows)</option><option value="iso-8859-7">Ελληνικά (ISO)</option></select></div><div><label>Μέγιστο πλάτος σελίδας (px, κενό = όλο)</label><input type="number" id="soScreen" min="0" step="10" value="${store.get('webScreen', '')}"></div></div>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => { d.querySelector('#soEnc').value = store.get('txtEnc', 'utf-8'); d.querySelector('#soEol').value = store.get('txtEol', 'crlf'); d.querySelector('#soWeb').value = store.get('webEnc', 'utf-8'); });
  if (r !== 'ok') return;
  state.page.embedFonts = $('#soEmbed').checked; store.set('embedFonts', $('#soEmbed').checked); store.set('saveThumb', $('#soThumb').checked); store.set('confirmConversion', $('#soConfirm').checked);
  store.set('txtEnc', $('#soEnc').value); store.set('txtEol', $('#soEol').value); store.set('txtBom', $('#soBom').checked); store.set('webEnc', $('#soWeb').value); store.set('webScreen', +$('#soScreen').value || '');
  if ($('#soEmbed').checked && !P.isDesktop) toast('Η ενσωμάτωση γραμματοσειρών γίνεται μόνο στην εφαρμογή για Windows.');
}
async function recoverDialog() {
  closeMenus(); const f = await P.openFile(); if (!f) return;
  const { loadFile } = await import('./file.js'); await loadFile({ ...f, name: f.name.replace(/\.[^.]+$/, '') + ' (ανακτημένο).txt', path: null, recover: true });
}

export function init() {
  Object.assign(commands, { saveOptions, recoverText: recoverDialog });
  // κουμπιά στο Backstage «Αποθήκευση ως» και «Άνοιγμα»
  const addBtns = () => {
    const sa = document.querySelector('[data-bs-page="saveas"], #bsSaveAs, .bs-saveas'); if (sa && !sa.querySelector('[data-cmd="saveOptions"]')) sa.insertAdjacentHTML('beforeend', '<div class="ms-row" style="margin-top:10px"><button class="pill sm" data-cmd="saveOptions">Επιλογές αποθήκευσης…</button></div>');
    const op = document.querySelector('[data-bs-page="open"], #bsOpen, .bs-open'); if (op && !op.querySelector('[data-cmd="recoverText"]')) op.insertAdjacentHTML('beforeend', '<div class="ms-row" style="margin-top:10px"><button class="pill sm" data-cmd="recoverText">Ανάκτηση κειμένου από οποιοδήποτε αρχείο…</button></div>');
  };
  addBtns();
}
