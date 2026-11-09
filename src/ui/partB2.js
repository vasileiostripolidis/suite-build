// Μέρος Β — Εισαγωγή: περισσότερα εξώφυλλα, διάλογοι Πίνακα / Μετατροπής σε πίνακα / Συνδέσμου / Σελιδοδείκτη / Αριθμού σελίδας /
// Αρχιγράμματος / Ημερομηνίας / Συμβόλου, Alt+= για εξίσωση, σχήματα με σχεδίαση από το ποντίκι, ιδιότητες πλαισίου κειμένου.
import { $, $$, ch, commands, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, setDirty, toast } from '../app/ui.js';
import { layoutPageBreaks } from '../editor/layout.js';
import * as P from '../core/platform.js';

/* ---------- εξώφυλλα ---------- */
const today = () => new Date().toLocaleDateString('el-GR', { day: 'numeric', month: 'long', year: 'numeric' });
const COVERS2 = {
  band: ['Ταινία', () => `<div data-textbox data-box-style="accent"><p style="margin-top:20pt"><span style="font-size:12pt">ΕΤΑΙΡΕΙΑ</span></p></div><p style="margin-top:150pt"><span style="font-size:44pt"><strong>Τίτλος εγγράφου</strong></span></p><p><span style="font-size:18pt;color:#595959">Υπότιτλος</span></p><p style="margin-top:200pt">${escHtml(store.get('user', ''))} · ${today()}</p>`],
  centered: ['Κεντραρισμένο', () => `<p style="text-align:center;margin-top:200pt"><span style="font-size:36pt;font-family:Georgia">Τίτλος εγγράφου</span></p><hr><p style="text-align:center"><span style="font-size:16pt;color:#595959">Υπότιτλος εγγράφου</span></p><p style="text-align:center;margin-top:220pt">${escHtml(store.get('user', ''))}</p><p style="text-align:center">${today()}</p>`],
  minimal: ['Λιτό', () => `<p style="margin-top:300pt"><span style="font-size:32pt;font-weight:300">Τίτλος εγγράφου</span></p><p><span style="font-size:14pt;color:#808080">${today()}</span></p>`],
  academic: ['Ακαδημαϊκό', () => `<p style="text-align:center">ΙΔΡΥΜΑ</p><p style="text-align:center">ΣΧΟΛΗ · ΤΜΗΜΑ</p><p style="text-align:center;margin-top:160pt"><span style="font-size:26pt"><strong>Τίτλος εργασίας</strong></span></p><p style="text-align:center;margin-top:40pt">Ονοματεπώνυμο · Α.Μ.</p><p style="text-align:center">Επιβλέπων/ουσα: …</p><p style="text-align:center;margin-top:160pt">${new Date().getFullYear()}</p>`],
  report: ['Αναφορά', () => `<p style="margin-top:80pt"><span style="font-size:14pt;color:#1b5cb8"><strong>ΑΝΑΦΟΡΑ</strong></span></p><p><span style="font-size:40pt"><strong>Τίτλος</strong></span></p><hr><p>Περίληψη: σύντομη περιγραφή του περιεχομένου.</p><p style="margin-top:260pt"><strong>Συντάκτης:</strong> ${escHtml(store.get('user', ''))}<br><strong>Ημερομηνία:</strong> ${today()}</p>`],
};
function insertCover2(k) {
  closeMenus(); const html = COVERS2[k][1]();
  if (state.page.design?.cover) { let brk = null; editor.state.doc.forEach((n, off) => { if (brk == null && n.type.name === 'pageBreak') brk = off + n.nodeSize; }); if (brk != null) editor.chain().deleteRange({ from: 0, to: brk }).run(); }
  editor.chain().focus().insertContentAt(0, html + '<div class="page-break"></div>').run(); state.page.design.cover = true; layoutPageBreaks(editor);
}

/* ---------- πίνακας ---------- */
async function tableDialog() {
  closeMenus(); const mem = store.get('tableDims', null);
  const r = await dialog('Εισαγωγή πίνακα', `<div class="grid2"><div><label>Αριθμός στηλών</label><input type="number" id="tdCols" min="1" max="63" value="${mem?.cols || 3}"></div><div><label>Αριθμός γραμμών</label><input type="number" id="tdRows" min="1" max="500" value="${mem?.rows || 3}"></div></div>
    <label>Αυτόματη προσαρμογή</label><label class="tg"><input type="radio" name="tdFit" value="fixed" checked> Σταθερό πλάτος στήλης: <input type="number" id="tdW" min="0" step="0.1" value="0" style="width:60px"> cm (0 = Αυτόματο)</label><br><label class="tg"><input type="radio" name="tdFit" value="contents"> Προσαρμογή στα περιεχόμενα</label><br><label class="tg"><input type="radio" name="tdFit" value="window"> Προσαρμογή στο παράθυρο</label>
    <div class="checks2"><label><input type="checkbox" id="tdHead" ${mem?.head !== false ? 'checked' : ''}> Γραμμή κεφαλίδων</label><label><input type="checkbox" id="tdMem" ${mem ? 'checked' : ''}> Απομνημόνευση διαστάσεων για νέους πίνακες</label></div>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => { if (mem?.fit) d.querySelector(`input[name="tdFit"][value="${mem.fit}"]`).checked = true; });
  if (r !== 'ok') return;
  const rows = Math.max(1, +$('#tdRows').value); const cols = Math.max(1, +$('#tdCols').value); const fit = document.querySelector('input[name="tdFit"]:checked').value; const w = +$('#tdW').value;
  store.set('tableDims', $('#tdMem').checked ? { rows, cols, fit, head: $('#tdHead').checked } : null);
  ch().insertTable({ rows, cols, withHeaderRow: $('#tdHead').checked }).run();
  setTimeout(() => { if (fit !== 'fixed' || w) ({ contents: commands.fitContents, window: commands.fitWindow, fixed: commands.fitFixed }[fit])?.(); if (w && fit === 'fixed') { const px = Math.round((w / 2.54) * 96); editor.chain().command(({ tr, state: st }) => { const $p = st.selection.$from; for (let dd = $p.depth; dd > 0; dd--) { const n = $p.node(dd); if (n.type.name === 'table') { const start = $p.before(dd); n.descendants((c, off) => { if (c.type.name === 'tableCell' || c.type.name === 'tableHeader') tr.setNodeMarkup(start + 1 + off, undefined, { ...c.attrs, colwidth: [px] }); return c.type.name === 'tableRow' || c.type.name === 'table'; }); break; } } return true; }).run(); } }, 50);
}
async function textToTable() {
  closeMenus(); const { from, to, empty } = editor.state.selection;
  if (empty) return toast('Επίλεξε πρώτα τις γραμμές κειμένου.');
  const text = editor.state.doc.textBetween(from, to, '\n', '\t');
  const lines = text.split('\n').filter((l) => l.trim()); const guess = lines.some((l) => l.includes('\t')) ? 'tab' : lines.some((l) => l.includes(';')) ? ';' : lines.some((l) => l.includes(',')) ? ',' : 'para';
  const r = await dialog('Μετατροπή κειμένου σε πίνακα', `<div class="grid2"><div><label>Αριθμός στηλών</label><input type="number" id="ttCols" min="1" max="63" value="1"></div><div><label>Αριθμός γραμμών</label><input type="number" id="ttRows" disabled></div></div>
    <label>Διαχωρισμός κειμένου σε</label><div class="ms-row">${[['para', 'Παραγράφους'], ['tab', 'Στηλοθέτες'], [';', 'Ερωτηματικά'], [',', 'Κόμματα'], ['other', 'Άλλο:']].map(([v, l]) => `<label class="tg"><input type="radio" name="ttSep" value="${v}" ${v === guess ? 'checked' : ''}> ${l}</label>`).join('')}<input type="text" id="ttOther" maxlength="1" style="width:30px" value="-"></div>
    <label>Αυτόματη προσαρμογή</label><select id="ttFit"><option value="fixed">Σταθερό πλάτος</option><option value="contents">Προσαρμογή στα περιεχόμενα</option><option value="window">Προσαρμογή στο παράθυρο</option></select>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => {
    const upd = () => { const v = d.querySelector('input[name="ttSep"]:checked').value; const sep = v === 'tab' ? '\t' : v === 'other' ? d.querySelector('#ttOther').value : v; const n = v === 'para' ? 1 : Math.max(...lines.map((l) => l.split(sep).length)); d.querySelector('#ttCols').value = n; d.querySelector('#ttRows').value = v === 'para' ? lines.length : lines.length; };
    d.querySelectorAll('input[name="ttSep"]').forEach((x) => x.addEventListener('change', upd)); d.querySelector('#ttOther').addEventListener('input', upd); upd();
  });
  if (r !== 'ok') return;
  const v = document.querySelector('input[name="ttSep"]:checked').value; const sep = v === 'tab' ? '\t' : v === 'other' ? $('#ttOther').value : v; const cols = Math.max(1, +$('#ttCols').value);
  let cells = v === 'para' ? lines : lines.flatMap((l) => { const c = l.split(sep).map((x) => x.trim()); while (c.length < cols) c.push(''); return c.slice(0, cols); });
  if (v === 'para') { const rows = []; for (let i = 0; i < cells.length; i += cols) rows.push(cells.slice(i, i + cols)); cells = rows.flatMap((rr) => { while (rr.length < cols) rr.push(''); return rr; }); }
  const html = '<table><tbody>' + Array.from({ length: Math.ceil(cells.length / cols) }, (_, i) => '<tr>' + cells.slice(i * cols, i * cols + cols).map((c) => `<td><p>${escHtml(c)}</p></td>`).join('') + '</tr>').join('') + '</tbody></table>';
  ch().deleteSelection().insertContent(html).run(); const fit = $('#ttFit').value; if (fit !== 'fixed') setTimeout(() => ({ contents: commands.fitContents, window: commands.fitWindow }[fit])?.(), 50);
}

/* ---------- σύνδεσμος ---------- */
function headingTargets() { const out = []; editor.state.doc.descendants((n, pos) => { if (n.type.name === 'heading' && n.textContent.trim()) out.push({ pos, level: n.attrs.level, text: n.textContent.trim() }); return true; }); return out; }
function bookmarks() { const out = []; editor.state.doc.descendants((n, pos) => { if (n.type.name === 'bookmark') out.push({ pos, name: n.attrs.name }); return true; }); return out; }
async function linkDialog() {
  closeMenus(); const cur = editor.getAttributes('link'); const { from, to, empty } = editor.state.selection;
  const shown = empty ? '' : editor.state.doc.textBetween(from, to, ' ');
  const r = await dialog('Σύνδεσμος', `<div class="link-dlg"><div class="ld-nav">${[['web', 'Υπάρχον αρχείο ή ιστοσελίδα'], ['place', 'Θέση σε αυτό το έγγραφο'], ['new', 'Δημιουργία νέου εγγράφου'], ['mail', 'Διεύθυνση email']].map(([k, l], i) => `<button type="button" class="pill sm ${i === 0 ? 'primary' : ''}" data-ld="${k}">${l}</button>`).join('')}</div>
    <div><label>Κείμενο για εμφάνιση</label><input type="text" id="ldText" value="${escHtml(shown)}" ${empty ? '' : 'readonly'}>
    <div data-ldp="web"><label>Διεύθυνση</label><div class="ms-row"><input type="text" id="ldUrl" value="${escHtml(cur.href && !/^#|^mailto:/.test(cur.href) ? cur.href : '')}" placeholder="https://…" style="flex:1"><button type="button" class="pill sm" id="ldFile">Αρχείο…</button></div></div>
    <div data-ldp="place" hidden><label>Επιλέξτε μια θέση σε αυτό το έγγραφο</label><select id="ldPlace" size="8" style="width:100%"><option value="#top">Αρχή του εγγράφου</option><optgroup label="Επικεφαλίδες">${headingTargets().map((h, i) => `<option value="h:${i}">${' '.repeat((h.level - 1) * 3)}${escHtml(h.text.slice(0, 60))}</option>`).join('')}</optgroup><optgroup label="Σελιδοδείκτες">${bookmarks().map((b) => `<option value="#bm-${escHtml(b.name)}">${escHtml(b.name)}</option>`).join('')}</optgroup></select></div>
    <div data-ldp="new" hidden><label>Όνομα νέου εγγράφου</label><input type="text" id="ldNew" value="Νέο έγγραφο.docx"><p class="muted small">Το νέο έγγραφο δημιουργείται στον ίδιο φάκελο και ανοίγει για επεξεργασία αργότερα.</p></div>
    <div data-ldp="mail" hidden><label>Διεύθυνση email</label><input type="email" id="ldMail" value="${escHtml((cur.href || '').startsWith('mailto:') ? cur.href.slice(7).split('?')[0] : '')}"><label>Θέμα</label><input type="text" id="ldSubj"></div>
    <div class="grid2"><div><label>Συμβουλή οθόνης (ScreenTip)</label><input type="text" id="ldTip" value="${escHtml(cur.title || '')}"></div><div><label>Πλαίσιο-στόχος</label><select id="ldTarget"><option value="">Προεπιλογή (ίδιο παράθυρο)</option><option value="_blank">Νέο παράθυρο</option></select></div></div></div></div>`,
  [...(cur.href ? [{ label: 'Κατάργηση συνδέσμου', value: 'remove', danger: true }] : []), { label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => {
    let tab = cur.href?.startsWith('#') ? 'place' : cur.href?.startsWith('mailto:') ? 'mail' : 'web';
    const show = (k) => { tab = k; d.querySelectorAll('[data-ld]').forEach((b) => b.classList.toggle('primary', b.dataset.ld === k)); d.querySelectorAll('[data-ldp]').forEach((p) => { p.hidden = p.dataset.ldp !== k; }); d._tab = k; };
    d.querySelectorAll('[data-ld]').forEach((b) => b.addEventListener('click', () => show(b.dataset.ld))); show(tab);
    d.querySelector('#ldTarget').value = cur.target || '';
    d.querySelector('#ldFile').onclick = async () => { const f = await P.openFile(); if (f) d.querySelector('#ldUrl').value = f.path ? 'file:///' + f.path.replace(/\\/g, '/') : f.name; };
  });
  if (r === 'remove') return ch().extendMarkRange('link').unsetLink().run();
  if (r !== 'ok') return;
  const tab = $('#dlg')._tab; let href = '';
  if (tab === 'web') { const u = $('#ldUrl').value.trim(); if (!u) return; href = /^(https?:|file:|ftp:|tel:|#)/i.test(u) ? u : 'https://' + u; }
  if (tab === 'mail') { const m = $('#ldMail').value.trim(); if (!m) return; href = 'mailto:' + m + ($('#ldSubj').value ? '?subject=' + encodeURIComponent($('#ldSubj').value) : ''); }
  if (tab === 'new') { const nm = $('#ldNew').value.trim() || 'Νέο έγγραφο.docx'; href = nm; if (P.isDesktop && state.path) { const dir = state.path.replace(/[\\/][^\\/]*$/, ''); const full = dir + (state.path.includes('\\') ? '\\' : '/') + nm; try { const { htmlDocToDocx } = await import('../io/docx-export.js'); const blob = await htmlDocToDocx({ type: 'doc', content: [{ type: 'paragraph' }] }, (await import('./file.js')).pageForExport()); await P.saveFile(new Uint8Array(await blob.arrayBuffer()), { path: full }); href = 'file:///' + full.replace(/\\/g, '/'); } catch { /* */ } } }
  if (tab === 'place') {
    const v = $('#ldPlace').value; if (!v) return;
    if (v.startsWith('h:')) { const h = headingTargets()[+v.slice(2)]; const name = '_Ref' + Math.random().toString(36).slice(2, 9); editor.chain().command(({ tr }) => { tr.insert(h.pos + 1, editor.schema.nodes.bookmark.create({ name })); return true; }).run(); href = '#bm-' + name; }
    else href = v;
  }
  const attrs = { href, target: $('#ldTarget').value || null, title: $('#ldTip').value.trim() || null };
  const text = $('#ldText').value.trim() || href;
  if (editor.state.selection.empty && !editor.isActive('link')) ch().insertContent({ type: 'text', text, marks: [{ type: 'link', attrs }] }).run();
  else ch().extendMarkRange('link').setLink(attrs).run();
}

/* ---------- σελιδοδείκτης ---------- */
async function bookmarkDialog() {
  closeMenus(); let sort = 'name'; let showHidden = false;
  const r = await dialog('Σελιδοδείκτης', `<label>Όνομα σελιδοδείκτη</label><input type="text" id="bmName2"><select id="bmList" size="8" style="width:100%"></select>
    <div class="ms-row"><label class="tg"><input type="radio" name="bmSort" value="name" checked> Ταξινόμηση κατά όνομα</label><label class="tg"><input type="radio" name="bmSort" value="pos"> κατά θέση</label><label class="tg"><input type="checkbox" id="bmHidden"> Κρυφοί σελιδοδείκτες</label></div>
    <div class="ms-row"><button type="button" class="pill sm primary" id="bmAdd">Προσθήκη</button><button type="button" class="pill sm" id="bmDel">Διαγραφή</button><button type="button" class="pill sm" id="bmGo">Μετάβαση</button></div>`,
  [{ label: 'Κλείσιμο', value: 'ok' }], (d) => {
    const list = () => bookmarks().filter((b) => showHidden || !b.name.startsWith('_')).sort((a, b) => (sort === 'name' ? a.name.localeCompare(b.name, 'el') : a.pos - b.pos));
    const render = () => { d.querySelector('#bmList').innerHTML = list().map((b) => `<option value="${escHtml(b.name)}">${escHtml(b.name)}</option>`).join(''); };
    d.querySelectorAll('input[name="bmSort"]').forEach((x) => x.addEventListener('change', () => { sort = x.value; render(); }));
    d.querySelector('#bmHidden').addEventListener('change', (e) => { showHidden = e.target.checked; render(); });
    d.querySelector('#bmList').addEventListener('change', (e) => { d.querySelector('#bmName2').value = e.target.value; });
    d.querySelector('#bmAdd').onclick = () => { const n = d.querySelector('#bmName2').value.trim().replace(/\s+/g, '_'); if (!n || !/^[\p{L}_][\p{L}\p{N}_]*$/u.test(n)) return toast('Το όνομα πρέπει να αρχίζει με γράμμα και να μην έχει κενά.'); const ex = bookmarks().find((b) => b.name === n); if (ex) editor.view.dispatch(editor.state.tr.delete(ex.pos, ex.pos + 1)); ch().insertContent({ type: 'bookmark', attrs: { name: n } }).run(); render(); toast(`Ο σελιδοδείκτης «${escHtml(n)}» προστέθηκε.`); };
    d.querySelector('#bmDel').onclick = () => { const n = d.querySelector('#bmList').value; const b = bookmarks().find((x) => x.name === n); if (b) { editor.view.dispatch(editor.state.tr.delete(b.pos, b.pos + 1)); render(); } };
    d.querySelector('#bmGo').onclick = () => { const n = d.querySelector('#bmList').value; const b = bookmarks().find((x) => x.name === n); if (b) { editor.chain().focus().setTextSelection(b.pos + 1).scrollIntoView().run(); } };
    render();
  });
  void r;
}

/* ---------- αριθμός σελίδας ---------- */
async function pageNumbersDialog() {
  closeMenus(); const pn = state.page.pageNum || {};
  const r = await dialog('Αριθμός σελίδας', `<div class="grid2"><div><label>Θέση</label><select id="pnPos"><option value="footer|right">Κάτω μέρος σελίδας — δεξιά</option><option value="footer|left">Κάτω μέρος σελίδας — αριστερά</option><option value="footer|center">Κάτω μέρος σελίδας — στο κέντρο</option><option value="header|center">Επάνω μέρος σελίδας — στο κέντρο</option><option value="header|right">Επάνω μέρος σελίδας — δεξιά</option><option value="header|left">Επάνω μέρος σελίδας — αριστερά</option><option value="here">Τρέχουσα θέση</option></select></div>
    <div><label>Μορφή αριθμού</label><select id="pnFmt"><option value="">1, 2, 3, …</option><option value="dash">- 1 -, - 2 -, …</option><option value="lowerRoman">i, ii, iii, …</option><option value="upperRoman">I, II, III, …</option><option value="lowerLetter">a, b, c, …</option><option value="upperLetter">A, B, C, …</option></select></div>
    <div><label>Κείμενο</label><select id="pnText"><option value="{page}">Μόνο αριθμός</option><option value="Σελίδα {page}">Σελίδα Χ</option><option value="Σελίδα {page} από {total}">Σελίδα Χ από Υ</option><option value="{page} / {total}">Χ / Υ</option></select></div>
    <div><label>Έναρξη από</label><input type="number" id="pnStart" min="0" value="${pn.start || 1}"></div></div>
<label class="tg"><input type="checkbox" id="pnFirst" ${state.page.setup?.firstDiff ? 'checked' : ''}> Να μην εμφανίζεται στην πρώτη σελίδα</label>`,
  [{ label: 'Κατάργηση αριθμών σελίδας', value: 'remove', danger: true }, { label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => { d.querySelector('#pnFmt').value = pn.fmt || ''; });
  const strip = (s) => String(s || '').replace(/(Σελίδα\s*)?-?\s?\{page\}\s?-?(\s*(από|\/)\s*\{total\})?/g, '').trim();
  if (r === 'remove') { for (const k of ['header', 'footer']) { const h = state.page[k] || {}; state.page[k] = { left: strip(h.left), right: strip(h.right), ...(h.center ? { center: strip(h.center) } : {}) }; } state.page.pageNum = null; (await import('./page.js')).applyPage(); setDirty(true); return; }
  if (r !== 'ok') return;
  const fmt = $('#pnFmt').value; const text = $('#pnText').value;
  state.page.pageNum = { fmt: fmt === 'dash' ? 'dash' : fmt || null, start: Math.max(0, +$('#pnStart').value || 1) };
  const pos = $('#pnPos').value;
  if (pos === 'here') { ch().insertContent({ type: 'docField', attrs: { kind: 'page', code: 'PAGE' } }).run(); }
  else { const [where, side] = pos.split('|'); const h = state.page[where] || { left: '', right: '' }; for (const k of ['header', 'footer']) { const x = state.page[k] || {}; state.page[k] = { left: strip(x.left), right: strip(x.right), ...(x.center ? { center: strip(x.center) } : {}) }; } state.page[where] = { ...state.page[where], [side]: (strip(h[side]) ? strip(h[side]) + '   ' : '') + text }; }
  state.page.setup = { ...(state.page.setup || {}), firstDiff: $('#pnFirst').checked || undefined };
  (await import('./page.js')).applyPage(); setDirty(true);
  if (fmt && fmt !== 'dash') toast('Η μορφή αρίθμησης εφαρμόζεται στην εκτύπωση, στο PDF και στο .docx· στην οθόνη οι σελίδες φαίνονται με 1, 2, 3.');
}

/* ---------- αρχίγραμμα ---------- */
async function dropCapDialog() {
  closeMenus(); const a = editor.getAttributes('paragraph');
  const r = await dialog('Αρχίγραμμα', `<label>Θέση</label><div class="ms-row">${[['', 'Κανένα'], ['drop', 'Στο κείμενο'], ['margin', 'Στο περιθώριο']].map(([v, l]) => `<label class="tg"><input type="radio" name="dcPos" value="${v}" ${(a.dropCap ? (a.dropCapCfg?.pos || 'drop') : '') === v ? 'checked' : ''}> ${l}</label>`).join('')}</div>
    <div class="grid3"><div><label>Γραμματοσειρά</label><input type="text" id="dcFont" list="defaultFontList" value="${escHtml(a.dropCapCfg?.font || '')}" placeholder="(του κειμένου)"></div><div><label>Γραμμές</label><input type="number" id="dcLines" min="1" max="10" value="${a.dropCapCfg?.lines || 3}"></div><div><label>Απόσταση από κείμενο (cm)</label><input type="number" id="dcDist" min="0" step="0.1" value="${a.dropCapCfg?.dist || 0.1}"></div></div>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r !== 'ok') return; const pos = document.querySelector('input[name="dcPos"]:checked').value;
  ch().updateAttributes('paragraph', { dropCap: !!pos || null, dropCapCfg: pos ? { pos, font: $('#dcFont').value.trim() || null, lines: +$('#dcLines').value || 3, dist: +$('#dcDist').value || 0 } : null }).run();
}

/* ---------- ημερομηνία ---------- */
async function dateDialog() {
  closeMenus();
  const LANGS = { 'el-GR': 'Ελληνικά', 'en-US': 'Αγγλικά (ΗΠΑ)', 'en-GB': 'Αγγλικά (ΗΒ)', 'de-DE': 'Γερμανικά', 'fr-FR': 'Γαλλικά', 'es-ES': 'Ισπανικά', 'it-IT': 'Ιταλικά' };
  const PICS = ['d/M/yyyy', 'dddd, d MMMM yyyy', 'd MMMM yyyy', 'd/M/yy', 'yyyy-MM-dd', 'd-MMM-yy', 'd.M.yyyy', 'MMMM yyyy', 'MMM-yy', 'd/M/yyyy H:mm', 'd/M/yyyy H:mm:ss', 'H:mm', 'H:mm:ss'];
  const { formatDate } = await import('../editor/fieldengine.js');
  const r = await dialog('Ημερομηνία και ώρα', `<div class="grid2"><div><label>Διαθέσιμες μορφές</label><select id="dtFmt2" size="12" style="width:100%"></select></div><div><label>Γλώσσα</label><select id="dtLang">${Object.entries(LANGS).map(([k, l]) => `<option value="${k}">${l}</option>`).join('')}</select><label class="tg" style="margin-top:12px"><input type="checkbox" id="dtAuto" ${store.get('dateAuto', false) ? 'checked' : ''}> Αυτόματη ενημέρωση</label><p class="muted small">Με αυτόματη ενημέρωση μπαίνει πεδίο DATE που ενημερώνεται (F9).</p></div></div>`,
  [{ label: 'Ορισμός ως προεπιλογής', value: 'default' }, { label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => {
    const fill = () => { const lang = d.querySelector('#dtLang').value; const now = new Date(); d.querySelector('#dtFmt2').innerHTML = (lang === 'el-GR' ? PICS.map((p) => `<option value="${escHtml(p)}">${escHtml(formatDate(now, p))}</option>`) : [{ dateStyle: 'short' }, { dateStyle: 'medium' }, { dateStyle: 'long' }, { dateStyle: 'full' }, { year: 'numeric', month: 'long' }, { timeStyle: 'short' }, { dateStyle: 'short', timeStyle: 'short' }].map((o, i) => `<option value="intl:${i}">${escHtml(now.toLocaleString(lang, o))}</option>`)).join(''); d.querySelector('#dtFmt2').selectedIndex = Math.max(0, PICS.indexOf(store.get('dateDefault', 'd MMMM yyyy'))); d._intl = [{ dateStyle: 'short' }, { dateStyle: 'medium' }, { dateStyle: 'long' }, { dateStyle: 'full' }, { year: 'numeric', month: 'long' }, { timeStyle: 'short' }, { dateStyle: 'short', timeStyle: 'short' }]; };
    d.querySelector('#dtLang').value = store.get('dateLang', 'el-GR'); d.querySelector('#dtLang').addEventListener('change', fill); fill();
  });
  if (r !== 'ok' && r !== 'default') return;
  const v = $('#dtFmt2').value; const lang = $('#dtLang').value; store.set('dateAuto', $('#dtAuto').checked); store.set('dateLang', lang);
  if (r === 'default') { store.set('dateDefault', v); toast('Ορίστηκε ως προεπιλογή.'); }
  if (!v) return;
  if ($('#dtAuto').checked && !v.startsWith('intl:')) return ch().insertContent({ type: 'docField', attrs: { kind: 'date', code: `DATE \\@ "${v}"` } }).run();
  const txt = v.startsWith('intl:') ? new Date().toLocaleString(lang, $('#dlg')._intl[+v.slice(5)]) : (await import('../editor/fieldengine.js')).formatDate(new Date(), v);
  ch().insertContent(txt).run();
}

/* ---------- σύμβολο ---------- */
const RANGES = { 'Βασικά λατινικά': [0x21, 0x7e], 'Λατινικά-1 συμπλήρωμα': [0xa1, 0xff], 'Λατινικά εκτεταμένα-A': [0x100, 0x17f], 'Ελληνικά και κοπτικά': [0x370, 0x3ff], 'Εκτεταμένα ελληνικά': [0x1f00, 0x1ffe], 'Κυριλλικά': [0x400, 0x4ff], 'Γενική στίξη': [0x2010, 0x205e], 'Σύμβολα νομισμάτων': [0x20a0, 0x20c0], 'Σύμβολα σαν γράμματα': [0x2100, 0x214f], 'Αριθμητικές μορφές': [0x2150, 0x218b], 'Βέλη': [0x2190, 0x21ff], 'Μαθηματικοί τελεστές': [0x2200, 0x22ff], 'Διάφορα τεχνικά': [0x2300, 0x23ff], 'Γεωμετρικά σχήματα': [0x25a0, 0x25ff], 'Διάφορα σύμβολα': [0x2600, 0x26ff], 'Dingbats': [0x2700, 0x27bf] };
const SPECIAL = [['—', 'Μεγάλη παύλα', 'Alt+Ctrl+Num -'], ['–', 'Μικρή παύλα', 'Ctrl+Num -'], ['‑', 'Αδιάσπαστο ενωτικό', 'Ctrl+Shift+_'], ['­', 'Προαιρετικό ενωτικό', 'Ctrl+-'], [' ', 'Κενό Em', ''], [' ', 'Κενό En', ''], [' ', '1/4 κενό Em', ''], [' ', 'Αδιάσπαστο κενό', 'Ctrl+Shift+Space'], ['©', 'Πνευματικά δικαιώματα', 'Alt+Ctrl+C'], ['®', 'Σήμα κατατεθέν', 'Alt+Ctrl+R'], ['™', 'Εμπορικό σήμα', 'Alt+Ctrl+T'], ['§', 'Ενότητα', ''], ['¶', 'Παράγραφος', ''], ['…', 'Αποσιωπητικά', 'Alt+Ctrl+.'], ['‘', 'Μονό εισαγωγικό ανοίγματος', ''], ['’', 'Μονό εισαγωγικό κλεισίματος', ''], ['“', 'Διπλό εισαγωγικό ανοίγματος', ''], ['”', 'Διπλό εισαγωγικό κλεισίματος', ''], ['​', 'Χωρίς πλάτος (προαιρετική αλλαγή)', ''], ['‍', 'Σύνδεση μηδενικού πλάτους', '']];
async function symbolDialog() {
  closeMenus(); let recent = store.get('recentSymbols', ['€', '£', '¥', '©', '®', '™', '±', '≠', '≤', '≥', '÷', '×', '∞', 'μ', 'α', 'β']);
  const r = await dialog('Σύμβολο', `<div class="tabs-row"><button type="button" class="on" data-sy="1">Σύμβολα</button><button type="button" data-sy="2">Ειδικοί χαρακτήρες</button></div>
    <div data-syp="1"><div class="grid2"><div><label>Γραμματοσειρά</label><input type="text" id="syFont" list="defaultFontList" value="(κανονικό κείμενο)"></div><div><label>Υποσύνολο</label><select id="sySub">${Object.keys(RANGES).map((k) => `<option>${k}</option>`).join('')}</select></div></div>
      <div class="sym-grid2" id="syGrid"></div><label>Πρόσφατα χρησιμοποιημένα σύμβολα</label><div class="sym-recent" id="syRecent"></div>
      <div class="grid3"><div><label>Όνομα</label><div id="syName" class="muted small">—</div></div><div><label>Κωδικός χαρακτήρα</label><input type="text" id="syCode" maxlength="6" style="width:90px"></div><div><label>από</label><select disabled><option>Unicode (δεκαεξαδικό)</option></select></div></div></div>
    <div data-syp="2" hidden><table class="src sym-special">${SPECIAL.map(([c, n, k], i) => `<tr data-sp="${i}"><td>${c === ' ' || /\s/.test(c) ? '·' : c}</td><td>${n}</td><td class="muted small">${k}</td></tr>`).join('')}</table></div>`,
  [{ label: 'Κλείσιμο', value: 'cancel' }, { label: 'Εισαγωγή', value: 'ok', primary: true }], (d) => {
    let sel = '';
    const font = () => { const f = d.querySelector('#syFont').value; return f && !f.startsWith('(') ? `'${f}'` : ''; };
    const pick = (c) => { sel = c; d.querySelectorAll('.sym-grid2 button, .sym-recent button').forEach((b) => b.classList.toggle('on', b.textContent === c)); d.querySelector('#syCode').value = c.codePointAt(0).toString(16).toUpperCase().padStart(4, '0'); d.querySelector('#syName').textContent = 'U+' + d.querySelector('#syCode').value; d._sel = c; };
    const grid = () => { const [a, b] = RANGES[d.querySelector('#sySub').value]; let h = ''; for (let i = a; i <= b; i++) h += `<button type="button" style="font-family:${font() || 'inherit'}">${String.fromCodePoint(i)}</button>`; d.querySelector('#syGrid').innerHTML = h; };
    const rec = () => { d.querySelector('#syRecent').innerHTML = recent.map((c) => `<button type="button">${c}</button>`).join(''); };
    d.addEventListener('click', (e) => { const b = e.target.closest('.sym-grid2 button, .sym-recent button'); if (b) pick(b.textContent); const tr = e.target.closest('[data-sp]'); if (tr) { d.querySelectorAll('[data-sp]').forEach((x) => x.classList.toggle('on', x === tr)); d._sel = SPECIAL[+tr.dataset.sp][0]; } });
    d.addEventListener('dblclick', (e) => { if (e.target.closest('.sym-grid2 button, .sym-recent button, [data-sp]')) d.querySelector('#dlgActions .pill.primary').click(); });
    d.querySelector('#sySub').addEventListener('change', grid); d.querySelector('#syFont').addEventListener('change', grid);
    d.querySelector('#syCode').addEventListener('input', (e) => { const cp = parseInt(e.target.value, 16); if (cp > 0x1f && cp < 0x110000) { const c = String.fromCodePoint(cp); sel = c; d._sel = c; const sub = Object.entries(RANGES).find(([, [a, b]]) => cp >= a && cp <= b); if (sub) { d.querySelector('#sySub').value = sub[0]; grid(); } pick(c); } });
    d.querySelectorAll('[data-sy]').forEach((b) => b.addEventListener('click', () => { d.querySelectorAll('[data-sy]').forEach((x) => x.classList.toggle('on', x === b)); d.querySelectorAll('[data-syp]').forEach((p) => { p.hidden = p.dataset.syp !== b.dataset.sy; }); }));
    d.querySelector('#sySub').value = 'Ελληνικά και κοπτικά'; grid(); rec(); d._font = font;
  });
  if (r !== 'ok') return; const c = $('#dlg')._sel; if (!c) return;
  const f = $('#dlg')._font(); if (f) ch().insertContent({ type: 'text', text: c, marks: [{ type: 'textStyle', attrs: { fontFamily: f.replace(/'/g, '') } }] }).run(); else ch().insertContent(c).run();
  recent = [c, ...recent.filter((x) => x !== c)].slice(0, 20); store.set('recentSymbols', recent);
}

/* ---------- σχήματα με σχεδίαση ---------- */
let drawShape = null;
function shapeDrawing() {
  document.addEventListener('click', (e) => { const b = e.target.closest('#shapesMenu [data-shape]'); if (!b || !e.altKey) return; }, true);
  $('#shapesMenu')?.insertAdjacentHTML('afterbegin', '<label class="tg small sm-wide" style="grid-column:1/-1"><input type="checkbox" id="shapeDraw" checked> Σχεδίαση με το ποντίκι</label>');
  document.addEventListener('click', (e) => {
    const b = e.target.closest('#shapesMenu [data-shape]'); if (!b || !$('#shapeDraw')?.checked) return;
    e.stopImmediatePropagation(); e.preventDefault(); closeMenus(); drawShape = b.dataset.shape; document.body.classList.add('shape-drawing'); toast('Σύρε πάνω στη σελίδα για να σχεδιάσεις το σχήμα (Esc για ακύρωση).');
  }, true);
  let start = null; let box = null;
  editor.view.dom.addEventListener('mousedown', (e) => { if (!drawShape) return; e.preventDefault(); e.stopPropagation(); start = { x: e.clientX, y: e.clientY }; box = document.createElement('div'); box.className = 'shape-rubber'; document.body.appendChild(box); }, true);
  window.addEventListener('mousemove', (e) => { if (!start || !box) return; Object.assign(box.style, { left: Math.min(start.x, e.clientX) + 'px', top: Math.min(start.y, e.clientY) + 'px', width: Math.abs(e.clientX - start.x) + 'px', height: Math.abs(e.clientY - start.y) + 'px' }); });
  window.addEventListener('mouseup', async (e) => {
    if (!start || !drawShape) return; const w = Math.max(30, Math.abs(e.clientX - start.x)); const h = Math.max(20, Math.abs(e.clientY - start.y)); const kind = drawShape; box?.remove(); box = null;
    const pos = editor.view.posAtCoords({ left: Math.min(start.x, e.clientX), top: Math.min(start.y, e.clientY) })?.pos; start = null; drawShape = null; document.body.classList.remove('shape-drawing');
    const { shapeSvg2 } = await import('./picture10.js'); const { svgToDataUrl } = await import('../graphics/svg.js');
    const spec = { kind, stretch: true, fill: $('#shapeColor')?.value || '#c7d2fe', stroke: '#1f2937', strokeW: 2, text: '', fontSize: 16, textFill: '#111111', align: 'center', valign: 'middle', pad: 12 };
    const svg = shapeSvg2(spec).replace('width="200" height="120"', `width="${w}" height="${h}" preserveAspectRatio="none"`);
    editor.chain().focus().insertContentAt(pos ?? editor.state.selection.from, { type: 'image', attrs: { src: svgToDataUrl(svg), width: w, shape: spec } }).run();
  });
  document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && drawShape) { drawShape = null; start = null; box?.remove(); document.body.classList.remove('shape-drawing'); } });
}

/* ---------- πλαίσιο κειμένου ---------- */
async function textboxProps() {
  closeMenus(); if (!editor.isActive('textBox')) return toast('Τοποθέτησε τον δρομέα μέσα σε πλαίσιο κειμένου.');
  const a = editor.getAttributes('textBox');
  const r = await dialog('Μορφοποίηση πλαισίου κειμένου', `<div class="grid2"><div><label>Κατεύθυνση κειμένου</label><select id="tbDir"><option value="">Οριζόντια</option><option value="vertical-rl">Περιστροφή 90°</option><option value="vertical-lr">Περιστροφή 270°</option></select></div><div><label>Κατακόρυφη στοίχιση</label><select id="tbVa"><option value="">Επάνω</option><option value="center">Μέση</option><option value="end">Κάτω</option></select></div>
    <div><label>Εσωτερικά περιθώρια (pt): αριστερά/δεξιά</label><input type="number" id="tbPx" min="0" max="72" value="${a.padX ?? 7}"></div><div><label>επάνω/κάτω</label><input type="number" id="tbPy" min="0" max="72" value="${a.padY ?? 4}"></div>
    <div><label>Πλάτος (cm, 0 = αυτόματο)</label><input type="number" id="tbW" min="0" step="0.1" value="${a.boxW || 0}"></div><div><label>Ύψος (cm, 0 = αυτόματο)</label><input type="number" id="tbH" min="0" step="0.1" value="${a.boxH || 0}"></div></div>
    <label class="tg"><input type="checkbox" id="tbAuto" ${a.autofit !== false ? 'checked' : ''}> Προσαρμογή μεγέθους σχήματος για να χωράει το κείμενο</label><br><label class="tg"><input type="checkbox" id="tbFloat" ${a.float ? 'checked' : ''}> Ελεύθερη θέση (αναδίπλωση γύρω από το πλαίσιο)</label> <select id="tbSide"><option value="right">δεξιά</option><option value="left">αριστερά</option></select>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => { d.querySelector('#tbDir').value = a.textDir || ''; d.querySelector('#tbVa').value = a.vAlign || ''; d.querySelector('#tbSide').value = a.float || 'right'; });
  if (r !== 'ok') return;
  ch().updateAttributes('textBox', { textDir: $('#tbDir').value || null, vAlign: $('#tbVa').value || null, padX: +$('#tbPx').value, padY: +$('#tbPy').value, boxW: +$('#tbW').value || null, boxH: +$('#tbH').value || null, autofit: $('#tbAuto').checked, float: $('#tbFloat').checked ? $('#tbSide').value : null }).run();
}

export function init() {
  $('#coverMenu')?.insertAdjacentHTML('beforeend', Object.entries(COVERS2).map(([k, [l]]) => `<button data-cover2="${k}" class="cover-item"><span class="cover-thumb cv2-${k}"></span><small>${l}</small></button>`).join(''));
  document.addEventListener('click', (e) => { const b = e.target.closest('[data-cover2]'); if (b) insertCover2(b.dataset.cover2); });
  shapeDrawing();
  Object.assign(commands, { tableDialog, textToTable, link: linkDialog, bookmark: bookmarkDialog, pageNumbers: pageNumbersDialog, dropCap: dropCapDialog, dateTime: dateDialog, moreSymbols: symbolDialog, textboxProps });
  $('#symbolMenu')?.insertAdjacentHTML('beforeend', '<button class="sm-wide" data-cmd="moreSymbols" style="grid-column:1/-1">Περισσότερα σύμβολα…</button>');
  // Alt+= : νέα εξίσωση
  document.addEventListener('keydown', (e) => { if (e.altKey && !e.ctrlKey && (e.key === '=' || e.code === 'Equal') && editor.isFocused) { e.preventDefault(); commands.equation?.(); } });
  // ο νέος διάλογος συνδέσμου και στο Ctrl+K / δεξί κλικ
  document.addEventListener('keydown', (e) => { if (e.ctrlKey && !e.altKey && !e.shiftKey && (e.key === 'k' || e.key === 'K' || e.code === 'KeyK') && editor.isFocused) { e.preventDefault(); e.stopImmediatePropagation(); linkDialog(); } }, true);
}
