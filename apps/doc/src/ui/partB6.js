// Μέρος Β — Μορφές αρχείων, διεπαφή, ανάκτηση: επιλογές PDF (περιοχή σελίδων, ιδιότητες, σελιδοδείκτες από επικεφαλίδες),
// διατήρηση του έργου VBA κατά την επαναποθήκευση .docm (οι μακροεντολές ΔΕΝ εκτελούνται ποτέ), προσαρμογή της γραμμής
// γρήγορης πρόσβασης (εντολές, θέση κάτω από την κορδέλα, ετικέτες), συντομεύσεις του Word που έλειπαν, προεπιλογές
// εγγράφου τύπου Normal.dotm, λίστα ανάκτησης μη αποθηκευμένων εγγράφων σε IndexedDB.
// η βιβλιοθήκη zip φορτώνεται μόνο όταν χρειαστεί (όχι στην εκκίνηση)
const zipLib = () => import('jszip').then((m) => m.default);
import { $, $$, ch, commands, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, fmtDate, toast, toggleMenu } from '../app/ui.js';
import { pageOfPos } from '../editor/references.js';
import { changeCase } from '../editor/formatting.js';
import { icons } from '../core/icons.js';

/* =================== PDF =================== */
let lastPdfOpts = null;
export async function pdfOptions() {
  const o = store.get('pdfOpts', { range: 'all', from: 1, to: 1, props: true, marks: 'headings', openAfter: false });
  const cur = (() => { try { return pageOfPos(editor, editor.state.selection.from); } catch { return 1; } })();
  const r = await dialog('Επιλογές PDF', `
    <fieldset><legend>Περιοχή σελίδων</legend>
      <label class="tg"><input type="radio" name="pdR" value="all" ${o.range === 'all' ? 'checked' : ''}> Όλες</label>
      <label class="tg"><input type="radio" name="pdR" value="cur" ${o.range === 'cur' ? 'checked' : ''}> Τρέχουσα σελίδα (${cur})</label>
      <label class="tg"><input type="radio" name="pdR" value="range" ${o.range === 'range' ? 'checked' : ''}> Σελίδες από <input type="number" id="pdFrom" min="1" value="${o.from}" style="width:60px"> έως <input type="number" id="pdTo" min="1" value="${o.to}" style="width:60px"></label>
    </fieldset>
    <fieldset><legend>Να συμπεριληφθούν</legend>
      <label class="tg"><input type="checkbox" id="pdProps" ${o.props ? 'checked' : ''}> Ιδιότητες εγγράφου (τίτλος, συντάκτης, θέμα, λέξεις-κλειδιά)</label>
      <label class="tg"><input type="checkbox" id="pdMarks" ${o.marks ? 'checked' : ''}> Δημιουργία σελιδοδεικτών από τις επικεφαλίδες</label>
      <label class="tg"><input type="checkbox" id="pdOpen" ${o.openAfter ? 'checked' : ''}> Άνοιγμα του αρχείου μετά τη δημοσίευση</label>
    </fieldset>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r !== 'ok') return null;
  const range = $('[name="pdR"]:checked').value;
  const out = { range, from: Math.max(1, +$('#pdFrom').value || 1), to: Math.max(1, +$('#pdTo').value || 1), props: $('#pdProps').checked, marks: $('#pdMarks').checked ? 'headings' : '', openAfter: $('#pdOpen').checked, cur };
  store.set('pdfOpts', { ...out, cur: undefined }); lastPdfOpts = out; return out;
}
/** Επικεφαλίδες με επίπεδο και (εκτιμώμενη) σελίδα, για σελιδοδείκτες PDF. */
export function headingPages() {
  const out = []; editor.state.doc.descendants((n, pos) => { if (n.type.name === 'heading' && n.textContent.trim()) out.push({ level: n.attrs.level || 1, title: n.textContent.trim().slice(0, 120), page: pageOfPos(editor, pos + 1) }); return n.type.name !== 'heading'; });
  return out;
}
/** Μετα-επεξεργασία του PDF: περιοχή σελίδων, ιδιότητες, περίγραμμα (bookmarks). */
export async function pdfPost(path, opts, marks = []) {
  if (!path || !opts) return;
  const { invoke } = await import('@tauri-apps/api/core'); const { PDFDocument, PDFName, PDFString, PDFNumber, PDFArray, PDFNull } = await import('pdf-lib');
  const raw = await invoke('read_file', { path }); let pdf = await PDFDocument.load(raw instanceof ArrayBuffer ? raw : new Uint8Array(raw));
  const n = pdf.getPageCount(); let first = 1; let last = n;
  if (opts.range === 'cur') { first = last = Math.min(n, opts.cur || 1); }
  if (opts.range === 'range') { first = Math.min(n, opts.from); last = Math.min(n, Math.max(first, opts.to)); }
  if (first !== 1 || last !== n) { const np = await PDFDocument.create(); const pages = await np.copyPages(pdf, Array.from({ length: last - first + 1 }, (_, i) => first - 1 + i)); pages.forEach((p) => np.addPage(p)); pdf = np; }
  const pr = state.page.props || {};
  if (opts.props) { if (pr.title) pdf.setTitle(pr.title); if (pr.author || store.get('user', '')) pdf.setAuthor(pr.author || store.get('user', '')); if (pr.subject) pdf.setSubject(pr.subject); if (pr.keywords) pdf.setKeywords(String(pr.keywords).split(/[,;]\s*/)); pdf.setCreator('DOC'); pdf.setProducer('DOC'); }
  if (opts.marks && marks.length) {
    const pageRefs = pdf.getPages().map((p) => p.ref); const ctx = pdf.context;
    const items = marks.map((m) => ({ ...m, page: m.page - first })).filter((m) => m.page >= 0 && m.page < pageRefs.length);
    if (items.length) {
      // δέντρο σύμφωνα με τα επίπεδα επικεφαλίδων
      const root = { kids: [], level: 0 }; const stack = [root];
      for (const it of items) { const node = { ...it, kids: [] }; while (stack.length > 1 && stack[stack.length - 1].level >= it.level) stack.pop(); stack[stack.length - 1].kids.push(node); stack.push(node); }
      const outlineRef = ctx.nextRef();
      const count = (nd) => nd.kids.reduce((s, k) => s + 1 + count(k), 0);
      const build = (parentRef, kids) => {
        const refs = kids.map(() => ctx.nextRef());
        kids.forEach((k, i) => {
          const dict = { Title: PDFString.of(k.title), Parent: parentRef, Dest: ctx.obj([pageRefs[k.page], PDFName.of('XYZ'), PDFNull, PDFNull, PDFNull]) };
          if (i > 0) dict.Prev = refs[i - 1]; if (i < kids.length - 1) dict.Next = refs[i + 1];
          if (k.kids.length) { const sub = build(refs[i], k.kids); dict.First = sub[0]; dict.Last = sub[sub.length - 1]; dict.Count = PDFNumber.of(count(k)); }
          ctx.assign(refs[i], ctx.obj(dict));
        });
        return refs;
      };
      const top = build(outlineRef, root.kids);
      ctx.assign(outlineRef, ctx.obj({ Type: 'Outlines', First: top[0], Last: top[top.length - 1], Count: PDFNumber.of(count(root)) }));
      pdf.catalog.set(PDFName.of('Outlines'), outlineRef); pdf.catalog.set(PDFName.of('PageMode'), PDFName.of('UseOutlines')); void PDFArray;
    }
  }
  const bytes = await pdf.save();
  await invoke('write_file', bytes, { headers: { 'x-path': encodeURIComponent(path) } });
  if (opts.openAfter) (await import('../core/platform.js')).openUrl(path);
}

/* =================== VBA (.docm): διατήρηση του έργου κατά την αποθήκευση =================== */
let vba = null; let vbaPromise = Promise.resolve();
export const vbaLoaded = () => vbaPromise;
/** Το τρέχον vbaProject.bin (αν υπάρχει). */
export function getVbaBin() { if (!vba) return null; return vba.parts['word/' + vba.target] || null; }
/** Αντικαθιστά/δημιουργεί το έργο VBA που θα γραφτεί στο .docm. */
export function setVbaBin(bin) {
  if (!bin) { vba = null; return; }
  if (!vba) vba = { parts: {}, target: 'vbaProject.bin', cts: ['<Override PartName="/word/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/>'] };
  vba.parts['word/' + vba.target] = bin;
}
const VBA_REL = 'http://schemas.microsoft.com/office/2006/relationships/vbaProject';
async function captureVba(data, name) {
  vba = null; if (!/\.(docm|dotm)$/i.test(name || '') || !data) return;
  try {
    const zip = await (await zipLib()).loadAsync(data); const rels = await zip.file('word/_rels/document.xml.rels')?.async('string'); const m = rels?.match(new RegExp(`<Relationship[^>]*Type="${VBA_REL.replace(/\./g, '\\.')}"[^>]*>`)); if (!m) return;
    const target = (m[0].match(/Target="([^"]+)"/) || [])[1] || 'vbaProject.bin'; const base = 'word/' + target.replace(/^\/?word\//, '');
    const parts = {}; for (const f of Object.keys(zip.files)) if (f === base || f.startsWith('word/vbaData') || f === base.replace(/([^/]+)$/, '_rels/$1.rels') || /^word\/(?:_rels\/)?vba/i.test(f)) parts[f] = await zip.file(f).async('uint8array');
    const ct = await zip.file('[Content_Types].xml').async('string');
    const cts = [...ct.matchAll(/<(?:Default|Override)[^>]*>/g)].map((x) => x[0]).filter((x) => /vba|Extension="bin"/i.test(x));
    vba = { parts, target: base.replace(/^word\//, ''), cts };
  } catch (e) { console.warn('vba capture', e); }
}
export async function injectVba(bytes) {
  if (!vba) return bytes;
  const zip = await (await zipLib()).loadAsync(bytes);
  for (const [k, v] of Object.entries(vba.parts)) zip.file(k, v);
  const rp = 'word/_rels/document.xml.rels'; let rels = await zip.file(rp).async('string');
  if (!rels.includes(VBA_REL)) rels = rels.replace('</Relationships>', `<Relationship Id="rIdVba1" Type="${VBA_REL}" Target="${vba.target}"/></Relationships>`);
  zip.file(rp, rels);
  let ct = await zip.file('[Content_Types].xml').async('string');
  for (const x of vba.cts) { const key = (x.match(/(?:Extension|PartName)="([^"]+)"/) || [])[0]; if (key && !ct.includes(key)) ct = ct.replace('</Types>', x.replace(/\/?>$/, '/>') + '</Types>'); }
  zip.file('[Content_Types].xml', ct);
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

/* =================== Γραμμή γρήγορης πρόσβασης =================== */
const QAT_COMMON = [['newDoc', 'Νέο'], ['openDoc', 'Άνοιγμα'], ['save', 'Αποθήκευση'], ['emailDoc', 'Αποστολή με email'], ['quickPrint', 'Γρήγορη εκτύπωση'], ['print', 'Προεπισκόπηση εκτύπωσης'], ['spell', 'Ορθογραφία και γραμματική'], ['undo', 'Αναίρεση'], ['redo', 'Επανάληψη'], ['drawTable', 'Σχεδίαση πίνακα'], ['readAloud', 'Ανάγνωση φωναχτά']];
function ribbonCommands() {
  const seen = new Map();
  for (const b of $$('.ribbon [data-cmd], .menu [data-cmd]')) { const c = b.dataset.cmd; if (seen.has(c) || /Menu$|^qat/.test(c)) continue; const l = (b.title || b.querySelector('span')?.textContent || b.textContent || '').replace(/\s+/g, ' ').trim(); if (!l || l.length > 60) continue; seen.set(c, { cmd: c, label: l, svg: b.querySelector('svg')?.outerHTML || '' }); }
  for (const [c, l] of QAT_COMMON) if (!seen.has(c)) seen.set(c, { cmd: c, label: l, svg: '' });
  return [...seen.values()].sort((a, b) => a.label.localeCompare(b.label, 'el'));
}
const QAT_ICON = { newDoc: 'file-plus', openDoc: 'folder-open', emailDoc: 'mail', quickPrint: 'printer', spell: 'spell-check', drawTable: 'table', readAloud: 'volume-2' };
function renderQat() {
  const q = $('.quick'); if (!q) return; $$('.quick .qat-user').forEach((b) => b.remove());
  const list = store.get('qatCmds', []); const all = new Map(ribbonCommands().map((x) => [x.cmd, x])); const dd = $('#qatDD');
  for (const c of list) {
    const info = all.get(c) || { cmd: c, label: c, svg: '' }; const b = document.createElement('button'); b.className = 'qbtn qat-user'; b.dataset.cmd = c; b.title = info.label;
    b.innerHTML = (info.svg || `<i data-lucide="${QAT_ICON[c] || 'circle-dot'}"></i>`) + (store.get('qatLabels', false) ? `<span class="qat-lbl">${escHtml(info.label)}</span>` : '');
    b.addEventListener('mousedown', (e) => e.preventDefault()); q.insertBefore(b, dd);
  }
  document.body.classList.toggle('qat-labels', !!store.get('qatLabels', false));
  placeQat(); icons();
}
function placeQat() {
  const q = $('.quick'); if (!q) return; const below = store.get('qatBelow', false);
  let bar = $('#qatBar'); if (below && !bar) { bar = document.createElement('div'); bar.id = 'qatBar'; bar.className = 'qat-bar'; $('.ribbon')?.after(bar); }
  if (below) bar.appendChild(q); else if (bar) { $('.titlebar .brand')?.parentElement?.insertBefore(q, $('.titlebar .doc-title')); bar.remove(); }
  document.body.classList.toggle('qat-below', below);
}
async function qatDialog() {
  closeMenus(); const all = ribbonCommands(); let sel = [...store.get('qatCmds', [])];
  const r = await dialog('Προσαρμογή γραμμής γρήγορης πρόσβασης', `<div class="qat-dlg"><div><label>Επιλογή εντολών</label><input type="search" id="qdQ" placeholder="Αναζήτηση εντολής…"><select id="qdAll" size="14" style="width:100%"></select></div>
    <div class="qat-mid"><button type="button" class="pill sm" id="qdAdd">Προσθήκη »</button><button type="button" class="pill sm" id="qdDel">« Κατάργηση</button></div>
    <div><label>Γραμμή γρήγορης πρόσβασης</label><select id="qdSel" size="14" style="width:100%"></select><div class="ms-row"><button type="button" class="pill sm" id="qdUp">▲</button><button type="button" class="pill sm" id="qdDown">▼</button><button type="button" class="pill sm" id="qdReset">Επαναφορά</button></div></div></div>
    <label class="tg"><input type="checkbox" id="qdBelow" ${store.get('qatBelow', false) ? 'checked' : ''}> Εμφάνιση κάτω από την κορδέλα</label>
    <label class="tg"><input type="checkbox" id="qdLabels" ${store.get('qatLabels', false) ? 'checked' : ''}> Εμφάνιση ετικετών εντολών</label>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => {
    const g = (id) => d.querySelector('#' + id); const name = (c) => all.find((x) => x.cmd === c)?.label || c;
    const drawAll = () => { const q = g('qdQ').value.trim().toLowerCase(); g('qdAll').innerHTML = all.filter((x) => !q || x.label.toLowerCase().includes(q)).map((x) => `<option value="${x.cmd}">${escHtml(x.label)}</option>`).join(''); };
    const drawSel = (keep) => { g('qdSel').innerHTML = sel.map((c) => `<option value="${c}">${escHtml(name(c))}</option>`).join(''); if (keep != null) g('qdSel').selectedIndex = keep; };
    g('qdQ').oninput = drawAll; g('qdAdd').onclick = () => { const c = g('qdAll').value; if (c && !sel.includes(c)) { sel.push(c); drawSel(sel.length - 1); } }; g('qdAll').ondblclick = g('qdAdd').onclick;
    g('qdDel').onclick = () => { const i = g('qdSel').selectedIndex; if (i >= 0) { sel.splice(i, 1); drawSel(Math.min(i, sel.length - 1)); } };
    g('qdUp').onclick = () => { const i = g('qdSel').selectedIndex; if (i > 0) { [sel[i - 1], sel[i]] = [sel[i], sel[i - 1]]; drawSel(i - 1); } };
    g('qdDown').onclick = () => { const i = g('qdSel').selectedIndex; if (i >= 0 && i < sel.length - 1) { [sel[i + 1], sel[i]] = [sel[i], sel[i + 1]]; drawSel(i + 1); } };
    g('qdReset').onclick = () => { sel = []; drawSel(); };
    drawAll(); drawSel();
  });
  if (r !== 'ok') return;
  store.set('qatCmds', sel); store.set('qatBelow', $('#qdBelow').checked); store.set('qatLabels', $('#qdLabels').checked); renderQat();
}
function qatMenu() {
  const q = $('.quick'); if (!q) return;
  q.insertAdjacentHTML('beforeend', `<div class="dropdown qdd" id="qatDD"><button class="qbtn qarrow" data-cmd="qatMenu" title="Προσαρμογή γραμμής γρήγορης πρόσβασης"><i data-lucide="chevron-down" class="mini"></i></button><div class="menu" id="qatMenuList"></div></div>`);
  commands.qatMenu = () => {
    const sel = store.get('qatCmds', []);
    $('#qatMenuList').innerHTML = `<div class="menu-h">Προσαρμογή γραμμής γρήγορης πρόσβασης</div>${QAT_COMMON.filter(([c]) => !['save', 'undo', 'redo'].includes(c)).map(([c, l]) => `<button data-qatt="${c}">${sel.includes(c) ? '✓ ' : '<span style="display:inline-block;width:1em"></span> '}${l}</button>`).join('')}<hr><button data-qatt="__more">Περισσότερες εντολές…</button><button data-qatt="__below">${store.get('qatBelow', false) ? 'Εμφάνιση πάνω από την κορδέλα' : 'Εμφάνιση κάτω από την κορδέλα'}</button>`;
    toggleMenu('#qatMenuList');
  };
  $('#qatMenuList').addEventListener('click', (e) => {
    const b = e.target.closest('[data-qatt]'); if (!b) return; closeMenus(); const c = b.dataset.qatt;
    if (c === '__more') return qatDialog(); if (c === '__below') { store.set('qatBelow', !store.get('qatBelow', false)); return renderQat(); }
    const s = store.get('qatCmds', []); store.set('qatCmds', s.includes(c) ? s.filter((x) => x !== c) : [...s, c]); renderQat();
  });
  // δεξί κλικ σε κουμπί της κορδέλας → προσθήκη στη γραμμή γρήγορης πρόσβασης
  document.addEventListener('contextmenu', (e) => {
    const b = e.target.closest('.ribbon [data-cmd], .quick .qat-user'); if (!b) return; e.preventDefault(); const c = b.dataset.cmd; const inQ = store.get('qatCmds', []).includes(c);
    const m = document.createElement('div'); m.className = 'cc-menu'; m.innerHTML = `<button data-a="t">${inQ ? 'Κατάργηση από τη γραμμή γρήγορης πρόσβασης' : 'Προσθήκη στη γραμμή γρήγορης πρόσβασης'}</button><button data-a="c">Προσαρμογή γραμμής γρήγορης πρόσβασης…</button><button data-a="b">${store.get('qatBelow', false) ? 'Εμφάνιση πάνω από την κορδέλα' : 'Εμφάνιση κάτω από την κορδέλα'}</button>`;
    Object.assign(m.style, { left: e.clientX + 'px', top: e.clientY + 'px', display: 'flex' }); document.body.appendChild(m);
    m.onmousedown = (ev) => { const a = ev.target.closest('[data-a]')?.dataset.a; m.remove(); const s = store.get('qatCmds', []); if (a === 't') { store.set('qatCmds', inQ ? s.filter((x) => x !== c) : [...s, c]); renderQat(); } if (a === 'c') qatDialog(); if (a === 'b') { store.set('qatBelow', !store.get('qatBelow', false)); renderQat(); } };
    setTimeout(() => document.addEventListener('mousedown', function c2(ev) { if (!m.contains(ev.target)) { m.remove(); document.removeEventListener('mousedown', c2); } }), 0);
  });
  Object.assign(commands, { qatCustomize: qatDialog, newDoc: commands.newDoc || (() => import('./file.js').then((f) => f.newDoc())), openDoc: commands.openDoc || (() => import('./file.js').then((f) => f.openDoc())), quickPrint: commands.quickPrint || commands.printSystem || commands.print, emailDoc: commands.emailDoc || commands.sendMail || commands.share });
  renderQat();
}

/* =================== συντομεύσεις =================== */
function blocksInSel() { const out = []; const { from, to } = editor.state.selection; editor.state.doc.nodesBetween(from, to, (n, pos) => { if (n.isTextblock) { out.push({ n, pos }); return false; } return true; }); return out; }
function setParaAttrs(fn) { const tr = editor.state.tr; for (const { n, pos } of blocksInSel()) { const a = fn(n.attrs); if (a) tr.setNodeMarkup(pos, undefined, { ...n.attrs, ...a }); } editor.view.dispatch(tr); }
function shortcuts() {
  window.addEventListener('keydown', (e) => {
    if ($('#dlg')?.open || !editor.view.hasFocus()) return; const mod = e.ctrlKey || e.metaKey; const c = e.code; let fn = null;
    if (e.key === 'F3' && e.shiftKey && !mod && !e.altKey) fn = () => { const { from, to, empty } = editor.state.selection; if (empty) return; const t = editor.state.doc.textBetween(from, to); const up = t.toLocaleUpperCase('el-GR'); const lo = t.toLocaleLowerCase('el-GR'); changeCase(editor, t === lo ? 'upper' : t === up ? 'title' : 'lower'); };
    if (mod && !e.altKey && !e.shiftKey && c === 'KeyQ') fn = () => setParaAttrs(() => ({ textAlign: null, lineHeight: null, indent: 0, indentRight: null, firstLine: null, spaceBefore: null, spaceAfter: null, shading: null, lineRule: null, contextual: null, pBorder: null }));
    if (mod && !e.altKey && c === 'KeyM') fn = () => setParaAttrs((a) => ({ indent: Math.max(0, Math.min(10, (a.indent || 0) + (e.shiftKey ? -1 : 1))) }));
    if (mod && !e.altKey && c === 'KeyT') fn = () => setParaAttrs((a) => { const lv = Math.max(0, Math.min(10, (a.indent || 0) + (e.shiftKey ? -1 : 1))); return { indent: lv, firstLine: lv ? -36 : null }; });
    if (mod && !e.altKey && !e.shiftKey && ['Digit1', 'Digit2', 'Digit5'].includes(c)) fn = () => ch().setLineHeight({ Digit1: '1', Digit2: '2', Digit5: '1.5' }[c]).run();
    if (mod && e.altKey && !e.shiftKey && c === 'KeyF') fn = () => commands.footnote?.();
    if (mod && e.altKey && !e.shiftKey && c === 'KeyD') fn = () => commands.endnote?.();
    if (!mod && e.altKey && e.shiftKey && c === 'KeyX') fn = () => commands.markEntry?.();
    if (!mod && e.altKey && e.shiftKey && c === 'KeyO') fn = () => commands.markCitation?.() || commands.markTocEntry?.();
    if (!fn) return; e.preventDefault(); e.stopImmediatePropagation(); fn();
  }, true);
}

/* =================== προεπιλογές τύπου Normal.dotm =================== */
function normalDefaults() {
  commands.setAsDefaultPage = async () => {
    const r = await dialog('Ορισμός ως προεπιλογής', '<p>Να εφαρμόζονται το μέγεθος χαρτιού, ο προσανατολισμός και τα περιθώρια αυτού του εγγράφου σε <b>όλα τα νέα έγγραφα</b> (πρότυπο Normal);</p>', [{ label: 'Όχι', value: 'cancel' }, { label: 'Ναι', value: 'ok', primary: true }]);
    if (r !== 'ok') return; const p = state.page; store.set('defaultPageSetup', { size: p.size, orientation: p.orientation, margins: p.margins, custom: p.custom, paperW: p.paperW, paperH: p.paperH }); toast('Οι ρυθμίσεις σελίδας θα χρησιμοποιούνται στα νέα έγγραφα.');
  };
  commands.setAsDefaultStyles = async () => {
    const r = await dialog('Ορισμός ως προεπιλογής', '<p>Να αποθηκευτούν τα στυλ, το σύνολο στυλ και το θέμα αυτού του εγγράφου ως προεπιλογή για τα νέα έγγραφα;</p>', [{ label: 'Όχι', value: 'cancel' }, { label: 'Ναι', value: 'ok', primary: true }]);
    if (r !== 'ok') return; store.set('defaultStyles', state.page.styles || {}); store.set('defaultDesign', state.page.design || {}); toast('Τα στυλ έγιναν προεπιλογή για τα νέα έγγραφα.');
  };
  commands.resetNormal = async () => { const r = await dialog('Επαναφορά προτύπου Normal', '<p>Να επανέλθουν οι αρχικές ρυθμίσεις σελίδας, γραμματοσειράς και στυλ για τα νέα έγγραφα;</p>', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Επαναφορά', value: 'ok', primary: true }]); if (r !== 'ok') return; for (const k of ['defaultPageSetup', 'defaultStyles', 'defaultDesign', 'defaultFont', 'defaultSize']) store.set(k, null); toast('Το πρότυπο Normal επανήλθε.'); };
  // κουμπιά στους διαλόγους
  new MutationObserver(() => {
    const d = $('#dlg'); if (!d?.open) return; const t = $('#dlgTitle')?.textContent || ''; const acts = $('#dlgActions'); if (!acts || acts.querySelector('.b6-def')) return;
    if (/Διαμόρφωση σελίδας|Ρυθμίσεις σελίδας|Περιθώρια/.test(t)) acts.insertAdjacentHTML('afterbegin', '<button type="button" class="pill b6-def" style="margin-right:auto">Ορισμός ως προεπιλογής</button>');
    acts.querySelector('.b6-def')?.addEventListener('click', () => { d.close('cancel'); setTimeout(() => commands.setAsDefaultPage(), 50); });
  }).observe($('#dlg'), { attributes: true, attributeFilter: ['open'] });
}

/* =================== ανάκτηση (IndexedDB) =================== */
const DB = 'doc-recovery';
const idb0 = () => new Promise((res, rej) => { const r = indexedDB.open(DB, 1); r.onupgradeneeded = () => r.result.createObjectStore('drafts', { keyPath: 'id' }); r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); });
let migrated = null;
const idb = () => (migrated ||= import('../core/migrate.js').then((m) => m.migrateDb(idb0))).then(idb0);
async function tx(mode, fn) { const db = await idb(); return new Promise((res, rej) => { const t = db.transaction('drafts', mode); const st = t.objectStore('drafts'); const out = fn(st); t.oncomplete = () => res(out?.result ?? out); t.onerror = () => rej(t.error); }); }
const session = Date.now().toString(36);
let lastSaved = 0; let changedSince = false;
async function snapshot(reason = 'auto') {
  if (!editor || editor.isEmpty) return;
  const id = (state.path || state.name || 'Χωρίς τίτλο') + '|' + session;
  await tx('readwrite', (st) => st.put({ id, name: state.name || 'Χωρίς τίτλο', path: state.path || null, html: editor.getHTML(), page: JSON.parse(JSON.stringify(state.page || {})), at: Date.now(), reason, words: editor.storage.characterCount?.words?.() || 0 }));
  // κρατάμε τα 25 πιο πρόσφατα
  const all = await listDrafts(); for (const d of all.slice(25)) await tx('readwrite', (st) => st.delete(d.id));
  lastSaved = Date.now(); changedSince = false;
}
export async function listDrafts() { const all = await tx('readonly', (st) => st.getAll()); return (all || []).sort((a, b) => b.at - a.at); }
async function recoverDialog() {
  closeMenus(); let list = []; try { list = await listDrafts(); } catch { /* */ }
  const r = await dialog('Ανάκτηση μη αποθηκευμένων εγγράφων', list.length ? `<p class="muted small">Αντίγραφα που κράτησε το DOC κατά την επεξεργασία (τα 25 πιο πρόσφατα).</p><div class="rec-list">${list.map((d, i) => `<label class="rec-item"><input type="radio" name="recI" value="${i}" ${i ? '' : 'checked'}><div><b>${escHtml(d.name)}</b><small>${fmtDate(d.at)}${d.reason === 'close' ? ' · κατά το κλείσιμο' : ''}${d.path ? ' · ' + escHtml(d.path) : ''}</small><div class="muted small rec-prev">${escHtml((d.html || '').replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 140))}</div></div></label>`).join('')}</div>` : '<p>Δεν υπάρχουν αντίγραφα ανάκτησης.</p>', list.length ? [{ label: 'Διαγραφή όλων', value: 'clear', danger: true }, { label: 'Άκυρο', value: 'cancel' }, { label: 'Άνοιγμα', value: 'ok', primary: true }] : [{ label: 'OK', value: 'cancel' }]);
  if (r === 'clear') { await tx('readwrite', (st) => st.clear()); return toast('Τα αντίγραφα ανάκτησης διαγράφηκαν.'); }
  if (r !== 'ok') return; const d = list[+$('[name="recI"]:checked')?.value || 0]; if (!d) return;
  const F = await import('./file.js'); if (!(await F.confirmDiscard())) return;
  const U = await import('../app/ui.js'); U.setDirty(false); await F.newDoc(); editor.commands.setContent(d.html); if (d.page) Object.assign(state.page, d.page); (await import('./page.js')).applyPage?.();
  const { setDocName, setDirty } = await import('../app/ui.js'); setDocName(d.name.replace(/(\.[^.]+)?$/, ' (Ανακτημένο)$1'), null); setDirty(true);
  toast('Το έγγραφο ανακτήθηκε. Αποθήκευσέ το για να το κρατήσεις.');
}
function recovery() {
  editor.on('update', () => { changedSince = true; });
  setInterval(() => { const min = +store.get('recoveryMin', 2) || 2; if (store.get('recovery', true) && state.dirty && changedSince && Date.now() - lastSaved > min * 60000) snapshot().catch(() => {}); }, 15000);
  window.addEventListener('beforeunload', () => { if (store.get('keepLastUnsaved', true) && state.dirty) snapshot('close').catch(() => {}); });
  window.addEventListener('doc-saved', () => { changedSince = false; lastSaved = Date.now(); });
  commands.recoverUnsaved = recoverDialog;
  const sec = $('[data-opt-page="save"]');
  sec?.insertAdjacentHTML('beforeend', `<div class="setting"><div><b>Αποθήκευση πληροφοριών αυτόματης ανάκτησης κάθε</b><small>λεπτά</small></div><input type="number" id="recMin" min="1" max="120" value="${store.get('recoveryMin', 2)}" style="width:70px"></div><div class="setting"><div><b>Διατήρηση της τελευταίας έκδοσης αν κλείσω χωρίς αποθήκευση</b></div><label class="switch"><input type="checkbox" id="recKeep" ${store.get('keepLastUnsaved', true) ? 'checked' : ''}><span></span></label></div><div class="setting"><div><b>Μη αποθηκευμένα έγγραφα</b></div><button class="pill sm" data-cmd="recoverUnsaved">Ανάκτηση…</button></div>`);
  $('#recMin')?.addEventListener('change', (e) => store.set('recoveryMin', Math.max(1, +e.target.value || 2)));
  $('#recKeep')?.addEventListener('change', (e) => store.set('keepLastUnsaved', e.target.checked));
  // σύνδεσμος στη σελίδα «Άνοιγμα» / «Πληροφορίες»
  const where = $('[data-bs-page="open"]') || $('#bsOpen') || $('[data-bs="open"]');
  where?.insertAdjacentHTML('beforeend', '<button class="pill sm rec-link" data-cmd="recoverUnsaved">Ανάκτηση μη αποθηκευμένων εγγράφων</button>');
}

export function init() {
  window.addEventListener('doc-opened', (e) => { vbaPromise = captureVba(e.detail?.data, e.detail?.name); });
  window.addEventListener('doc-new', () => { vba = null; });
  qatMenu(); shortcuts(); normalDefaults(); recovery();
  Object.assign(commands, { pdfOptions });
  void lastPdfOpts;
}
