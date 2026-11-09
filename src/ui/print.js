// Εκτύπωση: σελίδα προεπισκόπησης στο Αρχείο (όπως το Αρχείο → Εκτύπωση του Word) και άνοιγμα του παραθύρου εκτύπωσης.
import { printWysiwyg } from '../editor/pagelayout.js';
import { $, $$, commands, escHtml, state, store, PAGE_SIZES } from '../app/context.js';
import { editor } from '../app/editor.js';
import { dialog, toast } from '../app/ui.js';
import { icons } from '../core/icons.js';
import { listChanges } from '../editor/track-changes.js';
import { listComments } from '../editor/comments.js';
import { markPrinted } from './properties.js';
import { pageCount } from './home.js';
import { changeLayout, pageDims } from './page.js';
import { closeBackstage, openBackstage } from './file.js';
import * as P from '../core/platform.js';

const GAP = 28;
let cur = 1; let scale = 0.6;

/** Προετοιμασία εκτύπωσης: ενημέρωση πεδίων, πρόχειρη ποιότητα, κωδικοί πεδίων. Επιστρέφει συνάρτηση επαναφοράς. */
function prepare() {
  markPrinted();
  if (store.get('printUpdateFields', true)) editor.view.dispatch(editor.state.tr.setMeta('fieldsRefresh', true).setMeta('addToHistory', false));
  const B = document.body.classList;
  B.toggle('print-draft', !!store.get('printDraft', false));
  B.toggle('print-field-codes', !!store.get('printFieldCodes', false));
  // εκτύπωση όπως στην οθόνη (υποσημειώσεις στη σελίδα, κεφαλίδες ανά ενότητα, αρίθμηση) — εκτός αν ζητήθηκε η παλιά ροή
  const undoWys = store.get('printWysiwyg', true) && !B.contains('web-layout') ? printWysiwyg(editor) : null;
  return () => { B.remove('print-draft', 'print-field-codes', 'print-alt'); undoWys?.(); };
}

/** Ανοίγει το παράθυρο εκτύπωσης του συστήματος (Windows: επιλογή εκτυπωτή, αντιγράφων, σελίδων). */
export async function printNow() {
  const opts = readOpts();
  if (['props', 'markup', 'styles', 'autotext', 'keys'].includes(opts.what)) return printInfo(opts.what);
  if (needsPipeline(opts)) return printAdvanced(opts);
  closeBackstage();
  const restore = prepare();
  await new Promise((r) => setTimeout(r, 150));
  try {
    if (P.isDesktop) {
      try { const { invoke } = await import('@tauri-apps/api/core'); await invoke('print_system'); return; } catch { /* παλαιότερο WebView2 */ }
    }
    window.print();
  } finally { setTimeout(restore, 1500); }
}

/* ---------- Επιλογές εκτύπωσης ---------- */
function readOpts() {
  const v = (id, d) => ($(id) ? $(id).value : d);
  return {
    what: v('#prWhat', 'all'), range: v('#prRange', ''), copies: Math.max(1, +v('#prCopies', 1) || 1), collate: $('#prCollate')?.checked ?? true,
    sides: v('#prSides', 'single'), nup: +v('#prNup', 1) || 1, scale: v('#prScale', '') || (store.get('printScaleA4', true) ? '' : ''),
    reverse: !!store.get('printReverse', false),
  };
}
const needsPipeline = (o) => o.what !== 'all' || o.sides !== 'single' || o.nup > 1 || o.scale || o.reverse || o.copies > 1;
const SIZES_PT = { A4: [595.28, 841.89], A3: [841.89, 1190.55], A5: [419.53, 595.28], Letter: [612, 792], Legal: [612, 1008], B5: [498.9, 708.66], Executive: [522, 756] };

/** Σελίδες από κείμενο τύπου «1-3, 5, 8». */
function parseRange(text, total) {
  const out = [];
  for (const part of String(text).split(/[,;]/)) {
    const m = part.trim().match(/^(\d+)\s*(?:-\s*(\d+))?$/); if (!m) continue;
    const a = +m[1]; const b = m[2] ? +m[2] : a;
    for (let i = Math.min(a, b); i <= Math.max(a, b); i++) if (i >= 1 && i <= total) out.push(i - 1);
  }
  return out;
}

/** Εκτύπωση για προχωρημένους: PDF της εφαρμογής → επιλογή/αναδιάταξη σελίδων → εκτύπωση. */
async function printAdvanced(o) {
  if (!P.isDesktop) {
    toast('Οι επιλογές αυτές (μονές/ζυγές, σελίδες ανά φύλλο, φυλλάδιο κ.ά.) λειτουργούν στην εφαρμογή Windows. Ανοίγει το απλό παράθυρο εκτύπωσης.');
    closeBackstage(); const restore = prepare(); setTimeout(() => { window.print(); setTimeout(restore, 1500); }, 150); return;
  }
  closeBackstage();
  const restore = prepare();
  const busy = toastBusy('Προετοιμασία εκτύπωσης…');
  try {
    const { invoke } = await import('@tauri-apps/api/core');
    const dir = await invoke('temp_dir'); const sep = dir.includes('\\') ? '\\' : '/';
    const src = `${dir}${sep}print-${Date.now()}.pdf`;
    await new Promise((r) => setTimeout(r, 200));
    await invoke('print_to_pdf', { path: src });
    restore();
    const bytes = new Uint8Array(await invoke('read_file', { path: src }));
    const { PDFDocument } = await import('pdf-lib');
    const pdf = await PDFDocument.load(bytes);
    const total = pdf.getPageCount();
    let idx = [...Array(total).keys()];
    if (o.what === 'current') idx = [Math.min(total - 1, Math.max(0, currentPageIndex()))];
    else if (o.what === 'range') idx = parseRange(o.range, total);
    else if (o.what === 'odd') idx = idx.filter((i) => i % 2 === 0);
    else if (o.what === 'even') idx = idx.filter((i) => i % 2 === 1);
    if (!idx.length) { busy(); return toast('Δεν υπάρχουν σελίδες για εκτύπωση με αυτή την επιλογή.', null, true); }
    const build = async (pages) => {
      let list = [...pages];
      if (o.reverse) list.reverse();
      let out;
      if (o.sides === 'booklet') out = await booklet(pdf, list, o);
      else if (o.nup > 1) out = await nUp(pdf, list, o);
      else if (o.scale) out = await scaled(pdf, list, o);
      else { out = await PDFDocument.create(); (await out.copyPages(pdf, list)).forEach((p) => out.addPage(p)); }
      if (o.copies > 1) {
        const n = out.getPageCount(); const base = await PDFDocument.load(await out.save());
        const order = o.collate ? Array.from({ length: o.copies }, () => [...Array(n).keys()]).flat() : [...Array(n).keys()].flatMap((i) => Array(o.copies).fill(i));
        out = await PDFDocument.create(); (await out.copyPages(base, order)).forEach((p) => out.addPage(p));
      }
      return out.save();
    };
    busy();
    if (o.sides === 'manual') {
      // χειροκίνητη διπλή όψη: πρώτα οι μονές, μετά (αφού γυρίσεις τα φύλλα) οι ζυγές
      const odd = idx.filter((_, k) => k % 2 === 0); const even = idx.filter((_, k) => k % 2 === 1);
      await showPdf(await build(odd), 'Βήμα 1 από 2: εκτύπωση της πρώτης όψης');
      if (even.length) {
        const r = await dialog('Χειροκίνητη εκτύπωση διπλής όψης', '<p>Όταν τελειώσει η εκτύπωση, πάρε τα φύλλα, <b>γύρισέ τα</b> και βάλε τα ξανά στον δίσκο του εκτυπωτή. Μετά πάτα OK για να τυπωθεί η πίσω όψη.</p>', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
        if (r === 'ok') await showPdf(await build(o.reverse ? even : [...even].reverse()), 'Βήμα 2 από 2: εκτύπωση της πίσω όψης');
      }
    } else await showPdf(await build(idx), 'Προεπισκόπηση εκτύπωσης');
  } catch (e) {
    busy(); restore(); console.error(e);
    toast('Η προετοιμασία της εκτύπωσης απέτυχε: ' + escHtml(String(e.message || e)) + '. Ανοίγει το απλό παράθυρο εκτύπωσης.', null, true);
    window.print();
  }
}
function toastBusy(msg) { const t = document.createElement('div'); t.className = 'toast'; t.innerHTML = `<div>${msg}</div>`; $('#toasts').appendChild(t); return () => t.remove(); }
function currentPageIndex() { const m = /Σελίδα (\d+)/.exec($('#stPages')?.textContent || ''); return m ? +m[1] - 1 : 0; }
function sheetSize(o, srcPage, landscape) {
  const [w, h] = o.scale ? SIZES_PT[o.scale] : [srcPage.getWidth(), srcPage.getHeight()];
  const pw = Math.min(w, h); const ph = Math.max(w, h);
  return landscape ? [ph, pw] : [pw, ph];
}
async function scaled(pdf, list, o) {
  const { PDFDocument } = await import('pdf-lib');
  const out = await PDFDocument.create(); const emb = await out.embedPdf(pdf, list);
  emb.forEach((e, k) => {
    const src = pdf.getPage(list[k]); const land = src.getWidth() > src.getHeight();
    const [W, H] = sheetSize(o, src, land); const p = out.addPage([W, H]);
    const s = Math.min(W / e.width, H / e.height); p.drawPage(e, { x: (W - e.width * s) / 2, y: (H - e.height * s) / 2, width: e.width * s, height: e.height * s });
  });
  return out;
}
async function nUp(pdf, list, o) {
  const { PDFDocument } = await import('pdf-lib');
  const out = await PDFDocument.create(); const emb = await out.embedPdf(pdf, list);
  const src = pdf.getPage(list[0]); const portrait = src.getHeight() >= src.getWidth();
  const grid = { 2: [2, 1, true], 4: [2, 2, false], 6: [3, 2, true], 8: [4, 2, true], 16: [4, 4, false] }[o.nup];
  const [cols, rows, landSheet] = grid; const land = portrait ? landSheet : !landSheet;
  const [W, H] = sheetSize(o, src, land); const m = 18; const cw = (W - 2 * m) / (portrait ? cols : rows); const chh = (H - 2 * m) / (portrait ? rows : cols);
  const c = portrait ? cols : rows; const r = portrait ? rows : cols;
  for (let i = 0; i < emb.length; i += o.nup) {
    const p = out.addPage([W, H]);
    emb.slice(i, i + o.nup).forEach((e, k) => {
      const col = k % c; const row = Math.floor(k / c);
      const s = Math.min((cw - 8) / e.width, (chh - 8) / e.height); const w = e.width * s; const h = e.height * s;
      p.drawPage(e, { x: m + col * cw + (cw - w) / 2, y: H - m - (row + 1) * chh + (chh - h) / 2, width: w, height: h });
    });
    void r;
  }
  return out;
}
async function booklet(pdf, list, o) {
  const { PDFDocument } = await import('pdf-lib');
  const out = await PDFDocument.create(); const emb = await out.embedPdf(pdf, list);
  const n = Math.ceil(emb.length / 4) * 4; const src = pdf.getPage(list[0]);
  const [W, H] = sheetSize(o, src, true);
  const put = (p, e, left) => { if (!e) return; const half = W / 2; const s = Math.min((half - 24) / e.width, (H - 24) / e.height); const w = e.width * s; const h = e.height * s; p.drawPage(e, { x: (left ? 0 : half) + (half - w) / 2, y: (H - h) / 2, width: w, height: h }); };
  for (let i = 0; i < n / 2; i += 2) {
    const front = out.addPage([W, H]); put(front, emb[n - 1 - i], true); put(front, emb[i], false);
    const back = out.addPage([W, H]); put(back, emb[i + 1], true); put(back, emb[n - 2 - i], false);
  }
  return out;
}

export const pdfTools = { nUp, booklet, scaled, parseRange };

/** Δείχνει το έτοιμο PDF μέσα στην εφαρμογή με κουμπί εκτύπωσης. */
function showPdf(bytes, title) {
  return new Promise((resolve) => {
    const url = URL.createObjectURL(new Blob([bytes], { type: 'application/pdf' }));
    const ov = document.createElement('div'); ov.className = 'pdf-overlay';
    ov.innerHTML = `<div class="pdf-bar"><b>${escHtml(title)}</b><span class="grow"></span><button class="pill primary" data-a="print"><i data-lucide="printer"></i> Εκτύπωση</button><button class="pill" data-a="open"><i data-lucide="external-link"></i> Άνοιγμα σε πρόγραμμα PDF</button><button class="pill" data-a="close">Κλείσιμο</button></div><iframe title="PDF"></iframe>`;
    document.body.appendChild(ov); icons();
    const fr = ov.querySelector('iframe'); fr.src = url;
    const done = () => { ov.remove(); URL.revokeObjectURL(url); resolve(); };
    ov.addEventListener('click', async (e) => {
      const a = e.target.closest('[data-a]')?.dataset.a; if (!a) return;
      if (a === 'close') done();
      else if (a === 'print') { try { fr.contentWindow.focus(); fr.contentWindow.print(); } catch { toast('Πάτα το κουμπί εκτύπωσης στη γραμμή του PDF.'); } }
      else if (a === 'open') {
        try {
          const { invoke } = await import('@tauri-apps/api/core'); const dir = await invoke('temp_dir'); const sep = dir.includes('\\') ? '\\' : '/';
          const path = `${dir}${sep}${state.name.replace(/\.[^.]+$/, '')}-εκτύπωση.pdf`;
          await invoke('write_file', bytes, { headers: { 'x-path': encodeURIComponent(path) } });
          const { openPath } = await import('@tauri-apps/plugin-opener'); await openPath(path);
        } catch (err) { toast(escHtml(String(err)), null, true); }
      }
    });
  });
}

/* ---------- Εκτύπωση πληροφοριών εγγράφου ---------- */
async function printInfo(what) {
  const p = state.page.props || {}; const s = state.page.stats || {}; const fmt = (ms) => (ms ? new Date(ms).toLocaleString('el-GR') : '—');
  let html = '';
  if (what === 'props') {
    const rows = [['Όνομα αρχείου', state.name], ['Θέση', state.path || '—'], ['Τίτλος', p.title], ['Θέμα', p.subject], ['Συντάκτης', p.author], ['Διαχειριστής', p.manager], ['Εταιρεία', p.company], ['Κατηγορία', p.category], ['Λέξεις-κλειδιά', p.keywords], ['Σχόλια', p.description],
      ['Δημιουργήθηκε', fmt(s.created)], ['Τροποποιήθηκε', fmt(s.modified)], ['Τελευταία αποθήκευση από', s.lastSavedBy], ['Αριθμός αναθεώρησης', s.revision], ['Συνολικός χρόνος επεξεργασίας', `${Math.round(s.editMinutes || 0)} λεπτά`],
      ['Σελίδες', pageCount()], ['Λέξεις', editor.storage.characterCount.words()], ['Χαρακτήρες', editor.storage.characterCount.characters()],
      ...(state.page.customProps || []).map((c) => [c.name, String(c.value)])];
    html = `<h1>Ιδιότητες εγγράφου</h1><table>${rows.map(([k, v]) => `<tr><th>${escHtml(k)}</th><td>${escHtml(v ?? '')}</td></tr>`).join('')}</table>`;
  } else if (what === 'markup') {
    const items = [...listChanges(editor.state.doc).map((c) => ({ ...c, label: c.type === 'insertion' ? 'Εισαγωγή' : 'Διαγραφή', text: editor.state.doc.textBetween(c.from, c.to, ' ') })), ...listComments(editor.state.doc).map((c) => ({ ...c, label: 'Σχόλιο', text: c.text, quote: editor.state.doc.textBetween(c.from, c.to, ' ') }))].sort((a, b) => a.from - b.from);
    html = `<h1>Λίστα σημάνσεων — ${escHtml(state.name)}</h1>${items.length ? `<table><tr><th>Τύπος</th><th>Συντάκτης</th><th>Ημερομηνία</th><th>Κείμενο</th></tr>${items.map((i) => `<tr><td>${i.label}</td><td>${escHtml(i.author || '')}</td><td>${escHtml(i.date ? new Date(i.date).toLocaleString('el-GR') : '')}</td><td>${escHtml(i.text)}${i.quote ? `<br><small>«${escHtml(i.quote)}»</small>` : ''}</td></tr>`).join('')}</table>` : '<p>Δεν υπάρχουν σημάνσεις.</p>'}`;
  } else if (what === 'styles') {
    const styles = $$('#stylesGallery .style-card').map((c) => c.textContent.trim());
    html = `<h1>Στυλ — ${escHtml(state.name)}</h1><table><tr><th>Στυλ</th><th>Περιγραφή</th></tr>${styles.map((n) => `<tr><td>${escHtml(n)}</td><td>Γραμματοσειρά σώματος: ${escHtml(state.page.design?.bodyFont || 'Calibri')}, ${state.page.design?.bodySize || 11} pt · Θέμα: ${escHtml(state.page.design?.theme || 'grafida')}</td></tr>`).join('')}</table>`;
  } else if (what === 'autotext') {
    const parts = store.get('quickParts', []);
    html = `<h1>Καταχωρήσεις Αυτόματου κειμένου / Γρήγορα τμήματα</h1>${parts.length ? parts.map((q) => `<h3>${escHtml(q.name)}</h3><div class="pa-box">${q.html}</div>`).join('') : '<p>Δεν υπάρχουν αποθηκευμένα τμήματα.</p>'}`;
  } else if (what === 'keys') {
    html = `<h1>Αντιστοιχίσεις πλήκτρων</h1>${$('.shortcuts') ? `<div class="shortcuts">${$('.shortcuts').innerHTML}</div>` : ''}`;
  }
  let box = $('#printAlt'); if (!box) { box = document.createElement('div'); box.id = 'printAlt'; document.body.appendChild(box); }
  box.innerHTML = html;
  closeBackstage(); const restore = prepare(); document.body.classList.add('print-alt');
  await new Promise((r) => setTimeout(r, 150));
  try {
    if (P.isDesktop) { try { const { invoke } = await import('@tauri-apps/api/core'); await invoke('print_system'); setTimeout(restore, 4000); return; } catch { /* */ } }
    window.print(); restore();
  } catch { restore(); }
}

/** Σχεδιάζει την προεπισκόπηση: αντίγραφο των σελίδων, σε κλίμακα ώστε να χωράει μία σελίδα. */
export function renderPreview() {
  const box = $('#pvPages'); const wrap = $('#pvScroll');
  if (!box || $('#backstage').hidden) return;
  const d = pageDims();
  scale = Math.max(0.2, Math.min(1, ((wrap.clientHeight - 40) / d.h) * (+$('#pvZoom').value / 100)));
  const clone = $('#page').cloneNode(true);
  clone.removeAttribute('id');
  clone.querySelectorAll('[contenteditable]').forEach((e) => e.setAttribute('contenteditable', 'false'));
  clone.querySelectorAll('[id]').forEach((e) => e.removeAttribute('id'));
  clone.classList.add('pv-clone');
  box.replaceChildren(clone);
  box.style.width = d.w * scale + 'px';
  box.style.height = clone.offsetHeight * scale + 'px';
  clone.style.transform = `scale(${scale})`;
  syncControls();
  goto(Math.min(cur, pageCount()));
}

function goto(n) {
  const total = pageCount();
  cur = Math.max(1, Math.min(total, n));
  $('#pvScroll').scrollTop = (cur - 1) * (pageDims().h + GAP) * scale;
  $('#pvInfo').textContent = `${cur} από ${total}`;
}

function syncControls() {
  $('#prSize').value = state.page.size; $('#prOrient').value = state.page.orientation;
  $('#prMargins').value = state.page.margins in { normal: 1, narrow: 1, moderate: 1, wide: 1 } ? state.page.margins : 'custom';
  $('#prBg').checked = store.get('printBg', true);
  $('#prDocTitle').textContent = state.name;
  $('#prSrcFirst').value = state.page.paperSrc?.first || ''; $('#prSrcOther').value = state.page.paperSrc?.other || '';
}

export function init() {
  $('#prSize').innerHTML = Object.keys(PAGE_SIZES).map((k) => `<option value="${k}">${k}</option>`).join('');
  const change = (key) => (e) => { if (e.target.value !== 'custom') changeLayout({ [key]: e.target.value }); setTimeout(renderPreview, 120); };
  $('#prSize').addEventListener('change', change('size'));
  $('#prOrient').addEventListener('change', change('orientation'));
  $('#prMargins').addEventListener('change', change('margins'));
  const TRAYS = [['', 'Προεπιλεγμένος δίσκος'], ['7', 'Αυτόματη επιλογή'], ['1', 'Επάνω δίσκος'], ['3', 'Μεσαίος δίσκος'], ['2', 'Κάτω δίσκος'], ['4', 'Χειροκίνητη τροφοδοσία'], ['5', 'Φάκελοι']];
  $$('.pr-src').forEach((sel) => { sel.innerHTML = TRAYS.map(([v, n]) => `<option value="${v}">${n}</option>`).join(''); });
  const setSrc = () => { state.page.paperSrc = { first: $('#prSrcFirst').value, other: $('#prSrcOther').value }; };
  $('#prSrcFirst').addEventListener('change', setSrc); $('#prSrcOther').addEventListener('change', setSrc);
  $('#prWhat').addEventListener('change', (e) => { $('#prRangeRow').hidden = e.target.value !== 'range'; });
  $('#prBg').addEventListener('change', (e) => { store.set('printBg', e.target.checked); document.body.classList.toggle('print-no-bg', !e.target.checked); });
  $('#pvZoom').addEventListener('input', renderPreview);
  $('#pvScroll').addEventListener('scroll', () => {
    const n = Math.floor($('#pvScroll').scrollTop / ((pageDims().h + GAP) * scale) + 0.5) + 1;
    $('#pvInfo').textContent = `${Math.min(n, pageCount())} από ${pageCount()}`; cur = n;
  }, { passive: true });
  window.addEventListener('resize', () => { if (!$('#backstage').hidden && !$('[data-bs-page="print"]').hidden) renderPreview(); });
  Object.assign(commands, {
    print: () => openBackstage('print'),
    printNow,
    pvPrev: () => goto(cur - 1), pvNext: () => goto(cur + 1),
  });
}
