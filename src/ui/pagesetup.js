// Διαμόρφωση σελίδας όπως στο Word: Περιθώρια (βιβλιοδεσία, πολλαπλές σελίδες), Χαρτί, Διάταξη (κεφαλίδες πρώτης/μονών-ζυγών,
// απόσταση κεφαλίδας/υποσέλιδου, κατακόρυφη στοίχιση, αριθμοί γραμμών, περιγράμματα), Πλέγμα εγγράφου.
import { $, $$, PAGE_SIZES, commands, escHtml, state } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, setDirty } from '../app/ui.js';
import { applyDesign } from './design.js';
import { pageCount } from './home.js';
import { applyPage, changeLayout, pageDims } from './page.js';

const cmv = (px) => +(px / (96 / 2.54)).toFixed(2);
const pxv = (c) => Math.round(Math.max(0, +c || 0) * (96 / 2.54));
export const setup = () => state.page.setup || (state.page.setup = {});

/** Κεφαλίδες/υποσέλιδα ανά σελίδα: πρώτη σελίδα, μονές/ζυγές (με τις εντολές της σελιδοποίησης). */
export function applyHeaderVariants(hfHtml) {
  const st = editor.storage.PaginationPlus; if (!st) return;
  const s = setup(); st.customHeader = {}; st.customFooter = {};
  if (!s.firstDiff && !s.oddEven) return;
  const total = pageCount() + 3;
  const H = (o) => [hfHtml(o?.left || ''), hfHtml(o?.right || '')];
  for (let p = 1; p <= total; p++) {
    let h = null; let f = null;
    if (p === 1 && s.firstDiff) { h = s.headerFirst || { left: '', right: '' }; f = s.footerFirst || { left: '', right: '' }; }
    else if (s.oddEven && p % 2 === 0) { h = s.headerEven || { left: '', right: '' }; f = s.footerEven || { left: '', right: '' }; }
    if (h) { const [l, r] = H(h); st.customHeader[p] = { headerLeft: l, headerRight: r }; }
    if (f) { const [l, r] = H(f); st.customFooter[p] = { footerLeft: l, footerRight: r }; }
  }
}

async function pageSetup(tab = 'margins') {
  closeMenus();
  const d = pageDims(); const s = setup();
  const r = await dialog('Διαμόρφωση σελίδας', `<div class="tabs-row">${[['margins', 'Περιθώρια'], ['paper', 'Χαρτί'], ['layout', 'Διάταξη'], ['grid', 'Πλέγμα εγγράφου']].map(([k, l]) => `<button type="button" data-pt="${k}" class="${k === tab ? 'on' : ''}">${l}</button>`).join('')}</div>
  <div data-pp="margins" ${tab === 'margins' ? '' : 'hidden'}>
    <div class="grid2"><div><label>Επάνω (cm)</label><input type="number" id="psT" step="0.1" min="0" max="15" value="${cmv(d.mt)}"></div><div><label>Κάτω (cm)</label><input type="number" id="psB" step="0.1" min="0" max="15" value="${cmv(d.mb)}"></div>
      <div><label id="psLl">Αριστερά (cm)</label><input type="number" id="psL" step="0.1" min="0" max="15" value="${cmv(d.ml - (d.gutterL || 0))}"></div><div><label id="psRl">Δεξιά (cm)</label><input type="number" id="psR" step="0.1" min="0" max="15" value="${cmv(d.mr)}"></div>
      <div><label>Βιβλιοδεσία (cm)</label><input type="number" id="psG" step="0.1" min="0" max="10" value="${s.gutter || 0}"></div><div><label>Θέση βιβλιοδεσίας</label><select id="psGP"><option value="left">Αριστερά</option><option value="top">Επάνω</option></select></div></div>
    <label>Προσανατολισμός</label><div class="ms-row"><label class="tg"><input type="radio" name="psO" value="portrait" ${state.page.orientation !== 'landscape' ? 'checked' : ''}> Κατακόρυφος</label><label class="tg"><input type="radio" name="psO" value="landscape" ${state.page.orientation === 'landscape' ? 'checked' : ''}> Οριζόντιος</label></div>
    <label>Σελίδες — Πολλαπλές σελίδες</label><select id="psMulti"><option value="">Κανονικό</option><option value="mirror">Κατοπτρικά περιθώρια</option><option value="twoOnOne">2 σελίδες ανά φύλλο</option><option value="bookFold">Δίπλωση βιβλίου</option></select>
  </div>
  <div data-pp="paper" ${tab === 'paper' ? '' : 'hidden'}>
    <div class="grid2"><div><label>Μέγεθος χαρτιού</label><select id="psS">${Object.keys(PAGE_SIZES).map((k) => `<option ${k === state.page.size ? 'selected' : ''}>${k}</option>`).join('')}</select></div><div></div>
      <div><label>Πλάτος (cm)</label><input type="number" id="psW" step="0.1" value="${cmv(d.w)}" disabled></div><div><label>Ύψος (cm)</label><input type="number" id="psHh" step="0.1" value="${cmv(d.h)}" disabled></div>
      <div><label>Πρώτη σελίδα — δίσκος</label><select id="psSrc1"><option value="">Προεπιλεγμένος δίσκος</option><option value="7">Αυτόματη επιλογή</option><option value="1">Επάνω δίσκος</option><option value="3">Μεσαίος δίσκος</option><option value="2">Κάτω δίσκος</option><option value="4">Χειροκίνητη τροφοδοσία</option><option value="5">Φάκελοι</option></select></div>
      <div><label>Υπόλοιπες σελίδες — δίσκος</label><select id="psSrc2"><option value="">Προεπιλεγμένος δίσκος</option><option value="7">Αυτόματη επιλογή</option><option value="1">Επάνω δίσκος</option><option value="3">Μεσαίος δίσκος</option><option value="2">Κάτω δίσκος</option><option value="4">Χειροκίνητη τροφοδοσία</option><option value="5">Φάκελοι</option></select></div></div>
  </div>
  <div data-pp="layout" ${tab === 'layout' ? '' : 'hidden'}>
    <label>Κεφαλίδες και υποσέλιδα</label><label class="tg"><input type="checkbox" id="psOE" ${s.oddEven ? 'checked' : ''}> Διαφορετικά σε μονές και ζυγές</label><label class="tg"><input type="checkbox" id="psFP" ${s.firstDiff ? 'checked' : ''}> Διαφορετικά στην πρώτη σελίδα</label>
    <div class="grid2"><div><label>Από την άκρη: Κεφαλίδα (cm)</label><input type="number" id="psHD" step="0.05" min="0" value="${s.headerDist ?? 1.25}"></div><div><label>Υποσέλιδο (cm)</label><input type="number" id="psFD" step="0.05" min="0" value="${s.footerDist ?? 1.25}"></div>
      <div><label>Κατακόρυφη στοίχιση σελίδας</label><select id="psVA"><option value="">Επάνω</option><option value="center">Στο κέντρο</option><option value="both">Πλήρης</option><option value="bottom">Κάτω</option></select></div><div></div></div>
    <div class="ms-row"><button type="button" class="pill sm" id="psLN">Αριθμοί γραμμών…</button><button type="button" class="pill sm" id="psBorders">Περιγράμματα…</button></div>
  </div>
  <div data-pp="grid" ${tab === 'grid' ? '' : 'hidden'}>
    <label>Πλέγμα</label><select id="psGrid"><option value="">Χωρίς πλέγμα</option><option value="lines">Καθορισμός μόνο του πλέγματος γραμμών</option><option value="linesChars">Καθορισμός πλέγματος γραμμών και χαρακτήρων</option></select>
    <div class="grid2"><div><label>Χαρακτήρες ανά γραμμή</label><input type="number" id="psCPL" min="1" max="120" value="${s.grid?.chars || 40}"></div><div><label>Γραμμές ανά σελίδα</label><input type="number" id="psLPP" min="1" max="120" value="${s.grid?.lines || 44}"></div></div>
    <p class="muted small">Το πλέγμα ρυθμίζει το διάστιχο ώστε κάθε σελίδα να έχει τον αριθμό γραμμών που όρισες (και την απόσταση χαρακτήρων για τους χαρακτήρες ανά γραμμή).</p>
  </div>
  <label>Εφαρμογή σε</label><select id="psApply"><option>Ολόκληρο το έγγραφο</option></select>`,
  [{ label: 'Ορισμός ως προεπιλογής', value: 'default' }, { label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (dl) => {
    dl.querySelectorAll('[data-pt]').forEach((b) => b.addEventListener('click', () => { dl.querySelectorAll('[data-pt]').forEach((x) => x.classList.toggle('on', x === b)); dl.querySelectorAll('[data-pp]').forEach((p) => { p.hidden = p.dataset.pp !== b.dataset.pt; }); }));
    dl.querySelector('#psGP').value = s.gutterPos || 'left'; dl.querySelector('#psMulti').value = s.multi || ''; dl.querySelector('#psVA').value = s.vAlign || ''; dl.querySelector('#psGrid').value = s.grid?.type || '';
    dl.querySelector('#psSrc1').value = state.page.paperSrc?.first || ''; dl.querySelector('#psSrc2').value = state.page.paperSrc?.other || '';
    const lab = () => { const mir = dl.querySelector('#psMulti').value === 'mirror'; dl.querySelector('#psLl').textContent = mir ? 'Εσωτερικό (cm)' : 'Αριστερά (cm)'; dl.querySelector('#psRl').textContent = mir ? 'Εξωτερικό (cm)' : 'Δεξιά (cm)'; };
    dl.querySelector('#psMulti').addEventListener('change', lab); lab();
    dl.querySelector('#psS').addEventListener('change', (e) => { const [w, h] = PAGE_SIZES[e.target.value] || []; if (w) { const land = dl.querySelector('input[name="psO"]:checked').value === 'landscape'; dl.querySelector('#psW').value = cmv(land ? h : w); dl.querySelector('#psHh').value = cmv(land ? w : h); } });
    dl.querySelector('#psLN').addEventListener('click', () => { dl.close('lineNumbers'); });
    dl.querySelector('#psBorders').addEventListener('click', () => { dl.close('borders'); });
  });
  if (r === 'cancel' || !r) return;
  const val = (id) => $(id)?.value;
  Object.assign(s, {
    gutter: Math.max(0, +val('#psG') || 0), gutterPos: val('#psGP'), multi: val('#psMulti') || null,
    oddEven: $('#psOE').checked, firstDiff: $('#psFP').checked, headerDist: Math.max(0, +val('#psHD') || 0), footerDist: Math.max(0, +val('#psFD') || 0),
    vAlign: val('#psVA') || null, grid: val('#psGrid') ? { type: val('#psGrid'), chars: +val('#psCPL') || 40, lines: +val('#psLPP') || 44 } : null,
  });
  state.page.paperSrc = (val('#psSrc1') || val('#psSrc2')) ? { first: val('#psSrc1'), other: val('#psSrc2') } : null;
  const o = document.querySelector('input[name="psO"]:checked')?.value || 'portrait';
  changeLayout({ margins: 'custom', custom: { t: pxv(val('#psT')), b: pxv(val('#psB')), l: pxv(val('#psL')), r: pxv(val('#psR')) }, orientation: o, size: val('#psS') });
  applyGrid(); setDirty(true);
  if (r === 'default') { const { store } = await import('../app/context.js'); store.set('defaultSetup', { ...s }); }
  if (r === 'lineNumbers') commands.lineNumbersDialog?.();
  if (r === 'borders') commands.pageBordersDialog?.();
}
/** Πλέγμα εγγράφου: γραμμές ανά σελίδα → διάστιχο, χαρακτήρες ανά γραμμή → απόσταση χαρακτήρων. */
export function applyGrid() {
  const g = setup().grid; const el = editor.view.dom;
  if (!g) { el.style.removeProperty('--grid-lh'); el.classList.remove('doc-grid'); el.style.removeProperty('--grid-ls'); return; }
  const d = pageDims(); const ch = d.h - d.mt - d.mb; const lh = ch / g.lines; el.style.setProperty('--grid-lh', lh.toFixed(2) + 'px'); el.classList.add('doc-grid');
  if (g.type === 'linesChars') { const cw = d.w - d.ml - d.mr; const fontPx = (state.page.design?.bodySize || 11) * 96 / 72; const natural = fontPx * 0.5; el.style.setProperty('--grid-ls', Math.max(-1, cw / g.chars - natural * 1.05).toFixed(2) + 'px'); } else el.style.removeProperty('--grid-ls');
}

/* ---------- Κεφαλίδα/υποσέλιδο: επιλογές πρώτης και μονών/ζυγών ---------- */
async function headerFooterOptions(kind = 'header') {
  closeMenus();
  const s = setup(); const K = kind === 'header' ? 'header' : 'footer';
  const r = await dialog(kind === 'header' ? 'Κεφαλίδα — επιλογές' : 'Υποσέλιδο — επιλογές', `<label class="tg"><input type="checkbox" id="hoFP" ${s.firstDiff ? 'checked' : ''}> Διαφορετική πρώτη σελίδα</label> <label class="tg"><input type="checkbox" id="hoOE" ${s.oddEven ? 'checked' : ''}> Διαφορετικές μονές και ζυγές σελίδες</label>
    <div class="ho-block" id="hoFirst"><b>Πρώτη σελίδα</b><div class="two"><div><label>Αριστερά</label><input type="text" id="hoF_L" value="${escHtml(s[K + 'First']?.left || '')}"></div><div><label>Δεξιά</label><input type="text" id="hoF_R" value="${escHtml(s[K + 'First']?.right || '')}"></div></div></div>
    <div class="ho-block"><b id="hoMainLbl">Όλες οι σελίδες</b><div class="two"><div><label>Αριστερά</label><input type="text" id="hoM_L" value="${escHtml(state.page[K].left || '')}"></div><div><label>Δεξιά</label><input type="text" id="hoM_R" value="${escHtml(state.page[K].right || '')}"></div></div></div>
    <div class="ho-block" id="hoEven"><b>Ζυγές σελίδες</b><div class="two"><div><label>Αριστερά</label><input type="text" id="hoE_L" value="${escHtml(s[K + 'Even']?.left || '')}"></div><div><label>Δεξιά</label><input type="text" id="hoE_R" value="${escHtml(s[K + 'Even']?.right || '')}"></div></div></div>
    <div class="grid2"><div><label>Απόσταση ${kind === 'header' ? 'κεφαλίδας από το επάνω' : 'υποσέλιδου από το κάτω'} μέρος (cm)</label><input type="number" id="hoDist" step="0.05" min="0" value="${s[kind === 'header' ? 'headerDist' : 'footerDist'] ?? 1.25}"></div></div>
    <p class="muted small">Το <b>{page}</b> γίνεται ο αριθμός σελίδας και το <b>{total}</b> το σύνολο σελίδων.</p>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (dl) => {
    const upd = () => { dl.querySelector('#hoFirst').hidden = !dl.querySelector('#hoFP').checked; dl.querySelector('#hoEven').hidden = !dl.querySelector('#hoOE').checked; dl.querySelector('#hoMainLbl').textContent = dl.querySelector('#hoOE').checked ? 'Μονές σελίδες' : 'Όλες οι σελίδες'; };
    dl.querySelectorAll('#hoFP,#hoOE').forEach((c) => c.addEventListener('change', upd)); upd();
  });
  if (r !== 'ok') return;
  Object.assign(s, { firstDiff: $('#hoFP').checked, oddEven: $('#hoOE').checked, [K + 'First']: { left: $('#hoF_L').value.trim(), right: $('#hoF_R').value.trim() }, [K + 'Even']: { left: $('#hoE_L').value.trim(), right: $('#hoE_R').value.trim() }, [kind === 'header' ? 'headerDist' : 'footerDist']: Math.max(0, +$('#hoDist').value || 0) });
  state.page[K] = { left: $('#hoM_L').value.trim(), right: $('#hoM_R').value.trim() };
  applyPage(); setDirty(true);
}

/* ---------- Αλλαγές ενότητας ---------- */
const SECT_NAMES = { nextPage: 'Επόμενη σελίδα', continuous: 'Συνεχής', evenPage: 'Ζυγή σελίδα', oddPage: 'Μονή σελίδα' };
function insertSection(kind) {
  closeMenus();
  editor.chain().focus().insertContent([{ type: 'pageBreak', attrs: { section: kind } }, { type: 'paragraph' }]).run();
  import('../editor/layout.js').then((m) => m.layoutPageBreaks(editor));
}
async function sectionSettings(pos) {
  const n = editor.state.doc.nodeAt(pos); if (!n?.attrs.section) return;
  const sc = n.attrs.sect || {};
  const FMT = [['', 'Όπως η προηγούμενη ενότητα'], ['decimal', '1, 2, 3'], ['dash', '- 1 -, - 2 -'], ['lowerRoman', 'i, ii, iii'], ['upperRoman', 'I, II, III'], ['lowerLetter', 'a, b, c'], ['upperLetter', 'A, B, C'], ['greek', 'αʹ, βʹ, γʹ']];
  const r = await dialog('Ρυθμίσεις ενότητας', `<div class="grid2"><div><label>Έναρξη ενότητας</label><select id="seType">${Object.entries(SECT_NAMES).map(([k, l]) => `<option value="${k}" ${k === n.attrs.section ? 'selected' : ''}>${l}</option>`).join('')}</select></div>
    <div><label>Προσανατολισμός ενότητας</label><select id="seOr"><option value="">Όπως το έγγραφο</option><option value="portrait">Κατακόρυφος</option><option value="landscape">Οριζόντιος</option></select></div>
    <div><label>Μέγεθος χαρτιού ενότητας</label><select id="seSize"><option value="">Όπως το έγγραφο</option>${Object.keys(PAGE_SIZES).filter((k) => k !== 'Custom').map((k) => `<option>${k}</option>`).join('')}</select></div>
    <div><label>Κατακόρυφη στοίχιση</label><select id="seVA"><option value="">Όπως το έγγραφο</option><option value="top">Επάνω</option><option value="center">Στο κέντρο</option><option value="bottom">Κάτω</option></select></div>
    <div><label>Μορφή αριθμού σελίδας</label><select id="seFmt">${FMT.map(([v, l]) => `<option value="${v}">${l}</option>`).join('')}</select></div>
    <div><label>Επανεκκίνηση αρίθμησης από</label><input type="number" id="sePg" min="0" placeholder="(συνέχεια)" value="${sc.pgStart ?? ''}"></div>
    <div><label>Στήλες (στο .docx)</label><input type="number" id="seCols" min="1" max="6" value="${sc.cols || 1}"></div>
    <div><label class="tg" style="margin-top:22px"><input type="checkbox" id="seFirst" ${sc.firstDiff ? 'checked' : ''}> Διαφορετική πρώτη σελίδα</label></div></div>
    <div class="ms-row"><button type="button" class="pill sm" id="seHdr">Κεφαλίδα ενότητας…</button><button type="button" class="pill sm" id="seFtr">Υποσέλιδο ενότητας…</button></div>
    <p class="muted small">Για στήλες στην οθόνη χρησιμοποίησε Διάταξη → Στήλες στο κείμενο της ενότητας.</p>`,
  [{ label: 'Κατάργηση αλλαγής', value: 'remove', danger: true }, { label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (dl) => {
    dl.querySelector('#seOr').value = sc.orientation || ''; dl.querySelector('#seSize').value = sc.size || ''; dl.querySelector('#seVA').value = sc.vAlign || ''; dl.querySelector('#seFmt').value = sc.pgFmt === undefined ? '' : sc.pgFmt || 'decimal';
    const hfBtn = (kind) => async () => { dl.close('cancel'); const { layoutState } = await import('../editor/pagelayout.js'); const si = (layoutState.secs || []).findIndex((x) => x.breakPos === pos); const pg = si > 0 ? layoutState.secs[si].startPage : 1; (await import('./hfedit.js')).editHeaderFooter(kind, { pageNumber: pg }); };
    dl.querySelector('#seHdr').onclick = hfBtn('header'); dl.querySelector('#seFtr').onclick = hfBtn('footer');
  });
  if (r === 'remove') { editor.chain().focus().deleteRange({ from: pos, to: pos + n.nodeSize }).run(); return; }
  if (r !== 'ok') return;
  const v = (id) => $(id).value; const fmt = v('#seFmt');
  const sect = { ...sc };
  for (const [k, val] of [['orientation', v('#seOr')], ['size', v('#seSize')], ['vAlign', v('#seVA')]]) { if (val) sect[k] = val; else delete sect[k]; }
  if (fmt === '') delete sect.pgFmt; else sect.pgFmt = fmt === 'decimal' ? null : fmt;
  if (v('#sePg') !== '') sect.pgStart = +v('#sePg'); else delete sect.pgStart;
  if (+v('#seCols') > 1) sect.cols = +v('#seCols'); else delete sect.cols;
  if ($('#seFirst').checked) sect.firstDiff = true; else delete sect.firstDiff;
  editor.chain().focus().command(({ tr }) => { tr.setNodeMarkup(pos, undefined, { section: v('#seType'), sect: Object.keys(sect).length ? sect : null }); return true; }).run();
  import('../editor/layout.js').then((m) => m.layoutPageBreaks(editor));
}

export function init() {
  editor.view.dom.addEventListener('dblclick', (e) => { const el = e.target.closest('[data-section]'); if (el) { e.preventDefault(); sectionSettings(editor.view.posAtDOM(el, 0)); } });
  Object.assign(commands, {
    sectionNext: () => insertSection('nextPage'), sectionContinuous: () => insertSection('continuous'), sectionEven: () => insertSection('evenPage'), sectionOdd: () => insertSection('oddPage'),
    pageSetupDialog: () => pageSetup('margins'), pageSetupPaper: () => pageSetup('paper'), pageSetupLayout: () => pageSetup('layout'), pageSetupGrid: () => pageSetup('grid'),
    headerOptions: () => headerFooterOptions('header'), footerOptions: () => headerFooterOptions('footer'),
  });
  editor.on('create', applyGrid);
  void $$; void applyDesign;
}
