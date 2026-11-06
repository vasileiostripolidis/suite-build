// Σύστημα στυλ όπως στο Word: ενσωματωμένα και δικά σου στυλ (παραγράφου, χαρακτήρα, συνδεδεμένα, πίνακα, λίστας),
// δημιουργία από μορφοποίηση, Τροποποίηση στυλ, ενημέρωση ώστε να ταιριάζει, παράθυρο Στυλ, Εφαρμογή στυλ (Ctrl+Shift+S),
// Επιθεωρητής στυλ, Αποκάλυψη μορφοποίησης (Shift+F1), Διαχείριση στυλ & Οργανωτής, ψευδώνυμα και συντομεύσεις,
// συλλογή Γρήγορων στυλ, επιλογή όλων των εμφανίσεων, σήμανση ασυνεπειών μορφοποίησης.
import { $, $$, ch, commands, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, setDirty, toast } from '../app/ui.js';
import { icons } from '../core/icons.js';
import { applyDesign } from './design.js';
import * as P from '../core/platform.js';

/* ---------- Ενσωματωμένα στυλ ---------- */
export const BUILTIN = {
  p: { name: 'Κανονικό', type: 'paragraph', quick: true, next: 'p' },
  nospacing: { name: 'Χωρίς διάστιχο', type: 'paragraph', quick: true, basedOn: 'p', para: { after: 0, lh: 1 } },
  h1: { name: 'Επικεφαλίδα 1', type: 'linked', quick: true, basedOn: 'p', next: 'p', alias: 'H1' },
  h2: { name: 'Επικεφαλίδα 2', type: 'linked', quick: true, basedOn: 'p', next: 'p', alias: 'H2' },
  title: { name: 'Τίτλος', type: 'linked', quick: true, basedOn: 'p', next: 'p' },
  subtitle: { name: 'Υπότιτλος', type: 'linked', quick: true, basedOn: 'p', next: 'p' },
  h3: { name: 'Επικεφαλίδα 3', type: 'linked', quick: true, basedOn: 'p', next: 'p', alias: 'H3' },
  h4: { name: 'Επικεφαλίδα 4', type: 'linked', quick: false, basedOn: 'p', next: 'p' },
  h5: { name: 'Επικεφαλίδα 5', type: 'linked', quick: false, basedOn: 'p', next: 'p', font: { color: '#1f4e79' } },
  h6: { name: 'Επικεφαλίδα 6', type: 'linked', quick: false, basedOn: 'p', next: 'p', font: { italic: true, color: '#1f4e79' } },
  h7: { name: 'Επικεφαλίδα 7', type: 'linked', quick: false, basedOn: 'p', next: 'p', font: { italic: true, color: '#1f3864' }, para: { before: 2, after: 0 } },
  h8: { name: 'Επικεφαλίδα 8', type: 'linked', quick: false, basedOn: 'p', next: 'p', font: { size: 10.5, color: '#272727' }, para: { before: 2, after: 0 } },
  h9: { name: 'Επικεφαλίδα 9', type: 'linked', quick: false, basedOn: 'p', next: 'p', font: { size: 10.5, italic: true, color: '#272727' }, para: { before: 2, after: 0 } },
  quote: { name: 'Απόσπασμα', type: 'linked', quick: true, basedOn: 'p' },
  intense: { name: 'Έντονο απόσπασμα', type: 'linked', quick: true, basedOn: 'p' },
  listpara: { name: 'Παράγραφος λίστας', type: 'paragraph', quick: true, basedOn: 'p' },
  code: { name: 'Κώδικας', type: 'paragraph', quick: false },
  strong: { name: 'Έντονο', type: 'character', quick: true, font: { bold: true } },
  emphasis: { name: 'Έμφαση', type: 'character', quick: true, font: { italic: true } },
  subtleEmph: { name: 'Διακριτική έμφαση', type: 'character', quick: false, font: { italic: true, color: '#404040' } },
  intenseEmph: { name: 'Έντονη έμφαση', type: 'character', quick: false, font: { italic: true, color: '#1a55ab' } },
  subtleRef: { name: 'Διακριτική παραπομπή', type: 'character', quick: false, font: { caps: true, color: '#5a5a5a' } },
  intenseRef: { name: 'Έντονη παραπομπή', type: 'character', quick: false, font: { caps: true, bold: true, color: '#1a55ab' } },
  bookTitle: { name: 'Τίτλος βιβλίου', type: 'character', quick: false, font: { bold: true, italic: true, spacing: 0.5 } },
};
const CSS_PREVIEW = { p: 'font-size:13px', nospacing: 'font-size:13px', h1: 'font-size:14px;font-weight:650;color:var(--accent-ink)', h2: 'font-size:13px;font-weight:650;color:var(--accent-ink)', title: 'font-size:17px;font-weight:300', subtitle: 'font-size:12.5px;color:var(--muted)', h3: 'font-size:12.5px;font-weight:600', h4: 'font-size:12px;font-weight:600;font-style:italic', quote: 'font-size:12.5px;font-style:italic', intense: 'font-size:12.5px;font-style:italic;color:var(--accent-ink)', listpara: 'font-size:12.5px', code: 'font-family:Consolas,monospace;font-size:12px' };

const custom = () => state.page.styles || (state.page.styles = {});
/** Όλα τα στυλ: ενσωματωμένα με τις αλλαγές του χρήστη + δικά του. */
export function allStyles() {
  const out = {};
  for (const [id, s] of Object.entries(BUILTIN)) out[id] = { ...s, builtin: true, ...(custom()[id] || {}), font: { ...(s.font || {}), ...(custom()[id]?.font || {}) }, para: { ...(s.para || {}), ...(custom()[id]?.para || {}) } };
  for (const [id, s] of Object.entries(custom())) if (!BUILTIN[id]) out[id] = { font: {}, para: {}, ...s };
  return out;
}
const hidden = () => store.get('hiddenQuick', []);

/* ---------- CSS από τους ορισμούς ---------- */
const SEL = { p: '.ProseMirror p:not([data-pstyle]):not(.doc-title-style)', h1: '.ProseMirror h1', h2: '.ProseMirror h2', h3: '.ProseMirror h3', h4: '.ProseMirror h4', h5: '.ProseMirror h5', h6: '.ProseMirror h6', title: '.ProseMirror p.doc-title-style', code: '.ProseMirror pre' };
function cssFor(s) {
  const f = s.font || {}; const p = s.para || {}; const c = [];
  if (f.family) c.push(`font-family:"${f.family}",sans-serif`); if (f.size) c.push(`font-size:${f.size}pt`);
  if (f.bold != null) c.push(`font-weight:${f.bold ? 700 : 400}`); if (f.italic != null) c.push(`font-style:${f.italic ? 'italic' : 'normal'}`);
  if (f.underline) c.push('text-decoration:underline'); if (f.color) c.push(`color:${f.color}`); if (f.caps) c.push('text-transform:uppercase'); if (f.smallCaps) c.push('font-variant:small-caps');
  if (f.spacing) c.push(`letter-spacing:${f.spacing}pt`); if (f.highlight) c.push(`background-color:${f.highlight}`);
  if (p.align) c.push(`text-align:${p.align}`); if (p.before != null) c.push(`margin-top:${p.before}pt`); if (p.after != null) c.push(`margin-bottom:${p.after}pt`);
  if (p.lh) c.push(`line-height:${p.lh}`); if (p.left) c.push(`margin-left:${p.left}pt`); if (p.right) c.push(`margin-right:${p.right}pt`); if (p.first) c.push(`text-indent:${p.first}pt`);
  if (s.border) c.push(`border-${s.border === 'box' ? 'top:1px solid currentColor;border-bottom:1px solid currentColor;border-left:1px solid currentColor;border-right' : s.border}:1px solid currentColor;padding:2pt 4pt`);
  if (s.shading) c.push(`background-color:${s.shading}`);
  return c.map((x) => x + ' !important').join(';');
}
export function applyStyleCss() {
  let el = document.getElementById('docStylesCss'); if (!el) { el = document.createElement('style'); el.id = 'docStylesCss'; document.head.appendChild(el); }
  const all = allStyles(); let css = '';
  for (const [id, s] of Object.entries(all)) {
    const overridden = !BUILTIN[id] || custom()[id];
    const base = !s.builtin || ['strong', 'emphasis', 'subtleEmph', 'intenseEmph', 'subtleRef', 'intenseRef', 'bookTitle'].includes(id);
    if (!overridden && !base) continue;
    const rule = cssFor(s); if (!rule) continue;
    if (s.type === 'character' || s.type === 'linked') css += `.ProseMirror [data-cstyle="${id}"]{${rule.replace(/margin[^;]*;?|text-indent[^;]*;?|text-align[^;]*;?|line-height[^;]*;?/g, '')}}`;
    if (s.type !== 'character') css += `${SEL[id] || `.ProseMirror [data-pstyle="${id}"]`}{${rule}}`;
    if (s.type === 'table' && s.table) {
      const t = s.table; const sel = `.ProseMirror table[data-tstyle="${id}"]`;
      css += `${sel} td,${sel} th{border:1px solid ${t.border || '#999'} !important}${sel} tr:first-child > *{background:${t.header || '#1b5cb8'} !important;color:${t.headerText || '#fff'} !important;font-weight:${t.headerBold === false ? 400 : 700}}`;
      if (t.band) css += `${sel} tr:nth-child(2n+3) > *{background:${t.band} !important}`;
      if (t.firstCol) css += `${sel} tr > *:first-child{font-weight:700}`;
    }
  }
  el.textContent = css;
}

/* ---------- Τρέχον στυλ & εφαρμογή ---------- */
export function currentStyleId() {
  const ts = editor.getAttributes('textStyle');
  if (!editor.state.selection.empty && ts.cstyle) return ts.cstyle;
  const pa = editor.getAttributes('paragraph');
  return editor.isActive('heading') ? 'h' + editor.getAttributes('heading').level : editor.isActive('codeBlock') ? 'code' : pa.titleStyle ? 'title' : pa.pstyle || 'p';
}
export function applyStyleById(id) {
  const s = allStyles()[id]; if (!s) return toast('Το στυλ δεν βρέθηκε.');
  const sel = editor.state.selection;
  const partial = !sel.empty && sel.$from.parent === sel.$to.parent && (sel.from > sel.$from.start() || sel.to < sel.$from.end());
  if (s.type === 'character' || (s.type === 'linked' && partial && !['p'].includes(id))) {
    // στυλ χαρακτήρα στην επιλογή (ή στη λέξη του κέρσορα)
    if (sel.empty) { const t = sel.$from.parent.textContent; const o = sel.$from.parentOffset; const a = t.slice(0, o).match(/[\p{L}\p{N}]*$/u)[0].length; const b = t.slice(o).match(/^[\p{L}\p{N}]*/u)[0].length; if (a || b) editor.commands.setTextSelection({ from: sel.from - a, to: sel.from + b }); }
    return ch().setMark('textStyle', { cstyle: id }).run();
  }
  if (s.type === 'table') { if (!editor.isActive('table')) return toast('Τοποθέτησε τον κέρσορα σε πίνακα.'); return ch().updateAttributes('table', { tstyle: id }).run(); }
  if (s.type === 'list') return applyListStyle(s);
  const c = ch();
  if (id === 'code') return c.toggleCodeBlock().run();
  if (/^h[1-6]$/.test(id)) return c.setHeading({ level: +id[1] }).run();
  if (/^h[7-9]$/.test(id)) return c.setParagraph().updateAttributes('paragraph', { pstyle: id, outlineLvl: +id[1], titleStyle: false }).run();
  c.setParagraph().updateAttributes('paragraph', { titleStyle: id === 'title', pstyle: ['p', 'title'].includes(id) ? null : id }).run();
}
function applyListStyle(s) {
  const L = s.list || {};
  if (L.kind === 'ul') { if (!editor.isActive('bulletList')) ch().toggleBulletList().run(); ch().updateAttributes('bulletList', { bullet: L.bullet || null, bulletColor: L.color || null }).run(); }
  else { if (!editor.isActive('orderedList')) ch().toggleOrderedList().run(); ch().updateAttributes('orderedList', { numFmt: L.numFmt || null, numPre: L.pre || '', numPost: L.post ?? null, multilevel: L.multilevel || null }).run(); }
}

/* ---------- Μορφοποίηση από την επιλογή ---------- */
function formattingAtCursor() {
  const ts = editor.getAttributes('textStyle'); const pa = editor.isActive('heading') ? editor.getAttributes('heading') : editor.getAttributes('paragraph');
  const pt = (v) => (v ? parseFloat(v) * (/px/.test(v) ? 0.75 : 1) : null);
  const font = { family: ts.fontFamily ? ts.fontFamily.split(',')[0].replace(/["']/g, '') : null, size: pt(ts.fontSize), bold: editor.isActive('bold') || null, italic: editor.isActive('italic') || null, underline: editor.isActive('underline') || null, color: ts.color || null, caps: ts.textTransform === 'uppercase' || null, smallCaps: ts.fontVariant === 'small-caps' || null };
  const para = { align: pa.textAlign && pa.textAlign !== 'left' ? pa.textAlign : null, before: pa.spaceBefore, after: pa.spaceAfter, lh: pa.lineHeight ? parseFloat(pa.lineHeight) : null, left: pa.indent ? pa.indent * 36 : null, right: pa.indentRight || null, first: pa.firstLine || null };
  const clean = (o) => Object.fromEntries(Object.entries(o).filter(([, v]) => v != null && v !== false));
  return { font: clean(font), para: clean(para), shading: pa.shading || null, border: pa.border || null };
}
function newId(name) { let id = 'u_' + (name.normalize('NFD').replace(/[^a-zA-Z0-9]+/g, '').slice(0, 12) || 's') + Date.now().toString(36).slice(-4); while (allStyles()[id]) id += 'x'; return id; }

/* ---------- Δημιουργία / τροποποίηση στυλ ---------- */
export async function modifyStyle(id = null, fromSelection = false) {
  const all = allStyles(); const s0 = id ? all[id] : { name: '', type: 'paragraph', basedOn: 'p', next: 'p', quick: true, font: {}, para: {}, ...(fromSelection ? formattingAtCursor() : {}) };
  const isNew = !id;
  const f = { ...(s0.font || {}) }; const p = { ...(s0.para || {}) }; const t = { header: '#1b5cb8', headerText: '#ffffff', band: '#e8f0fe', border: '#9ca3af', firstCol: false, ...(s0.table || {}) };
  const opt = (v, l, cur) => `<option value="${v}" ${v === cur ? 'selected' : ''}>${l}</option>`;
  const styleOpts = (cur, filter) => Object.entries(all).filter(([k, s]) => k !== id && (!filter || filter(s))).map(([k, s]) => opt(k, escHtml(s.name), cur)).join('');
  const r = await dialog(isNew ? 'Δημιουργία νέου στυλ από τη μορφοποίηση' : `Τροποποίηση στυλ: ${s0.name}`, `
    <div class="grid2">
      <div><label>Όνομα</label><input type="text" id="msName" value="${escHtml(s0.name)}" ${s0.builtin ? 'readonly' : ''}></div>
      <div><label>Τύπος στυλ</label><select id="msType" ${isNew ? '' : 'disabled'}>${opt('paragraph', 'Παράγραφος', s0.type)}${opt('character', 'Χαρακτήρας', s0.type)}${opt('linked', 'Συνδεδεμένο (παράγραφος και χαρακτήρας)', s0.type)}${opt('table', 'Πίνακας', s0.type)}${opt('list', 'Λίστα', s0.type)}</select></div>
      <div><label>Στυλ με βάση το</label><select id="msBased"><option value="">(κανένα στυλ)</option>${styleOpts(s0.basedOn, (x) => x.type !== 'character' && x.type !== 'table' && x.type !== 'list')}</select></div>
      <div><label>Στυλ για την επόμενη παράγραφο</label><select id="msNext">${styleOpts(s0.next || id || 'p', (x) => x.type === 'paragraph' || x.type === 'linked')}${id ? opt(id, escHtml(s0.name), s0.next || id) : ''}</select></div>
    </div>
    <div class="ms-sec" data-ms="text"><label>Μορφοποίηση</label>
      <div class="ms-row"><input type="text" id="msFont" list="defaultFontList" placeholder="(από το βασικό)" value="${escHtml(f.family || '')}" style="width:160px">
        <input type="number" id="msSize" min="1" max="400" step="0.5" placeholder="pt" value="${f.size || ''}" style="width:70px">
        <label class="tg"><input type="checkbox" id="msB" ${f.bold ? 'checked' : ''}><b>B</b></label><label class="tg"><input type="checkbox" id="msI" ${f.italic ? 'checked' : ''}><i>I</i></label><label class="tg"><input type="checkbox" id="msU" ${f.underline ? 'checked' : ''}><u>U</u></label>
        <input type="color" id="msColor" value="${f.color && f.color.startsWith('#') ? f.color.slice(0, 7) : '#000000'}" title="Χρώμα"><label class="tg"><input type="checkbox" id="msColorOn" ${f.color ? 'checked' : ''}> χρώμα</label></div>
      <div class="ms-row ms-para"><select id="msAlign"><option value="">Στοίχιση: (βασικό)</option>${opt('left', 'Αριστερά', p.align)}${opt('center', 'Κέντρο', p.align)}${opt('right', 'Δεξιά', p.align)}${opt('justify', 'Πλήρης', p.align)}</select>
        <select id="msLh"><option value="">Διάστιχο: (βασικό)</option>${['1', '1.15', '1.5', '2'].map((v) => opt(v, v.replace('.', ','), String(p.lh || ''))).join('')}</select>
        <label>Πριν <input type="number" id="msBefore" value="${p.before ?? ''}" style="width:56px"> pt</label><label>Μετά <input type="number" id="msAfter" value="${p.after ?? ''}" style="width:56px"> pt</label></div>
      <div class="ms-row ms-para"><label>Εσοχή αριστερά <input type="number" id="msLeft" value="${p.left ?? ''}" style="width:56px"> pt</label><label>Πρώτη γραμμή <input type="number" id="msFirst" value="${p.first ?? ''}" style="width:56px"> pt</label>
        <label class="tg"><input type="checkbox" id="msKeepNext" ${p.keepNext ? 'checked' : ''}> Διατήρηση με επόμενη</label></div>
    </div>
    <div class="ms-sec" data-ms="table" hidden><label>Στυλ πίνακα</label><div class="ms-row">
      <label>Κεφαλίδα <input type="color" id="mtH" value="${t.header}"></label><label>Κείμενο κεφαλίδας <input type="color" id="mtHT" value="${t.headerText}"></label>
      <label>Ζώνες <input type="color" id="mtB" value="${t.band}"></label><label>Περίγραμμα <input type="color" id="mtBo" value="${t.border}"></label><label class="tg"><input type="checkbox" id="mtFC" ${t.firstCol ? 'checked' : ''}> Πρώτη στήλη έντονη</label></div></div>
    <div class="ms-sec" data-ms="list" hidden><label>Στυλ λίστας</label><div class="ms-row">
      <select id="mlKind">${opt('ol', 'Αρίθμηση', s0.list?.kind || 'ol')}${opt('ul', 'Κουκκίδες', s0.list?.kind)}</select>
      <select id="mlFmt">${[['decimal', '1, 2, 3'], ['decimal-leading-zero', '01, 02, 03'], ['lower-alpha', 'α, β, γ / a, b, c'], ['upper-alpha', 'A, B, C'], ['lower-roman', 'i, ii, iii'], ['upper-roman', 'I, II, III'], ['lower-greek', 'α, β, γ'], ['greek-ordinal', '1ος, 2ος'], ['greek-words', 'Ένα, Δύο']].map(([v, l]) => opt(v, l, s0.list?.numFmt || 'decimal')).join('')}</select>
      <select id="mlML"><option value="">Ένα επίπεδο</option>${[['decimal', '1 / 1.1 / 1.1.1'], ['legal', 'Νομική 1.1.1'], ['outline', 'I / A / 1 / a'], ['chapter', 'Κεφάλαιο 1 / 1.1'], ['article', 'Άρθρο 1 / Ενότητα 1.1']].map(([v, l]) => opt(v, l, s0.list?.multilevel)).join('')}</select>
      <input type="text" id="mlBullet" maxlength="2" value="${escHtml(s0.list?.bullet || '•')}" style="width:44px" title="Κουκκίδα"></div></div>
    <div class="ms-preview"><span id="msPrev">Παράδειγμα κειμένου · Γραφή · AaBbΓγ 123</span></div>
    <div class="ms-row"><label class="tg"><input type="checkbox" id="msQuick" ${s0.quick !== false && !hidden().includes(id) ? 'checked' : ''}> Προσθήκη στη συλλογή Στυλ</label><label class="tg"><input type="checkbox" id="msAuto" ${s0.autoUpdate ? 'checked' : ''}> Αυτόματη ενημέρωση</label></div>
    <div class="grid2"><div><label>Ψευδώνυμο (π.χ. H1)</label><input type="text" id="msAlias" value="${escHtml(s0.alias || '')}"></div><div><label>Πλήκτρο συντόμευσης</label><input type="text" id="msKey" readonly placeholder="Πάτα τον συνδυασμό…" value="${escHtml(s0.shortcut || '')}"></div></div>
    <div class="ms-row"><label class="tg"><input type="radio" name="msScope" value="doc" checked> Μόνο σε αυτό το έγγραφο</label><label class="tg"><input type="radio" name="msScope" value="all"> Νέα έγγραφα με βάση αυτό το πρότυπο</label></div>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => {
    const prev = () => {
      const el = d.querySelector('#msPrev'); el.style.fontFamily = d.querySelector('#msFont').value || ''; el.style.fontSize = d.querySelector('#msSize').value ? d.querySelector('#msSize').value * 1.33 + 'px' : '';
      el.style.fontWeight = d.querySelector('#msB').checked ? 700 : 400; el.style.fontStyle = d.querySelector('#msI').checked ? 'italic' : 'normal';
      el.style.textDecoration = d.querySelector('#msU').checked ? 'underline' : 'none'; el.style.color = d.querySelector('#msColorOn').checked ? d.querySelector('#msColor').value : '';
      const ty = d.querySelector('#msType').value;
      d.querySelector('[data-ms="text"]').hidden = ty === 'table' || ty === 'list'; d.querySelector('[data-ms="table"]').hidden = ty !== 'table'; d.querySelector('[data-ms="list"]').hidden = ty !== 'list';
      d.querySelectorAll('.ms-para').forEach((x) => { x.hidden = ty === 'character'; });
    };
    d.querySelectorAll('input,select').forEach((i) => i.addEventListener('input', prev)); prev();
    d.querySelector('#msKey').addEventListener('keydown', (e) => {
      e.preventDefault(); if (['Control', 'Alt', 'Shift', 'Meta'].includes(e.key)) return;
      if (e.key === 'Backspace' || e.key === 'Delete') { e.target.value = ''; return; }
      if (!e.ctrlKey && !e.altKey) return; e.target.value = [e.ctrlKey && 'Ctrl', e.altKey && 'Alt', e.shiftKey && 'Shift', e.key.length === 1 ? e.key.toUpperCase() : e.key].filter(Boolean).join('+');
    });
  });
  if (r !== 'ok') return;
  const name = $('#msName').value.trim() || s0.name; if (!name) return;
  const type = $('#msType').value; const sid = id || newId(name);
  const num = (x) => ($(x).value === '' ? undefined : +$(x).value);
  const def = {
    ...(custom()[sid] || {}), name, type, basedOn: $('#msBased').value || null, next: $('#msNext').value || sid,
    alias: $('#msAlias').value.trim(), shortcut: $('#msKey').value, autoUpdate: $('#msAuto').checked, quick: $('#msQuick').checked,
    font: Object.fromEntries(Object.entries({ family: $('#msFont').value.trim() || undefined, size: num('#msSize'), bold: $('#msB').checked || undefined, italic: $('#msI').checked || undefined, underline: $('#msU').checked || undefined, color: $('#msColorOn').checked ? $('#msColor').value : undefined }).filter(([, v]) => v !== undefined)),
    para: Object.fromEntries(Object.entries({ align: $('#msAlign').value || undefined, lh: $('#msLh').value ? +$('#msLh').value : undefined, before: num('#msBefore'), after: num('#msAfter'), left: num('#msLeft'), first: num('#msFirst'), keepNext: $('#msKeepNext').checked || undefined }).filter(([, v]) => v !== undefined)),
  };
  if (type === 'table') def.table = { header: $('#mtH').value, headerText: $('#mtHT').value, band: $('#mtB').value, border: $('#mtBo').value, firstCol: $('#mtFC').checked };
  if (type === 'list') def.list = { kind: $('#mlKind').value, numFmt: $('#mlFmt').value, multilevel: $('#mlML').value || null, bullet: $('#mlBullet').value || '•' };
  if (BUILTIN[sid]) { delete def.type; def.name = BUILTIN[sid].name; }
  custom()[sid] = def;
  const hq = hidden().filter((x) => x !== sid); if (!def.quick) hq.push(sid); store.set('hiddenQuick', hq);
  if (document.querySelector('input[name="msScope"]:checked')?.value === 'all') store.set('defaultStyles', { ...store.get('defaultStyles', {}), [sid]: def });
  setDirty(true); refreshAll();
  if (isNew) applyStyleById(sid);
}

/** Ενημέρωση στυλ ώστε να ταιριάζει με την επιλογή. */
export function updateStyleToMatch(id = currentStyleId()) {
  const f = formattingAtCursor(); const prev = custom()[id] || {};
  custom()[id] = { ...prev, font: { ...(prev.font || {}), ...f.font }, para: { ...(prev.para || {}), ...f.para } };
  // καθαρισμός άμεσης μορφοποίησης στις παραγράφους του στυλ (τώρα την κρατά το στυλ)
  setDirty(true); refreshAll(); toast(`Το στυλ «${escHtml(allStyles()[id]?.name || id)}» ενημερώθηκε.`);
}

/* ---------- Συλλογή στυλ (κορδέλα) ---------- */
export function renderGallery() {
  const all = allStyles(); const hq = hidden();
  const ids = Object.entries(all).filter(([k, s]) => s.quick !== false && !hq.includes(k) && s.type !== 'table' && s.type !== 'list').map(([k]) => k);
  $('#stylesGallery').innerHTML = ids.map((k) => `<button class="style-card" data-style="${k}" title="${escHtml(all[k].name)}${all[k].shortcut ? ' (' + all[k].shortcut + ')' : ''}"><b style="${CSS_PREVIEW[k] || previewCss(all[k])}">${escHtml(all[k].name)}</b></button>`).join('');
  $$('#stylesGallery .style-card').forEach((b) => b.addEventListener('mousedown', (e) => e.preventDefault()));
}
const previewCss = (s) => `font-size:12.5px;${s.font?.bold ? 'font-weight:700;' : ''}${s.font?.italic ? 'font-style:italic;' : ''}${s.font?.color ? `color:${s.font.color};` : ''}${s.font?.family ? `font-family:'${s.font.family}';` : ''}`;
function galleryMenu(e, id) {
  e.preventDefault();
  const m = $('#ctxMenu'); const s = allStyles()[id];
  const it = (k, l, icon) => `<button class="cx-item" data-sm="${k}"><i data-lucide="${icon}"></i><span>${l}</span></button>`;
  m.innerHTML = it('update', `Ενημέρωση του «${escHtml(s.name)}» ώστε να ταιριάζει με την επιλογή`, 'refresh-cw') + it('modify', 'Τροποποίηση…', 'pencil') + it('selectAll', 'Επιλογή όλων των εμφανίσεων', 'list-filter') + it('rename', 'Μετονομασία…', 'text-cursor-input') + it('hide', 'Κατάργηση από τη συλλογή Στυλ', 'eye-off') + (s.builtin ? '' : it('delete', 'Διαγραφή στυλ', 'trash-2'));
  m.hidden = false; icons();
  m.style.left = Math.min(e.clientX, innerWidth - m.offsetWidth - 6) + 'px'; m.style.top = Math.min(e.clientY, innerHeight - m.offsetHeight - 6) + 'px';
  m.onclick = async (ev) => {
    const b = ev.target.closest('[data-sm]'); if (!b) return; m.hidden = true; m.onclick = null;
    const k = b.dataset.sm;
    if (k === 'update') updateStyleToMatch(id);
    else if (k === 'modify') modifyStyle(id);
    else if (k === 'selectAll') selectStyleInstances(id);
    else if (k === 'rename') { const n = prompt('Νέο όνομα στυλ:', s.name); if (n) { custom()[id] = { ...(custom()[id] || {}), name: n }; setDirty(true); refreshAll(); } }
    else if (k === 'hide') { store.set('hiddenQuick', [...hidden(), id]); refreshAll(); }
    else if (k === 'delete') { delete custom()[id]; setDirty(true); refreshAll(); }
  };
}

/* ---------- Επιλογή όλων των εμφανίσεων / παρόμοιας μορφοποίησης ---------- */
export function selectStyleInstances(id = currentStyleId()) {
  const s = allStyles()[id];
  commands.findWithFormat?.(s?.type === 'character' ? { cstyle: id } : { style: id }, `Στυλ: ${s?.name || id}`);
}
function selectSimilar() {
  const f = formattingAtCursor().font; const fmt = {};
  if (f.bold) fmt.bold = true; if (f.italic) fmt.italic = true; if (f.underline) fmt.underline = true; if (f.family) fmt.font = f.family; if (f.size) fmt.size = f.size; if (f.color) fmt.color = f.color;
  if (!Object.keys(fmt).length) { fmt.bold = false; fmt.italic = false; }
  commands.findWithFormat?.(fmt, 'Παρόμοια μορφοποίηση');
}

/* ---------- Παράθυρο Στυλ, Επιθεωρητής, Αποκάλυψη μορφοποίησης ---------- */
let paneMode = 'styles';
function pane() {
  let p = $('#stylesPane');
  if (!p) {
    p = document.createElement('aside'); p.id = 'stylesPane'; p.className = 'side styles-pane'; p.hidden = true;
    p.innerHTML = `<div class="side-head"><b id="spTitle">Στυλ</b><button class="btn sm" data-sp="close" title="Κλείσιμο"><i data-lucide="x"></i></button></div><div class="sp-body" id="spBody"></div>`;
    $('.workspace').appendChild(p);
    p.addEventListener('click', onPaneClick);
    p.addEventListener('contextmenu', (e) => { const it = e.target.closest('[data-sp-style]'); if (it) galleryMenu(e, it.dataset.spStyle); });
  }
  return p;
}
function renderPane() {
  const p = pane(); if (p.hidden) return;
  const all = allStyles(); const cur = currentStyleId();
  if (paneMode === 'styles') {
    $('#spTitle').textContent = 'Στυλ';
    const show = store.get('spShow', 'all'); const preview = store.get('spPreview', false);
    const tracked = store.get('trackFormatting', false) ? formattingInUse() : [];
    const list = Object.entries(all).filter(([k, s]) => show === 'all' || (show === 'quick' && s.quick !== false && !hidden().includes(k)) || (show === 'used' && styleUsed(k)));
    $('#spBody').innerHTML = `<div class="sp-list">${list.map(([k, s]) => `<button class="sp-item ${k === cur ? 'on' : ''}" data-sp-style="${k}" title="${escHtml(s.alias ? s.name + ', ' + s.alias : s.name)}"><span style="${preview ? (CSS_PREVIEW[k] || previewCss(s)) : ''}">${escHtml(s.name)}</span><small>${{ paragraph: '¶', character: 'a', linked: '¶a', table: '▦', list: '≡' }[s.type] || '¶'}</small></button>`).join('')}
      ${tracked.map((t) => `<button class="sp-item tracked" data-sp-fmt='${escHtml(JSON.stringify(t.fmt))}'><span>${escHtml(t.label)}</span><small>μορφ.</small></button>`).join('')}</div>
      <div class="sp-opts"><label><input type="checkbox" id="spPreview" ${preview ? 'checked' : ''}> Εμφάνιση προεπισκόπησης</label>
      <label>Εμφάνιση: <select id="spShow"><option value="all">Όλα τα στυλ</option><option value="quick">Προτεινόμενα</option><option value="used">Σε χρήση</option></select></label></div>
      <div class="sp-btns"><button class="btn" data-sp="new" title="Νέο στυλ"><i data-lucide="square-plus"></i></button><button class="btn" data-sp="inspector" title="Επιθεωρητής στυλ"><i data-lucide="scan-search"></i></button><button class="btn" data-sp="manage" title="Διαχείριση στυλ"><i data-lucide="settings-2"></i></button><button class="btn" data-sp="reveal" title="Αποκάλυψη μορφοποίησης (Shift+F1)"><i data-lucide="eye"></i></button></div>`;
    $('#spShow').value = show;
    $('#spShow').onchange = (e) => { store.set('spShow', e.target.value); renderPane(); };
    $('#spPreview').onchange = (e) => { store.set('spPreview', e.target.checked); renderPane(); };
  } else if (paneMode === 'inspector') {
    $('#spTitle').textContent = 'Επιθεωρητής στυλ';
    const f = formattingAtCursor(); const ts = editor.getAttributes('textStyle');
    const desc = (o) => Object.entries(o).map(([k, v]) => ({ family: v, size: v + ' pt', bold: 'Έντονα', italic: 'Πλάγια', underline: 'Υπογράμμιση', color: 'Χρώμα ' + v, caps: 'Κεφαλαία', smallCaps: 'Μικρά κεφαλαία', align: { center: 'Στο κέντρο', right: 'Δεξιά', justify: 'Πλήρης' }[v] || v, before: 'Πριν: ' + v + ' pt', after: 'Μετά: ' + v + ' pt', lh: 'Διάστιχο ' + v, left: 'Εσοχή ' + v + ' pt', right: 'Δεξιά εσοχή ' + v + ' pt', first: 'Πρώτη γραμμή ' + v + ' pt' }[k] || '')).filter(Boolean).join(', ');
    $('#spBody').innerHTML = `<div class="insp-box"><b>Μορφοποίηση παραγράφου</b><div class="insp-v">${escHtml(all[editor.isActive('heading') ? 'h' + editor.getAttributes('heading').level : editor.getAttributes('paragraph').titleStyle ? 'title' : editor.getAttributes('paragraph').pstyle || 'p']?.name || '')}</div>
      <div class="insp-sub">+ ${escHtml(desc(f.para) || '<χωρίς άμεση μορφοποίηση>')}</div><button class="pill sm" data-sp="clearPara">Καθαρισμός μορφοποίησης παραγράφου</button></div>
      <div class="insp-box"><b>Μορφοποίηση επιπέδου κειμένου</b><div class="insp-v">${escHtml(ts.cstyle ? all[ts.cstyle]?.name || ts.cstyle : 'Προεπιλεγμένη γραμματοσειρά παραγράφου')}</div>
      <div class="insp-sub">+ ${escHtml(desc(f.font) || '<χωρίς άμεση μορφοποίηση>')}</div><button class="pill sm" data-sp="clearChar">Καθαρισμός μορφοποίησης χαρακτήρων</button></div>
      <div class="sp-btns"><button class="pill sm" data-sp="back">← Στυλ</button><button class="pill sm" data-sp="reveal">Αποκάλυψη μορφοποίησης</button><button class="pill sm" data-sp="new">Νέο στυλ</button></div>`;
  } else if (paneMode === 'reveal') {
    $('#spTitle').textContent = 'Αποκάλυψη μορφοποίησης';
    const info = revealInfo(); const cmp = revealCompare;
    const rows = (o, other) => Object.entries(o).map(([k, v]) => `<div class="rv-row ${other && other[k] !== v ? 'diff' : ''}"><span>${k}</span><b>${escHtml(String(v))}</b>${other && other[k] !== v ? `<small>→ ${escHtml(String(other[k] ?? '—'))}</small>` : ''}</div>`).join('');
    $('#spBody').innerHTML = `<div class="rv-sel">Επιλεγμένο κείμενο: «${escHtml(info.sample)}»</div>
      <label class="rv-cmp"><input type="checkbox" id="rvCmp" ${cmp ? 'checked' : ''}> Σύγκριση με άλλη επιλογή</label>
      ${cmp ? `<div class="muted small">Σύγκριση με: «${escHtml(cmp.sample)}». Επίλεξε άλλο κείμενο για να δεις τις διαφορές.</div>` : ''}
      <details open><summary>Γραμματοσειρά</summary>${rows(info.font, cmp?.font)}</details>
      <details open><summary>Παράγραφος</summary>${rows(info.para, cmp?.para)}</details>
      <details><summary>Ενότητα</summary>${rows(info.section)}</details>
      <div class="sp-btns"><button class="pill sm" data-sp="back">← Στυλ</button></div>`;
    $('#rvCmp').onchange = (e) => { revealCompare = e.target.checked ? revealInfo() : null; renderPane(); };
  }
  icons();
}
let revealCompare = null;
function revealInfo() {
  const ts = editor.getAttributes('textStyle'); const pa = editor.isActive('heading') ? editor.getAttributes('heading') : editor.getAttributes('paragraph');
  const { from, to } = editor.state.selection; const el = editor.view.domAtPos(from).node; const cs = getComputedStyle(el.nodeType === 1 ? el : el.parentElement);
  const d = state.page;
  return {
    sample: editor.state.doc.textBetween(from, Math.min(to, from + 40), ' ') || editor.state.selection.$from.parent.textContent.slice(0, 40),
    font: { 'Γραμματοσειρά': (ts.fontFamily || cs.fontFamily).split(',')[0].replace(/["']/g, ''), 'Μέγεθος': ts.fontSize || Math.round(parseFloat(cs.fontSize) * 0.75 * 2) / 2 + 'pt', 'Έντονα': editor.isActive('bold') ? 'Ναι' : 'Όχι', 'Πλάγια': editor.isActive('italic') ? 'Ναι' : 'Όχι', 'Υπογράμμιση': editor.isActive('underline') ? 'Ναι' : 'Όχι', 'Χρώμα': ts.color || cs.color, 'Γλώσσα': state.lang === 'el' ? 'Ελληνικά' : state.lang },
    para: { 'Στυλ': allStyles()[currentStyleId()]?.name || '', 'Στοίχιση': { center: 'Κέντρο', right: 'Δεξιά', justify: 'Πλήρης' }[pa.textAlign] || 'Αριστερά', 'Εσοχή αριστερά': (pa.indent || 0) * 36 + ' pt', 'Εσοχή δεξιά': (pa.indentRight || 0) + ' pt', 'Πρώτη γραμμή': (pa.firstLine || 0) + ' pt', 'Διάστημα πριν': (pa.spaceBefore ?? 0) + ' pt', 'Διάστημα μετά': (pa.spaceAfter ?? 8) + ' pt', 'Διάστιχο': pa.lineHeight || '1,15', 'Διατήρηση με επόμενη': pa.keepNext ? 'Ναι' : 'Όχι', 'Κατεύθυνση': pa.dir === 'rtl' ? 'Δεξιά προς αριστερά' : 'Αριστερά προς δεξιά' },
    section: { 'Μέγεθος χαρτιού': d.size, 'Προσανατολισμός': d.orientation === 'landscape' ? 'Οριζόντιος' : 'Κατακόρυφος', 'Περιθώρια': d.margins },
  };
}
function styleUsed(id) { let used = false; editor.state.doc.descendants((n) => { if (used) return false; if (n.isTextblock) { const sid = n.type.name === 'heading' ? 'h' + n.attrs.level : n.attrs.titleStyle ? 'title' : n.attrs.pstyle || 'p'; if (sid === id) used = true; } if (n.isText && n.marks.some((m) => m.attrs?.cstyle === id)) used = true; return true; }); return used; }
function formattingInUse() {
  const seen = new Map();
  editor.state.doc.descendants((n) => {
    if (!n.isText) return true;
    const ts = n.marks.find((m) => m.type.name === 'textStyle')?.attrs || {}; const b = n.marks.some((m) => m.type.name === 'bold'); const i = n.marks.some((m) => m.type.name === 'italic');
    if (!ts.fontFamily && !ts.fontSize && !ts.color && !b && !i) return true;
    const fmt = { ...(ts.fontFamily ? { font: ts.fontFamily.split(',')[0].replace(/["']/g, '') } : {}), ...(ts.fontSize ? { size: parseFloat(ts.fontSize) } : {}), ...(ts.color ? { color: ts.color } : {}), ...(b ? { bold: true } : {}), ...(i ? { italic: true } : {}) };
    const label = [fmt.font, fmt.size && fmt.size + ' pt', fmt.bold && 'Έντονα', fmt.italic && 'Πλάγια', fmt.color].filter(Boolean).join(', ');
    seen.set(label, { label, fmt }); return true;
  });
  return [...seen.values()].slice(0, 20);
}
async function onPaneClick(e) {
  const st = e.target.closest('[data-sp-style]'); if (st) { applyStyleById(st.dataset.spStyle); return; }
  const tf = e.target.closest('[data-sp-fmt]'); if (tf) { const f = JSON.parse(tf.dataset.spFmt); let c = ch(); if (f.bold) c = c.setBold(); if (f.italic) c = c.setItalic(); c.setMark('textStyle', { ...(f.font ? { fontFamily: f.font } : {}), ...(f.size ? { fontSize: f.size + 'pt' } : {}), ...(f.color ? { color: f.color } : {}) }).run(); return; }
  const a = e.target.closest('[data-sp]')?.dataset.sp; if (!a) return;
  if (a === 'close') { pane().hidden = true; }
  else if (a === 'new') modifyStyle(null, true);
  else if (a === 'inspector') { paneMode = 'inspector'; renderPane(); }
  else if (a === 'reveal') { paneMode = 'reveal'; renderPane(); }
  else if (a === 'back') { paneMode = 'styles'; renderPane(); }
  else if (a === 'manage') manageStyles();
  else if (a === 'clearPara') { ch().setParagraphSpacing({ textAlign: null, lineHeight: null, indent: 0, indentRight: null, firstLine: null, spaceBefore: null, spaceAfter: null, shading: null, border: null }).unsetTextAlign().run(); renderPane(); }
  else if (a === 'clearChar') { ch().unsetAllMarks().run(); renderPane(); }
}
function openPane(mode) { const p = pane(); paneMode = mode; p.hidden = false; renderPane(); }

/* ---------- Εφαρμογή στυλ (Ctrl+Shift+S) ---------- */
function applyStylesBox() {
  let box = $('#applyStylesBox');
  if (!box) {
    box = document.createElement('div'); box.id = 'applyStylesBox'; box.className = 'fr-panel apply-styles';
    box.innerHTML = `<div class="fr-head"><b>Εφαρμογή στυλ</b><button class="btn" data-as="close"><i data-lucide="x"></i></button></div><div class="fr-body"><label>Όνομα στυλ:</label><input id="asName" list="asList" spellcheck="false"><datalist id="asList"></datalist>
      <label class="pr-check"><input type="checkbox" id="asAuto" checked> Αυτόματη συμπλήρωση ονομάτων στυλ</label>
      <div class="fr-actions"><button class="pill sm" data-as="new">Νέο…</button><button class="pill sm" data-as="modify">Τροποποίηση…</button><span class="grow"></span><button class="pill sm primary" data-as="apply">Επανεφαρμογή</button></div></div>`;
    document.body.appendChild(box); icons();
    const find = () => { const v = $('#asName').value.trim().toLowerCase(); return Object.entries(allStyles()).find(([k, s]) => s.name.toLowerCase() === v || (s.alias || '').toLowerCase().split(',').map((x) => x.trim()).includes(v) || k === v)?.[0]; };
    box.addEventListener('click', (e) => {
      const a = e.target.closest('[data-as]')?.dataset.as; if (!a) return;
      if (a === 'close') box.hidden = true;
      else if (a === 'apply') { const id = find(); if (id) applyStyleById(id); else toast('Το στυλ δεν υπάρχει. Πάτα «Νέο…» για να το δημιουργήσεις.'); }
      else if (a === 'modify') { const id = find(); if (id) modifyStyle(id); }
      else if (a === 'new') modifyStyle(null, true);
    });
    $('#asName').addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); box.querySelector('[data-as="apply"]').click(); } if (e.key === 'Escape') { box.hidden = true; editor.commands.focus(); } });
    $('#asAuto').addEventListener('change', (e) => { $('#asName').setAttribute('list', e.target.checked ? 'asList' : ''); });
  }
  $('#asList').innerHTML = Object.values(allStyles()).map((s) => `<option value="${escHtml(s.name)}">${s.alias ? escHtml(s.alias) : ''}</option>`).join('');
  box.hidden = false; $('#asName').value = allStyles()[currentStyleId()]?.name || ''; setTimeout(() => { $('#asName').focus(); $('#asName').select(); }, 20);
}

/* ---------- Διαχείριση στυλ & Οργανωτής ---------- */
async function manageStyles() {
  const all = allStyles(); const restricted = state.page.restrictedStyles || [];
  const r = await dialog('Διαχείριση στυλ', `
    <div class="ap-tabs"><button type="button" class="on" data-mt="edit">Επεξεργασία</button><button type="button" data-mt="rec">Προτεινόμενα</button><button type="button" data-mt="res">Περιορισμός</button><button type="button" data-mt="def">Ορισμός προεπιλογών</button><button type="button" data-mt="org">Οργανωτής</button></div>
    <div data-mtp="edit"><select id="mgList" size="10" style="height:auto;width:100%">${Object.entries(all).map(([k, s]) => `<option value="${k}">${escHtml(s.name)}${s.builtin ? '' : ' (δικό σου)'}${s.shortcut ? ' — ' + s.shortcut : ''}</option>`).join('')}</select>
      <div class="ms-row"><button type="button" class="pill sm" data-mg="modify">Τροποποίηση…</button><button type="button" class="pill sm" data-mg="delete">Διαγραφή</button><button type="button" class="pill sm" data-mg="new">Νέο στυλ…</button></div></div>
    <div data-mtp="rec" hidden><p class="muted small">Επίλεξε ποια στυλ προτείνονται στη συλλογή Στυλ.</p><div class="checks2">${Object.entries(all).filter(([, s]) => s.type !== 'table' && s.type !== 'list').map(([k, s]) => `<label><input type="checkbox" data-rec="${k}" ${s.quick !== false && !hidden().includes(k) ? 'checked' : ''}> ${escHtml(s.name)}</label>`).join('')}</div></div>
    <div data-mtp="res" hidden><p class="muted small">Τα στυλ με σημάδι δεν επιτρέπονται όταν το έγγραφο είναι σε «Περιορισμό επεξεργασίας».</p><div class="checks2">${Object.entries(all).map(([k, s]) => `<label><input type="checkbox" data-res="${k}" ${restricted.includes(k) ? 'checked' : ''}> ${escHtml(s.name)}</label>`).join('')}</div></div>
    <div data-mtp="def" hidden><div class="grid2"><div><label>Γραμματοσειρά</label><input type="text" id="dfFont" list="defaultFontList" value="${escHtml(state.page.design.bodyFont || 'Calibri')}"></div><div><label>Μέγεθος</label><input type="number" id="dfSize" value="${state.page.design.bodySize || 11}"></div>
      <div><label>Διάστημα μετά (pt)</label><input type="number" id="dfAfter" value="${(state.page.design.pspace || '8|1.15').split('|')[0]}"></div><div><label>Διάστιχο</label><input type="number" step="0.05" id="dfLh" value="${(state.page.design.pspace || '8|1.15').split('|')[1]}"></div></div>
      <div class="ms-row"><label class="tg"><input type="radio" name="dfScope" value="doc" checked> Μόνο σε αυτό το έγγραφο</label><label class="tg"><input type="radio" name="dfScope" value="all"> Νέα έγγραφα</label></div></div>
    <div data-mtp="org" hidden><p class="muted small">Αντέγραψε στυλ από άλλο έγγραφο Word (.docx/.dotx) σε αυτό, ή αποθήκευσε τα στυλ αυτού του εγγράφου ως προεπιλογή για τα νέα.</p>
      <div class="ms-row"><button type="button" class="pill sm" data-mg="import">Εισαγωγή στυλ από αρχείο…</button><button type="button" class="pill sm" data-mg="saveDefault">Αποθήκευση στυλ ως προεπιλογή νέων εγγράφων</button><button type="button" class="pill sm" data-mg="resetDefault">Επαναφορά αρχικών στυλ</button></div><div id="orgInfo" class="muted small"></div></div>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => {
    d.querySelectorAll('[data-mt]').forEach((b) => b.addEventListener('click', () => { d.querySelectorAll('[data-mt]').forEach((x) => x.classList.toggle('on', x === b)); d.querySelectorAll('[data-mtp]').forEach((p) => { p.hidden = p.dataset.mtp !== b.dataset.mt; }); }));
    d.querySelectorAll('[data-mg]').forEach((b) => b.addEventListener('click', async () => {
      const k = b.dataset.mg; const id = d.querySelector('#mgList').value;
      if (k === 'modify' && id) { d.close('cancel'); modifyStyle(id); }
      else if (k === 'new') { d.close('cancel'); modifyStyle(null, true); }
      else if (k === 'delete' && id) { if (BUILTIN[id]) { delete custom()[id]; toast('Το ενσωματωμένο στυλ επανήλθε στις αρχικές ρυθμίσεις.'); } else delete custom()[id]; setDirty(true); refreshAll(); d.querySelector(`#mgList option[value="${id}"]`)?.remove(); }
      else if (k === 'import') { const n = await importStylesFromFile(); d.querySelector('#orgInfo').textContent = n ? `Εισήχθησαν ${n} στυλ.` : 'Δεν βρέθηκαν στυλ.'; }
      else if (k === 'saveDefault') { store.set('defaultStyles', JSON.parse(JSON.stringify(custom()))); d.querySelector('#orgInfo').textContent = 'Τα στυλ θα χρησιμοποιούνται στα νέα έγγραφα.'; }
      else if (k === 'resetDefault') { store.set('defaultStyles', {}); d.querySelector('#orgInfo').textContent = 'Τα νέα έγγραφα θα έχουν τα αρχικά στυλ.'; }
    }));
  });
  if (r !== 'ok') return;
  const hq = []; $$('[data-rec]').forEach((c) => { if (!c.checked) hq.push(c.dataset.rec); }); store.set('hiddenQuick', hq);
  state.page.restrictedStyles = $$('[data-res]').filter((c) => c.checked).map((c) => c.dataset.res);
  const dd = state.page.design; dd.bodyFont = $('#dfFont').value.trim() === 'Calibri' ? '' : $('#dfFont').value.trim(); dd.bodySize = +$('#dfSize').value || 11; dd.pspace = `${+$('#dfAfter').value || 0}|${+$('#dfLh').value || 1.15}`;
  if (document.querySelector('input[name="dfScope"]:checked')?.value === 'all') { store.set('defaultFont', $('#dfFont').value.trim() || 'Calibri'); store.set('defaultSize', dd.bodySize); store.set('defaultDesign', { ...(store.get('defaultDesign', {}) || {}), pspace: dd.pspace, bodyFont: dd.bodyFont, bodySize: dd.bodySize }); }
  setDirty(true); refreshAll(); applyDesign();
}
/** Οργανωτής: εισαγωγή στυλ από το styles.xml άλλου εγγράφου. */
async function importStylesFromFile() {
  const f = await P.openFile(); if (!f) return 0;
  try {
    const JSZip = (await import('jszip')).default; const zip = await JSZip.loadAsync(f.data);
    const xml = await zip.file('word/styles.xml')?.async('string'); if (!xml) return 0;
    const n = importStylesXml(xml); setDirty(true); refreshAll(); return n;
  } catch (e) { toast('Δεν ήταν δυνατή η ανάγνωση: ' + escHtml(e.message || e), null, true); return 0; }
}
/** Μετατρέπει τα στυλ του Word (styles.xml) σε στυλ του DOC. Επιστρέφει πόσα προστέθηκαν. */
export function importStylesXml(xml, onlyCustom = false) {
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const d = new DOMParser().parseFromString(xml, 'application/xml'); let n = 0;
  const g = (el, tag) => el?.getElementsByTagNameNS(W, tag)[0]; const v = (el) => el?.getAttributeNS(W, 'val') ?? el?.getAttribute('w:val');
  for (const s of d.getElementsByTagNameNS(W, 'style')) {
    const type = s.getAttributeNS(W, 'type') || s.getAttribute('w:type'); const sid = s.getAttributeNS(W, 'styleId') || s.getAttribute('w:styleId');
    const name = v(g(s, 'name')) || sid;
    if (!['paragraph', 'character', 'table'].includes(type) || /^(Normal|Heading\d|Title|Subtitle|DefaultParagraphFont|TableNormal|NoList|Quote|IntenseQuote|ListParagraph|NoSpacing)$/i.test(sid)) continue;
    if (onlyCustom && s.getAttributeNS(W, 'customStyle') !== '1' && s.getAttribute('w:customStyle') !== '1') continue;
    const rPr = g(s, 'rPr'); const pPr = g(s, 'pPr'); const id = /^u_/.test(sid) ? sid : 'w_' + sid;
    const font = {};
    if (rPr) { if (g(rPr, 'b') && v(g(rPr, 'b')) !== '0') font.bold = true; if (g(rPr, 'i') && v(g(rPr, 'i')) !== '0') font.italic = true; if (g(rPr, 'u') && v(g(rPr, 'u')) !== 'none') font.underline = true;
      const sz = v(g(rPr, 'sz')); if (sz) font.size = +sz / 2; const c = v(g(rPr, 'color')); if (c && c !== 'auto') font.color = '#' + c;
      const rf = g(rPr, 'rFonts'); const fam = rf && (rf.getAttributeNS(W, 'ascii') || rf.getAttribute('w:ascii')); if (fam) font.family = fam; if (g(rPr, 'caps')) font.caps = true; }
    const para = {};
    if (pPr) { const jc = v(g(pPr, 'jc')); if (jc) para.align = { both: 'justify', center: 'center', right: 'right', end: 'right' }[jc] || null; const sp = g(pPr, 'spacing'); if (sp) { const b = sp.getAttributeNS(W, 'before') || sp.getAttribute('w:before'); const a = sp.getAttributeNS(W, 'after') || sp.getAttribute('w:after'); if (b) para.before = +b / 20; if (a) para.after = +a / 20; }
      const ind = g(pPr, 'ind'); const l = ind && (ind.getAttributeNS(W, 'left') || ind.getAttribute('w:left') || ind.getAttribute('w:start')); if (l) para.left = +l / 20; if (g(pPr, 'keepNext')) para.keepNext = true; }
    Object.keys(para).forEach((k) => para[k] == null && delete para[k]);
    custom()[id] = { name, type: type === 'character' ? 'character' : type === 'table' ? 'table' : 'paragraph', basedOn: null, next: id, quick: type !== 'table', font, para, wordId: sid };
    n++;
  }
  return n;
}

/* ---------- Σήμανση ασυνεπειών μορφοποίησης ---------- */
function markInconsistencies() {
  const on = store.get('markInconsistent', false);
  editor.view.dom.querySelectorAll('.fmt-inconsistent').forEach((el) => el.classList.remove('fmt-inconsistent'));
  if (!on) return;
  const groups = new Map();
  editor.state.doc.descendants((n, pos) => {
    if (!n.isTextblock || !n.textContent.trim()) return n.isBlock;
    const sid = n.type.name === 'heading' ? 'h' + n.attrs.level : n.attrs.pstyle || 'p';
    const sizes = new Set(); n.forEach((c) => { if (c.isText) sizes.add((c.marks.find((m) => m.type.name === 'textStyle')?.attrs.fontSize) || '-'); });
    const key = [...sizes].sort().join('|');
    if (!groups.has(sid)) groups.set(sid, new Map());
    const g = groups.get(sid); g.set(key, [...(g.get(key) || []), pos]);
    return false;
  });
  for (const g of groups.values()) {
    if (g.size < 2) continue;
    const major = [...g.entries()].sort((a, b) => b[1].length - a[1].length)[0][0];
    for (const [k, list] of g) if (k !== major) list.forEach((pos) => editor.view.nodeDOM(pos)?.classList?.add('fmt-inconsistent'));
  }
}

/* ---------- Συντομεύσεις στυλ ---------- */
function keyName(e) { return [e.ctrlKey && 'Ctrl', e.altKey && 'Alt', e.shiftKey && 'Shift', e.key.length === 1 ? e.key.toUpperCase() : e.key].filter(Boolean).join('+'); }

export function refreshAll() { applyStyleCss(); renderGallery(); renderPane(); }

export function init() {
  // στυλ που ορίστηκαν ως προεπιλογή για νέα έγγραφα
  if (!state.page.styles) state.page.styles = JSON.parse(JSON.stringify(store.get('defaultStyles', {}) || {}));
  refreshAll();
  $('#stylesGallery').addEventListener('click', (e) => { const b = e.target.closest('[data-style]'); if (b) applyStyleById(b.dataset.style); }, true);
  $('#stylesGallery').addEventListener('contextmenu', (e) => { const b = e.target.closest('[data-style]'); if (b) galleryMenu(e, b.dataset.style); });
  editor.on('selectionUpdate', () => { if (!$('#stylesPane')?.hidden) renderPaneSoon(); });
  editor.on('update', () => { if (store.get('markInconsistent', false)) inconsistSoon(); });
  // «Αυτόματη ενημέρωση»: αλλαγή μορφοποίησης σε παράγραφο με τέτοιο στυλ ενημερώνει το στυλ
  document.addEventListener('keydown', (e) => {
    if (!(e.ctrlKey || e.altKey) || ['Control', 'Alt', 'Shift', 'Meta'].includes(e.key)) return;
    const k = keyName(e); const hit = Object.entries(allStyles()).find(([, s]) => s.shortcut === k);
    if (hit) { e.preventDefault(); e.stopPropagation(); applyStyleById(hit[0]); return; }
    if (k === 'Ctrl+Shift+S') { e.preventDefault(); e.stopPropagation(); applyStylesBox(); }
    if (k === 'Ctrl+Alt+Shift+S') { e.preventDefault(); e.stopPropagation(); openPane('styles'); }
    if (k === 'Ctrl+Alt+Enter') { e.preventDefault(); e.stopPropagation(); ch().updateAttributes(editor.isActive('heading') ? 'heading' : 'paragraph', { runIn: true }).splitBlock().run(); }
  }, true);
  document.addEventListener('keydown', (e) => { if (e.key === 'F1' && e.shiftKey) { e.preventDefault(); openPane('reveal'); } });
  Object.assign(commands, {
    stylesPane: () => openPane('styles'), styleInspector: () => openPane('inspector'), revealFormatting: () => openPane('reveal'),
    applyStylesBox, manageStyles, newStyle: () => modifyStyle(null, true), modifyCurrentStyle: () => modifyStyle(currentStyleId()), updateStyleToMatch: () => updateStyleToMatch(),
    selectStyleInstances: () => selectStyleInstances(), selectSimilar, styleSeparator: () => ch().updateAttributes(editor.isActive('heading') ? 'heading' : 'paragraph', { runIn: true }).splitBlock().run(),
    toggleInconsistencies: () => { store.set('markInconsistent', !store.get('markInconsistent', false)); markInconsistencies(); toast(store.get('markInconsistent') ? 'Σημαίνονται οι ασυνέπειες μορφοποίησης (μπλε κυματιστή γραμμή).' : 'Η σήμανση ασυνεπειών απενεργοποιήθηκε.'); },
    stylesMenu: () => { closeMenus(); openPane('styles'); },
  });
  setTimeout(markInconsistencies, 500);
}
let paneT; const renderPaneSoon = () => { clearTimeout(paneT); paneT = setTimeout(renderPane, 120); };
let incT; const inconsistSoon = () => { clearTimeout(incT); incT = setTimeout(markInconsistencies, 600); };
