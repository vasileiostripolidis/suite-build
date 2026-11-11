// «Μορφή κελιών» (Ctrl+1): Αριθμός, Στοίχιση, Γραμματοσειρά, Περίγραμμα, Γέμισμα, Προστασία.
// Εφαρμόζονται μόνο όσα άλλαξε ο χρήστης (όπως στο Excel), ώστε σε πολλαπλή επιλογή να μη χάνονται οι υπόλοιπες μορφές.
// Ο ίδιος διάλογος χρησιμοποιείται και για τη μορφή της μορφοποίησης υπό όρους (λειτουργία «dxf»).
import { S, sheet, lastRange, toast } from './state.js';
import { styleAt, styleIndexAt, intern, merge } from '../core/styles.js';
import { format } from '../engine/numfmt.js';
import { applyStyle } from './actions.js';
import { mergeCommand, selectionMerged } from './merge.js';
import { render } from './grid.js';
import { MAX_ROWS, MAX_COLS } from '../engine/address.js';

const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
export const PALETTE = [
  '#ffffff', '#000000', '#e7e6e6', '#44546a', '#4472c4', '#ed7d31', '#a5a5a5', '#ffc000', '#5b9bd5', '#70ad47',
  '#f2f2f2', '#7f7f7f', '#d0cece', '#d6dce4', '#d9e2f3', '#fbe5d5', '#ededed', '#fff2cc', '#deebf6', '#e2efd9',
  '#d8d8d8', '#595959', '#aeabab', '#adb9ca', '#b4c6e7', '#f7cbac', '#dbdbdb', '#fee599', '#bdd7ee', '#c5e0b3',
  '#bfbfbf', '#3f3f3f', '#757070', '#8496b0', '#8eaadb', '#f4b183', '#c9c9c9', '#ffd965', '#9cc3e5', '#a8d08d',
  '#a5a5a5', '#262626', '#3a3838', '#323f4f', '#2f5496', '#c55a11', '#7b7b7b', '#bf9000', '#2e75b5', '#538135',
  '#c00000', '#ff0000', '#ffc000', '#ffff00', '#92d050', '#00b050', '#00b0f0', '#0070c0', '#002060', '#7030a0',
];
const FONTS = ['Calibri', 'Aptos', 'Arial', 'Arial Narrow', 'Cambria', 'Candara', 'Century Gothic', 'Consolas', 'Constantia', 'Corbel', 'Courier New', 'Franklin Gothic Medium', 'Garamond', 'Georgia', 'Palatino Linotype', 'Segoe UI', 'Tahoma', 'Times New Roman', 'Trebuchet MS', 'Verdana'];
const SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
export const LINE_STYLES = ['thin', 'hair', 'dotted', 'dashDotDot', 'dashDot', 'dashed', 'medium', 'mediumDashDotDot', 'slantDashDot', 'mediumDashDot', 'mediumDashed', 'thick', 'double'];

/* ======================= Κατηγορίες αριθμών ======================= */
const CURR = { '€': { pre: '', post: ' €' }, '$': { pre: '"$"', post: '' }, '£': { pre: '"£"', post: '' }, '¥': { pre: '"¥"', post: '' }, 'CHF': { pre: '', post: ' "CHF"' }, '': { pre: '', post: '' } };
const NEG = [ // κείμενο λίστας, κατασκευή κώδικα από το θετικό τμήμα
  { label: '-1234.10', make: (p) => p },
  { label: '1234.10', red: true, make: (p) => `${p};[Red]${p}` },
  { label: '-1234.10', red: true, make: (p) => `${p};[Red]-${p}` },
  { label: '(1234.10)', make: (p) => `${p}_);(${p})` },
  { label: '(1234.10)', red: true, make: (p) => `${p}_);[Red](${p})` },
];
const DATE_FMTS = ['d/m/yyyy', 'dd/mm/yyyy', 'd/m/yy', 'dddd, d mmmm yyyy', 'd mmmm yyyy', 'd-mmm-yy', 'd-mmm', 'mmm-yy', 'mmmm yyyy', 'mmmm-yy', 'yyyy-mm-dd', 'd/m/yyyy h:mm', 'd/m/yy h:mm AM/PM'];
const TIME_FMTS = ['h:mm', 'h:mm:ss', 'h:mm AM/PM', 'h:mm:ss AM/PM', 'mm:ss', 'mm:ss.0', '[h]:mm:ss', 'd/m/yyyy h:mm'];
const FRAC_FMTS = [['# ?/?', 'Έως ένα ψηφίο (1/4)'], ['# ??/??', 'Έως δύο ψηφία (21/25)'], ['# ???/???', 'Έως τρία ψηφία (312/943)'], ['# ?/2', 'Δεύτερα (1/2)'], ['# ?/4', 'Τέταρτα (2/4)'], ['# ?/8', 'Όγδοα (4/8)'], ['# ??/16', 'Δέκατα έκτα (8/16)'], ['# ?/10', 'Δέκατα (3/10)'], ['# ??/100', 'Εκατοστά (30/100)']];
const SPECIAL = [['00000', 'Ταχυδρομικός κώδικας (5 ψηφία)'], ['000 00', 'Ταχυδρομικός κώδικας (ΤΚ με κενό)'], ['000000000', 'ΑΦΜ (9 ψηφία)'], ['0000000000', 'Τηλέφωνο (10 ψηφία)'], ['00000000000', 'ΑΜΚΑ (11 ψηφία)']];
const CUSTOM_LIST = ['General', '0', '0.00', '#,##0', '#,##0.00', '#,##0;-#,##0', '#,##0;[Red]-#,##0', '#,##0.00;[Red]-#,##0.00', '#,##0.00 €', '0%', '0.00%', '0.00E+00', '##0.0E+0', '# ?/?', '# ??/??', 'd/m/yyyy', 'd-mmm-yy', 'd-mmm', 'mmm-yy', 'h:mm AM/PM', 'h:mm:ss AM/PM', 'h:mm', 'h:mm:ss', 'd/m/yyyy h:mm', 'mm:ss', '[h]:mm:ss', 'mm:ss.0', '@', '_-* #,##0.00 €_-;-* #,##0.00 €_-;_-* "-"?? €_-;_-@_-', '[Blue]#,##0;[Red]-#,##0;0', '[>=1000000]0.0,," εκ.";[>=1000]0.0," χιλ.";0'];
const CATS = [['general', 'Γενική'], ['number', 'Αριθμός'], ['currency', 'Νομισματική'], ['accounting', 'Λογιστική'], ['date', 'Ημερομηνία'], ['time', 'Ώρα'], ['percent', 'Ποσοστό'], ['fraction', 'Κλάσμα'], ['scientific', 'Επιστημονική'], ['text', 'Κείμενο'], ['special', 'Ειδική'], ['custom', 'Προσαρμοσμένη']];
const decs = (n) => (n > 0 ? '.' + '0'.repeat(n) : '');
/** Κατηγορία και επιλογές από υπάρχοντα κώδικα μορφής. */
function detect(code) {
  const c = code || 'General';
  if (c === 'General') return { cat: 'general' };
  if (c === '@') return { cat: 'text' };
  if (SPECIAL.some(([x]) => x === c)) return { cat: 'special', code: c };
  if (FRAC_FMTS.some(([x]) => x === c)) return { cat: 'fraction', code: c };
  let m;
  if ((m = /^0(?:\.(0+))?%$/.exec(c))) return { cat: 'percent', dec: m[1]?.length || 0 };
  if ((m = /^0(?:\.(0+))?E\+00$/.exec(c))) return { cat: 'scientific', dec: m[1]?.length || 0 };
  if ((m = /^_-\* #,##0(?:\.(0+))?( €|)_-/.exec(c))) return { cat: 'accounting', dec: m[1]?.length || 0, sym: m[2] ? '€' : '' };
  const pos = c.split(';')[0].replace(/_\)$/, '');
  if ((m = /^(#,##)?0(?:\.(0+))?$/.exec(pos))) { const ni = NEG.findIndex((n) => n.make(pos) === c); if (ni >= 0) return { cat: 'number', dec: m[2]?.length || 0, sep: !!m[1], neg: ni }; }
  for (const [sym, x] of Object.entries(CURR)) { if (!sym) continue; const re = new RegExp('^' + x.pre.replace(/[$"£¥]/g, (q) => '\\' + q) + '#,##0(?:\\.(0+))?' + x.post.replace(/[€"]/g, (q) => '\\' + q) + '$'); if ((m = re.exec(pos))) { const ni = NEG.findIndex((n) => n.make(pos) === c); if (ni >= 0) return { cat: 'currency', dec: m[1]?.length || 0, sym, neg: ni }; } }
  if (DATE_FMTS.includes(c)) return { cat: 'date', code: c };
  if (TIME_FMTS.includes(c)) return { cat: 'time', code: c };
  return { cat: 'custom', code: c };
}
function build(st) {
  switch (st.cat) {
    case 'general': return 'General';
    case 'number': { const p = (st.sep ? '#,##0' : '0') + decs(st.dec); return NEG[st.neg || 0].make(p); }
    case 'currency': { const x = CURR[st.sym ?? '€']; const p = x.pre + '#,##0' + decs(st.dec) + x.post; return NEG[st.neg || 0].make(p); }
    case 'accounting': { const s = st.sym === '€' ? ' €' : ''; const d = decs(st.dec); return `_-* #,##0${d}${s}_-;-* #,##0${d}${s}_-;_-* "-"${st.dec ? '??' : ''}${s}_-;_-@_-`; }
    case 'percent': return '0' + decs(st.dec) + '%';
    case 'scientific': return '0' + decs(st.dec) + 'E+00';
    case 'text': return '@';
    default: return st.code || 'General';
  }
}

/* ======================= Διάλογος ======================= */
/**
 * opts.dxf: λειτουργία για μορφοποίηση υπό όρους (χωρίς στοίχιση/προστασία, επιστρέφει αντικείμενο στυλ).
 * opts.initial: αρχικό στυλ (για dxf).
 */
export function formatCellsDialog(tab = 'number', opts = {}) {
  const dxf = !!opts.dxf;
  const st0 = dxf ? (opts.initial || {}) : styleAt(S.wb, sheet(), S.sel.r, S.sel.c);
  const sample = dxf ? 1234.5 : (() => { const v = S.wb.getValue(S.si, S.sel.r, S.sel.c); return typeof v === 'number' ? v : v == null ? 1234.5 : v; })();
  const touched = new Set();
  const num = { ...detect(st0.numFmt), ...{} }; if (num.dec == null) num.dec = 2; if (num.neg == null) num.neg = 0; if (num.sep == null) num.sep = num.cat === 'number' ? false : true; if (num.sym == null) num.sym = '€';
  const al = { ...(st0.align || {}) }; const fo = { ...(st0.font || {}) }; let fill = st0.fill?.color ?? null;
  const prot = { locked: st0.locked !== false, hidden: !!st0.hidden };
  const merged = !dxf && selectionMerged(); let mergeVal = merged;
  // περιγράμματα: κατάσταση κάθε πλευράς (undefined = αμετάβλητο, null = καμία, {style,color})
  const g0 = lastRange(); const multiR = g0.r2 > g0.r1; const multiC = g0.c2 > g0.c1;
  const bd = { t: st0.border?.t, b: st0.border?.b, l: st0.border?.l, r: st0.border?.r, h: undefined, v: undefined }; const bdTouched = new Set();
  let line = { style: 'thin', color: '#000000' };
  const tabs = dxf ? [['number', 'Αριθμός'], ['font', 'Γραμματοσειρά'], ['border', 'Περίγραμμα'], ['fill', 'Γέμισμα']] : [['number', 'Αριθμός'], ['align', 'Στοίχιση'], ['font', 'Γραμματοσειρά'], ['border', 'Περίγραμμα'], ['fill', 'Γέμισμα'], ['protect', 'Προστασία']];
  if (!tabs.some(([k]) => k === tab)) tab = 'number';

  return new Promise((resolve) => {
    const d = document.createElement('dialog'); d.className = 'fc-dlg';
    d.innerHTML = `<form method="dialog"><div class="dlg-h">${dxf ? 'Μορφή κελιών (μορφοποίηση υπό όρους)' : 'Μορφή κελιών'}</div>
      <div class="fc-tabs">${tabs.map(([k, l]) => `<button type="button" data-t="${k}">${l}</button>`).join('')}</div>
      <div class="dlg-b fc-body"></div>
      <div class="dlg-f">${dxf ? '<button class="pbtn" type="button" data-clear style="margin-right:auto">Απαλοιφή</button>' : ''}<button class="pbtn" type="button" data-x>Άκυρο</button><button class="pbtn primary" value="ok">OK</button></div></form>`;
    document.body.appendChild(d);
    const body = d.querySelector('.fc-body'); let ok = false;
    const show = (k) => { tab = k; d.querySelectorAll('.fc-tabs button').forEach((b) => b.classList.toggle('on', b.dataset.t === k)); body.innerHTML = PAGES[k](); wire[k]?.(); };
    const $b = (s) => body.querySelector(s);

    /* ---------- Αριθμός ---------- */
    const sampleText = () => { try { const code = build(num); const v = num.cat === 'text' ? String(sample) : sample; const r = format(v, code); return `<span style="color:${r.color || 'inherit'}">${esc(r.text)}</span>`; } catch { return '<span style="color:#c00">Μη έγκυρη μορφή</span>'; } };
    const numOpts = () => {
      const decIn = `<label>Δεκαδικά ψηφία: <input type="number" min="0" max="30" data-n="dec" value="${num.dec}" style="width:60px"></label>`;
      const negList = (withSym) => `<div class="fc-lbl">Αρνητικοί αριθμοί:</div><select size="5" data-n="neg" class="fc-list">${NEG.map((n, i) => { const p = withSym ? (CURR[num.sym ?? '€'].pre.replace(/"/g, '') + n.label.replace('-', '').replace(/[()]/g, '') + CURR[num.sym ?? '€'].post.replace(/"/g, '')) : n.label; const txt = n.label.startsWith('(') ? `(${p.replace(/[()]/g, '')})` : n.label.startsWith('-') ? '-' + p.replace(/^-/, '') : p; return `<option value="${i}"${i === num.neg ? ' selected' : ''} style="${n.red ? 'color:#c00' : ''}">${esc(txt)}</option>`; }).join('')}</select>`;
      switch (num.cat) {
        case 'general': return '<div class="fc-note">Τα κελιά με γενική μορφή δεν έχουν συγκεκριμένη μορφή αριθμού.</div>';
        case 'number': return `${decIn}<label><input type="checkbox" data-n="sep"${num.sep ? ' checked' : ''}> Χρήση διαχωριστικού χιλιάδων</label>${negList(false)}`;
        case 'currency': return `${decIn}<label>Σύμβολο: <select data-n="sym">${Object.keys(CURR).map((k) => `<option value="${k}"${k === num.sym ? ' selected' : ''}>${k || 'Κανένα'}</option>`).join('')}</select></label>${negList(true)}`;
        case 'accounting': return `${decIn}<label>Σύμβολο: <select data-n="sym"><option value="€"${num.sym === '€' ? ' selected' : ''}>€</option><option value=""${num.sym !== '€' ? ' selected' : ''}>Κανένα</option></select></label><div class="fc-note">Στοιχίζει τα σύμβολα νομίσματος και τις υποδιαστολές σε μια στήλη.</div>`;
        case 'date': return `<div class="fc-lbl">Τύπος:</div><select size="10" data-n="code" class="fc-list">${DATE_FMTS.map((f) => `<option value="${esc(f)}"${f === num.code ? ' selected' : ''}>${esc(format(45383.5625, f).text)}</option>`).join('')}</select>`;
        case 'time': return `<div class="fc-lbl">Τύπος:</div><select size="8" data-n="code" class="fc-list">${TIME_FMTS.map((f) => `<option value="${esc(f)}"${f === num.code ? ' selected' : ''}>${esc(format(45383.5625, f).text)}</option>`).join('')}</select>`;
        case 'percent': case 'scientific': return decIn;
        case 'fraction': return `<div class="fc-lbl">Τύπος:</div><select size="9" data-n="code" class="fc-list">${FRAC_FMTS.map(([f, l]) => `<option value="${esc(f)}"${f === num.code ? ' selected' : ''}>${l}</option>`).join('')}</select>`;
        case 'text': return '<div class="fc-note">Τα κελιά με μορφή κειμένου εμφανίζονται ακριβώς όπως πληκτρολογούνται, ακόμα και οι αριθμοί.</div>';
        case 'special': return `<div class="fc-lbl">Τύπος:</div><select size="5" data-n="code" class="fc-list">${SPECIAL.map(([f, l]) => `<option value="${esc(f)}"${f === num.code ? ' selected' : ''}>${l}</option>`).join('')}</select>`;
        case 'custom': return `<div class="fc-lbl">Τύπος:</div><input data-n="code" value="${esc(num.code || build(num))}" style="width:100%" spellcheck="false"><select size="9" data-n="pick" class="fc-list" style="margin-top:6px">${CUSTOM_LIST.map((f) => `<option value="${esc(f)}"${f === num.code ? ' selected' : ''}>${esc(f)}</option>`).join('')}</select>`;
      }
      return '';
    };
    const PAGES = {
      number: () => `<div class="fc-num"><div><div class="fc-lbl">Κατηγορία:</div><select size="12" class="fc-list" data-cat>${CATS.map(([k, l]) => `<option value="${k}"${k === num.cat ? ' selected' : ''}>${l}</option>`).join('')}</select></div>
        <div class="fc-right"><fieldset><legend>Δείγμα</legend><div class="fc-sample" data-sample>${sampleText()}</div></fieldset><div data-opts>${numOpts()}</div></div></div>`,
      align: () => `<div class="fc-grid2"><fieldset><legend>Στοίχιση κειμένου</legend>
          <label>Οριζόντια:<select data-a="h">${[['', 'Γενική'], ['left', 'Αριστερά (Εσοχή)'], ['center', 'Στο κέντρο'], ['right', 'Δεξιά (Εσοχή)'], ['fill', 'Γέμισμα'], ['justify', 'Πλήρης στοίχιση'], ['centerContinuous', 'Κεντράρισμα στην επιλογή'], ['distributed', 'Κατανεμημένη (Εσοχή)']].map(([v, l]) => `<option value="${v}"${(al.h || '') === v ? ' selected' : ''}>${l}</option>`).join('')}</select></label>
          <label>Εσοχή: <input type="number" min="0" max="15" data-a="indent" value="${al.indent || 0}" style="width:60px"></label>
          <label>Κατακόρυφη:<select data-a="v">${[['top', 'Επάνω'], ['center', 'Στο κέντρο'], ['', 'Κάτω'], ['justify', 'Πλήρης στοίχιση'], ['distributed', 'Κατανεμημένη']].map(([v, l]) => `<option value="${v}"${(al.v || '') === v ? ' selected' : ''}>${l}</option>`).join('')}</select></label></fieldset>
        <fieldset><legend>Προσανατολισμός</legend><div class="fc-orient"><canvas width="110" height="110" data-orient></canvas><div><label>Μοίρες: <input type="number" min="-90" max="90" data-a="rotate" value="${al.rotate === 255 ? 0 : al.rotate || 0}" style="width:64px"></label><label><input type="checkbox" data-a="vert"${al.rotate === 255 ? ' checked' : ''}> Κατακόρυφο κείμενο</label></div></div></fieldset>
        <fieldset style="grid-column:1/3"><legend>Έλεγχος κειμένου</legend><label><input type="checkbox" data-a="wrap"${al.wrap ? ' checked' : ''}> Αναδίπλωση κειμένου</label> <label><input type="checkbox" data-a="shrink"${al.shrink ? ' checked' : ''}> Σμίκρυνση για προσαρμογή</label> <label><input type="checkbox" data-merge${mergeVal ? ' checked' : ''}> Συγχώνευση κελιών</label></fieldset></div>`,
      font: () => `<div class="fc-font"><label>Γραμματοσειρά:<input data-f="name" list="fcFonts" value="${esc(fo.name || 'Calibri')}"><datalist id="fcFonts">${FONTS.map((f) => `<option value="${f}">`).join('')}</datalist></label>
        <label>Στυλ:<select data-f="style">${[['', 'Κανονική'], ['i', 'Πλάγια'], ['b', 'Έντονη'], ['bi', 'Έντονη πλάγια']].map(([v, l]) => `<option value="${v}"${(fo.b ? 'b' : '') + (fo.i ? 'i' : '') === v ? ' selected' : ''}>${l}</option>`).join('')}</select></label>
        <label>Μέγεθος:<input data-f="size" list="fcSizes" value="${fo.size || 11}" style="width:70px"><datalist id="fcSizes">${SIZES.map((x) => `<option value="${x}">`).join('')}</datalist></label>
        <label>Υπογράμμιση:<select data-f="u"><option value="">Καμία</option><option value="1"${fo.u === true ? ' selected' : ''}>Μονή</option><option value="double"${fo.u === 'double' ? ' selected' : ''}>Διπλή</option></select></label>
        <label>Χρώμα:<span class="fc-colors" data-f="color">${swatches(fo.color, 'Αυτόματο')}</span></label>
        <fieldset><legend>Εφέ</legend><label><input type="checkbox" data-f="s"${fo.s ? ' checked' : ''}> Διακριτή διαγραφή</label><label><input type="checkbox" data-f="sup"${fo.va === 'superscript' ? ' checked' : ''}> Εκθέτης</label><label><input type="checkbox" data-f="sub"${fo.va === 'subscript' ? ' checked' : ''}> Δείκτης</label></fieldset>
        <fieldset class="fc-wide"><legend>Προεπισκόπηση</legend><div class="fc-preview" data-fprev>AaBbΑαΒβ 123</div></fieldset></div>`,
      border: () => `<div class="fc-border"><div><fieldset><legend>Γραμμή</legend><div class="fc-lbl">Στυλ:</div><div class="fc-lines">${['none', ...LINE_STYLES].map((s) => `<button type="button" data-line="${s}" class="${s === line.style ? 'on' : ''}" title="${s}">${s === 'none' ? 'Κανένα' : `<canvas width="70" height="10" data-ls="${s}"></canvas>`}</button>`).join('')}</div><div class="fc-lbl">Χρώμα:</div><span class="fc-colors" data-bcolor>${swatches(line.color, null)}</span></fieldset></div>
        <div><div class="fc-presets"><button type="button" data-pre="none">Κανένα</button><button type="button" data-pre="outline">Περίγραμμα</button>${!dxf && (multiR || multiC) ? '<button type="button" data-pre="inside">Εσωτερικό</button>' : ''}</div>
        <div class="fc-bbox"><div class="fc-bsides"><button type="button" data-side="t" title="Επάνω">▔</button>${!dxf && multiR ? '<button type="button" data-side="h" title="Εσωτερικό οριζόντιο">═</button>' : ''}<button type="button" data-side="b" title="Κάτω">▁</button><button type="button" data-side="l" title="Αριστερά">▏</button>${!dxf && multiC ? '<button type="button" data-side="v" title="Εσωτερικό κατακόρυφο">║</button>' : ''}<button type="button" data-side="r" title="Δεξιά">▕</button></div><canvas width="220" height="140" data-bprev></canvas></div>
        <div class="fc-note">Επίλεξε στυλ και χρώμα γραμμής και μετά κάνε κλικ στις προκαθορισμένες επιλογές ή στις πλευρές.</div></div></div>`,
      fill: () => `<div><div class="fc-lbl">Χρώμα φόντου:</div><button type="button" class="pbtn" data-nofill>Χωρίς χρώμα</button><div class="fc-pal" data-pal>${PALETTE.map((c) => `<span data-c="${c}" style="background:${c}" class="${fill && fill.toLowerCase() === c ? 'on' : ''}"></span>`).join('')}</div><label>Περισσότερα χρώματα: <input type="color" data-more value="${fill || '#ffffff'}"></label><fieldset style="margin-top:12px"><legend>Δείγμα</legend><div class="fc-fsample" data-fs style="background:${fill || 'transparent'}"></div></fieldset></div>`,
      protect: () => `<label><input type="checkbox" data-p="locked"${prot.locked ? ' checked' : ''}> Κλειδωμένο</label><br><label><input type="checkbox" data-p="hidden"${prot.hidden ? ' checked' : ''}> Κρυφό (δεν εμφανίζεται ο τύπος)</label><div class="fc-note" style="margin-top:14px">Το κλείδωμα και η απόκρυψη τύπων ισχύουν μόνο όταν το φύλλο είναι προστατευμένο (Αναθεώρηση → Προστασία φύλλου, Φάση 9).</div>`,
    };
    function swatches(cur, autoLabel) { return `${autoLabel !== null ? `<span class="sw auto${!cur ? ' on' : ''}" data-c="" title="${autoLabel}">A</span>` : ''}${PALETTE.slice(0, 10).concat(PALETTE.slice(50)).map((c) => `<span class="sw${cur && cur.toLowerCase() === c ? ' on' : ''}" data-c="${c}" style="background:${c}"></span>`).join('')}<input type="color" value="${cur || '#000000'}" title="Περισσότερα χρώματα">`; }
    const pickColor = (box, fn) => { box.addEventListener('click', (e) => { const s = e.target.closest('[data-c]'); if (!s) return; box.querySelectorAll('.sw').forEach((x) => x.classList.toggle('on', x === s)); fn(s.dataset.c || null); }); box.querySelector('input[type=color]').addEventListener('input', (e) => { box.querySelectorAll('.sw').forEach((x) => x.classList.remove('on')); fn(e.target.value); }); };

    const wire = {
      number: () => {
        const refresh = () => { $b('[data-sample]').innerHTML = sampleText(); };
        const wireOpts = () => {
          body.querySelectorAll('[data-n]').forEach((el) => el.addEventListener(el.tagName === 'INPUT' && el.type !== 'checkbox' ? 'input' : 'change', () => {
            const k = el.dataset.n; touched.add('numFmt');
            if (k === 'dec') num.dec = Math.max(0, Math.min(30, +el.value || 0)); else if (k === 'sep') num.sep = el.checked; else if (k === 'neg') num.neg = +el.value; else if (k === 'sym') { num.sym = el.value; if (num.cat === 'currency') { $b('[data-opts]').innerHTML = numOpts(); wireOpts(); } }
            else if (k === 'code') num.code = el.value; else if (k === 'pick') { num.code = el.value; $b('input[data-n=code]').value = el.value; }
            refresh();
          }));
        };
        $b('[data-cat]').addEventListener('change', (e) => { const prev = build(num); num.cat = e.target.value; if (num.cat === 'custom') num.code = prev; else if (['date', 'time', 'fraction', 'special'].includes(num.cat)) { const lst = { date: DATE_FMTS, time: TIME_FMTS, fraction: FRAC_FMTS.map((x) => x[0]), special: SPECIAL.map((x) => x[0]) }[num.cat]; if (!lst.includes(num.code)) num.code = lst[0]; } if (num.cat === 'number' && num.sep == null) num.sep = false; touched.add('numFmt'); $b('[data-opts]').innerHTML = numOpts(); wireOpts(); refresh(); });
        wireOpts();
      },
      align: () => {
        const draw = () => { const cv = $b('[data-orient]'); const x = cv.getContext('2d'); x.clearRect(0, 0, 110, 110); x.strokeStyle = '#999'; x.beginPath(); x.arc(20, 55, 50, -Math.PI / 2, Math.PI / 2); x.stroke(); const vert = al.rotate === 255; const deg = vert ? 0 : al.rotate || 0; x.save(); x.translate(20, 55); x.rotate((-deg * Math.PI) / 180); x.fillStyle = '#c00'; x.font = '12px sans-serif'; if (vert) { x.restore(); x.fillStyle = '#c00'; 'ΚΕΙΜΕΝΟ'.split('').forEach((ch, i) => x.fillText(ch, 50, 14 + i * 13)); return; } x.fillText('Κείμενο ——', 4, 4); x.restore(); };
        body.querySelectorAll('[data-a]').forEach((el) => el.addEventListener(el.type === 'checkbox' || el.tagName === 'SELECT' ? 'change' : 'input', () => {
          const k = el.dataset.a;
          if (k === 'vert') { al.rotate = el.checked ? 255 : 0; touched.add('align.rotate'); $b('[data-a=rotate]').value = 0; }
          else if (k === 'rotate') { al.rotate = Math.max(-90, Math.min(90, +el.value || 0)); touched.add('align.rotate'); $b('[data-a=vert]').checked = false; }
          else if (el.type === 'checkbox') { al[k] = el.checked; touched.add('align.' + k); }
          else if (k === 'indent') { al.indent = Math.max(0, Math.min(15, +el.value || 0)); touched.add('align.indent'); if (al.indent && !['left', 'right', 'distributed'].includes(al.h)) { al.h = 'left'; $b('[data-a=h]').value = 'left'; touched.add('align.h'); } }
          else { al[k] = el.value || null; touched.add('align.' + k); }
          draw();
        }));
        $b('[data-merge]').addEventListener('change', (e) => { mergeVal = e.target.checked; });
        draw();
      },
      font: () => {
        const prev = () => { const p = $b('[data-fprev]'); p.style.fontFamily = `"${fo.name || 'Calibri'}", Carlito, sans-serif`; p.style.fontSize = (fo.size || 11) * 1.333 + 'px'; p.style.fontWeight = fo.b ? 'bold' : 'normal'; p.style.fontStyle = fo.i ? 'italic' : 'normal'; p.style.color = fo.color || '#000'; p.style.textDecoration = [fo.u ? 'underline' : '', fo.s ? 'line-through' : ''].filter(Boolean).join(' ') || 'none'; p.style.textDecorationStyle = fo.u === 'double' ? 'double' : 'solid'; };
        body.querySelectorAll('[data-f]').forEach((el) => {
          if (el.classList.contains('fc-colors')) return pickColor(el, (c) => { fo.color = c; touched.add('font.color'); prev(); });
          el.addEventListener(el.tagName === 'INPUT' && el.type !== 'checkbox' ? 'input' : 'change', () => {
            const k = el.dataset.f;
            if (k === 'style') { fo.b = el.value.includes('b'); fo.i = el.value.includes('i'); touched.add('font.b'); touched.add('font.i'); }
            else if (k === 'size') { const n = parseFloat(String(el.value).replace(',', '.')); if (n >= 1 && n <= 409) { fo.size = n; touched.add('font.size'); } }
            else if (k === 'name') { fo.name = el.value.trim() || 'Calibri'; touched.add('font.name'); }
            else if (k === 'u') { fo.u = el.value === '1' ? true : el.value || null; touched.add('font.u'); }
            else if (k === 's') { fo.s = el.checked; touched.add('font.s'); }
            else if (k === 'sup' || k === 'sub') { const other = k === 'sup' ? 'sub' : 'sup'; if (el.checked) $b(`[data-f=${other}]`).checked = false; fo.va = el.checked ? (k === 'sup' ? 'superscript' : 'subscript') : null; touched.add('font.va'); }
            prev();
          });
        });
        prev();
      },
      border: () => {
        const lsDraw = () => body.querySelectorAll('[data-ls]').forEach((cv) => { const x = cv.getContext('2d'); x.clearRect(0, 0, 70, 10); drawLine(x, { style: cv.dataset.ls, color: '#000' }, 4, 5, 66, 5); });
        const prev = () => {
          const cv = $b('[data-bprev]'); const x = cv.getContext('2d'); x.clearRect(0, 0, 220, 140); x.fillStyle = '#fff'; x.fillRect(0, 0, 220, 140);
          const L = 20, T = 15, R = 200, B = 125; const mx = (L + R) / 2; const my = (T + B) / 2;
          x.strokeStyle = '#ccc'; x.lineWidth = 1; x.beginPath(); for (const [a, b2, c, dd] of [[L - 6, T, L, T], [L, T - 6, L, T], [R, T - 6, R, T], [R, T, R + 6, T], [L - 6, B, L, B], [L, B, L, B + 6], [R, B, R + 6, B], [R, B, R, B + 6]]) { x.moveTo(a, b2); x.lineTo(c, dd); } x.stroke();
          x.fillStyle = '#888'; x.font = '12px sans-serif'; x.textAlign = 'center'; const tx = (px, py) => x.fillText('Κείμενο', px, py);
          if (multiC && multiR) { tx((L + mx) / 2, (T + my) / 2 + 4); tx((mx + R) / 2, (T + my) / 2 + 4); tx((L + mx) / 2, (my + B) / 2 + 4); tx((mx + R) / 2, (my + B) / 2 + 4); } else if (multiC) { tx((L + mx) / 2, my + 4); tx((mx + R) / 2, my + 4); } else if (multiR) { tx(mx, (T + my) / 2 + 4); tx(mx, (my + B) / 2 + 4); } else tx(mx, my + 4);
          if (bd.t) drawLine(x, bd.t, L, T, R, T); if (bd.b) drawLine(x, bd.b, L, B, R, B); if (bd.l) drawLine(x, bd.l, L, T, L, B); if (bd.r) drawLine(x, bd.r, R, T, R, B);
          if (bd.h && multiR) drawLine(x, bd.h, L, my, R, my); if (bd.v && multiC) drawLine(x, bd.v, mx, T, mx, B);
          body.querySelectorAll('[data-side]').forEach((b) => b.classList.toggle('on', !!bd[b.dataset.side]));
        };
        body.querySelectorAll('[data-line]').forEach((b) => b.addEventListener('click', () => { body.querySelectorAll('[data-line]').forEach((x) => x.classList.toggle('on', x === b)); line = { ...line, style: b.dataset.line }; }));
        pickColor($b('[data-bcolor]'), (c) => { line = { ...line, color: c || '#000000' }; });
        const cur = () => (line.style === 'none' ? null : { style: line.style, color: line.color });
        const set = (k, v) => { bd[k] = v; bdTouched.add(k); };
        body.querySelectorAll('[data-pre]').forEach((b) => b.addEventListener('click', () => {
          const p = b.dataset.pre; const l = cur();
          if (p === 'none') for (const k of ['t', 'b', 'l', 'r', 'h', 'v']) set(k, null);
          if (p === 'outline') for (const k of ['t', 'b', 'l', 'r']) set(k, l);
          if (p === 'inside') { if (multiR) set('h', l); if (multiC) set('v', l); }
          prev();
        }));
        body.querySelectorAll('[data-side]').forEach((b) => b.addEventListener('click', () => { const k = b.dataset.side; const l = cur(); const same = bd[k] && l && bd[k].style === l.style && bd[k].color === l.color; set(k, same ? null : l); prev(); }));
        $b('[data-bprev]').addEventListener('click', (e) => { const r = e.target.getBoundingClientRect(); const px = (e.clientX - r.left) * (220 / r.width); const py = (e.clientY - r.top) * (140 / r.height); const near = [['t', Math.abs(py - 15)], ['b', Math.abs(py - 125)], ['l', Math.abs(px - 20)], ['r', Math.abs(px - 200)], ...(multiR ? [['h', Math.abs(py - 70)]] : []), ...(multiC ? [['v', Math.abs(px - 110)]] : [])].sort((a, b) => a[1] - b[1])[0]; if (near[1] < 14) { const l = cur(); const k = near[0]; const same = bd[k] && l && bd[k].style === l.style && bd[k].color === l.color; set(k, same ? null : l); prev(); } });
        lsDraw(); prev();
      },
      fill: () => {
        const upd = () => { $b('[data-fs]').style.background = fill || 'transparent'; body.querySelectorAll('[data-pal] span').forEach((s) => s.classList.toggle('on', !!fill && s.dataset.c === fill.toLowerCase())); };
        $b('[data-pal]').addEventListener('click', (e) => { const s = e.target.closest('[data-c]'); if (!s) return; fill = s.dataset.c; touched.add('fill'); upd(); });
        $b('[data-nofill]').addEventListener('click', () => { fill = null; touched.add('fill'); upd(); });
        $b('[data-more]').addEventListener('input', (e) => { fill = e.target.value; touched.add('fill'); upd(); });
      },
      protect: () => { body.querySelectorAll('[data-p]').forEach((el) => el.addEventListener('change', () => { prot[el.dataset.p] = el.checked; touched.add('prot.' + el.dataset.p); })); },
    };
    d.querySelector('.fc-tabs').addEventListener('click', (e) => { const b = e.target.closest('[data-t]'); if (b) show(b.dataset.t); });
    d.querySelector('[data-x]').addEventListener('click', () => d.close());
    d.querySelector('[data-clear]')?.addEventListener('click', () => { ok = 'clear'; d.close(); });
    d.querySelector('form').addEventListener('submit', (e) => { e.preventDefault(); if (touched.has('numFmt')) { try { format(1, build(num)); } catch { toast('Ο κώδικας μορφής δεν είναι έγκυρος.'); return; } } ok = true; d.close(); });
    d.addEventListener('close', () => {
      d.remove(); document.getElementById('cellInput')?.focus();
      if (ok === 'clear') return resolve({});
      if (!ok) return resolve(null);
      // «μπάλωμα» μόνο με όσα άλλαξαν
      const patch = {};
      if (touched.has('numFmt')) { const c = build(num); patch.numFmt = c === 'General' ? null : c; }
      for (const t of touched) { const [grp, k] = t.split('.'); if (grp === 'align') { patch.align ||= {}; const v = al[k]; patch.align[k] = v === false || v === '' || v === 0 && k !== 'rotate' ? null : k === 'rotate' && !v ? null : v; } if (grp === 'font') { patch.font ||= {}; const v = fo[k]; patch.font[k] = v === false || v === '' ? null : k === 'name' && v === 'Calibri' ? null : k === 'size' && v === 11 ? null : k === 'color' && !v ? null : v; } }
      if (touched.has('fill')) patch.fill = fill ? { color: fill } : null;
      if (touched.has('prot.locked')) patch.locked = prot.locked ? null : false; if (touched.has('prot.hidden')) patch.hidden = prot.hidden || null;
      if (dxf) { // πλήρες αντικείμενο για τη μορφοποίηση υπό όρους
        let st = merge(st0, patch); const b = { ...(st.border || {}) }; for (const k of ['t', 'b', 'l', 'r']) if (bdTouched.has(k)) { if (bd[k]) b[k] = bd[k]; else delete b[k]; } st = { ...st }; if (Object.keys(b).length) st.border = b; else delete st.border;
        return resolve(st);
      }
      applyFormat(patch, bdTouched.size ? { ...Object.fromEntries([...bdTouched].map((k) => [k, bd[k]])) } : null);
      if (mergeVal !== merged) mergeCommand(mergeVal ? 'cells' : 'unmerge');
      resolve(true);
    });
    d.showModal(); show(tab);
  });
}

/** Εφαρμογή μορφής και περιγραμμάτων ως μία ενέργεια αναίρεσης. border: {t,b,l,r,h,v} με null = αφαίρεση. */
export function applyFormat(patch, border) {
  const sh = sheet(); const si = S.si;
  S.doc.change('Μορφή κελιών', () => {
    if (Object.keys(patch).length) applyStyle(patch);
    if (!border) return;
    for (const g of S.sel.ranges) {
      if (g.r2 - g.r1 >= MAX_ROWS - 1 || g.c2 - g.c1 >= MAX_COLS - 1) continue; // περιγράμματα σε ολόκληρες γραμμές/στήλες: όχι
      for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) {
        const st = S.wb.styles[styleIndexAt(sh, r, c)] || {}; const b = { ...(st.border || {}) };
        const sides = { t: r === g.r1 ? 't' : 'h', b: r === g.r2 ? 'b' : 'h', l: c === g.c1 ? 'l' : 'v', r: c === g.c2 ? 'r' : 'v' };
        let changed = false;
        for (const [side, src] of Object.entries(sides)) { if (!(src in border)) continue; changed = true; if (border[src]) b[side] = border[src]; else delete b[side]; }
        if (!changed) continue;
        const ns = { ...st }; if (Object.keys(b).length) ns.border = b; else delete ns.border;
        S.doc.styleCell(si, r, c, intern(S.wb, ns));
      }
    }
  });
  render();
}

/** Σχεδίαση γραμμής περιγράμματος σε καμβά (και για το πλέγμα). */
export function drawLine(x, s, x1, y1, x2, y2) {
  const W = { thin: 1, hair: 1, dotted: 1, dashed: 1, dashDot: 1, dashDotDot: 1, medium: 2, mediumDashed: 2, mediumDashDot: 2, mediumDashDotDot: 2, slantDashDot: 2, thick: 3, double: 1 };
  const DASH = { hair: [1, 1], dotted: [1, 2], dashed: [3, 1], dashDot: [5, 2, 1, 2], dashDotDot: [5, 2, 1, 2, 1, 2], mediumDashed: [6, 2], mediumDashDot: [6, 2, 2, 2], mediumDashDotDot: [6, 2, 2, 2, 2, 2], slantDashDot: [6, 1, 2, 1] };
  x.save(); x.strokeStyle = s.color || '#000'; x.lineWidth = W[s.style] || 1; x.setLineDash(DASH[s.style] || []);
  const hor = y1 === y2; const o = (W[s.style] || 1) % 2 ? 0.5 : 0;
  x.beginPath();
  if (s.style === 'double') { if (hor) { x.moveTo(x1, y1 - 1 + o); x.lineTo(x2, y2 - 1 + o); x.moveTo(x1, y1 + 1 + o); x.lineTo(x2, y2 + 1 + o); } else { x.moveTo(x1 - 1 + o, y1); x.lineTo(x2 - 1 + o, y2); x.moveTo(x1 + 1 + o, y1); x.lineTo(x2 + 1 + o, y2); } }
  else if (hor) { x.moveTo(x1, Math.round(y1) + o); x.lineTo(x2, Math.round(y2) + o); } else { x.moveTo(Math.round(x1) + o, y1); x.lineTo(Math.round(x2) + o, y2); }
  x.stroke(); x.restore();
}
