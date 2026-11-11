// Μορφοποίηση υπό όρους: μενού της κορδέλας, γρήγοροι κανόνες, «Νέος κανόνας», «Διαχείριση κανόνων», απαλοιφή.
import { S, sheet, lastRange, toast, commands } from './state.js';
import { registerMenu } from './menus.js';
import { formatCellsDialog } from './formatcells.js';
import { iconSetPreview } from './cficons.js';
import { render } from './grid.js';
import { ICON_SETS } from '../engine/cf.js';
import { parse } from '../engine/parser.js';
import { parseRange, rangeA1, MAX_ROWS, MAX_COLS } from '../engine/address.js';
import { icons } from './icons.js';
import { subtractRanges } from './actions.js';

const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
const snapSel = () => ({ ...S.sel, ranges: S.sel.ranges.map((x) => ({ ...x })) });
export const PRESETS = [
  ['Ανοιχτό κόκκινο γέμισμα με σκούρο κόκκινο κείμενο', { fill: { color: '#ffc7ce' }, font: { color: '#9c0006' } }],
  ['Κίτρινο γέμισμα με σκούρο κίτρινο κείμενο', { fill: { color: '#ffeb9c' }, font: { color: '#9c5700' } }],
  ['Πράσινο γέμισμα με σκούρο πράσινο κείμενο', { fill: { color: '#c6efce' }, font: { color: '#006100' } }],
  ['Ανοιχτό κόκκινο γέμισμα', { fill: { color: '#ffc7ce' } }],
  ['Κόκκινο κείμενο', { font: { color: '#9c0006' } }],
  ['Κόκκινο περίγραμμα', { border: { t: { style: 'thin', color: '#ff0000' }, b: { style: 'thin', color: '#ff0000' }, l: { style: 'thin', color: '#ff0000' }, r: { style: 'thin', color: '#ff0000' } } }],
];
const GREEN = '#63be7b'; const YELLOW = '#ffeb84'; const RED = '#f8696b'; const WHITE = '#fcfcff'; const BLUE = '#5a8ac6';
export const SCALES = [
  ['Πράσινο - Κίτρινο - Κόκκινο', [RED, YELLOW, GREEN]], ['Κόκκινο - Κίτρινο - Πράσινο', [GREEN, YELLOW, RED]], ['Πράσινο - Λευκό - Κόκκινο', [RED, WHITE, GREEN]], ['Κόκκινο - Λευκό - Πράσινο', [GREEN, WHITE, RED]],
  ['Μπλε - Λευκό - Κόκκινο', [RED, WHITE, BLUE]], ['Κόκκινο - Λευκό - Μπλε', [BLUE, WHITE, RED]], ['Λευκό - Κόκκινο', [RED, WHITE]], ['Κόκκινο - Λευκό', [WHITE, RED]],
  ['Πράσινο - Λευκό', [WHITE, GREEN]], ['Λευκό - Πράσινο', [GREEN, WHITE]], ['Πράσινο - Κίτρινο', [YELLOW, GREEN]], ['Κίτρινο - Πράσινο', [GREEN, YELLOW]],
];
export const BARS = [['Μπλε', '#638ec6'], ['Πράσινο', '#63c384'], ['Κόκκινο', '#ff555a'], ['Πορτοκαλί', '#ffb628'], ['Γαλάζιο', '#008aef'], ['Μωβ', '#d6007b']];
export const ICONS = [
  ['Κατευθυντικά', [['3Arrows', '3 βέλη (έγχρωμα)'], ['3ArrowsGray', '3 βέλη (γκρι)'], ['3Triangles', '3 τρίγωνα'], ['4Arrows', '4 βέλη (έγχρωμα)'], ['4ArrowsGray', '4 βέλη (γκρι)'], ['5Arrows', '5 βέλη (έγχρωμα)'], ['5ArrowsGray', '5 βέλη (γκρι)']]],
  ['Σχήματα', [['3TrafficLights1', '3 φανάρια (χωρίς πλαίσιο)'], ['3TrafficLights2', '3 φανάρια (με πλαίσιο)'], ['3Signs', '3 σήματα'], ['4TrafficLights', '4 φανάρια'], ['4RedToBlack', 'Κόκκινο προς μαύρο']]],
  ['Ενδείξεις', [['3Symbols', '3 σύμβολα (σε κύκλο)'], ['3Symbols2', '3 σύμβολα'], ['3Flags', '3 σημαίες']]],
  ['Αξιολογήσεις', [['3Stars', '3 αστέρια'], ['4Rating', '4 αξιολογήσεις'], ['5Quarters', '5 τέταρτα'], ['5Rating', '5 αξιολογήσεις'], ['5Boxes', '5 κουτιά']]],
];
const OPS = [['between', 'μεταξύ'], ['notBetween', 'όχι μεταξύ'], ['equal', 'ίσο με'], ['notEqual', 'διάφορο του'], ['greaterThan', 'μεγαλύτερο από'], ['lessThan', 'μικρότερο από'], ['greaterThanOrEqual', 'μεγαλύτερο ή ίσο με'], ['lessThanOrEqual', 'μικρότερο ή ίσο με']];
const PERIODS = [['yesterday', 'Χθες'], ['today', 'Σήμερα'], ['tomorrow', 'Αύριο'], ['last7Days', 'Τις τελευταίες 7 ημέρες'], ['lastWeek', 'Την περασμένη εβδομάδα'], ['thisWeek', 'Αυτήν την εβδομάδα'], ['nextWeek', 'Την επόμενη εβδομάδα'], ['lastMonth', 'Τον περασμένο μήνα'], ['thisMonth', 'Αυτόν τον μήνα'], ['nextMonth', 'Τον επόμενο μήνα']];
const iconDefaults = (set) => { const n = ICON_SETS[set] || 3; return Array.from({ length: n }, (_, i) => ({ type: 'percent', val: Math.round((i * 100) / n) })); };

/* ---------- βοηθητικά ---------- */
/** Κείμενο χρήστη → τύπος κανόνα: «10» → 10, «=$A$1» → $A$1, «καφές» → "καφές". */
export function toFormula(t) { t = String(t ?? '').trim(); if (t.startsWith('=')) return t.slice(1); if (t !== '' && Number.isFinite(Number(t.replace(',', '.')))) return String(Number(t.replace(',', '.'))); return '"' + t.replace(/"/g, '""') + '"'; }
const fromFormula = (f) => (f == null ? '' : /^"(.*)"$/s.test(f) ? f.slice(1, -1).replace(/""/g, '"') : /^-?[\d.]+(E[+-]?\d+)?$/i.test(f) ? f : '=' + f);
function selRanges() { return S.sel.ranges.map((g) => ({ ...g })); }
const rangesText = (rs) => '=' + rs.map((g) => { const t = rangeA1(g); return t.replace(/([A-Z]+)(\d+)/g, '$$$1$$$2').replace(/^([A-Z]+):([A-Z]+)$/, '$$$1:$$$2'); }).join(',');
function parseRanges(t) { const out = []; for (const part of String(t).replace(/^=/, '').split(/[,;]/)) { const s = part.trim().replace(/\$/g, '').replace(/^'?[^!]*'?!/, ''); if (!s) continue; const g = parseRange(s.toUpperCase()); if (!g) return null; out.push(g); } return out.length ? out : null; }
function addRule(rule, label = 'Μορφοποίηση υπό όρους') {
  const sh = sheet(); if (!rule.ranges) rule.ranges = selRanges();
  S.doc.part(label, S.si, 'cf', () => { sh.cf = [rule, ...sh.cf]; }, snapSel());
  done();
}
function done() { S.cf?.invalidate(); render(); }
export function describe(rule) {
  const q = (f) => (f == null ? '' : '=' + f);
  switch (rule.type) {
    case 'cellIs': return `Τιμή κελιού ${OPS.find((o) => o[0] === rule.operator)?.[1] || rule.operator} ${q(rule.formulas?.[0])}${/between/i.test(rule.operator) ? ' και ' + q(rule.formulas?.[1]) : ''}`;
    case 'expression': return `Τύπος: =${rule.formulas?.[0] || ''}`;
    case 'containsText': return `Το κείμενο περιέχει «${rule.text}»`; case 'notContainsText': return `Το κείμενο δεν περιέχει «${rule.text}»`;
    case 'beginsWith': return `Το κείμενο ξεκινά με «${rule.text}»`; case 'endsWith': return `Το κείμενο τελειώνει σε «${rule.text}»`;
    case 'timePeriod': return `Ημερομηνία: ${PERIODS.find((p) => p[0] === rule.period)?.[1] || rule.period}`;
    case 'duplicateValues': return 'Διπλότυπες τιμές'; case 'uniqueValues': return 'Μοναδικές τιμές';
    case 'top10': return `${rule.bottom ? 'Τελευταίες' : 'Πρώτες'} ${rule.rank}${rule.percent ? '%' : ''}`;
    case 'aboveAverage': return `${rule.below ? 'Κάτω' : 'Πάνω'} από τον μέσο όρο${rule.equalAverage ? ' ή ίσο' : ''}${rule.stdDev ? ` (${rule.stdDev} τυπ. απόκλ.)` : ''}`;
    case 'containsBlanks': return 'Κενά κελιά'; case 'notContainsBlanks': return 'Μη κενά κελιά'; case 'containsErrors': return 'Σφάλματα'; case 'notContainsErrors': return 'Χωρίς σφάλματα';
    case 'colorScale': return `Κλίμακα ${rule.colors.length} χρωμάτων`; case 'dataBar': return 'Γραμμή δεδομένων'; case 'iconSet': return 'Σύνολο εικονιδίων';
  }
  return rule.type;
}
function preview(rule) {
  if (rule.type === 'colorScale') return `<span class="cf-pv" style="background:linear-gradient(90deg,${rule.colors.join(',')})"></span>`;
  if (rule.type === 'dataBar') return `<span class="cf-pv" style="background:linear-gradient(90deg,${rule.color} 0,${rule.gradient === false ? rule.color : '#fff'} 70%,transparent 70%)"></span>`;
  if (rule.type === 'iconSet') return `<img src="${iconSetPreview(rule.iconSet, ICON_SETS[rule.iconSet] || 3)}" height="14">`;
  const st = rule.style || {}; const f = st.font || {}; const b = st.border ? 'border:1px solid ' + (st.border.t?.color || '#000') : '';
  return `<span class="cf-pv" style="background:${st.fill?.color || '#fff'};color:${f.color || '#000'};${f.b ? 'font-weight:bold;' : ''}${f.i ? 'font-style:italic;' : ''}${f.s ? 'text-decoration:line-through;' : ''}${b}">AaBbΑαΒβ</span>`;
}

/* ---------- γρήγορος κανόνας (τιμή + μορφή) ---------- */
function quick({ title, prompt, fields = 1, kind, make, defaults = [] }) {
  return new Promise((resolve) => {
    const d = document.createElement('dialog'); d.className = 'cf-quick';
    const inputs = kind === 'period' ? `<select data-v="0">${PERIODS.map(([v, l]) => `<option value="${v}">${l}</option>`).join('')}</select>`
      : kind === 'dupe' ? '<select data-v="0"><option value="dup">Διπλότυπες</option><option value="uniq">Μοναδικές</option></select>'
      : kind === 'top' ? `<input type="number" min="1" max="1000" data-v="0" value="${defaults[0] ?? 10}" style="width:80px">`
      : kind === 'none' ? ''
      : Array.from({ length: fields }, (_, i) => `${i ? '<span>και</span>' : ''}<input data-v="${i}" value="${esc(defaults[i] ?? '')}" style="flex:1">`).join('');
    d.innerHTML = `<form method="dialog"><div class="dlg-h">${title}</div><div class="dlg-b"><div style="margin-bottom:8px">${prompt}</div><div class="cf-row">${inputs}<span>με</span><select data-preset>${PRESETS.map(([l], i) => `<option value="${i}">${l}</option>`).join('')}<option value="custom">Προσαρμοσμένη μορφή…</option></select></div></div><div class="dlg-f"><button class="pbtn" type="button" data-x>Άκυρο</button><button class="pbtn primary" value="ok">OK</button></div></form>`;
    document.body.appendChild(d);
    let style = PRESETS[0][1]; let ok = false;
    // προεπισκόπηση ζωντανά: προσωρινός κανόνας που αφαιρείται στο Άκυρο
    const sh = sheet(); const ranges = selRanges(); let temp = null;
    const refresh = () => { const vals = [...d.querySelectorAll('[data-v]')].map((x) => x.value); const rule = make(vals); if (temp) sh.cf.splice(sh.cf.indexOf(temp), 1); temp = rule ? { ...rule, ranges, style } : null; if (temp) sh.cf.unshift(temp); done(); };
    d.querySelectorAll('[data-v]').forEach((x) => x.addEventListener('input', refresh));
    d.querySelector('[data-preset]').addEventListener('change', async (e) => {
      if (e.target.value === 'custom') { const r = await formatCellsDialog('font', { dxf: true, initial: style }); if (r) style = r; }
      else style = PRESETS[+e.target.value][1];
      refresh();
    });
    d.querySelector('[data-x]').addEventListener('click', () => d.close());
    d.querySelector('form').addEventListener('submit', (e) => { e.preventDefault(); ok = true; d.close(); });
    d.addEventListener('close', () => {
      if (temp) { sh.cf.splice(sh.cf.indexOf(temp), 1); temp = null; }
      const vals = [...d.querySelectorAll('[data-v]')].map((x) => x.value); d.remove(); document.getElementById('cellInput')?.focus();
      if (!ok) { done(); return resolve(null); }
      const rule = make(vals); if (!rule) { done(); return resolve(null); }
      addRule({ ...rule, ranges, style }); resolve(true);
    });
    d.showModal(); d.querySelector('[data-v]')?.focus(); refresh();
  });
}
const firstVal = () => { const v = S.wb.getValue(S.si, S.sel.r, S.sel.c); return typeof v === 'number' || typeof v === 'string' ? String(v) : ''; };
const Q = {
  greater: () => quick({ title: 'Μεγαλύτερο από', prompt: 'Μορφοποίηση κελιών που είναι ΜΕΓΑΛΥΤΕΡΑ ΑΠΟ:', defaults: [firstVal()], make: ([a]) => (a === '' ? null : { type: 'cellIs', operator: 'greaterThan', formulas: [toFormula(a)] }) }),
  less: () => quick({ title: 'Μικρότερο από', prompt: 'Μορφοποίηση κελιών που είναι ΜΙΚΡΟΤΕΡΑ ΑΠΟ:', defaults: [firstVal()], make: ([a]) => (a === '' ? null : { type: 'cellIs', operator: 'lessThan', formulas: [toFormula(a)] }) }),
  between: () => quick({ title: 'Μεταξύ', prompt: 'Μορφοποίηση κελιών που είναι ΜΕΤΑΞΥ:', fields: 2, make: ([a, b]) => (a === '' || b === '' ? null : { type: 'cellIs', operator: 'between', formulas: [toFormula(a), toFormula(b)] }) }),
  equal: () => quick({ title: 'Ίσο με', prompt: 'Μορφοποίηση κελιών που είναι ΙΣΑ ΜΕ:', defaults: [firstVal()], make: ([a]) => (a === '' ? null : { type: 'cellIs', operator: 'equal', formulas: [toFormula(a)] }) }),
  text: () => quick({ title: 'Κείμενο που περιέχει', prompt: 'Μορφοποίηση κελιών που περιέχουν το κείμενο:', make: ([a]) => (a === '' ? null : { type: 'containsText', text: a }) }),
  date: () => quick({ title: 'Ημερομηνία που συμβαίνει', prompt: 'Μορφοποίηση κελιών που περιέχουν ημερομηνία:', kind: 'period', make: ([p]) => ({ type: 'timePeriod', period: p }) }),
  dupe: () => quick({ title: 'Διπλότυπες τιμές', prompt: 'Μορφοποίηση κελιών που περιέχουν:', kind: 'dupe', make: ([k]) => ({ type: k === 'uniq' ? 'uniqueValues' : 'duplicateValues' }) }),
  top: (bottom, percent) => quick({ title: `${bottom ? 'Τελευταία' : 'Πρώτα'} 10${percent ? '%' : ' στοιχεία'}`, prompt: `Μορφοποίηση των κελιών που κατατάσσονται στα ${bottom ? 'ΤΕΛΕΥΤΑΙΑ' : 'ΠΡΩΤΑ'}${percent ? ' (%)' : ''}:`, kind: 'top', make: ([n]) => (+n > 0 ? { type: 'top10', rank: +n, percent: !!percent, bottom: !!bottom } : null) }),
  avg: (below) => quick({ title: below ? 'Κάτω από τον μέσο όρο' : 'Πάνω από τον μέσο όρο', prompt: `Μορφοποίηση των κελιών που είναι ${below ? 'ΚΑΤΩ' : 'ΠΑΝΩ'} ΑΠΟ ΤΟΝ ΜΕΣΟ ΟΡΟ της επιλεγμένης περιοχής`, kind: 'none', make: () => ({ type: 'aboveAverage', below: !!below }) }),
};
export function colorScale(colors) { const n = colors.length; addRule({ type: 'colorScale', colors, cfvo: n === 3 ? [{ type: 'min' }, { type: 'percentile', val: 50 }, { type: 'max' }] : [{ type: 'min' }, { type: 'max' }] }); }
export function dataBar(color, gradient = true) { addRule({ type: 'dataBar', color, gradient, cfvo: [{ type: 'min' }, { type: 'max' }] }); }
export function iconSet(set) { addRule({ type: 'iconSet', iconSet: set, cfvo: iconDefaults(set) }); }
export function clearRules(scope) {
  const sh = sheet(); if (!sh.cf.length) return;
  const sel = S.sel.ranges; const hit = (g) => sel.some((s) => !(g.r2 < s.r1 || g.r1 > s.r2 || g.c2 < s.c1 || g.c1 > s.c2));
  S.doc.part('Απαλοιφή κανόνων', S.si, 'cf', () => {
    if (scope === 'sheet') { sh.cf = []; return; }
    // αφαίρεση των επιλεγμένων κελιών από τις περιοχές (οι κανόνες μένουν για τα υπόλοιπα)
    sh.cf = sh.cf.map((r) => ({ ...r, ranges: r.ranges.flatMap((g) => (hit(g) ? subtractRanges(g, sel) : [g])) })).filter((r) => r.ranges.length);
  }, snapSel());
  done();
}
/* ---------- «Νέος κανόνας» / «Επεξεργασία κανόνα» ---------- */
const KINDS = [['values', 'Μορφοποίηση όλων των κελιών με βάση τις τιμές τους'], ['contains', 'Μορφοποίηση μόνο των κελιών που περιέχουν'], ['top', 'Μορφοποίηση μόνο των πρώτων ή τελευταίων τιμών'], ['avg', 'Μορφοποίηση μόνο των τιμών πάνω ή κάτω από τον μέσο όρο'], ['dupe', 'Μορφοποίηση μόνο μοναδικών ή διπλότυπων τιμών'], ['formula', 'Χρήση τύπου για τον καθορισμό των κελιών που θα μορφοποιηθούν']];
const kindOf = (r) => (['colorScale', 'dataBar', 'iconSet'].includes(r.type) ? 'values' : r.type === 'top10' ? 'top' : r.type === 'aboveAverage' ? 'avg' : ['duplicateValues', 'uniqueValues'].includes(r.type) ? 'dupe' : r.type === 'expression' ? 'formula' : 'contains');
export function ruleDialog(rule0 = null) {
  const editing = !!rule0;
  let r = rule0 ? JSON.parse(JSON.stringify(rule0)) : { type: 'cellIs', operator: 'between', formulas: ['', ''], style: {} };
  if (r.type === 'cellIs') r.formulas = (r.formulas || []).map(fromFormula);
  let kind = kindOf(r);
  return new Promise((resolve) => {
    const d = document.createElement('dialog'); d.className = 'cf-rule';
    d.innerHTML = `<form method="dialog"><div class="dlg-h">${editing ? 'Επεξεργασία κανόνα μορφοποίησης' : 'Νέος κανόνας μορφοποίησης'}</div><div class="dlg-b"><div class="fc-lbl">Επιλέξτε τύπο κανόνα:</div><div class="cf-kinds">${KINDS.map(([k, l]) => `<button type="button" data-k="${k}">► ${l}</button>`).join('')}</div><div class="fc-lbl" style="margin-top:10px">Επεξεργασία της περιγραφής του κανόνα:</div><div class="cf-desc"></div></div><div class="dlg-f"><button class="pbtn" type="button" data-x>Άκυρο</button><button class="pbtn primary" value="ok">OK</button></div></form>`;
    document.body.appendChild(d); let ok = false;
    const desc = d.querySelector('.cf-desc');
    const fmtRow = () => `<div class="cf-row" style="margin-top:12px"><span>Προεπισκόπηση:</span><span data-pv>${preview(r)}</span><button type="button" class="pbtn" data-fmt>Μορφοποίηση…</button></div>`;
    const cfvoRow = (label, i, defType) => { const c = r.cfvo?.[i] || { type: defType }; const types = i === 0 ? [['min', 'Χαμηλότερη τιμή'], ['num', 'Αριθμός'], ['percent', 'Ποσοστό'], ['percentile', 'Εκατοστημόριο'], ['formula', 'Τύπος']] : i === (r.cfvo.length - 1) && r.type !== 'iconSet' ? [['max', 'Υψηλότερη τιμή'], ['num', 'Αριθμός'], ['percent', 'Ποσοστό'], ['percentile', 'Εκατοστημόριο'], ['formula', 'Τύπος']] : [['num', 'Αριθμός'], ['percent', 'Ποσοστό'], ['percentile', 'Εκατοστημόριο'], ['formula', 'Τύπος']]; return `<div class="cf-row"><span style="width:110px">${label}</span><select data-ct="${i}">${types.map(([v, l]) => `<option value="${v}"${v === c.type ? ' selected' : ''}>${l}</option>`).join('')}</select><input data-cv="${i}" value="${esc(c.val ?? '')}" style="width:110px"${['min', 'max'].includes(c.type) ? ' disabled' : ''}>${r.type === 'colorScale' ? `<input type="color" data-cc="${i}" value="${r.colors[i]}">` : ''}</div>`; };
    const PAGES = {
      values: () => {
        const style = r.type === 'colorScale' ? (r.colors.length === 3 ? '3' : '2') : r.type === 'dataBar' ? 'bar' : 'icon';
        let h = `<div class="cf-row"><span>Στυλ μορφοποίησης:</span><select data-style><option value="2"${style === '2' ? ' selected' : ''}>Κλίμακα 2 χρωμάτων</option><option value="3"${style === '3' ? ' selected' : ''}>Κλίμακα 3 χρωμάτων</option><option value="bar"${style === 'bar' ? ' selected' : ''}>Γραμμή δεδομένων</option><option value="icon"${style === 'icon' ? ' selected' : ''}>Σύνολο εικονιδίων</option></select></div>`;
        if (r.type === 'colorScale') h += cfvoRow('Ελάχιστο:', 0, 'min') + (r.colors.length === 3 ? cfvoRow('Ενδιάμεσο:', 1, 'percentile') : '') + cfvoRow('Μέγιστο:', r.colors.length - 1, 'max');
        if (r.type === 'dataBar') h += cfvoRow('Ελάχιστο:', 0, 'min') + cfvoRow('Μέγιστο:', 1, 'max') + `<div class="cf-row"><span style="width:110px">Χρώμα:</span><input type="color" data-bc value="${r.color}"><label><input type="checkbox" data-grad${r.gradient !== false ? ' checked' : ''}> Διαβάθμιση</label><label><input type="checkbox" data-hide${r.showValue === false ? ' checked' : ''}> Μόνο γραμμή</label></div>`;
        if (r.type === 'iconSet') { const n = ICON_SETS[r.iconSet] || 3; h += `<div class="cf-row"><span style="width:110px">Σύνολο:</span><select data-set>${ICONS.flatMap(([, l]) => l).map(([v, l]) => `<option value="${v}"${v === r.iconSet ? ' selected' : ''}>${l}</option>`).join('')}</select><img src="${iconSetPreview(r.iconSet, n)}" height="16"><label><input type="checkbox" data-rev${r.reverse ? ' checked' : ''}> Αντίστροφη σειρά</label><label><input type="checkbox" data-hide${r.showValue === false ? ' checked' : ''}> Μόνο εικονίδιο</label></div>`; for (let i = n - 1; i >= 1; i--) h += cfvoRow(`Εικονίδιο ${n - i} όταν ≥`, i, 'percent'); }
        return h;
      },
      contains: () => {
        const sub = r.type === 'cellIs' ? 'cell' : ['containsText', 'notContainsText', 'beginsWith', 'endsWith'].includes(r.type) ? 'text' : r.type === 'timePeriod' ? 'date' : r.type;
        let h = `<div class="cf-row"><span>Μορφοποίηση μόνο κελιών με:</span><select data-sub>${[['cell', 'Τιμή κελιού'], ['text', 'Συγκεκριμένο κείμενο'], ['date', 'Ημερομηνίες που συμβαίνουν'], ['containsBlanks', 'Κενά'], ['notContainsBlanks', 'Χωρίς κενά'], ['containsErrors', 'Σφάλματα'], ['notContainsErrors', 'Χωρίς σφάλματα']].map(([v, l]) => `<option value="${v}"${v === sub ? ' selected' : ''}>${l}</option>`).join('')}</select>`;
        if (sub === 'cell') h += `<select data-op>${OPS.map(([v, l]) => `<option value="${v}"${v === r.operator ? ' selected' : ''}>${l}</option>`).join('')}</select><input data-f="0" value="${esc(fromFormula(r.formulas?.[0]))}" style="width:110px">${/between/i.test(r.operator) ? `<span>και</span><input data-f="1" value="${esc(fromFormula(r.formulas?.[1]))}" style="width:110px">` : ''}`;
        if (sub === 'text') h += `<select data-tt>${[['containsText', 'περιέχει'], ['notContainsText', 'δεν περιέχει'], ['beginsWith', 'ξεκινά με'], ['endsWith', 'τελειώνει σε']].map(([v, l]) => `<option value="${v}"${v === r.type ? ' selected' : ''}>${l}</option>`).join('')}</select><input data-text value="${esc(r.text || '')}" style="width:140px">`;
        if (sub === 'date') h += `<select data-period>${PERIODS.map(([v, l]) => `<option value="${v}"${v === r.period ? ' selected' : ''}>${l}</option>`).join('')}</select>`;
        return h + '</div>' + fmtRow();
      },
      top: () => `<div class="cf-row"><select data-bot><option value="0"${!r.bottom ? ' selected' : ''}>Πρώτες</option><option value="1"${r.bottom ? ' selected' : ''}>Τελευταίες</option></select><input type="number" min="1" data-rank value="${r.rank ?? 10}" style="width:80px"><label><input type="checkbox" data-pct${r.percent ? ' checked' : ''}> % της επιλεγμένης περιοχής</label></div>` + fmtRow(),
      avg: () => `<div class="cf-row"><span>Μορφοποίηση τιμών που είναι:</span><select data-avg>${[['above', 'πάνω'], ['below', 'κάτω'], ['eqAbove', 'ίσες ή πάνω'], ['eqBelow', 'ίσες ή κάτω'], ['sd1a', '1 τυπ. απόκλ. πάνω'], ['sd1b', '1 τυπ. απόκλ. κάτω'], ['sd2a', '2 τυπ. απόκλ. πάνω'], ['sd2b', '2 τυπ. απόκλ. κάτω'], ['sd3a', '3 τυπ. απόκλ. πάνω'], ['sd3b', '3 τυπ. απόκλ. κάτω']].map(([v, l]) => `<option value="${v}"${v === avgKey() ? ' selected' : ''}>${l}</option>`).join('')}</select><span>από τον μέσο όρο της περιοχής</span></div>` + fmtRow(),
      dupe: () => `<div class="cf-row"><span>Μορφοποίηση όλων των:</span><select data-dupe><option value="duplicateValues"${r.type === 'duplicateValues' ? ' selected' : ''}>διπλότυπων</option><option value="uniqueValues"${r.type === 'uniqueValues' ? ' selected' : ''}>μοναδικών</option></select><span>τιμών της περιοχής</span></div>` + fmtRow(),
      formula: () => `<div class="fc-lbl">Μορφοποίηση τιμών όπου αυτός ο τύπος είναι αληθής (οι σχετικές αναφορές αφορούν το πάνω αριστερό κελί):</div><input data-expr value="${esc(r.formulas?.[0] ? '=' + r.formulas[0] : '=')}" style="width:100%" spellcheck="false">` + fmtRow(),
    };
    function avgKey() { if (r.stdDev) return `sd${r.stdDev}${r.below ? 'b' : 'a'}`; return (r.equalAverage ? 'eq' + (r.below ? 'Below' : 'Above') : r.below ? 'below' : 'above'); }
    const setKind = (k) => {
      kind = k; d.querySelectorAll('[data-k]').forEach((b) => b.classList.toggle('on', b.dataset.k === k));
      const st = r.style || {};
      if (kindOf(r) !== k) r = k === 'values' ? { type: 'colorScale', colors: [RED, YELLOW, GREEN], cfvo: [{ type: 'min' }, { type: 'percentile', val: 50 }, { type: 'max' }] } : k === 'contains' ? { type: 'cellIs', operator: 'between', formulas: ['', ''], style: st } : k === 'top' ? { type: 'top10', rank: 10, style: st } : k === 'avg' ? { type: 'aboveAverage', style: st } : k === 'dupe' ? { type: 'duplicateValues', style: st } : { type: 'expression', formulas: [''], style: st };
      draw();
    };
    const draw = () => { desc.innerHTML = PAGES[kind](); wire(); };
    const wire = () => {
      const q = (s) => desc.querySelector(s); const on = (s, ev, fn) => { const el = q(s); if (el) el.addEventListener(ev, fn); };
      on('[data-fmt]', 'click', async () => { const st = await formatCellsDialog('font', { dxf: true, initial: r.style || {} }); if (st) { r.style = st; q('[data-pv]').innerHTML = preview(r); } });
      on('[data-style]', 'change', (e) => { const v = e.target.value; r = v === 'bar' ? { type: 'dataBar', color: '#638ec6', gradient: true, cfvo: [{ type: 'min' }, { type: 'max' }] } : v === 'icon' ? { type: 'iconSet', iconSet: '3TrafficLights1', cfvo: iconDefaults('3TrafficLights1') } : v === '3' ? { type: 'colorScale', colors: [RED, YELLOW, GREEN], cfvo: [{ type: 'min' }, { type: 'percentile', val: 50 }, { type: 'max' }] } : { type: 'colorScale', colors: [RED, GREEN], cfvo: [{ type: 'min' }, { type: 'max' }] }; draw(); });
      desc.querySelectorAll('[data-ct]').forEach((el) => el.addEventListener('change', () => { const i = +el.dataset.ct; r.cfvo[i] = { ...r.cfvo[i], type: el.value }; if (['min', 'max'].includes(el.value)) delete r.cfvo[i].val; else if (r.cfvo[i].val == null) r.cfvo[i].val = el.value === 'percentile' || el.value === 'percent' ? 50 : 0; draw(); }));
      desc.querySelectorAll('[data-cv]').forEach((el) => el.addEventListener('input', () => { r.cfvo[+el.dataset.cv].val = el.value.replace(/^=/, ''); }));
      desc.querySelectorAll('[data-cc]').forEach((el) => el.addEventListener('input', () => { r.colors[+el.dataset.cc] = el.value; }));
      on('[data-bc]', 'input', (e) => { r.color = e.target.value; }); on('[data-grad]', 'change', (e) => { r.gradient = e.target.checked; });
      on('[data-hide]', 'change', (e) => { r.showValue = e.target.checked ? false : undefined; }); on('[data-rev]', 'change', (e) => { r.reverse = e.target.checked; });
      on('[data-set]', 'change', (e) => { r.iconSet = e.target.value; r.cfvo = iconDefaults(r.iconSet); draw(); });
      on('[data-sub]', 'change', (e) => { const v = e.target.value; const st = r.style; r = v === 'cell' ? { type: 'cellIs', operator: 'between', formulas: ['', ''] } : v === 'text' ? { type: 'containsText', text: '' } : v === 'date' ? { type: 'timePeriod', period: 'yesterday' } : { type: v }; r.style = st; draw(); });
      on('[data-op]', 'change', (e) => { r.operator = e.target.value; draw(); });
      desc.querySelectorAll('[data-f]').forEach((el) => el.addEventListener('input', () => { r.formulas ||= []; r.formulas[+el.dataset.f] = el.value; }));
      on('[data-tt]', 'change', (e) => { r.type = e.target.value; }); on('[data-text]', 'input', (e) => { r.text = e.target.value; }); on('[data-period]', 'change', (e) => { r.period = e.target.value; });
      on('[data-bot]', 'change', (e) => { r.bottom = e.target.value === '1'; }); on('[data-rank]', 'input', (e) => { r.rank = Math.max(1, +e.target.value || 1); }); on('[data-pct]', 'change', (e) => { r.percent = e.target.checked; });
      on('[data-avg]', 'change', (e) => { const v = e.target.value; r.below = /b$|Below|below/.test(v); r.equalAverage = v.startsWith('eq'); r.stdDev = v.startsWith('sd') ? +v[2] : undefined; });
      on('[data-dupe]', 'change', (e) => { r.type = e.target.value; });
      on('[data-expr]', 'input', (e) => { r.formulas = [e.target.value.replace(/^=/, '')]; });
    };
    d.querySelector('.cf-kinds').addEventListener('click', (e) => { const b = e.target.closest('[data-k]'); if (b) setKind(b.dataset.k); });
    d.querySelector('[data-x]').addEventListener('click', () => d.close());
    d.querySelector('form').addEventListener('submit', (e) => {
      e.preventDefault();
      // έλεγχος
      if (r.type === 'cellIs') { const n = /between/i.test(r.operator) ? 2 : 1; const fs = (r.formulas || []).slice(0, n); if (fs.length < n || fs.some((x) => String(x ?? '').trim() === '')) { toast('Συμπλήρωσε την τιμή του κανόνα.'); return; } r.formulas = fs.map(toFormula); }
      if (r.type === 'expression') { const f = (r.formulas?.[0] || '').trim(); if (!f) { toast('Γράψε έναν τύπο.'); return; } try { parse(f); } catch (err) { toast('Ο τύπος δεν είναι έγκυρος: ' + err.message); return; } }
      if (['containsText', 'notContainsText', 'beginsWith', 'endsWith'].includes(r.type) && !r.text) { toast('Γράψε το κείμενο.'); return; }
      if (!['colorScale', 'dataBar', 'iconSet'].includes(r.type) && !r.style) r.style = {};
      ok = true; d.close();
    });
    d.addEventListener('close', () => { d.remove(); document.getElementById('cellInput')?.focus(); resolve(ok ? r : null); });
    d.showModal(); setKind(kind);
  });
}
export async function newRule() { const r = await ruleDialog(); if (r) addRule({ ...r, ranges: selRanges() }); }

/* ---------- Διαχείριση κανόνων ---------- */
export function manager() {
  const sh = sheet(); let list = sh.cf.map((r) => JSON.parse(JSON.stringify(r))); let scope = 'sel'; let cur = -1;
  const sel = S.sel.ranges; const touches = (r) => r.ranges.some((g) => sel.some((s) => !(g.r2 < s.r1 || g.r1 > s.r2 || g.c2 < s.c1 || g.c1 > s.c2)));
  return new Promise((resolve) => {
    const d = document.createElement('dialog'); d.className = 'cf-mgr';
    d.innerHTML = `<form method="dialog"><div class="dlg-h">Διαχείριση κανόνων μορφοποίησης υπό όρους</div><div class="dlg-b"><div class="cf-row"><span>Εμφάνιση κανόνων για:</span><select data-scope><option value="sel">Τρέχουσα επιλογή</option><option value="sheet">Αυτό το φύλλο</option></select></div>
      <div class="cf-row"><button type="button" class="pbtn" data-a="new">Νέος κανόνας…</button><button type="button" class="pbtn" data-a="edit">Επεξεργασία κανόνα…</button><button type="button" class="pbtn" data-a="del">Διαγραφή κανόνα</button><button type="button" class="pbtn" data-a="up" title="Μετακίνηση πάνω">▲</button><button type="button" class="pbtn" data-a="down" title="Μετακίνηση κάτω">▼</button></div>
      <table class="cf-table"><thead><tr><th>Κανόνας (εφαρμόζεται με τη σειρά που εμφανίζεται)</th><th>Μορφή</th><th>Ισχύει για</th><th>Διακοπή αν ισχύει</th></tr></thead><tbody></tbody></table></div>
      <div class="dlg-f"><button class="pbtn" type="button" data-x>Άκυρο</button><button class="pbtn primary" value="ok">OK</button></div></form>`;
    document.body.appendChild(d); let ok = false;
    const tb = d.querySelector('tbody');
    const visible = () => list.map((r, i) => [r, i]).filter(([r]) => scope === 'sheet' || touches(r));
    const draw = () => {
      const rows = visible(); if (!rows.some(([, i]) => i === cur)) cur = rows[0]?.[1] ?? -1;
      tb.innerHTML = rows.length ? rows.map(([r, i]) => `<tr data-i="${i}" class="${i === cur ? 'on' : ''}"><td>${esc(describe(r))}</td><td>${preview(r)}</td><td><input data-rg="${i}" value="${esc(rangesText(r.ranges))}" spellcheck="false"></td><td style="text-align:center">${['colorScale', 'dataBar', 'iconSet'].includes(r.type) ? '' : `<input type="checkbox" data-stop="${i}"${r.stopIfTrue ? ' checked' : ''}>`}</td></tr>`).join('') : '<tr><td colspan="4" class="fc-note" style="padding:14px">Δεν υπάρχουν κανόνες.</td></tr>';
    };
    tb.addEventListener('mousedown', (e) => { const tr = e.target.closest('tr[data-i]'); if (tr) { cur = +tr.dataset.i; tb.querySelectorAll('tr').forEach((x) => x.classList.toggle('on', x === tr)); } });
    tb.addEventListener('dblclick', (e) => { if (e.target.closest('tr[data-i]') && !e.target.matches('input')) act('edit'); });
    tb.addEventListener('change', (e) => { const t = e.target; if (t.dataset.stop) list[+t.dataset.stop].stopIfTrue = t.checked || undefined; if (t.dataset.rg) { const rs = parseRanges(t.value); if (!rs) { toast('Μη έγκυρη περιοχή.'); t.value = rangesText(list[+t.dataset.rg].ranges); } else list[+t.dataset.rg].ranges = rs; } });
    d.querySelector('[data-scope]').addEventListener('change', (e) => { scope = e.target.value; draw(); });
    const act = async (a) => {
      if (a === 'new') { const r = await ruleDialog(); if (r) { list.unshift({ ...r, ranges: selRanges() }); cur = 0; } }
      if (cur < 0) return draw();
      if (a === 'edit') { const r = await ruleDialog(list[cur]); if (r) list[cur] = { ...r, ranges: list[cur].ranges, stopIfTrue: list[cur].stopIfTrue }; }
      if (a === 'del') { list.splice(cur, 1); cur = Math.min(cur, list.length - 1); }
      if (a === 'up' && cur > 0) { [list[cur - 1], list[cur]] = [list[cur], list[cur - 1]]; cur--; }
      if (a === 'down' && cur < list.length - 1) { [list[cur + 1], list[cur]] = [list[cur], list[cur + 1]]; cur++; }
      draw();
    };
    d.querySelectorAll('[data-a]').forEach((b) => b.addEventListener('click', () => act(b.dataset.a)));
    d.querySelector('[data-x]').addEventListener('click', () => d.close());
    d.querySelector('form').addEventListener('submit', (e) => { e.preventDefault(); ok = true; d.close(); });
    d.addEventListener('close', () => {
      d.remove(); document.getElementById('cellInput')?.focus();
      if (ok && JSON.stringify(list) !== JSON.stringify(sh.cf)) { S.doc.part('Διαχείριση κανόνων', S.si, 'cf', () => { sh.cf = list; }, snapSel()); done(); }
      resolve(ok);
    });
    d.showModal(); draw();
  });
}

/* ---------- μενού ---------- */
const sw = (bg, fg = '#000') => `<span style="display:inline-block;width:18px;height:12px;background:${bg};border:1px solid #bbb;color:${fg}"></span>`;
registerMenu('cfMenu', () => [
  { label: 'Κανόνες επισήμανσης κελιών', icon: 'highlighter', sub: () => [
    { label: 'Μεγαλύτερο από…', fn: Q.greater }, { label: 'Μικρότερο από…', fn: Q.less }, { label: 'Μεταξύ…', fn: Q.between }, { label: 'Ίσο με…', fn: Q.equal },
    { label: 'Κείμενο που περιέχει…', fn: Q.text }, { label: 'Ημερομηνία που συμβαίνει…', fn: Q.date }, { label: 'Διπλότυπες τιμές…', fn: Q.dupe }, '-', { label: 'Περισσότεροι κανόνες…', fn: newRule }] },
  { label: 'Κανόνες πρώτων/τελευταίων', icon: 'list-ordered', sub: () => [
    { label: '10 πρώτα στοιχεία…', fn: () => Q.top(false, false) }, { label: '10% πρώτα…', fn: () => Q.top(false, true) }, { label: '10 τελευταία στοιχεία…', fn: () => Q.top(true, false) }, { label: '10% τελευταία…', fn: () => Q.top(true, true) },
    { label: 'Πάνω από τον μέσο όρο…', fn: () => Q.avg(false) }, { label: 'Κάτω από τον μέσο όρο…', fn: () => Q.avg(true) }, '-', { label: 'Περισσότεροι κανόνες…', fn: newRule }] },
  '-',
  { label: 'Γραμμές δεδομένων', icon: 'bar-chart-horizontal', sub: () => [{ header: 'Διαβαθμισμένο γέμισμα' }, { grid: BARS.map(([l, c]) => ({ title: l, html: `<span class="cf-tile" style="background:linear-gradient(90deg,${c},#fff)"></span>`, fn: () => dataBar(c, true) })), cols: 6 }, { header: 'Συμπαγές γέμισμα' }, { grid: BARS.map(([l, c]) => ({ title: l, html: `<span class="cf-tile" style="background:${c}"></span>`, fn: () => dataBar(c, false) })), cols: 6 }, '-', { label: 'Περισσότεροι κανόνες…', fn: newRule }] },
  { label: 'Κλίμακες χρωμάτων', icon: 'palette', sub: () => [{ grid: SCALES.map(([l, cs]) => ({ title: l, html: `<span class="cf-tile" style="background:linear-gradient(180deg,${[...cs].reverse().join(',')})"></span>`, fn: () => colorScale(cs) })), cols: 4 }, '-', { label: 'Περισσότεροι κανόνες…', fn: newRule }] },
  { label: 'Σύνολα εικονιδίων', icon: 'traffic-cone', sub: () => [...ICONS.flatMap(([t, list]) => [{ header: t }, { grid: list.map(([set, l]) => ({ title: l, html: `<img src="${iconSetPreview(set, ICON_SETS[set])}" height="16">`, fn: () => iconSet(set) })), cols: 2 }]), '-', { label: 'Περισσότεροι κανόνες…', fn: newRule }] },
  '-',
  { label: 'Νέος κανόνας…', icon: 'plus', fn: newRule },
  { label: 'Απαλοιφή κανόνων', icon: 'eraser', sub: () => [{ label: 'Απαλοιφή κανόνων από τα επιλεγμένα κελιά', fn: () => clearRules('sel') }, { label: 'Απαλοιφή κανόνων από ολόκληρο το φύλλο', fn: () => clearRules('sheet') }] },
  { label: 'Διαχείριση κανόνων…', icon: 'list-checks', fn: manager },
]);
void sw; void lastRange; void commands; void icons; void MAX_ROWS; void MAX_COLS;
