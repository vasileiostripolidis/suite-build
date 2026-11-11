// Στυλ κελιών (όπως η συλλογή «Στυλ κελιών» του Excel).
import { applyStyle } from './actions.js';
import { registerMenu } from './menus.js';

const tint = (hex, t) => '#' + [1, 3, 5].map((i) => { const c = parseInt(hex.slice(i, i + 2), 16); return Math.round(c + (255 - c) * t).toString(16).padStart(2, '0'); }).join('');
const thin = (c) => ({ style: 'thin', color: c });
const box = (c) => ({ t: thin(c), b: thin(c), l: thin(c), r: thin(c) });
const ACCENTS = ['#4472c4', '#ed7d31', '#a5a5a5', '#ffc000', '#5b9bd5', '#70ad47'];

/** Ομάδες στυλ: [τίτλος, [[όνομα, ορισμός]]]. Ο ορισμός περιγράφει font/fill/border (αντικαθίστανται) ή numFmt. */
export const CELL_STYLES = [
  ['Καλό, κακό και ουδέτερο', [
    ['Κανονικό', { reset: true }],
    ['Κακό', { font: { color: '#9c0006' }, fill: { color: '#ffc7ce' } }],
    ['Καλό', { font: { color: '#006100' }, fill: { color: '#c6efce' } }],
    ['Ουδέτερο', { font: { color: '#9c5700' }, fill: { color: '#ffeb9c' } }],
  ]],
  ['Δεδομένα και μοντέλο', [
    ['Υπολογισμός', { font: { b: true, color: '#fa7d00' }, fill: { color: '#f2f2f2' }, border: box('#7f7f7f') }],
    ['Κελί ελέγχου', { font: { b: true, color: '#ffffff' }, fill: { color: '#a5a5a5' }, border: { t: { style: 'double', color: '#3f3f3f' }, b: { style: 'double', color: '#3f3f3f' }, l: { style: 'double', color: '#3f3f3f' }, r: { style: 'double', color: '#3f3f3f' } } }],
    ['Επεξηγηματικό κείμενο', { font: { i: true, color: '#7f7f7f' } }],
    ['Εισαγωγή', { font: { color: '#3f3f76' }, fill: { color: '#ffcc99' }, border: box('#7f7f7f') }],
    ['Συνδεδεμένο κελί', { font: { color: '#fa7d00' }, border: { b: { style: 'double', color: '#ff8001' } } }],
    ['Σημείωση', { fill: { color: '#ffffcc' }, border: box('#b2b2b2') }],
    ['Αποτέλεσμα', { font: { b: true, color: '#3f3f3f' }, fill: { color: '#f2f2f2' }, border: box('#3f3f3f') }],
    ['Κείμενο προειδοποίησης', { font: { color: '#ff0000' } }],
  ]],
  ['Τίτλοι και επικεφαλίδες', [
    ['Τίτλος', { font: { size: 18, color: '#44546a', name: 'Calibri Light' } }],
    ['Επικεφαλίδα 1', { font: { size: 15, b: true, color: '#44546a' }, border: { b: { style: 'thick', color: '#4472c4' } } }],
    ['Επικεφαλίδα 2', { font: { size: 13, b: true, color: '#44546a' }, border: { b: { style: 'thick', color: '#a2b8e1' } } }],
    ['Επικεφαλίδα 3', { font: { b: true, color: '#44546a' }, border: { b: { style: 'medium', color: '#8ea9db' } } }],
    ['Επικεφαλίδα 4', { font: { b: true, color: '#44546a' } }],
    ['Σύνολο', { font: { b: true }, border: { t: thin('#4472c4'), b: { style: 'double', color: '#4472c4' } } }],
  ]],
  ['Στυλ κελιών με θέμα', [
    ...ACCENTS.map((c, i) => [`20% - Έμφαση${i + 1}`, { fill: { color: tint(c, 0.8) } }]),
    ...ACCENTS.map((c, i) => [`40% - Έμφαση${i + 1}`, { fill: { color: tint(c, 0.6) } }]),
    ...ACCENTS.map((c, i) => [`60% - Έμφαση${i + 1}`, { font: { color: '#ffffff' }, fill: { color: tint(c, 0.4) } }]),
    ...ACCENTS.map((c, i) => [`Έμφαση${i + 1}`, { font: { color: '#ffffff' }, fill: { color: c } }]),
  ]],
  ['Μορφή αριθμού', [
    ['Κόμμα', { numFmt: '_-* #,##0.00_-;-* #,##0.00_-;_-* "-"??_-;_-@_-' }],
    ['Κόμμα [0]', { numFmt: '_-* #,##0_-;-* #,##0_-;_-* "-"_-;_-@_-' }],
    ['Νομισματική', { numFmt: '_-* #,##0.00 €_-;-* #,##0.00 €_-;_-* "-"?? €_-;_-@_-' }],
    ['Νομισματική [0]', { numFmt: '_-* #,##0 €_-;-* #,##0 €_-;_-* "-" €_-;_-@_-' }],
    ['Ποσοστό', { numFmt: '0%' }],
  ]],
];
const FONT_KEYS = { b: null, i: null, u: null, s: null, color: null, size: null, name: null, va: null };
/** «Μπάλωμα» που εφαρμόζει ένα στυλ κελιού. */
export function cellStylePatch(def) {
  if (def.reset) return { font: null, fill: null, border: null, numFmt: null, align: null };
  if ('numFmt' in def && Object.keys(def).length === 1) return { numFmt: def.numFmt };
  const p = { font: { ...FONT_KEYS, ...(def.font || {}) }, fill: def.fill || null, border: { t: null, b: null, l: null, r: null, ...(def.border || {}) } };
  if (def.font === undefined) delete p.font; // τα στυλ που ορίζουν μόνο γέμισμα κρατούν τη γραμματοσειρά
  if (def.border === undefined && def.fill !== null) delete p.border;
  if (def.fill === undefined) delete p.fill;
  if (def.font && def.font.size == null) delete p.font.size;
  if (def.font && def.font.name == null) delete p.font.name;
  return p;
}
export function applyCellStyle(name) { for (const [, list] of CELL_STYLES) for (const [n, def] of list) if (n === name) return applyStyle(cellStylePatch(def)); }

function tile(name, def) {
  const f = def.font || {}; const css = [`background:${def.fill?.color || '#fff'}`, `color:${f.color || '#000'}`, f.b ? 'font-weight:bold' : '', f.i ? 'font-style:italic' : '', f.size ? `font-size:${Math.min(16, f.size)}px` : ''];
  const b = def.border || {}; for (const [k, side] of [['t', 'top'], ['b', 'bottom'], ['l', 'left'], ['r', 'right']]) if (b[k]) css.push(`border-${side}:${b[k].style === 'thick' ? 3 : b[k].style === 'medium' ? 2 : b[k].style === 'double' ? 3 : 1}px ${b[k].style === 'double' ? 'double' : 'solid'} ${b[k].color}`);
  return `<span class="style-tile" style="${css.filter(Boolean).join(';')}">${name}</span>`;
}
registerMenu('cellStylesMenu', () => CELL_STYLES.flatMap(([title, list]) => [{ header: title }, { grid: list.map(([n, def]) => ({ html: tile(n, def), title: n, fn: () => applyStyle(cellStylePatch(def)) })), cols: list.length > 6 ? 6 : 4 }]));
