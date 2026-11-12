// Μοντέλο παρουσίασης: διαφάνειες, σχήματα, κείμενο, θέματα και διατάξεις.
//
// Μονάδες: στιγμές (pt). Διαφάνεια 16:9 = 960×540 pt (όπως το PowerPoint: 13,333″ × 7,5″).
// Χρώματα: '#rrggbb' ή χρώμα θέματος ('accent1', 'tx1', 'bg1', …) με προαιρετικές αλλαγές φωτεινότητας
// ('accent1/lm75000' = σκουρότερο, 'accent1/lm60000/lo40000' = ανοιχτότερο), ώστε να ακολουθούν το θέμα.
//
// pres   = { size:{w,h}, theme, layouts:[layout], slides:[slide], media:{id:{mime,data}}, props:{title,author} }
// layout = { id, name, type, bg, decor:[shape], phs:[shape με ph] }   (το «αφεντικό» και η διάταξη μαζί)
// slide  = { id, layout, shapes:[shape], notes, bg, transition:{type,dir,dur}, hidden }
// shape  = { id, name, kind:'sp'|'pic'|'table'|'other', x,y,w,h, rot, flipH, flipV, geom, fill, line:{color,w,dash}, shadow,
//            ph:{type,idx}, text:{paras, anchor, inset:[l,t,r,b], wrap, autofit, vert}, media, crop, table:{cols,rows}, label }
// para   = { runs:[{t, b,i,u,s, sz, color, font, hl}], algn, lvl, bullet:null|{char}|{num:'arabicPeriod'}|'none', lnSpc, spcBef, spcAft, marL, indent }

let seq = 0;
export const uid = (p = 's') => `${p}${Date.now().toString(36)}${(seq++).toString(36)}`;

export const SIZES = { '16:9': { w: 960, h: 540, label: 'Ευρεία οθόνη (16:9)' }, '4:3': { w: 720, h: 540, label: 'Κανονικό (4:3)' }, '16:10': { w: 864, h: 540, label: 'Ευρεία (16:10)' }, A4: { w: 780, h: 540, label: 'Χαρτί A4' } };

/* ---------------- θέματα ---------------- */
const C = (dk1, lt1, dk2, lt2, a1, a2, a3, a4, a5, a6, hl = '#0563c1') => ({ dk1, lt1, dk2, lt2, accent1: a1, accent2: a2, accent3: a3, accent4: a4, accent5: a5, accent6: a6, hlink: hl, folHlink: '#954f72' });
/**
 * Ενσωματωμένα θέματα. bg: φόντο (χρώμα, ή {grad:[χρ1,χρ2], ang}), decor: διακοσμητικά σχήματα του «αφεντικού»
 * (σε κλάσματα του πλάτους/ύψους), titleDecor: διακοσμητικά της διαφάνειας τίτλου.
 */
export const THEMES = [
  { id: 'office', name: 'Office', colors: C('#000000', '#ffffff', '#0e2841', '#e8e8e8', '#156082', '#e97132', '#196b24', '#0f9ed5', '#a02b93', '#4ea72e'), fonts: { major: 'Aptos Display', minor: 'Aptos' }, bg: 'bg1', decor: [], titleDecor: [] },
  { id: 'facet', name: 'Πρίσμα', colors: C('#000000', '#ffffff', '#2c3c43', '#ebebeb', '#90c226', '#54a021', '#e6b91e', '#e76618', '#c42f1a', '#918655', '#6b9f25'), fonts: { major: 'Trebuchet MS', minor: 'Trebuchet MS' }, bg: 'bg1',
    decor: [{ geom: 'rect', x: 0, y: 0, w: 0.012, h: 1, fill: 'accent1' }], titleDecor: [{ geom: 'rect', x: 0, y: 0, w: 0.04, h: 1, fill: 'accent1' }, { geom: 'rect', x: 0.04, y: 0, w: 0.008, h: 1, fill: 'accent2' }] },
  { id: 'ion', name: 'Ιόν', colors: C('#000000', '#ffffff', '#1e5155', '#ebebeb', '#b01513', '#ea6312', '#e6b729', '#6aac90', '#5f9c9d', '#9e5e9b'), fonts: { major: 'Century Gothic', minor: 'Century Gothic' }, bg: { grad: ['#1e5155', '#123336'], ang: 90 }, dark: true,
    decor: [{ geom: 'rect', x: 0.93, y: 0.08, w: 0.07, h: 0.12, fill: 'accent1' }], titleDecor: [{ geom: 'rect', x: 0.9, y: 0.36, w: 0.1, h: 0.2, fill: 'accent1' }] },
  { id: 'retro', name: 'Αναδρομή', colors: C('#000000', '#ffffff', '#373545', '#dceaf7', '#418ab3', '#a6b727', '#f69200', '#838383', '#fec306', '#df5327'), fonts: { major: 'Georgia', minor: 'Georgia' }, bg: 'bg1',
    decor: [{ geom: 'rect', x: 0, y: 0.94, w: 1, h: 0.06, fill: 'accent1' }], titleDecor: [{ geom: 'rect', x: 0, y: 0.8, w: 1, h: 0.2, fill: 'accent1' }, { geom: 'rect', x: 0, y: 0.785, w: 1, h: 0.015, fill: 'accent3' }] },
  { id: 'ocean', name: 'Ωκεανός', colors: C('#0b1d2e', '#ffffff', '#123a5a', '#e6f0f6', '#1f77b4', '#17becf', '#2ca02c', '#ff7f0e', '#9467bd', '#8c564b'), fonts: { major: 'Segoe UI Semibold', minor: 'Segoe UI' }, bg: { grad: ['#ffffff', '#e6f0f6'], ang: 90 },
    decor: [{ geom: 'rect', x: 0, y: 0, w: 1, h: 0.018, fill: 'accent1' }], titleDecor: [{ geom: 'ellipse', x: 0.68, y: -0.35, w: 0.6, h: 1.05, fill: 'accent1/lm20000/lo80000' }, { geom: 'ellipse', x: 0.78, y: 0.45, w: 0.4, h: 0.7, fill: 'accent2/lm40000/lo60000' }] },
  { id: 'forest', name: 'Δάσος', colors: C('#1b2a1f', '#ffffff', '#24452f', '#eef3ea', '#2e7d32', '#8bc34a', '#c0a060', '#5d8aa8', '#a0522d', '#607d8b'), fonts: { major: 'Cambria', minor: 'Calibri' }, bg: 'bg1',
    decor: [{ geom: 'rect', x: 0, y: 0, w: 1, h: 0.12, fill: 'dk2' }], titleDecor: [{ geom: 'rect', x: 0, y: 0.6, w: 1, h: 0.4, fill: 'dk2' }, { geom: 'rect', x: 0, y: 0.6, w: 1, h: 0.012, fill: 'accent2' }] },
  { id: 'sunset', name: 'Ηλιοβασίλεμα', colors: C('#2b1a12', '#ffffff', '#5a2a17', '#fff4ec', '#e8590c', '#f59f00', '#d6336c', '#7048e8', '#1c7ed6', '#37b24d'), fonts: { major: 'Segoe UI Black', minor: 'Segoe UI' }, bg: 'bg1',
    decor: [{ geom: 'rect', x: 0, y: 0, w: 0.03, h: 1, fill: 'accent1' }], titleDecor: [{ geom: 'rect', x: 0, y: 0, w: 1, h: 1, fill: { grad: ['accent1', 'accent3'], ang: 45 } }], titleDark: true },
  { id: 'mono', name: 'Μινιμαλιστικό', colors: C('#111111', '#ffffff', '#333333', '#f2f2f2', '#333333', '#777777', '#b0b0b0', '#c9a24a', '#5b7083', '#8a6d5a'), fonts: { major: 'Georgia', minor: 'Segoe UI' }, bg: 'bg1',
    decor: [{ geom: 'rect', x: 0.06, y: 0.205, w: 0.06, h: 0.006, fill: 'accent4' }], titleDecor: [{ geom: 'rect', x: 0.08, y: 0.62, w: 0.12, h: 0.008, fill: 'accent4' }] },
  { id: 'graphite', name: 'Γραφίτης', colors: C('#000000', '#ffffff', '#1f2329', '#e9ecef', '#4dabf7', '#ffd43b', '#69db7c', '#ff8787', '#b197fc', '#ffa94d'), fonts: { major: 'Segoe UI Semibold', minor: 'Segoe UI' }, bg: { grad: ['#2a2f36', '#16191d'], ang: 120 }, dark: true,
    decor: [{ geom: 'rect', x: 0.06, y: 0.19, w: 0.05, h: 0.008, fill: 'accent1' }], titleDecor: [{ geom: 'rect', x: 0.08, y: 0.6, w: 0.1, h: 0.01, fill: 'accent1' }] },
];
/** Παραλλαγές χρωμάτων (Σχεδίαση → Παραλλαγές). */
export const PALETTES = [
  ['Office', C('#000000', '#ffffff', '#0e2841', '#e8e8e8', '#156082', '#e97132', '#196b24', '#0f9ed5', '#a02b93', '#4ea72e')],
  ['Μπλε', C('#000000', '#ffffff', '#17406d', '#dbeff9', '#0f6fc6', '#009dd9', '#0bd0d9', '#10cf9b', '#7cca62', '#a5c249')],
  ['Πράσινο', C('#000000', '#ffffff', '#455f51', '#e3ded1', '#549e39', '#8ab833', '#c0cf3a', '#029676', '#4ab5c4', '#0989b1')],
  ['Κόκκινο', C('#000000', '#ffffff', '#323232', '#e5c243', '#a5300f', '#d55816', '#e19825', '#b19c7d', '#7f5f52', '#b27d49')],
  ['Πορτοκαλί', C('#000000', '#ffffff', '#637052', '#ccddea', '#e48312', '#bd582c', '#865640', '#9b8357', '#c2bc80', '#94a088')],
  ['Μωβ', C('#000000', '#ffffff', '#373545', '#dceaf7', '#92278f', '#9b57d3', '#755dd9', '#665eb8', '#45a5ed', '#5982db')],
  ['Κεχριμπάρι', C('#000000', '#ffffff', '#4e3b30', '#fbeec9', '#f0a22e', '#a5644e', '#b58b80', '#c3986d', '#a19574', '#c17529')],
  ['Γκρι', C('#000000', '#ffffff', '#000000', '#f8f8f8', '#dddddd', '#b2b2b2', '#969696', '#808080', '#5f5f5f', '#4d4d4d')],
];
export const themeById = (id) => THEMES.find((t) => t.id === id) || THEMES[0];
/** Αντίγραφο θέματος για χρήση σε παρουσίαση. */
export function makeTheme(id = 'office') { const t = themeById(id); return JSON.parse(JSON.stringify({ id: t.id, name: t.name, colors: t.colors, fonts: t.fonts, bg: t.bg, dark: !!t.dark, titleDark: !!t.titleDark })); }

/* ---------------- χρώματα ---------------- */
const ALIAS = { tx1: 'dk1', bg1: 'lt1', tx2: 'dk2', bg2: 'lt2' };
const hex2 = (n) => Math.max(0, Math.min(255, Math.round(n))).toString(16).padStart(2, '0');
export function hexToRgb(h) { h = String(h || '#000').replace('#', ''); if (h.length === 3) h = [...h].map((c) => c + c).join(''); const n = parseInt(h.slice(0, 6), 16) || 0; return [(n >> 16) & 255, (n >> 8) & 255, n & 255]; }
export const rgbToHex = ([r, g, b]) => `#${hex2(r)}${hex2(g)}${hex2(b)}`;
function rgbToHsl([r, g, b]) { r /= 255; g /= 255; b /= 255; const mx = Math.max(r, g, b); const mn = Math.min(r, g, b); let h = 0; let s = 0; const l = (mx + mn) / 2; if (mx !== mn) { const d = mx - mn; s = l > 0.5 ? d / (2 - mx - mn) : d / (mx + mn); h = mx === r ? (g - b) / d + (g < b ? 6 : 0) : mx === g ? (b - r) / d + 2 : (r - g) / d + 4; h /= 6; } return [h, s, l]; }
function hslToRgb([h, s, l]) { if (!s) return [l * 255, l * 255, l * 255]; const q = l < 0.5 ? l * (1 + s) : l + s - l * s; const p = 2 * l - q; const f = (t) => { t = (t + 1) % 1; return 255 * (t < 1 / 6 ? p + (q - p) * 6 * t : t < 1 / 2 ? q : t < 2 / 3 ? p + (q - p) * (2 / 3 - t) * 6 : p); }; return [f(h + 1 / 3), f(h), f(h - 1 / 3)]; }
/** Εφαρμογή αλλαγών OOXML (lumMod, lumOff, tint, shade, alpha αγνοείται εδώ) σε χρώμα. */
export function applyMods(hex, mods = {}) {
  let rgb = hexToRgb(hex);
  if (mods.lm != null || mods.lo != null) { const [h, s, l] = rgbToHsl(rgb); rgb = hslToRgb([h, s, Math.max(0, Math.min(1, l * ((mods.lm ?? 100000) / 100000) + (mods.lo ?? 0) / 100000))]); }
  if (mods.shade != null) rgb = rgb.map((v) => v * (mods.shade / 100000));
  if (mods.tint != null) rgb = rgb.map((v) => v + (255 - v) * (1 - mods.tint / 100000));
  return rgbToHex(rgb);
}
/** «accent1/lm75000/lo25000» → { key, mods } */
export function parseColorRef(c) {
  const [key, ...rest] = String(c).split('/'); const mods = {};
  for (const r of rest) { const m = /^(lm|lo|shade|tint|alpha)(-?\d+)$/.exec(r); if (m) mods[m[1]] = +m[2]; }
  return { key, mods };
}
/** Χρώμα → '#rrggbb' (ή null). */
export function resolveColor(c, theme) {
  if (!c) return null; if (typeof c === 'object') return c.grad ? resolveColor(c.grad[0], theme) : null;
  if (c[0] === '#') return c;
  const { key, mods } = parseColorRef(c); const k = ALIAS[key] || key; const base = theme?.colors?.[k];
  if (!base) { if (!/^[0-9a-f]{6}$/i.test(key)) return '#000000'; return Object.keys(mods).length ? applyMods('#' + key, mods) : '#' + key; }
  return Object.keys(mods).length ? applyMods(base, mods) : base;
}
export const colorAlpha = (c) => { if (typeof c !== 'string') return 1; const a = parseColorRef(c).mods.alpha; return a == null ? 1 : a / 100000; };
/** Οι 10 βασικές αποχρώσεις του θέματος και 5 παραλλαγές της καθεμιάς (όπως η παλέτα του Office). */
export function themeGrid() {
  const keys = ['bg1', 'tx1', 'bg2', 'tx2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6'];
  const rows = [keys.map((k) => k)];
  const lighter = [['lm20000', 'lo80000'], ['lm40000', 'lo60000'], ['lm60000', 'lo40000']]; const darker = [['lm75000'], ['lm50000']];
  for (const m of lighter) rows.push(keys.map((k) => (k === 'bg1' ? `${k}/lm${[95000, 85000, 75000][rows.length - 1]}` : k === 'tx1' ? `${k}/lm${[50000, 65000, 75000][rows.length - 1]}/lo${[50000, 35000, 25000][rows.length - 1]}` : `${k}/${m.join('/')}`)));
  for (const m of darker) rows.push(keys.map((k) => (k === 'bg1' ? `${k}/lm${m[0] === 'lm75000' ? 65000 : 50000}` : k === 'tx1' ? `${k}/lm${m[0] === 'lm75000' ? 85000 : 95000}/lo${m[0] === 'lm75000' ? 15000 : 5000}` : `${k}/${m[0]}`)));
  return rows;
}
export const STANDARD = ['#c00000', '#ff0000', '#ffc000', '#ffff00', '#92d050', '#00b050', '#00b0f0', '#0070c0', '#002060', '#7030a0'];

/* ---------------- γραμματοσειρές ---------------- */
/** 'major'/'minor' (γραμματοσειρές θέματος) → πραγματικό όνομα. */
export const resolveFont = (f, theme) => (f === 'major' || f === '+mj-lt' ? theme?.fonts?.major : f === 'minor' || f === '+mn-lt' || !f ? theme?.fonts?.minor : f) || 'Calibri';

/* ---------------- διατάξεις ---------------- */
// θέσεις σε κλάσματα διαφάνειας 16:9 (ίδιες αναλογίες με το Office)
const P = (type, idx, x, y, w, h, extra = {}) => ({ ph: { type, idx }, x, y, w, h, ...extra });
export const LAYOUTS = [
  { type: 'title', name: 'Διαφάνεια τίτλου', phs: [P('ctrTitle', 0, 0.125, 0.164, 0.75, 0.348, { anchor: 'b', sz: 54, algn: 'ctr' }), P('subTitle', 1, 0.125, 0.525, 0.75, 0.241, { anchor: 't', sz: 22, algn: 'ctr' })] },
  { type: 'obj', name: 'Τίτλος και περιεχόμενο', phs: [P('title', 0, 0.069, 0.053, 0.862, 0.194), P('body', 1, 0.069, 0.266, 0.862, 0.635)] },
  { type: 'secHead', name: 'Κεφαλίδα ενότητας', phs: [P('title', 0, 0.069, 0.249, 0.862, 0.416, { anchor: 'b', sz: 54 }), P('body', 1, 0.069, 0.67, 0.862, 0.219, { sz: 22, bullets: false, color: 'tx1/lm75000/lo25000' })] },
  { type: 'twoObj', name: 'Δύο περιεχόμενα', phs: [P('title', 0, 0.069, 0.053, 0.862, 0.194), P('body', 1, 0.069, 0.266, 0.425, 0.635, { sz: 24 }), P('body', 2, 0.506, 0.266, 0.425, 0.635, { sz: 24 })] },
  { type: 'twoTxTwoObj', name: 'Σύγκριση', phs: [P('title', 0, 0.069, 0.053, 0.862, 0.194), P('body', 1, 0.069, 0.245, 0.423, 0.12, { anchor: 'b', sz: 22, bold: true, bullets: false }), P('body', 2, 0.069, 0.365, 0.423, 0.536, { sz: 20 }), P('body', 3, 0.506, 0.245, 0.425, 0.12, { anchor: 'b', sz: 22, bold: true, bullets: false }), P('body', 4, 0.506, 0.365, 0.425, 0.536, { sz: 20 })] },
  { type: 'titleOnly', name: 'Μόνο τίτλος', phs: [P('title', 0, 0.069, 0.053, 0.862, 0.194)] },
  { type: 'blank', name: 'Κενή', phs: [] },
  { type: 'objTx', name: 'Περιεχόμενο με λεζάντα', phs: [P('title', 0, 0.069, 0.067, 0.322, 0.233, { anchor: 'b', sz: 32 }), P('body', 1, 0.425, 0.144, 0.506, 0.711, { sz: 24 }), P('body', 2, 0.069, 0.3, 0.322, 0.556, { sz: 16, bullets: false })] },
  { type: 'picTx', name: 'Εικόνα με λεζάντα', phs: [P('title', 0, 0.069, 0.067, 0.322, 0.233, { anchor: 'b', sz: 32 }), P('pic', 1, 0.425, 0.144, 0.506, 0.711), P('body', 2, 0.069, 0.3, 0.322, 0.556, { sz: 16, bullets: false })] },
];
const isTitle = (t) => t === 'title' || t === 'ctrTitle';
/** Κείμενο που εμφανίζεται σε κενό σύμβολο κράτησης θέσης. */
export function phPrompt(type) {
  return { title: 'Κάντε κλικ για προσθήκη τίτλου', ctrTitle: 'Κάντε κλικ για προσθήκη τίτλου', subTitle: 'Κάντε κλικ για προσθήκη υπότιτλου', body: 'Κάντε κλικ για προσθήκη κειμένου', pic: 'Κάντε κλικ στο εικονίδιο για προσθήκη εικόνας', obj: 'Κάντε κλικ για προσθήκη κειμένου' }[type] || 'Κάντε κλικ για προσθήκη κειμένου';
}
/** Διατάξεις για θέμα και μέγεθος (σε pt). */
export function buildLayouts(theme, size) {
  const { w: W, h: H } = size;
  return LAYOUTS.map((L) => {
    const titleSlide = L.type === 'title';
    const t = themeById(theme.id);
    const decor = (titleSlide ? t.titleDecor : L.type === 'secHead' ? t.titleDecor.slice(0, 1) : t.decor).map((d, i) => ({ id: `d${L.type}${i}`, kind: 'sp', name: 'Διακοσμητικό', geom: d.geom, x: d.x * W, y: d.y * H, w: d.w * W, h: d.h * H, fill: d.fill, line: null, decor: true }));
    const dark = theme.dark || (titleSlide && theme.titleDark);
    const phs = L.phs.map((p) => {
      const title = isTitle(p.ph.type); const sz = p.sz || (title ? 40 : 28);
      return {
        id: `p${L.type}${p.ph.idx}`, kind: 'sp', name: phName(p.ph.type, p.ph.idx), geom: 'rect', ph: { ...p.ph }, x: p.x * W, y: p.y * H, w: p.w * W, h: p.h * H,
        text: { anchor: p.anchor || (title ? 'ctr' : 't'), inset: [7.2, 3.6, 7.2, 3.6], wrap: true, autofit: title ? 'norm' : 'norm' },
        def: { sz, font: title ? 'major' : 'minor', color: dark ? 'bg1' : p.color || (title ? 'tx1' : 'tx1'), algn: p.algn || 'l', bullets: p.ph.type === 'body' && p.bullets !== false, b: !!p.bold, lnSpc: title ? 90 : 100 },
      };
    });
    return { id: `L${L.type}`, name: L.name, type: L.type, bg: null, dark, decor, phs };
  });
}
export const phName = (type, idx) => ({ title: 'Τίτλος', ctrTitle: 'Τίτλος', subTitle: 'Υπότιτλος', body: 'Θέση κειμένου', pic: 'Θέση εικόνας' }[type] || 'Θέση') + (idx > 1 ? ` ${idx}` : '');

/** Προεπιλογές κειμένου για επίπεδο λίστας (μέγεθος, εσοχή). */
export function levelDefaults(def, lvl) {
  const sz = def?.bullets ? Math.max(10, (def.sz || 28) - [0, 4, 8, 10, 10, 10, 10, 10, 10][lvl || 0]) : def?.sz || 18;
  const marL = def?.bullets ? 22.5 + (lvl || 0) * 36 : 0; const indent = def?.bullets ? -22.5 : 0;
  return { sz, marL, indent };
}

/* ---------------- δημιουργία ---------------- */
export const emptyPara = (extra = {}) => ({ runs: [{ t: '' }], ...extra });
export const isEmptyText = (text) => !text || !text.paras?.some((p) => p.runs.some((r) => r.t));
export const plainText = (text) => (text?.paras || []).map((p) => p.runs.map((r) => r.t).join('')).join('\n');
/** Κείμενο από απλό string (μία παράγραφος ανά γραμμή· «\t» στην αρχή = επίπεδο). */
export function textFrom(str, props = {}) {
  return String(str).split('\n').map((line) => { const lvl = /^\t*/.exec(line)[0].length; return { runs: [{ t: line.slice(lvl), ...props }], lvl: lvl || undefined }; });
}

/** Σχήμα σύμβολου κράτησης θέσης για διαφάνεια, από τη διάταξη. */
export function phShape(lp) {
  return { id: uid('sh'), kind: 'sp', name: lp.name, geom: 'rect', ph: { ...lp.ph }, x: lp.x, y: lp.y, w: lp.w, h: lp.h, rot: 0, fill: null, line: null, text: lp.ph.type === 'pic' ? null : { ...structuredClone(lp.text), paras: [emptyPara()] } };
}
export function newSlide(pres, layoutId) {
  const L = pres.layouts.find((l) => l.id === layoutId) || pres.layouts.find((l) => l.type === 'obj') || pres.layouts[0];
  return { id: uid('sl'), layout: L.id, shapes: L.phs.map(phShape), notes: '', bg: null, transition: null, hidden: false };
}
export function newPresentation({ theme = 'office', size = '16:9' } = {}) {
  const th = makeTheme(theme); const sz = { ...SIZES[size] || SIZES['16:9'] }; delete sz.label;
  const pres = { size: sz, theme: th, layouts: buildLayouts(th, sz), slides: [], media: {}, props: { title: '', author: '' } };
  pres.slides.push(newSlide(pres, 'Ltitle'));
  return pres;
}
export const layoutOf = (pres, slide) => pres.layouts.find((l) => l.id === slide.layout) || pres.layouts[0];
/** Η διάταξη-πρότυπο (για τα σύμβολα κράτησης θέσης και τις προεπιλογές κειμένου ενός σχήματος). */
export function phDef(pres, slide, shape) {
  if (!shape?.ph) return null; const L = layoutOf(pres, slide);
  return L.phs.find((p) => p.ph.idx === shape.ph.idx && sameKind(p.ph.type, shape.ph.type)) || L.phs.find((p) => sameKind(p.ph.type, shape.ph.type)) || null;
}
const sameKind = (a, b) => a === b || (isTitle(a) && isTitle(b)) || ((a === 'body' || a === 'obj') && (b === 'body' || b === 'obj'));
/** Προεπιλογές κειμένου ενός σχήματος (από τη διάταξη ή, για απλά σχήματα, του θέματος). */
export function textDefaults(pres, slide, shape) {
  const p = phDef(pres, slide, shape); if (p?.def) return p.def;
  if (shape?.def) return shape.def;
  if (shape?.ph) return { sz: isTitle(shape.ph.type) ? 40 : 24, font: isTitle(shape.ph.type) ? 'major' : 'minor', color: 'tx1', algn: 'l', bullets: shape.ph.type === 'body' };
  const onShape = shape?.fill && shape.geom !== 'rect' || (shape?.fill && shape?.kind === 'sp' && !shape?.textbox);
  return { sz: 18, font: 'minor', color: onShape ? 'bg1' : 'tx1', algn: onShape ? 'ctr' : 'l', bullets: false };
}
/** Αλλαγή μεγέθους διαφάνειας: κλιμάκωση όλων των θέσεων. */
export function resize(pres, size, mode = 'fit') {
  const sx = size.w / pres.size.w; const sy = size.h / pres.size.h; const k = mode === 'fit' ? Math.min(sx, sy) : Math.max(sx, sy);
  const dx = (size.w - pres.size.w * k) / 2; const dy = (size.h - pres.size.h * k) / 2;
  const fix = (s) => { s.x = s.x * k + dx; s.y = s.y * k + dy; s.w *= k; s.h *= k; };
  for (const sl of pres.slides) for (const s of sl.shapes) { const isPh = !!s.ph; fix(s); if (!isPh) continue; }
  pres.size = { w: size.w, h: size.h };
  const keep = pres.layouts.filter((l) => l.imported); const built = buildLayouts(pres.theme, pres.size);
  for (const L of keep) { for (const s of [...L.decor, ...L.phs]) fix(s); }
  pres.layouts = [...built, ...keep];
}
/** Αλλαγή θέματος: νέες διατάξεις, οι διαφάνειες κρατούν το περιεχόμενό τους (τα χρώματα θέματος ακολουθούν). */
export function applyTheme(pres, themeId, palette) {
  const old = pres.layouts; pres.theme = makeTheme(themeId); if (palette) pres.theme.colors = { ...palette };
  pres.layouts = buildLayouts(pres.theme, pres.size);
  for (const sl of pres.slides) {
    const prev = old.find((l) => l.id === sl.layout); const L = pres.layouts.find((l) => l.type === prev?.type) || pres.layouts.find((l) => l.type === 'obj');
    sl.layout = L.id;
    for (const s of sl.shapes) if (s.ph && s.text) { for (const p of s.text.paras) for (const r of p.runs) { if (r.font && r.font !== 'major' && r.font !== 'minor' && prev?.imported) delete r.font; } }
  }
}
