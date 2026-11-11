// Θέματα εγγράφου (όπως Διάταξη σελίδας → Θέματα): 12 χρώματα (lt1, dk1, lt2, dk2, έμφαση 1–6, υπερσύνδεση, επισκεφθείσα)
// και γραμματοσειρές επικεφαλίδων/σώματος. Η αλλαγή θέματος αντιστοιχίζει τα χρώματα της παλέτας του παλιού θέματος
// στα αντίστοιχα του νέου, σε όλα τα στυλ του βιβλίου (όπως συμβαίνει στο Excel με τα «χρώματα θέματος»).
export const THEME_KEYS = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
export const THEMES = [
  { id: 'office', name: 'Office', colors: ['FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '0563C1', '954F72'], major: 'Calibri Light', minor: 'Calibri' },
  { id: 'office24', name: 'Office 2024', colors: ['FFFFFF', '000000', 'E8E8E8', '0E2841', '156082', 'E97132', '196B24', '0F9ED5', 'A02B93', '4EA72E', '467886', '96607D'], major: 'Aptos Display', minor: 'Aptos' },
  { id: 'sea', name: 'Θάλασσα', colors: ['FFFFFF', '000000', 'E3EEF4', '1F3B4D', '0F6FA8', '18A3AC', '2E8B57', 'F2A541', '5C6BC0', 'C0504D', '0563C1', '7F5FA0'], major: 'Cambria', minor: 'Calibri' },
  { id: 'olive', name: 'Ελιά', colors: ['FFFFFF', '000000', 'EEECE1', '3B3A2E', '6B8E23', 'A3A847', 'C1913E', '8C5A3C', '5E7F8A', '9B6B9E', '386A1F', '7A6A3A'], major: 'Georgia', minor: 'Verdana' },
  { id: 'sunset', name: 'Δειλινό', colors: ['FFFFFF', '000000', 'F7E9DE', '4A2C2A', 'D9534F', 'F0883E', 'F6C344', '8E5B9E', '3C8DBC', '6BA368', 'C0392B', '8E44AD'], major: 'Trebuchet MS', minor: 'Trebuchet MS' },
  { id: 'violet', name: 'Βιολέτα', colors: ['FFFFFF', '000000', 'ECE8F2', '2F2545', '7B4FA0', 'B05FA6', 'E07A9A', '5B8DD6', '4BB3B1', 'A8B545', '6A4FB5', '944E8A'], major: 'Century Gothic', minor: 'Century Gothic' },
  { id: 'slate', name: 'Γραφίτης', colors: ['FFFFFF', '000000', 'E6E9EC', '2B3640', '4F6D8A', '7A8C99', 'A3B18A', 'D9A441', 'B5654D', '5D9B9B', '2E6DA4', '6E5A86'], major: 'Segoe UI Semibold', minor: 'Segoe UI' },
  { id: 'paper', name: 'Χαρτί', colors: ['FFFFFF', '000000', 'F4F1EA', '3D3A33', 'A5644E', 'B59A6A', '7E8D5C', '5C7E8D', '8D5C7E', 'C9A646', '6B5B95', '8A6D3B'], major: 'Constantia', minor: 'Constantia' },
  { id: 'gray', name: 'Κλίμακα του γκρι', colors: ['FFFFFF', '000000', 'F2F2F2', '000000', 'DDDDDD', 'B2B2B2', '969696', '808080', '5F5F5F', '4D4D4D', '5F5F5F', '919191'], major: 'Arial', minor: 'Arial' },
];
export const DEFAULT_THEME = THEMES[0];
import { DEFAULT_FONT } from './styles.js';
/** Η γραμματοσειρά σώματος του θέματος είναι η προεπιλογή των κελιών χωρίς δική τους γραμματοσειρά. */
export function syncDefaultFont(wb) { DEFAULT_FONT.name = themeOf(wb).minor || 'Calibri'; }
/** Το θέμα του βιβλίου (ή το προεπιλεγμένο). */
export const themeOf = (wb) => wb?.props?.theme || DEFAULT_THEME;

const toRgb = (h) => [0, 2, 4].map((i) => parseInt(h.replace('#', '').slice(i, i + 2), 16));
const toHex = (rgb) => '#' + rgb.map((v) => Math.max(0, Math.min(255, Math.round(v))).toString(16).padStart(2, '0')).join('');
/** Απόχρωση (t>0 ανοιχτότερο, t<0 σκουρότερο) όπως τα «tint» του Office (σε HSL φωτεινότητα). */
export function tint(hex, t) {
  let [r, g, b] = toRgb(hex).map((v) => v / 255); const mx = Math.max(r, g, b); const mn = Math.min(r, g, b); let h = 0; let s = 0; let l = (mx + mn) / 2;
  if (mx !== mn) { const d = mx - mn; s = l > 0.5 ? d / (2 - mx - mn) : d / (mx + mn); h = mx === r ? (g - b) / d + (g < b ? 6 : 0) : mx === g ? (b - r) / d + 2 : (r - g) / d + 4; h /= 6; }
  l = t < 0 ? l * (1 + t) : l * (1 - t) + t;
  const f = (p, q, x) => { if (x < 0) x += 1; if (x > 1) x -= 1; return x < 1 / 6 ? p + (q - p) * 6 * x : x < 1 / 2 ? q : x < 2 / 3 ? p + (q - p) * (2 / 3 - x) * 6 : p; };
  if (s === 0) { r = g = b = l; } else { const q = l < 0.5 ? l * (1 + s) : l + s - l * s; const p = 2 * l - q; r = f(p, q, h + 1 / 3); g = f(p, q, h); b = f(p, q, h - 1 / 3); }
  return toHex([r * 255, g * 255, b * 255]);
}
const OFFICE_PALETTE = [
  '#ffffff', '#000000', '#e7e6e6', '#44546a', '#4472c4', '#ed7d31', '#a5a5a5', '#ffc000', '#5b9bd5', '#70ad47',
  '#f2f2f2', '#7f7f7f', '#d0cece', '#d6dce4', '#d9e2f3', '#fbe5d5', '#ededed', '#fff2cc', '#deebf6', '#e2efd9',
  '#d8d8d8', '#595959', '#aeabab', '#adb9ca', '#b4c6e7', '#f7cbac', '#dbdbdb', '#fee599', '#bdd7ee', '#c5e0b3',
  '#bfbfbf', '#3f3f3f', '#757070', '#8496b0', '#8eaadb', '#f4b183', '#c9c9c9', '#ffd965', '#9cc3e5', '#a8d08d',
  '#a5a5a5', '#262626', '#3a3838', '#323f4f', '#2f5496', '#c55a11', '#7b7b7b', '#bf9000', '#2e75b5', '#538135',
];
export const STANDARD_COLORS = ['#c00000', '#ff0000', '#ffc000', '#ffff00', '#92d050', '#00b050', '#00b0f0', '#0070c0', '#002060', '#7030a0'];
/** Τα 50 χρώματα θέματος (10 βασικά × 5 αποχρώσεις), όπως στις παλέτες του Office. */
export function themePalette(theme = DEFAULT_THEME) {
  if (theme.id === 'office' && !theme.custom) return OFFICE_PALETTE.slice();
  const base = theme.colors.slice(0, 10).map((h) => '#' + h.toLowerCase().replace('#', ''));
  const rows = [base];
  const T = (i) => (i === 0 ? [-0.05, -0.15, -0.25, -0.35] : i === 1 ? [0.5, 0.35, 0.25, 0.15] : i === 2 ? [-0.1, -0.25, -0.5, -0.75] : i === 3 ? [0.8, 0.6, 0.4, -0.25] : [0.8, 0.6, 0.4, -0.25]);
  for (let k = 0; k < 4; k++) rows.push(base.map((h, i) => tint(h, T(i)[k])));
  return rows.flat();
}
/** Χάρτης «χρώμα παλιού θέματος → χρώμα νέου» (για τα 50 χρώματα θέματος). */
export function colorMap(from, to) {
  const a = themePalette(from); const b = themePalette(to); const m = new Map();
  a.forEach((c, i) => { if (!m.has(c.toLowerCase())) m.set(c.toLowerCase(), b[i]); });
  return m;
}
/** Εφαρμογή θέματος: αλλάζει χρώματα στυλ/γραφημάτων/σχημάτων και τη γραμματοσειρά σώματος. Επιστρέφει πόσα στυλ άλλαξαν. */
export function applyTheme(wb, next, { colors = true, fonts = true } = {}) {
  const prev = themeOf(wb); const m = colors ? colorMap(prev, next) : new Map(); let n = 0;
  const swap = (c) => (c && m.get(String(c).toLowerCase())) || c;
  wb.styles.forEach((st, i) => {
    if (!st || !i) return; const before = JSON.stringify(st);
    if (st.font?.color) st.font.color = swap(st.font.color);
    if (st.fill?.color) st.fill.color = swap(st.fill.color);
    if (st.border) for (const k of Object.keys(st.border)) if (st.border[k]?.color) st.border[k].color = swap(st.border[k].color);
    if (fonts && st.font && (st.font.name === prev.minor || (st.font.name === prev.major && prev.major !== prev.minor))) st.font.name = st.font.name === prev.major ? next.major : next.minor;
    if (JSON.stringify(st) !== before) n++;
  });
  if (colors) for (const sh of wb.sheets) {
    for (const ch of sh.charts || []) for (const s of ch.series || []) if (s.color) s.color = swap(s.color);
    for (const sp of sh.shapes || []) { if (sp.fill) sp.fill = swap(sp.fill); if (sp.line) sp.line = swap(sp.line); }
    if (sh.props.tabColor) sh.props.tabColor = swap(sh.props.tabColor);
  }
  wb._styleIndex = null;
  const merged = { ...next, colors: (colors ? next : prev).colors.slice(), major: (fonts ? next : prev).major, minor: (fonts ? next : prev).minor };
  merged.id = colors && fonts ? next.id : 'custom'; merged.name = colors && fonts ? next.name : 'Προσαρμογή'; if (merged.id === 'custom') merged.custom = true;
  if (merged.id === 'office') delete wb.props.theme; else wb.props.theme = merged;
  syncDefaultFont(wb);
  return n;
}
/** theme1.xml για το .xlsx. */
export function themeXml(theme) {
  const c = (k, i) => `<a:${k}>${k === 'dk1' ? `<a:sysClr val="windowText" lastClr="${theme.colors[i]}"/>` : k === 'lt1' ? `<a:sysClr val="window" lastClr="${theme.colors[i]}"/>` : `<a:srgbClr val="${theme.colors[i]}"/>`}</a:${k}>`;
  const order = ['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
  const esc = (s) => String(s).replace(/[&<>"]/g, (x) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[x]);
  const font = (f) => `<a:latin typeface="${esc(f)}"/><a:ea typeface=""/><a:cs typeface=""/>`;
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="${esc(theme.name)}"><a:themeElements><a:clrScheme name="${esc(theme.name)}">${order.map((k) => c(k, THEME_KEYS.indexOf(k))).join('')}</a:clrScheme><a:fontScheme name="${esc(theme.name)}"><a:majorFont>${font(theme.major)}</a:majorFont><a:minorFont>${font(theme.minor)}</a:minorFont></a:fontScheme><a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>`;
}
