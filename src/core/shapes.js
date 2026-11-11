// Σχήματα (προκαθορισμένες γεωμετρίες OOXML), πλαίσια κειμένου, εικόνες: γεωμετρία και σχεδίαση σε canvas (για εκτύπωση/PDF).
// Η γεωμετρία είναι λίστα εντολών [M x y] [L x y] [C x1 y1 x2 y2 x y] [Z] — ίδια για SVG (οθόνη) και canvas (εκτύπωση).
//
// Μοντέλο (sheet.shapes): { id, kind:'shape'|'textbox'|'image'|'smartart'|'control', name, anchor:{r,c,dx,dy}, w, h, rot, flipH, flipV,
//   geom, fill, line, lineW, dash, arrowEnd, arrowStart, shadow, text, font:{size,b,i,u,color,name}, align:'l'|'ctr'|'r', valign:'t'|'ctr'|'b',
//   textLink ('=A1'), alt, media (id στο wb.media), (smartart) layout/items/style, (control) ctl:{type,link,range,checked,val,min,max,inc,macro,lines} }

import { layout as smartLayout } from './smartart.js';

const K = 0.5523; // σταθερά τόξου με καμπύλες Bézier

/** Έλλειψη (cx, cy, rx, ry) ως εντολές. */
function ellipse(cx, cy, rx, ry) {
  return [['M', cx + rx, cy], ['C', cx + rx, cy + ry * K, cx + rx * K, cy + ry, cx, cy + ry], ['C', cx - rx * K, cy + ry, cx - rx, cy + ry * K, cx - rx, cy],
    ['C', cx - rx, cy - ry * K, cx - rx * K, cy - ry, cx, cy - ry], ['C', cx + rx * K, cy - ry, cx + rx, cy - ry * K, cx + rx, cy], ['Z']];
}
const poly = (pts) => [['M', ...pts[0]], ...pts.slice(1).map((p) => ['L', ...p]), ['Z']];
function roundRect(x, y, w, h, r) {
  r = Math.max(0, Math.min(r, w / 2, h / 2)); const k = r * (1 - K);
  return [['M', x + r, y], ['L', x + w - r, y], ['C', x + w - k, y, x + w, y + k, x + w, y + r], ['L', x + w, y + h - r], ['C', x + w, y + h - k, x + w - k, y + h, x + w - r, y + h],
    ['L', x + r, y + h], ['C', x + k, y + h, x, y + h - k, x, y + h - r], ['L', x, y + r], ['C', x, y + k, x + k, y, x + r, y], ['Z']];
}
function star(n, w, h, inner) {
  const pts = []; for (let i = 0; i < n * 2; i++) { const a = -Math.PI / 2 + (i * Math.PI) / n; const f = i % 2 ? inner : 1; pts.push([w / 2 + (w / 2) * f * Math.cos(a), h / 2 + (h / 2) * f * Math.sin(a)]); }
  return poly(pts);
}
function regular(n, w, h, rot = -Math.PI / 2) { const pts = []; for (let i = 0; i < n; i++) { const a = rot + (i * 2 * Math.PI) / n; pts.push([w / 2 + (w / 2) * Math.cos(a), h / 2 + (h / 2) * Math.sin(a)]); } return poly(pts); }

/** Προκαθορισμένα σχήματα: [όνομα OOXML, ελληνική ονομασία, κατηγορία]. */
export const PRESETS = [
  ['line', 'Γραμμή', 'Γραμμές'], ['straightConnector1', 'Βέλος γραμμής', 'Γραμμές'], ['lineDouble', 'Γραμμή με διπλό βέλος', 'Γραμμές'],
  ['rect', 'Ορθογώνιο', 'Ορθογώνια'], ['roundRect', 'Στρογγυλεμένο ορθογώνιο', 'Ορθογώνια'], ['snip1Rect', 'Ορθογώνιο με κομμένη γωνία', 'Ορθογώνια'],
  ['ellipse', 'Έλλειψη', 'Βασικά σχήματα'], ['triangle', 'Ισοσκελές τρίγωνο', 'Βασικά σχήματα'], ['rtTriangle', 'Ορθογώνιο τρίγωνο', 'Βασικά σχήματα'],
  ['parallelogram', 'Παραλληλόγραμμο', 'Βασικά σχήματα'], ['trapezoid', 'Τραπέζιο', 'Βασικά σχήματα'], ['diamond', 'Ρόμβος', 'Βασικά σχήματα'],
  ['pentagon', 'Κανονικό πεντάγωνο', 'Βασικά σχήματα'], ['hexagon', 'Εξάγωνο', 'Βασικά σχήματα'], ['octagon', 'Οκτάγωνο', 'Βασικά σχήματα'],
  ['plus', 'Σταυρός', 'Βασικά σχήματα'], ['can', 'Κύλινδρος', 'Βασικά σχήματα'], ['heart', 'Καρδιά', 'Βασικά σχήματα'], ['donut', 'Δακτύλιος', 'Βασικά σχήματα'],
  ['rightArrow', 'Βέλος δεξιά', 'Βέλη'], ['leftArrow', 'Βέλος αριστερά', 'Βέλη'], ['upArrow', 'Βέλος επάνω', 'Βέλη'], ['downArrow', 'Βέλος κάτω', 'Βέλη'],
  ['leftRightArrow', 'Βέλος αριστερά-δεξιά', 'Βέλη'], ['chevron', 'Σιρίτι', 'Βέλη'], ['homePlate', 'Πεντάγωνο βέλος', 'Βέλη'],
  ['star4', 'Αστέρι 4 ακτίνων', 'Αστέρια'], ['star5', 'Αστέρι 5 ακτίνων', 'Αστέρια'], ['star6', 'Αστέρι 6 ακτίνων', 'Αστέρια'], ['star8', 'Αστέρι 8 ακτίνων', 'Αστέρια'],
  ['wedgeRectCallout', 'Επεξήγηση: ορθογώνιο', 'Επεξηγήσεις'], ['wedgeRoundRectCallout', 'Επεξήγηση: στρογγυλεμένο', 'Επεξηγήσεις'], ['wedgeEllipseCallout', 'Επεξήγηση: έλλειψη', 'Επεξηγήσεις'],
  ['flowChartProcess', 'Διαδικασία', 'Διάγραμμα ροής'], ['flowChartDecision', 'Απόφαση', 'Διάγραμμα ροής'], ['flowChartTerminator', 'Τερματισμός', 'Διάγραμμα ροής'],
  ['flowChartInputOutput', 'Δεδομένα', 'Διάγραμμα ροής'], ['flowChartPredefinedProcess', 'Προκαθορισμένη διαδικασία', 'Διάγραμμα ροής'], ['flowChartDocument', 'Έγγραφο', 'Διάγραμμα ροής'], ['flowChartConnector', 'Σύνδεσμος', 'Διάγραμμα ροής'],
];
export const PRESET_SET = new Set(PRESETS.map((p) => p[0]));
export const isLine = (g) => g === 'line' || g === 'straightConnector1' || g === 'lineDouble';

/** Γεωμετρία σχήματος μεγέθους w×h. Επιστρέφει { path, extra } (extra: γραμμές χωρίς γέμισμα, π.χ. κύλινδρος). */
export function geometry(g, w, h, pts) {
  const m = Math.min(w, h); let extra = null; let p;
  switch (g) {
    case 'custom': p = pts?.length ? poly(pts.map(([x, y]) => [x * w, y * h])) : poly([[0, 0], [w, 0], [w, h], [0, h]]); break;
    case 'line': case 'straightConnector1': case 'lineDouble': p = [['M', 0, 0], ['L', w, h]]; break;
    case 'roundRect': p = roundRect(0, 0, w, h, m * 0.1667); break;
    case 'snip1Rect': { const s = m * 0.1667; p = poly([[0, 0], [w - s, 0], [w, s], [w, h], [0, h]]); break; }
    case 'ellipse': case 'flowChartConnector': p = ellipse(w / 2, h / 2, w / 2, h / 2); break;
    case 'triangle': p = poly([[w / 2, 0], [w, h], [0, h]]); break;
    case 'rtTriangle': p = poly([[0, 0], [w, h], [0, h]]); break;
    case 'parallelogram': case 'flowChartInputOutput': { const s = g === 'parallelogram' ? m * 0.25 : w * 0.2; p = poly([[s, 0], [w, 0], [w - s, h], [0, h]]); break; }
    case 'trapezoid': { const s = m * 0.25; p = poly([[s, 0], [w - s, 0], [w, h], [0, h]]); break; }
    case 'diamond': case 'flowChartDecision': p = poly([[w / 2, 0], [w, h / 2], [w / 2, h], [0, h / 2]]); break;
    case 'pentagon': p = regular(5, w, h); break;
    case 'hexagon': { const s = m * 0.25; p = poly([[s, 0], [w - s, 0], [w, h / 2], [w - s, h], [s, h], [0, h / 2]]); break; }
    case 'octagon': { const s = m * 0.2929; p = poly([[s, 0], [w - s, 0], [w, s], [w, h - s], [w - s, h], [s, h], [0, h - s], [0, s]]); break; }
    case 'plus': { const s = m * 0.25; p = poly([[w / 2 - s, 0], [w / 2 + s, 0], [w / 2 + s, h / 2 - s], [w, h / 2 - s], [w, h / 2 + s], [w / 2 + s, h / 2 + s], [w / 2 + s, h], [w / 2 - s, h], [w / 2 - s, h / 2 + s], [0, h / 2 + s], [0, h / 2 - s], [w / 2 - s, h / 2 - s]]); break; }
    case 'can': { const ry = Math.min(h * 0.25, m * 0.125);
      p = [['M', 0, ry], ...ellipseHalf(w / 2, ry, w / 2, ry, true), ['L', w, h - ry], ...ellipseHalf(w / 2, h - ry, w / 2, ry, false), ['Z']]; extra = [['M', 0, ry], ...ellipseHalf(w / 2, ry, w / 2, ry, false)]; break; }
    case 'heart': p = [['M', w / 2, h * 0.25], ['C', w / 2, h * 0.05, w * 0.05, -h * 0.05, w * 0.03, h * 0.3], ['C', 0, h * 0.55, w * 0.35, h * 0.75, w / 2, h], ['C', w * 0.65, h * 0.75, w, h * 0.55, w * 0.97, h * 0.3], ['C', w * 0.95, -h * 0.05, w / 2, h * 0.05, w / 2, h * 0.25], ['Z']]; break;
    case 'donut': { const t = m * 0.25; p = [...ellipse(w / 2, h / 2, w / 2, h / 2), ...reverseEllipse(w / 2, h / 2, w / 2 - t, h / 2 - t)]; break; }
    case 'rightArrow': { const hx = w - Math.min(w * 0.5, h * 0.5); p = poly([[0, h * 0.25], [hx, h * 0.25], [hx, 0], [w, h / 2], [hx, h], [hx, h * 0.75], [0, h * 0.75]]); break; }
    case 'leftArrow': { const hx = Math.min(w * 0.5, h * 0.5); p = poly([[w, h * 0.25], [hx, h * 0.25], [hx, 0], [0, h / 2], [hx, h], [hx, h * 0.75], [w, h * 0.75]]); break; }
    case 'upArrow': { const hy = Math.min(h * 0.5, w * 0.5); p = poly([[w * 0.25, h], [w * 0.25, hy], [0, hy], [w / 2, 0], [w, hy], [w * 0.75, hy], [w * 0.75, h]]); break; }
    case 'downArrow': { const hy = h - Math.min(h * 0.5, w * 0.5); p = poly([[w * 0.25, 0], [w * 0.25, hy], [0, hy], [w / 2, h], [w, hy], [w * 0.75, hy], [w * 0.75, 0]]); break; }
    case 'leftRightArrow': { const s = Math.min(w * 0.25, h * 0.5); p = poly([[0, h / 2], [s, 0], [s, h * 0.25], [w - s, h * 0.25], [w - s, 0], [w, h / 2], [w - s, h], [w - s, h * 0.75], [s, h * 0.75], [s, h]]); break; }
    case 'chevron': { const s = Math.min(w * 0.5, h * 0.5); p = poly([[0, 0], [w - s, 0], [w, h / 2], [w - s, h], [0, h], [s, h / 2]]); break; }
    case 'homePlate': { const s = Math.min(w * 0.5, h * 0.5); p = poly([[0, 0], [w - s, 0], [w, h / 2], [w - s, h], [0, h]]); break; }
    case 'star4': p = star(4, w, h, 0.25); break;
    case 'star5': p = star(5, w, h, 0.382); break;
    case 'star6': p = star(6, w, h, 0.5); break;
    case 'star8': p = star(8, w, h, 0.62); break;
    case 'wedgeRectCallout': p = poly([[0, 0], [w, 0], [w, h * 0.8], [w * 0.42, h * 0.8], [w * 0.2, h * 1.12], [w * 0.25, h * 0.8], [0, h * 0.8]]); break;
    case 'wedgeRoundRectCallout': { const r = m * 0.1; const b = h * 0.8; const k = r * (1 - K); p = [['M', r, 0], ['L', w - r, 0], ['C', w - k, 0, w, k, w, r], ['L', w, b - r], ['C', w, b - k, w - k, b, w - r, b], ['L', w * 0.42, b], ['L', w * 0.2, h * 1.12], ['L', w * 0.25, b], ['L', r, b], ['C', k, b, 0, b - k, 0, b - r], ['L', 0, r], ['C', 0, k, k, 0, r, 0], ['Z']]; break; }
    case 'wedgeEllipseCallout': p = [...ellipse(w / 2, h * 0.4, w / 2, h * 0.4).slice(0, -1), ['Z'], ['M', w * 0.3, h * 0.72], ['L', w * 0.2, h * 1.12], ['L', w * 0.45, h * 0.79], ['Z']]; break;
    case 'flowChartTerminator': p = roundRect(0, 0, w, h, h / 2); break;
    case 'flowChartPredefinedProcess': p = poly([[0, 0], [w, 0], [w, h], [0, h]]); extra = [['M', w * 0.125, 0], ['L', w * 0.125, h], ['M', w * 0.875, 0], ['L', w * 0.875, h]]; break;
    case 'flowChartDocument': p = [['M', 0, 0], ['L', w, 0], ['L', w, h * 0.83], ['C', w * 0.75, h * 0.7, w * 0.5, h * 0.9, w * 0.25, h * 1.0], ['C', w * 0.12, h * 1.04, 0, h * 0.95, 0, h * 0.9], ['Z']]; break;
    default: p = poly([[0, 0], [w, 0], [w, h], [0, h]]);
  }
  return { path: p, extra };
}
function ellipseHalf(cx, cy, rx, ry, top) {
  // από (cx-rx, cy) προς (cx+rx, cy) από επάνω (top) ή από κάτω· για κάτω η φορά είναι από δεξιά προς αριστερά
  if (top) return [['C', cx - rx, cy - ry * K, cx - rx * K, cy - ry, cx, cy - ry], ['C', cx + rx * K, cy - ry, cx + rx, cy - ry * K, cx + rx, cy]];
  return [['C', cx + rx, cy + ry * K, cx + rx * K, cy + ry, cx, cy + ry], ['C', cx - rx * K, cy + ry, cx - rx, cy + ry * K, cx - rx, cy]];
}
function reverseEllipse(cx, cy, rx, ry) {
  return [['M', cx + rx, cy], ['C', cx + rx, cy - ry * K, cx + rx * K, cy - ry, cx, cy - ry], ['C', cx - rx * K, cy - ry, cx - rx, cy - ry * K, cx - rx, cy],
    ['C', cx - rx, cy + ry * K, cx - rx * K, cy + ry, cx, cy + ry], ['C', cx + rx * K, cy + ry, cx + rx, cy + ry * K, cx + rx, cy], ['Z']];
}
const n2 = (v) => +(+v).toFixed(2);
export const toSvgPath = (cmds) => cmds.map(([c, ...a]) => c + a.map(n2).join(' ')).join(' ');
export function tracePath(ctx, cmds) {
  ctx.beginPath();
  for (const [c, ...a] of cmds) { if (c === 'M') ctx.moveTo(a[0], a[1]); else if (c === 'L') ctx.lineTo(a[0], a[1]); else if (c === 'C') ctx.bezierCurveTo(a[0], a[1], a[2], a[3], a[4], a[5]); else if (c === 'Z') ctx.closePath(); }
}

/** Προεπιλογές νέου σχήματος (όπως το «Στυλ 1» του Office, σε πράσινο). */
export const DEFAULT_FILL = '#4e9a6c'; export const DEFAULT_LINE = '#2f6b47';
export function newShape(geom, extra = {}) {
  const line = isLine(geom);
  return { kind: 'shape', geom, fill: line ? null : DEFAULT_FILL, line: line ? '#2f6b47' : DEFAULT_LINE, lineW: line ? 1.5 : 1, text: '', font: { size: 11, color: '#ffffff' }, align: 'ctr', valign: 'ctr', ...(geom === 'straightConnector1' ? { arrowEnd: true } : geom === 'lineDouble' ? { arrowEnd: true, arrowStart: true } : {}), ...extra };
}
export function newTextbox(extra = {}) { return { kind: 'textbox', geom: 'rect', fill: '#ffffff', line: '#bfbfbf', lineW: 0.75, text: '', font: { size: 11, color: '#000000' }, align: 'l', valign: 't', ...extra }; }

/** Αναδίπλωση κειμένου σε γραμμές που χωρούν στο πλάτος (με μετρητή ctx.measureText). */
export function wrapText(ctx, text, maxW) {
  const out = [];
  for (const para of String(text ?? '').split('\n')) {
    if (!para) { out.push(''); continue; }
    let line = '';
    for (const word of para.split(/(\s+)/)) {
      const test = line + word;
      if (ctx.measureText(test).width > maxW && line.trim()) { out.push(line.trimEnd()); line = word.trimStart(); }
      else line = test;
      while (ctx.measureText(line).width > maxW && line.length > 1) { let k = line.length - 1; while (k > 1 && ctx.measureText(line.slice(0, k)).width > maxW) k--; out.push(line.slice(0, k)); line = line.slice(k); }
    }
    out.push(line);
  }
  return out;
}
export const fontCss = (f = {}, scale = 1) => `${f.i ? 'italic ' : ''}${f.b ? 'bold ' : ''}${((f.size || 11) * (96 / 72) * scale).toFixed(2)}px ${f.name ? `"${f.name}", ` : ''}Calibri, Carlito, Arial, sans-serif`;

/** Σχεδίαση σχήματος σε canvas (εκτύπωση/PDF). imgFor(media) → canvas ή null. text(shape) → κείμενο προς εμφάνιση. */
export function drawShapeCanvas(ctx, s, { imgFor, textOf } = {}) {
  const w = s.w; const h = s.h;
  ctx.save();
  ctx.translate(w / 2, h / 2); if (s.rot) ctx.rotate((s.rot * Math.PI) / 180); ctx.scale(s.flipH ? -1 : 1, s.flipV ? -1 : 1); ctx.translate(-w / 2, -h / 2);
  if (s.kind === 'image') {
    const im = imgFor?.(s.media); if (im) ctx.drawImage(im, 0, 0, w, h);
    if (s.line) { ctx.strokeStyle = s.line; ctx.lineWidth = (s.lineW || 1) * 96 / 72; ctx.strokeRect(0, 0, w, h); }
    ctx.restore(); return;
  }
  if (s.kind === 'smartart') { for (const c of smartChildren(s)) { ctx.save(); ctx.translate(c.x, c.y); drawShapeCanvas(ctx, c); ctx.restore(); } ctx.restore(); return; }
  if (s.kind === 'control') { drawControlCanvas(ctx, s, textOf); ctx.restore(); return; }
  const { path, extra } = geometry(s.geom || 'rect', w, h, s.pts);
  if (s.shadow && !isLine(s.geom)) { ctx.save(); ctx.translate(3, 3); tracePath(ctx, path); ctx.fillStyle = 'rgba(0,0,0,0.25)'; ctx.fill(); ctx.restore(); }
  tracePath(ctx, path);
  if (s.fill && !isLine(s.geom)) { ctx.fillStyle = s.fill; if (s.alpha != null) ctx.globalAlpha = s.alpha; ctx.fill(); ctx.globalAlpha = 1; }
  if (s.line) {
    ctx.strokeStyle = s.line; ctx.lineWidth = Math.max(0.5, (s.lineW || 1) * 96 / 72); if (s.dash) ctx.setLineDash?.(s.dash === 'dot' ? [ctx.lineWidth, ctx.lineWidth * 2] : [ctx.lineWidth * 4, ctx.lineWidth * 3]);
    ctx.stroke(); if (extra) { tracePath(ctx, extra); ctx.stroke(); } ctx.setLineDash?.([]);
    if (isLine(s.geom)) { const L = Math.max(6, ctx.lineWidth * 4); const arrow = (x, y, fx, fy) => { const a = Math.atan2(y - fy, x - fx); ctx.beginPath(); ctx.moveTo(x, y); ctx.lineTo(x - L * Math.cos(a - 0.45), y - L * Math.sin(a - 0.45)); ctx.lineTo(x - L * Math.cos(a + 0.45), y - L * Math.sin(a + 0.45)); ctx.closePath(); ctx.fillStyle = s.line; ctx.fill(); }; if (s.arrowEnd) arrow(w, h, 0, 0); if (s.arrowStart) arrow(0, 0, w, h); }
  }
  const t = textOf ? textOf(s) : s.text;
  if (t && !isLine(s.geom)) {
    const f = s.font || {}; ctx.font = fontCss(f); ctx.fillStyle = f.color || '#000'; ctx.textBaseline = 'alphabetic';
    const pad = 7; const lh = (f.size || 11) * (96 / 72) * 1.2; const lines = wrapText(ctx, t, Math.max(10, w - pad * 2));
    const total = lines.length * lh; let y = s.valign === 't' ? pad : s.valign === 'b' ? h - pad - total : (h - total) / 2;
    ctx.save(); ctx.beginPath(); ctx.rect(0, 0, w, h); ctx.clip();
    for (const ln of lines) { y += lh; const tw = ctx.measureText(ln).width; const x = s.align === 'l' ? pad : s.align === 'r' ? w - pad - tw : (w - tw) / 2; ctx.fillText(ln, x, y - lh * 0.25); if (f.u) ctx.fillRect(x, y - lh * 0.2, tw, Math.max(0.75, (f.size || 11) / 14)); }
    ctx.restore();
  }
  ctx.restore();
}

/** Σχήματα-παιδιά ενός SmartArt (θέσεις σχετικά με το πλαίσιο του). */
export const smartChildren = (s) => smartLayout(s.layout, s.items, s.w, s.h, s.style);

/** Στοιχεία ελέγχου φόρμας για την εκτύπωση (απλή απεικόνιση όπως στο Excel). */
function drawControlCanvas(ctx, s, textOf) {
  const c = s.ctl || {}; const w = s.w; const h = s.h; ctx.font = '13px Calibri, Carlito, Arial, sans-serif'; ctx.textBaseline = 'middle'; ctx.lineWidth = 1; ctx.strokeStyle = '#7a7a7a';
  const label = textOf ? textOf(s) : s.text;
  if (c.type === 'button') { ctx.fillStyle = '#f0f0f0'; ctx.fillRect(0, 0, w, h); ctx.strokeRect(0.5, 0.5, w - 1, h - 1); ctx.fillStyle = '#000'; const tw = ctx.measureText(label || '').width; ctx.fillText(label || '', (w - tw) / 2, h / 2); return; }
  if (c.type === 'checkbox' || c.type === 'option') {
    const b = 13; const y = (h - b) / 2; ctx.fillStyle = '#fff';
    if (c.type === 'option') { tracePath(ctx, ellipse(2 + b / 2, h / 2, b / 2, b / 2)); ctx.fill(); ctx.stroke(); if (c.checked) { tracePath(ctx, ellipse(2 + b / 2, h / 2, b / 4, b / 4)); ctx.fillStyle = '#000'; ctx.fill(); } }
    else { ctx.fillRect(2, y, b, b); ctx.strokeRect(2.5, y + 0.5, b - 1, b - 1); if (c.checked) { ctx.beginPath(); ctx.moveTo(4.5, y + 7); ctx.lineTo(7.5, y + 10); ctx.lineTo(12.5, y + 3.5); ctx.strokeStyle = '#000'; ctx.lineWidth = 1.6; ctx.stroke(); } }
    ctx.fillStyle = '#000'; ctx.fillText(label || '', b + 7, h / 2); return;
  }
  if (c.type === 'label') { ctx.fillStyle = '#000'; ctx.fillText(label || '', 2, h / 2); return; }
  if (c.type === 'group') { ctx.strokeStyle = '#a0a0a0'; ctx.strokeRect(0.5, 7.5, w - 1, h - 8); const tw = ctx.measureText(label || '').width; ctx.fillStyle = '#fff'; ctx.fillRect(7, 0, tw + 6, 14); ctx.fillStyle = '#000'; ctx.fillText(label || '', 10, 7); return; }
  ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, w, h); ctx.strokeRect(0.5, 0.5, w - 1, h - 1); ctx.fillStyle = '#000';
  if (c.type === 'combo' || c.type === 'list') { const items = c.items || []; if (c.type === 'combo') { if (c.val) ctx.fillText(String(items[c.val - 1] ?? ''), 4, h / 2); ctx.fillStyle = '#e8e8e8'; ctx.fillRect(w - 17, 1, 16, h - 2); ctx.fillStyle = '#000'; ctx.beginPath(); ctx.moveTo(w - 13, h / 2 - 2); ctx.lineTo(w - 5, h / 2 - 2); ctx.lineTo(w - 9, h / 2 + 3); ctx.fill(); } else items.slice(0, Math.floor(h / 16)).forEach((it, i) => { if (c.val === i + 1) { ctx.fillStyle = '#cce4f7'; ctx.fillRect(1, 1 + i * 16, w - 2, 16); ctx.fillStyle = '#000'; } ctx.fillText(String(it), 4, 9 + i * 16); }); return; }
  if (c.type === 'spin' || c.type === 'scroll') { ctx.fillStyle = '#e8e8e8'; ctx.fillRect(1, 1, w - 2, h - 2); return; }
}
