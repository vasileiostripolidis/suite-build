// Μορφοποίηση υπό όρους: αξιολόγηση κανόνων (όπως στο Excel) χωρίς DOM.
// Κανόνας: { type, ranges:[{r1,c1,r2,c2}], stopIfTrue, style:{font,fill,border,numFmt}, ...παράμετροι }
//  cellIs {operator, formulas[]} · containsText/notContainsText/beginsWith/endsWith {text} · timePeriod {period}
//  duplicateValues · uniqueValues · top10 {rank, percent, bottom} · aboveAverage {below, equalAverage, stdDev}
//  expression {formulas[0]} · containsBlanks · notContainsBlanks · containsErrors · notContainsErrors
//  colorScale {cfvo[], colors[]} · dataBar {cfvo[2], color, gradient, showValue} · iconSet {iconSet, cfvo[], reverse, showValue}
// Η σειρά στον πίνακα sh.cf είναι η προτεραιότητα (πρώτος = υψηλότερη).
import { parse } from './parser.js';
import { isErr, isArr, compare, nowSerial, numberToText } from './values.js';
import { key, keyRow, keyCol } from './address.js';

/** Αντίγραφο AST με τις σχετικές αναφορές μετατοπισμένες κατά (dr, dc). */
export function shiftAst(n, dr, dc) {
  if (Array.isArray(n)) return n.map((x) => shiftAst(x, dr, dc));
  if (!n || typeof n !== 'object' || n.constructor !== Object) return n;
  if (n.t === 'ref') { const r = n.absR ? n.r : n.r + dr; const c = n.absC ? n.c : n.c + dc; return { ...n, r, c }; }
  const out = {}; for (const k in n) out[k] = shiftAst(n[k], dr, dc); return out;
}
const OPS = {
  between: (c, a, b) => (compare(a, b) <= 0 ? compare(c, a) >= 0 && compare(c, b) <= 0 : compare(c, b) >= 0 && compare(c, a) <= 0),
  notBetween: (c, a, b) => !OPS.between(c, a, b),
  equal: (c, a) => compare(c, a) === 0, notEqual: (c, a) => compare(c, a) !== 0,
  greaterThan: (c, a) => compare(c, a) > 0, lessThan: (c, a) => compare(c, a) < 0,
  greaterThanOrEqual: (c, a) => compare(c, a) >= 0, lessThanOrEqual: (c, a) => compare(c, a) <= 0,
};
export const ICON_SETS = {
  '3Arrows': 3, '3ArrowsGray': 3, '3Flags': 3, '3TrafficLights1': 3, '3TrafficLights2': 3, '3Signs': 3, '3Symbols': 3, '3Symbols2': 3, '3Stars': 3, '3Triangles': 3,
  '4Arrows': 4, '4ArrowsGray': 4, '4RedToBlack': 4, '4Rating': 4, '4TrafficLights': 4,
  '5Arrows': 5, '5ArrowsGray': 5, '5Rating': 5, '5Quarters': 5, '5Boxes': 5,
};
const truthy = (v) => (typeof v === 'number' ? v !== 0 : typeof v === 'boolean' ? v : false);
const textOf = (v) => (v == null ? '' : typeof v === 'number' ? numberToText(v) : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : isErr(v) ? v.code : String(v));
const inRanges = (rs, r, c) => rs.some((g) => r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2);

/** Παρεμβολή χρωμάτων #rrggbb. */
export function mix(a, b, t) { const p = (h, i) => parseInt(h.slice(1 + i * 2, 3 + i * 2), 16); return '#' + [0, 1, 2].map((i) => Math.round(p(a, i) + (p(b, i) - p(a, i)) * t).toString(16).padStart(2, '0')).join(''); }

export class CFEngine {
  constructor(wb) { this.wb = wb; this.cache = new Map(); this.prep = new Map(); this.ver = 0; }
  invalidate() { this.cache.clear(); this.prep.clear(); }
  /** Τιμές της περιοχής του κανόνα (μόνο κελιά με περιεχόμενο· γρήγορα και για ολόκληρες στήλες). */
  values(si, rule) {
    const sh = this.wb.sheets[si]; const out = []; let area = 0; for (const g of rule.ranges) area += (g.r2 - g.r1 + 1) * (g.c2 - g.c1 + 1);
    const seen = new Set();
    const take = (r, c) => { const k = key(r, c); if (seen.has(k)) return; seen.add(k); const v = this.wb.getValue(si, r, c); if (v != null && v !== '') out.push(v); };
    if (area > sh.cells.size + sh.spill.size) { for (const k of sh.cells.keys()) { const r = keyRow(k); const c = keyCol(k); if (inRanges(rule.ranges, r, c)) take(r, c); } for (const k of sh.spill.keys()) { const r = keyRow(k); const c = keyCol(k); if (inRanges(rule.ranges, r, c)) take(r, c); } }
    else for (const g of rule.ranges) for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) take(r, c);
    return out;
  }
  /** Δεδομένα που χρειάζεται ο κανόνας (μία φορά ανά αλλαγή δεδομένων). */
  prepared(si, rule) {
    let p = this.prep.get(rule); if (p) return p; p = {};
    const base = rule.ranges[0] || { r1: 0, c1: 0 };
    p.asts = (rule.formulas || []).map((f) => { try { return parse(String(f).replace(/^=/, '')); } catch { return null; } });
    p.base = base;
    const nums = () => this.values(si, rule).filter((v) => typeof v === 'number').sort((a, b) => a - b);
    switch (rule.type) {
      case 'duplicateValues': case 'uniqueValues': { const m = new Map(); for (const v of this.values(si, rule)) { if (isErr(v)) continue; const k = typeof v === 'string' ? 's' + v.toLowerCase() : 'n' + String(v); m.set(k, (m.get(k) || 0) + 1); } p.counts = m; break; }
      case 'top10': { const a = nums(); let n = rule.percent ? Math.floor((a.length * (rule.rank ?? 10)) / 100) : rule.rank ?? 10; n = Math.max(1, Math.min(a.length, n)); p.th = a.length ? (rule.bottom ? a[n - 1] : a[a.length - n]) : null; break; }
      case 'aboveAverage': { const a = nums(); const avg = a.reduce((s, x) => s + x, 0) / (a.length || 1); let sd = 0; if (rule.stdDev) { sd = Math.sqrt(a.reduce((s, x) => s + (x - avg) ** 2, 0) / Math.max(1, a.length - 1)); } p.avg = avg; p.sd = sd; p.empty = !a.length; break; }
      case 'colorScale': case 'dataBar': case 'iconSet': { const a = nums(); p.nums = a; p.min = a[0]; p.max = a[a.length - 1]; p.points = (rule.cfvo || []).map((x, i, arr) => this.cfvoValue(si, rule, x, a, i === 0 ? 'min' : i === arr.length - 1 ? 'max' : null)); break; }
    }
    this.prep.set(rule, p); return p;
  }
  /** Τιμή ενός σημείου αναφοράς (cfvo). */
  cfvoValue(si, rule, x, a, def) {
    if (!a.length) return null; const min = a[0]; const max = a[a.length - 1]; const t = x?.type || def;
    const val = () => { const s = String(x.val ?? '').replace(/^=/, ''); const n = Number(s); if (s !== '' && Number.isFinite(n)) return n; try { const v = this.wb.ev.evalFormula(parse(s), si, rule.ranges[0].r1, rule.ranges[0].c1); return typeof v === 'number' ? v : null; } catch { return null; } };
    switch (t) {
      case 'min': return min; case 'max': return max;
      case 'autoMin': return Math.min(0, min); case 'autoMax': return Math.max(0, max);
      case 'num': case 'formula': return val();
      case 'percent': return min + ((max - min) * (val() ?? 0)) / 100;
      case 'percentile': { const k = Math.max(0, Math.min(100, val() ?? 50)) / 100; const pos = (a.length - 1) * k; const lo = Math.floor(pos); return a[lo] + (a[Math.min(a.length - 1, lo + 1)] - a[lo]) * (pos - lo); }
      default: return def === 'max' ? max : min;
    }
  }
  /** Τιμή τύπου του κανόνα για ένα κελί (οι σχετικές αναφορές μετατοπίζονται από το πάνω αριστερό κελί). */
  evalF(si, rule, p, i, r, c) {
    const ast = p.asts[i]; if (!ast) return null;
    const a = r === p.base.r1 && c === p.base.c1 ? ast : shiftAst(ast, r - p.base.r1, c - p.base.c1);
    let v; try { v = this.wb.ev.evalFormula(a, si, r, c); } catch { return null; }
    if (isArr(v)) v = v.get(0, 0); return v;
  }
  /** Ισχύει ο κανόνας για το κελί; */
  test(si, rule, r, c, v) {
    const p = this.prepared(si, rule);
    switch (rule.type) {
      case 'cellIs': { if (isErr(v)) return false; const a = this.evalF(si, rule, p, 0, r, c); const b = this.evalF(si, rule, p, 1, r, c); if (isErr(a) || isErr(b)) return false; const f = OPS[rule.operator]; return f ? f(v, a, b) : false; }
      case 'expression': { const x = this.evalF(si, rule, p, 0, r, c); return !isErr(x) && truthy(x); }
      case 'containsText': return v != null && textOf(v).toLowerCase().includes(String(rule.text ?? '').toLowerCase());
      case 'notContainsText': return !textOf(v).toLowerCase().includes(String(rule.text ?? '').toLowerCase());
      case 'beginsWith': return v != null && textOf(v).toLowerCase().startsWith(String(rule.text ?? '').toLowerCase());
      case 'endsWith': return v != null && textOf(v).toLowerCase().endsWith(String(rule.text ?? '').toLowerCase());
      case 'containsBlanks': return v == null || (typeof v === 'string' && v.trim() === '');
      case 'notContainsBlanks': return !(v == null || (typeof v === 'string' && v.trim() === ''));
      case 'containsErrors': return isErr(v); case 'notContainsErrors': return !isErr(v);
      case 'duplicateValues': case 'uniqueValues': { if (v == null || v === '' || isErr(v)) return false; const k = typeof v === 'string' ? 's' + v.toLowerCase() : 'n' + String(v); const n = p.counts.get(k) || 0; return rule.type === 'duplicateValues' ? n > 1 : n === 1; }
      case 'top10': return typeof v === 'number' && p.th != null && (rule.bottom ? v <= p.th : v >= p.th);
      case 'aboveAverage': { if (typeof v !== 'number' || p.empty) return false; const below = !!rule.below; const lim = below ? p.avg - (rule.stdDev || 0) * p.sd : p.avg + (rule.stdDev || 0) * p.sd; if (rule.stdDev) return below ? v <= lim : v >= lim; return below ? (rule.equalAverage ? v <= lim : v < lim) : (rule.equalAverage ? v >= lim : v > lim); }
      case 'timePeriod': return typeof v === 'number' && inPeriod(Math.floor(v), rule.period);
    }
    return false;
  }
  /** Αποτέλεσμα για ένα κελί: { style, scale, bar, icon, hide } ή null. */
  at(si, r, c) {
    const sh = this.wb.sheets[si]; if (!sh || !sh.cf.length) return null;
    const ck = si + ':' + key(r, c); if (this.cache.has(ck)) return this.cache.get(ck);
    let res = null; const v = this.wb.getValue(si, r, c);
    for (const rule of sh.cf) {
      if (!inRanges(rule.ranges, r, c)) continue;
      const p = rule.type === 'colorScale' || rule.type === 'dataBar' || rule.type === 'iconSet' ? this.prepared(si, rule) : null;
      if (rule.type === 'colorScale') { if (typeof v !== 'number' || !p.nums.length) continue; res ||= {}; if (!res.scale) res.scale = scaleColor(v, p.points, rule.colors); continue; }
      if (rule.type === 'dataBar') { if (typeof v !== 'number' || !p.nums.length) continue; res ||= {}; if (!res.bar) { const [lo, hi] = [p.points[0] ?? p.min, p.points[1] ?? p.max]; const span = hi - lo || 1; const axis = lo < 0 && hi > 0 ? -lo / span : lo >= 0 ? 0 : 1; res.bar = { frac: Math.max(0, Math.min(1, (v - lo) / span)), axis, neg: v < 0, color: rule.color || '#638ec6', gradient: rule.gradient !== false }; if (rule.showValue === false) res.hide = true; } continue; }
      if (rule.type === 'iconSet') { if (typeof v !== 'number' || !p.nums.length) continue; res ||= {}; if (!res.icon) { const n = ICON_SETS[rule.iconSet] || 3; let idx = 0; for (let i = 1; i < n; i++) { const th = p.points[i]; if (th != null && (rule.cfvo?.[i]?.gte === false ? v > th : v >= th)) idx = i; } if (rule.reverse) idx = n - 1 - idx; res.icon = { set: rule.iconSet || '3TrafficLights1', idx, n }; if (rule.showValue === false) res.hide = true; } continue; }
      if (!this.test(si, rule, r, c, v)) continue;
      res ||= {}; res.style = fillMissing(res.style, rule.style || {});
      if (rule.stopIfTrue) break;
    }
    this.cache.set(ck, res); return res;
  }
}
/** Συνδυασμός μορφών: οι ιδιότητες του κανόνα υψηλότερης προτεραιότητας κερδίζουν. */
function fillMissing(cur, add) {
  if (!cur) return JSON.parse(JSON.stringify(add));
  for (const [k, v] of Object.entries(add)) {
    if (v && typeof v === 'object' && !Array.isArray(v)) { cur[k] ||= {}; for (const [k2, v2] of Object.entries(v)) if (!(k2 in cur[k])) cur[k][k2] = v2; }
    else if (!(k in cur)) cur[k] = v;
  }
  return cur;
}
function scaleColor(v, pts, colors) {
  const n = colors.length; if (n < 2) return colors[0];
  if (pts.some((x) => x == null)) return null;
  if (v <= pts[0]) return colors[0]; if (v >= pts[n - 1]) return colors[n - 1];
  for (let i = 0; i < n - 1; i++) if (v <= pts[i + 1]) { const span = pts[i + 1] - pts[i]; return mix(colors[i], colors[i + 1], span ? (v - pts[i]) / span : 0); }
  return colors[n - 1];
}
/** Χρονικές περίοδοι της «Ημερομηνία που συμβαίνει». */
export function inPeriod(d, period, today = Math.floor(nowSerial())) {
  const dow = (today + 6) % 7; // 0 = Κυριακή (ο σειριακός 1 = Κυριακή 1/1/1900)
  const wkStart = today - dow;
  const ym = (s) => { const dt = new Date(Date.UTC(1899, 11, 30) + s * 86400000); return dt.getUTCFullYear() * 12 + dt.getUTCMonth(); };
  switch (period) {
    case 'today': return d === today; case 'yesterday': return d === today - 1; case 'tomorrow': return d === today + 1;
    case 'last7Days': return d <= today && d > today - 7;
    case 'thisWeek': return d >= wkStart && d < wkStart + 7; case 'lastWeek': return d >= wkStart - 7 && d < wkStart; case 'nextWeek': return d >= wkStart + 7 && d < wkStart + 14;
    case 'thisMonth': return ym(d) === ym(today); case 'lastMonth': return ym(d) === ym(today) - 1; case 'nextMonth': return ym(d) === ym(today) + 1;
  }
  return false;
}
