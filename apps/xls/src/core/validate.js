// Επικύρωση δεδομένων: κανόνες ανά περιοχή και έλεγχος τιμών (χωρίς DOM).
// Κανόνας: { ranges, type: any|whole|decimal|list|date|time|textLength|custom, operator, formulas:[τύπος1, τύπος2],
//            allowBlank, dropdown, prompt:{show,title,text}, error:{show,style:stop|warning|information,title,text} }
import { parse } from '../engine/parser.js';
import { shiftAst } from '../engine/cf.js';
import { isErr, isArr, isRef, numberToText, compare } from '../engine/values.js';

export const ruleAt = (sh, r, c) => sh.validations.find((v) => v.ranges.some((g) => r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2));
const astCache = new WeakMap();
function evalRuleFormula(wb, si, rule, i, r, c, raw = false) {
  const f = rule.formulas?.[i]; if (f == null || f === '') return null;
  let list = astCache.get(rule); if (!list) { list = (rule.formulas || []).map((x) => { try { return parse(String(x).replace(/^=/, '')); } catch { return null; } }); astCache.set(rule, list); }
  const ast = list[i]; if (!ast) return null; const b = rule.ranges[0];
  const a = shiftAst(ast, r - b.r1, c - b.c1);
  try {
    if (raw) { const ctx = { ev: wb.ev, wb, si, r, c, scope: null }; return wb.ev.eval(a, ctx); }
    let v = wb.ev.evalFormula(a, si, r, c); if (isArr(v)) v = v.get(0, 0); return v;
  } catch { return null; }
}
/** Στοιχεία λίστας για κανόνα «Λίστα» (κείμενο «α,β,γ» ή περιοχή/όνομα). */
export function listItems(wb, si, rule, r, c) {
  const f = String(rule.formulas?.[0] ?? '');
  if (/^".*"$/s.test(f)) return f.slice(1, -1).replace(/""/g, '"').split(/[,;]/).map((x) => x.trim()).filter((x) => x !== '');
  const v = evalRuleFormula(wb, si, rule, 0, r, c, true);
  const out = []; const push = (x) => { if (x != null && x !== '' && !isErr(x)) out.push(typeof x === 'number' ? numberToText(x) : String(x)); };
  if (isRef(v)) { const d = wb.ev.deref(v); if (isArr(d)) { for (let i = 0; i < d.rows; i++) for (let j = 0; j < d.cols; j++) push(d.get(i, j)); } else push(d); }
  else if (isArr(v)) { for (let i = 0; i < v.rows; i++) for (let j = 0; j < v.cols; j++) push(v.get(i, j)); }
  else push(v);
  return out;
}
const OPS = {
  between: (x, a, b) => x >= Math.min(a, b) && x <= Math.max(a, b), notBetween: (x, a, b) => !(x >= Math.min(a, b) && x <= Math.max(a, b)),
  equal: (x, a) => x === a, notEqual: (x, a) => x !== a, greaterThan: (x, a) => x > a, lessThan: (x, a) => x < a, greaterThanOrEqual: (x, a) => x >= a, lessThanOrEqual: (x, a) => x <= a,
};
/** Ισχύει η τιμή του κελιού (r,c) για τον κανόνα του; */
export function isValid(wb, si, r, c, rule = ruleAt(wb.sheets[si], r, c)) {
  if (!rule || rule.type === 'any' || !rule.type) return true;
  const v = wb.getValue(si, r, c);
  if (v == null || v === '') return rule.allowBlank !== false;
  const num = (i) => { const x = evalRuleFormula(wb, si, rule, i, r, c); return typeof x === 'number' ? x : typeof x === 'string' && x.trim() !== '' && Number.isFinite(Number(x)) ? Number(x) : NaN; };
  const op = OPS[rule.operator || 'between'] || OPS.between;
  switch (rule.type) {
    case 'whole': return typeof v === 'number' && Number.isInteger(v) && op(v, num(0), num(1));
    case 'decimal': return typeof v === 'number' && op(v, num(0), num(1));
    case 'date': return typeof v === 'number' && op(Math.floor(v), num(0), num(1));
    case 'time': { if (typeof v !== 'number') return false; const t = v - Math.floor(v); const a = num(0); const b = num(1); return op(+t.toFixed(9), +(a - Math.floor(a)).toFixed(9), Number.isNaN(b) ? b : +(b - Math.floor(b)).toFixed(9)); }
    case 'textLength': { const t = typeof v === 'number' ? numberToText(v) : String(v); return op(t.length, num(0), num(1)); }
    case 'list': { const items = listItems(wb, si, rule, r, c); const t = typeof v === 'number' ? numberToText(v) : String(v); return items.some((x) => compare(x, t) === 0 || (typeof v === 'number' && Number(x) === v)); }
    case 'custom': { const x = evalRuleFormula(wb, si, rule, 0, r, c); return x === true || (typeof x === 'number' && x !== 0); }
  }
  return true;
}
/** Όλα τα μη έγκυρα κελιά με περιεχόμενο σε ένα φύλλο (για «Κύκλωση μη έγκυρων δεδομένων»). */
export function invalidCells(wb, si, limit = 255) {
  const sh = wb.sheets[si]; const out = [];
  for (const rule of sh.validations) for (const g of rule.ranges) {
    const area = (g.r2 - g.r1 + 1) * (g.c2 - g.c1 + 1);
    const check = (r, c) => { if (out.length < limit && !isValid(wb, si, r, c, rule)) out.push({ r, c }); };
    if (area > sh.cells.size) { for (const k of sh.cells.keys()) { const r = Math.floor(k / 16384); const c = k % 16384; if (r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2) check(r, c); } }
    else for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) if (wb.getValue(si, r, c) != null) check(r, c);
  }
  return out;
}
