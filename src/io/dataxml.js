// Επικύρωση δεδομένων και αυτόματα φίλτρα σε OOXML (.xlsx).
import { kids, kid, text, tag, esc } from './xml.js';
import { parseRange, colName } from '../engine/address.js';

const sq = (g) => (g.r1 === g.r2 && g.c1 === g.c2 ? `${colName(g.c1)}${g.r1 + 1}` : `${colName(g.c1)}${g.r1 + 1}:${colName(g.c2)}${g.r2 + 1}`);

/* ---------- επικύρωση ---------- */
export function readDV(sheetRoot, clean) {
  const out = [];
  const one = (v, f1, f2, sqref) => {
    const a = v.a; const ranges = String(sqref || '').split(/\s+/).map((s) => parseRange(s)).filter(Boolean); if (!ranges.length) return;
    const type = a.type || 'any'; const rule = { type: type === 'none' ? 'any' : type, ranges, allowBlank: a.allowBlank === '1' || a.allowBlank === 'true', dropdown: !(a.showDropDown === '1' || a.showDropDown === 'true') };
    if (a.operator || ['whole', 'decimal', 'date', 'time', 'textLength'].includes(rule.type)) rule.operator = a.operator || 'between';
    rule.formulas = (['list', 'custom'].includes(rule.type) ? [f1] : [f1, f2]).filter((x) => x != null && x !== '').map(clean);
    if (['list', 'custom', 'any'].includes(rule.type)) delete rule.operator;
    rule.prompt = { show: a.showInputMessage === '1' || a.showInputMessage === 'true', title: a.promptTitle || '', text: a.prompt || '' };
    rule.error = { show: a.showErrorMessage === '1' || a.showErrorMessage === 'true', style: a.errorStyle || 'stop', title: a.errorTitle || '', text: a.error || '' };
    out.push(rule);
  };
  for (const v of kids(kid(sheetRoot, 'dataValidations'), 'dataValidation')) { const f1 = kid(v, 'formula1'); const f2 = kid(v, 'formula2'); one(v, f1 ? text(f1) : null, f2 ? text(f2) : null, v.a.sqref); }
  // επέκταση x14 (λίστες από άλλο φύλλο σε παλιότερα αρχεία)
  for (const ext of kids(kid(sheetRoot, 'extLst'), 'ext')) for (const dvs of kids(ext, 'dataValidations')) for (const v of kids(dvs, 'dataValidation')) { const f1 = kid(kid(v, 'formula1'), 'f'); const f2 = kid(kid(v, 'formula2'), 'f'); one(v, f1 ? text(f1) : null, f2 ? text(f2) : null, text(kid(v, 'sqref'))); }
  return out;
}
export function dvXml(sh, fileFormula) {
  const list = sh.validations.filter((v) => v.ranges?.length); if (!list.length) return '';
  return `<dataValidations count="${list.length}">${list.map((v) => {
    const f = v.formulas || []; const inner = (f[0] != null && f[0] !== '' ? `<formula1>${esc(fileFormula(String(f[0])))}</formula1>` : '') + (f[1] != null && f[1] !== '' ? `<formula2>${esc(fileFormula(String(f[1])))}</formula2>` : '');
    return tag('dataValidation', { type: v.type && v.type !== 'any' ? v.type : null, errorStyle: v.error?.style && v.error.style !== 'stop' ? v.error.style : null, operator: v.operator && v.operator !== 'between' ? v.operator : null, allowBlank: v.allowBlank !== false ? 1 : null, showDropDown: v.type === 'list' && v.dropdown === false ? 1 : null, showInputMessage: v.prompt?.show !== false ? 1 : null, showErrorMessage: v.error?.show !== false ? 1 : null, errorTitle: v.error?.title || null, error: v.error?.text || null, promptTitle: v.prompt?.title || null, prompt: v.prompt?.text || null, sqref: v.ranges.map(sq).join(' ') }, inner || null);
  }).join('')}</dataValidations>`;
}

/* ---------- αυτόματα φίλτρα ---------- */
const OP_IN = { equal: 'equal', notEqual: 'notEqual', greaterThan: 'greaterThan', greaterThanOrEqual: 'greaterThanOrEqual', lessThan: 'lessThan', lessThanOrEqual: 'lessThanOrEqual' };
/** <autoFilter> → { r1,c1,r2,c2, cols } */
export function readAF(el) {
  if (!el) return null; const g = parseRange(el.a.ref || ''); if (!g) return null; const cols = {};
  for (const fc of kids(el, 'filterColumn')) {
    const c = g.c1 + (+fc.a.colId || 0); const fl = kid(fc, 'filters'); const cf = kid(fc, 'customFilters'); const top = kid(fc, 'top10'); const dyn = kid(fc, 'dynamicFilter');
    if (fl) { const values = kids(fl, 'filter').map((x) => x.a.val ?? ''); if (fl.a.blank === '1' || fl.a.blank === 'true') values.push(''); cols[c] = { values }; }
    else if (cf) { const conds = kids(cf, 'customFilter').map((x) => { const op = x.a.operator || 'equal'; const v = x.a.val ?? ''; let m; if (op === 'equal' && (m = /^\*(.*)\*$/.exec(v)) && !/[*?]/.test(m[1])) return { op: 'contains', val: m[1] }; if (op === 'notEqual' && (m = /^\*(.*)\*$/.exec(v)) && !/[*?]/.test(m[1])) return { op: 'notContains', val: m[1] }; if (op === 'equal' && /^[^*?]+\*$/.test(v)) return { op: 'beginsWith', val: v.slice(0, -1) }; if (op === 'equal' && /^\*[^*?]+$/.test(v)) return { op: 'endsWith', val: v.slice(1) }; return { op: OP_IN[op] || 'equal', val: v }; }); cols[c] = { custom: { and: cf.a.and === '1' || cf.a.and === 'true', conds } }; }
    else if (top) cols[c] = { top10: { top: top.a.top !== '0', percent: top.a.percent === '1', val: +top.a.val || 10 } };
    else if (dyn && /average/i.test(dyn.a.type)) cols[c] = { dynamic: dyn.a.type === 'belowAverage' ? 'belowAverage' : 'aboveAverage' };
  }
  return { ...g, cols };
}
export function afXml(af) {
  const cols = Object.entries(af.cols || {}).filter(([, k]) => k && Object.keys(k).length);
  const inner = cols.map(([c, k]) => {
    const id = +c - af.c1; let x = '';
    if (k.values) { const blank = k.values.includes(''); x = `<filters${blank ? ' blank="1"' : ''}>${k.values.filter((v) => v !== '').map((v) => tag('filter', { val: v })).join('')}</filters>`; }
    else if (k.custom) { x = `<customFilters${k.custom.and ? ' and="1"' : ''}>${k.custom.conds.filter((q) => q && q.op).map((q) => { const v = String(q.val ?? ''); const map = { contains: ['equal', `*${v}*`], notContains: ['notEqual', `*${v}*`], beginsWith: ['equal', `${v}*`], endsWith: ['equal', `*${v}`] }[q.op] || [q.op, v]; return tag('customFilter', { operator: map[0] === 'equal' ? null : map[0], val: map[1] }); }).join('')}</customFilters>`; }
    else if (k.top10) x = tag('top10', { top: k.top10.top === false ? 0 : null, percent: k.top10.percent ? 1 : null, val: k.top10.val });
    else if (k.dynamic) x = tag('dynamicFilter', { type: k.dynamic });
    return x ? `<filterColumn colId="${id}">${x}</filterColumn>` : '';
  }).join('');
  return tag('autoFilter', { ref: `${colName(af.c1)}${af.r1 + 1}:${colName(af.c2)}${af.r2 + 1}` }, inner || null);
}
