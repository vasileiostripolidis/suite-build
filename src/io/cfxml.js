// Μορφοποίηση υπό όρους σε OOXML (.xlsx): ανάγνωση/εγγραφή κανόνων και μορφών (dxf).
import { kids, kid, text, tag, esc } from './xml.js';
import { parseRange, colName } from '../engine/address.js';

const PERIOD_F = {
  today: (a) => `FLOOR(${a},1)=TODAY()`, yesterday: (a) => `FLOOR(${a},1)=TODAY()-1`, tomorrow: (a) => `FLOOR(${a},1)=TODAY()+1`,
  last7Days: (a) => `AND(TODAY()-FLOOR(${a},1)<=6,FLOOR(${a},1)<=TODAY())`,
  thisWeek: (a) => `AND(TODAY()-ROUNDDOWN(${a},0)<=WEEKDAY(TODAY())-1,ROUNDDOWN(${a},0)-TODAY()<=7-WEEKDAY(TODAY()))`,
  lastWeek: (a) => `AND(TODAY()-ROUNDDOWN(${a},0)>=(WEEKDAY(TODAY())),TODAY()-ROUNDDOWN(${a},0)<(WEEKDAY(TODAY())+7))`,
  nextWeek: (a) => `AND(ROUNDDOWN(${a},0)-TODAY()>(7-WEEKDAY(TODAY())),ROUNDDOWN(${a},0)-TODAY()<(15-WEEKDAY(TODAY())))`,
  thisMonth: (a) => `AND(MONTH(${a})=MONTH(TODAY()),YEAR(${a})=YEAR(TODAY()))`,
  lastMonth: (a) => `AND(MONTH(${a})=MONTH(EDATE(TODAY(),0-1)),YEAR(${a})=YEAR(EDATE(TODAY(),0-1)))`,
  nextMonth: (a) => `AND(MONTH(${a})=MONTH(EDATE(TODAY(),0+1)),YEAR(${a})=YEAR(EDATE(TODAY(),0+1)))`,
};

/** <dxfs> → [στυλ] */
export function readDxfs(stylesRoot, color0) {
  const color = (e) => color0(e)?.toLowerCase() ?? null;
  return kids(kid(stylesRoot, 'dxfs'), 'dxf').map((d) => {
    const st = {};
    const f = kid(d, 'font'); if (f) { const o = {}; const v = (n) => kid(f, n); if (v('b') && v('b').a.val !== '0') o.b = true; if (v('i') && v('i').a.val !== '0') o.i = true; if (v('strike') && v('strike').a.val !== '0') o.s = true; if (v('u')) o.u = v('u').a.val === 'double' ? 'double' : true; const c = color(v('color')); if (c) o.color = c; if (Object.keys(o).length) st.font = o; }
    const p = kid(kid(d, 'fill'), 'patternFill'); if (p) { const c = color(kid(p, 'bgColor')) || color(kid(p, 'fgColor')); if (c) st.fill = { color: c }; }
    const b = kid(d, 'border'); if (b) { const o = {}; for (const [k, n] of [['l', 'left'], ['r', 'right'], ['t', 'top'], ['b', 'bottom']]) { const e = kid(b, n); if (e && e.a.style && e.a.style !== 'none') o[k] = { style: e.a.style, color: color(kid(e, 'color')) || '#000000' }; } if (Object.keys(o).length) st.border = o; }
    const nf = kid(d, 'numFmt'); if (nf?.a.formatCode) st.numFmt = nf.a.formatCode;
    return st;
  });
}
const cfvoOf = (e) => { const o = { type: e.a.type }; if (e.a.val != null) o.val = e.a.val; if (e.a.gte === '0') o.gte = false; return o; };
/** <conditionalFormatting> ενός φύλλου → κανόνες (ταξινομημένοι κατά προτεραιότητα). */
export function readCF(sheetRoot, dxfs, color0, clean) {
  const color = (e) => color0(e)?.toLowerCase() ?? null;
  const out = [];
  for (const cfEl of kids(sheetRoot, 'conditionalFormatting')) {
    const ranges = String(cfEl.a.sqref || '').split(/\s+/).map((s) => parseRange(s)).filter(Boolean); if (!ranges.length) continue;
    for (const r of kids(cfEl, 'cfRule')) {
      const a = r.a; const rule = { type: a.type, ranges: ranges.map((g) => ({ ...g })), priority: +a.priority || 0 };
      if (a.stopIfTrue === '1') rule.stopIfTrue = true;
      const fs = kids(r, 'formula').map((x) => clean(text(x)));
      if (a.dxfId != null && dxfs[+a.dxfId]) rule.style = JSON.parse(JSON.stringify(dxfs[+a.dxfId]));
      switch (a.type) {
        case 'cellIs': rule.operator = a.operator; rule.formulas = fs; break;
        case 'expression': rule.formulas = fs; break;
        case 'containsText': case 'notContainsText': case 'beginsWith': case 'endsWith': rule.text = a.text ?? ''; break;
        case 'timePeriod': rule.period = a.timePeriod; break;
        case 'top10': rule.rank = +a.rank || 10; if (a.percent === '1') rule.percent = true; if (a.bottom === '1') rule.bottom = true; break;
        case 'aboveAverage': if (a.aboveAverage === '0') rule.below = true; if (a.equalAverage === '1') rule.equalAverage = true; if (a.stdDev) rule.stdDev = +a.stdDev; break;
        case 'colorScale': { const cs = kid(r, 'colorScale'); rule.cfvo = kids(cs, 'cfvo').map(cfvoOf); rule.colors = kids(cs, 'color').map((c) => color(c) || '#ffffff'); break; }
        case 'dataBar': { const db = kid(r, 'dataBar'); rule.cfvo = kids(db, 'cfvo').map(cfvoOf); rule.color = color(kid(db, 'color')) || '#638ec6'; if (db.a.showValue === '0') rule.showValue = false; break; }
        case 'iconSet': { const is = kid(r, 'iconSet'); rule.iconSet = is.a.iconSet || '3TrafficLights1'; rule.cfvo = kids(is, 'cfvo').map(cfvoOf); if (is.a.reverse === '1') rule.reverse = true; if (is.a.showValue === '0') rule.showValue = false; break; }
        case 'duplicateValues': case 'uniqueValues': case 'containsBlanks': case 'notContainsBlanks': case 'containsErrors': case 'notContainsErrors': break;
        default: continue; // άγνωστος τύπος
      }
      out.push(rule);
    }
  }
  // επεκτάσεις του Excel 2010+: σύνολα εικονιδίων που δεν υπάρχουν στο βασικό σχήμα (3Stars, 3Triangles, 5Boxes)
  for (const ext of kids(kid(sheetRoot, 'extLst'), 'ext')) for (const cfs of kids(ext, 'conditionalFormattings')) for (const cfEl of kids(cfs, 'conditionalFormatting')) {
    const ranges = text(kid(cfEl, 'sqref')).split(/\s+/).map((x) => parseRange(x)).filter(Boolean); if (!ranges.length) continue;
    for (const r of kids(cfEl, 'cfRule')) {
      if (r.a.type !== 'iconSet') continue; const is = kid(r, 'iconSet'); if (!is || !X14_SETS.includes(is.a.iconSet)) continue;
      const rule = { type: 'iconSet', iconSet: is.a.iconSet, ranges, priority: +r.a.priority || 0, cfvo: kids(is, 'cfvo').map((c) => { const o = { type: c.a.type }; const f = kid(c, 'f'); if (f) o.val = text(f); if (c.a.gte === '0') o.gte = false; return o; }) };
      if (is.a.reverse === '1') rule.reverse = true; if (is.a.showValue === '0') rule.showValue = false; out.push(rule);
    }
  }
  out.sort((x, y) => x.priority - y.priority); for (const r of out) delete r.priority;
  return out;
}
const X14_SETS = ['3Stars', '3Triangles', '5Boxes'];
/** Επέκταση x14 για τα σύνολα εικονιδίων του Excel 2010+ (μέσα στο <extLst> του φύλλου). */
export function cfExtXml(sh) {
  let n = 0; let x = '';
  sh.cf.forEach((r, i) => {
    if (r.type !== 'iconSet' || !X14_SETS.includes(r.iconSet)) return; n++;
    const id = `{${(0x10000000 + i).toString(16).toUpperCase()}-0000-4000-8000-${String(i).padStart(12, '0')}}`;
    x += `<x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="iconSet" priority="${i + 1}" id="${id}"><x14:iconSet iconSet="${r.iconSet}"${r.reverse ? ' reverse="1"' : ''}${r.showValue === false ? ' showValue="0"' : ''} custom="0">${r.cfvo.map((c) => `<x14:cfvo type="${c.type}"${c.gte === false ? ' gte="0"' : ''}><xm:f>${esc(String(c.val ?? 0))}</xm:f></x14:cfvo>`).join('')}</x14:iconSet></x14:cfRule><xm:sqref>${r.ranges.map(sq).join(' ')}</xm:sqref></x14:conditionalFormatting>`;
  });
  return n ? `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:conditionalFormattings>${x}</x14:conditionalFormattings></ext></extLst>` : '';
}
/** Στυλ → <dxf> */
export function dxfXml(st, colorAttr, fmtId) {
  let x = '<dxf>';
  const f = st.font; if (f && Object.keys(f).length) x += `<font>${f.b ? '<b/>' : ''}${f.i ? '<i/>' : ''}${f.s ? '<strike/>' : ''}${f.u ? `<u${f.u === 'double' ? ' val="double"' : ''}/>` : ''}${f.color ? tag('color', colorAttr(f.color)) : ''}</font>`;
  if (st.numFmt) x += tag('numFmt', { numFmtId: fmtId(st.numFmt), formatCode: st.numFmt });
  if (st.fill?.color) x += `<fill><patternFill>${tag('bgColor', colorAttr(st.fill.color))}</patternFill></fill>`;
  const b = st.border; if (b && Object.keys(b).length) { const side = (n, s) => (s ? `<${n} style="${s.style}">${tag('color', colorAttr(s.color || '#000000'))}</${n}>` : ''); x += `<border>${side('left', b.l)}${side('right', b.r)}${side('top', b.t)}${side('bottom', b.b)}</border>`; }
  return x + '</dxf>';
}
const sq = (g) => (g.r1 === g.r2 && g.c1 === g.c2 ? `${colName(g.c1)}${g.r1 + 1}` : `${colName(g.c1)}${g.r1 + 1}:${colName(g.c2)}${g.r2 + 1}`);
const cfvoXml = (c) => tag('cfvo', { type: c.type, val: c.val != null && !['min', 'max'].includes(c.type) ? c.val : null, gte: c.gte === false ? 0 : null });
/** Κανόνες φύλλου → <conditionalFormatting>… */
export function cfXml(sh, dxfIdOf, fileFormula, colorAttr) {
  let x = ''; let pr = 1;
  for (const r of sh.cf) {
    const g0 = r.ranges[0]; if (!g0) { pr++; continue; }
    if (r.type === 'iconSet' && X14_SETS.includes(r.iconSet)) { pr++; continue; } // γράφεται στο extLst
    const a1 = `${colName(g0.c1)}${g0.r1 + 1}`;
    const attrs = { type: r.type, dxfId: r.style && !['colorScale', 'dataBar', 'iconSet'].includes(r.type) ? dxfIdOf(r) : null, priority: pr++, stopIfTrue: r.stopIfTrue ? 1 : null };
    let inner = ''; const q = (t) => '"' + String(t).replace(/"/g, '""') + '"';
    switch (r.type) {
      case 'cellIs': attrs.operator = r.operator; inner = (r.formulas || []).slice(0, /between/i.test(r.operator) ? 2 : 1).map((f) => `<formula>${esc(fileFormula(f))}</formula>`).join(''); break;
      case 'expression': inner = `<formula>${esc(fileFormula(r.formulas?.[0] || 'FALSE'))}</formula>`; break;
      case 'containsText': attrs.operator = 'containsText'; attrs.text = r.text; inner = `<formula>${esc(`NOT(ISERROR(SEARCH(${q(r.text)},${a1})))`)}</formula>`; break;
      case 'notContainsText': attrs.operator = 'notContains'; attrs.text = r.text; inner = `<formula>${esc(`ISERROR(SEARCH(${q(r.text)},${a1}))`)}</formula>`; break;
      case 'beginsWith': attrs.operator = 'beginsWith'; attrs.text = r.text; inner = `<formula>${esc(`LEFT(${a1},LEN(${q(r.text)}))=${q(r.text)}`)}</formula>`; break;
      case 'endsWith': attrs.operator = 'endsWith'; attrs.text = r.text; inner = `<formula>${esc(`RIGHT(${a1},LEN(${q(r.text)}))=${q(r.text)}`)}</formula>`; break;
      case 'timePeriod': attrs.timePeriod = r.period; inner = `<formula>${esc(fileFormula((PERIOD_F[r.period] || PERIOD_F.today)(a1)))}</formula>`; break;
      case 'containsBlanks': inner = `<formula>LEN(TRIM(${a1}))=0</formula>`; break;
      case 'notContainsBlanks': inner = `<formula>LEN(TRIM(${a1}))&gt;0</formula>`; break;
      case 'containsErrors': inner = `<formula>ISERROR(${a1})</formula>`; break;
      case 'notContainsErrors': inner = `<formula>NOT(ISERROR(${a1}))</formula>`; break;
      case 'top10': attrs.rank = r.rank ?? 10; attrs.percent = r.percent ? 1 : null; attrs.bottom = r.bottom ? 1 : null; break;
      case 'aboveAverage': attrs.aboveAverage = r.below ? 0 : null; attrs.equalAverage = r.equalAverage ? 1 : null; attrs.stdDev = r.stdDev || null; break;
      case 'colorScale': inner = `<colorScale>${r.cfvo.map(cfvoXml).join('')}${r.colors.map((c) => tag('color', colorAttr(c))).join('')}</colorScale>`; break;
      case 'dataBar': inner = `<dataBar${r.showValue === false ? ' showValue="0"' : ''}>${(r.cfvo || [{ type: 'min' }, { type: 'max' }]).map(cfvoXml).join('')}${tag('color', colorAttr(r.color || '#638ec6'))}</dataBar>`; break;
      case 'iconSet': inner = `<iconSet${r.iconSet && r.iconSet !== '3TrafficLights1' ? ` iconSet="${r.iconSet}"` : ''}${r.reverse ? ' reverse="1"' : ''}${r.showValue === false ? ' showValue="0"' : ''}>${r.cfvo.map(cfvoXml).join('')}</iconSet>`; break;
    }
    x += `<conditionalFormatting sqref="${r.ranges.map(sq).join(' ')}">${tag('cfRule', attrs, inner || null)}</conditionalFormatting>`;
  }
  return x;
}
