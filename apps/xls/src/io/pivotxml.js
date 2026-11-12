// Συγκεντρωτικοί πίνακες σε .xlsx: pivotCacheDefinition (+ records) και pivotTableDefinition.
// Γράφεται πλήρης κρυφή μνήμη (cache) με τις εγγραφές, και refreshOnLoad="1" ώστε το Excel να ξαναχτίσει τη διάταξη.
// Οι αναλυτές (slicers) αποθηκεύονται ως προσαρμοσμένη ιδιότητα εγγράφου (το Excel τους αγνοεί, το XLS τους διαβάζει).
import { tag, esc, kids, kid, find, parseXML, XML_HEAD } from './xml.js';
import { readSource, computePivot, writePivot, fieldItems, itemKey, valueLabel, MONTH_NAMES } from '../core/pivot.js';
import { fromSerial, isErr, dateSerial, ERR_BY_CODE } from '../engine/values.js';
import { colName, parseRange, quoteSheet } from '../engine/address.js';

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const NSR = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const SHOW_OUT = { pctGrand: 'percentOfTotal', pctCol: 'percentOfCol', pctRow: 'percentOfRow', running: 'runTotal' };
const SHOW_IN = Object.fromEntries(Object.entries(SHOW_OUT).map(([a, b]) => [b, a]));
const SHOW_X14 = { pctParent: 'percentOfParentRow', rank: 'rankDescending' };
const SHOW_X14_IN = { percentOfParentRow: 'pctParent', percentOfParent: 'pctParent', rankDescending: 'rank', rankAscending: 'rank' };
const STYLE_OUT = { light16: 'PivotStyleLight16', light15: 'PivotStyleLight15', light14: 'PivotStyleLight14', light1: 'PivotStyleLight1', medium9: 'PivotStyleMedium9', medium7: 'PivotStyleMedium7' };
const STYLE_IN = Object.fromEntries(Object.entries(STYLE_OUT).map(([a, b]) => [b, a]));
const FN_OK = new Set(['sum', 'count', 'average', 'max', 'min', 'product', 'countNums', 'stdDev', 'stdDevp', 'var', 'varp']);

const iso = (n) => { const d = fromSerial(n); const p = (x) => String(x).padStart(2, '0'); return `${d.y}-${p(d.m)}-${p(d.d)}T${p(d.h)}:${p(d.mi)}:${p(d.s)}`; };
const isoToSerial = (s) => { const m = /^(\d{4})-(\d\d)-(\d\d)(?:T(\d\d):(\d\d):(\d\d))?/.exec(s || ''); if (!m) return null; return dateSerial(+m[1], +m[2], +m[3]) + ((+m[4] || 0) * 3600 + (+m[5] || 0) * 60 + (+m[6] || 0)) / 86400; };
const dmy = (n) => { const d = fromSerial(n); return `${d.d}/${d.m}/${d.y}`; };
/** Στοιχείο τιμής για το cache. */
function itemXml(v, isDate) {
  if (v == null || v === '') return '<m/>';
  if (typeof v === 'number') return isDate ? tag('d', { v: iso(v) }) : tag('n', { v: String(v) });
  if (typeof v === 'boolean') return tag('b', { v: v ? 1 : 0 });
  if (isErr(v)) return tag('e', { v: v.code });
  return tag('s', { v: String(v) });
}
/** Ιδιότητες sharedItems από τους τύπους που περιέχει το πεδίο. */
function sharedAttrs(vals, isDate) {
  let str = 0; let num = 0; let date = 0; let blank = 0; let bool = 0; let err = 0; let allInt = true; let min = Infinity; let max = -Infinity;
  for (const v of vals) {
    if (v == null || v === '') blank = 1; else if (typeof v === 'number') { if (isDate) date = 1; else { num = 1; if (!Number.isInteger(v)) allInt = false; } if (v < min) min = v; if (v > max) max = v; } else if (typeof v === 'boolean') bool = 1; else if (isErr(v)) err = 1; else str = 1;
  }
  const a = {};
  if (!str && !blank && !bool && !err) a.containsSemiMixedTypes = 0;
  if (date && !num && !str && !bool && !err) a.containsNonDate = 0;
  if (date) a.containsDate = 1;
  if (!str) a.containsString = 0;
  if (str + num + date + bool + err > 1) a.containsMixedTypes = 1;
  if (blank) a.containsBlank = 1;
  if (num) { a.containsNumber = 1; if (allInt) a.containsInteger = 1; a.minValue = min; a.maxValue = max; }
  if (date) { a.minDate = iso(min); a.maxDate = iso(max); }
  return a;
}
/** Λίστα ετικετών ομάδας (groupItems) όπως τις παράγει ο υπολογισμός, με τα «<» και «>» άκρα. */
function groupLabels(grp, vals) {
  const nums = vals.filter((x) => typeof x === 'number'); const lo = nums.length ? Math.min(...nums) : 0; const hi = nums.length ? Math.max(...nums) : 0;
  if (grp.by) {
    const mid = grp.by === 'years' ? Array.from({ length: fromSerial(hi).y - fromSerial(lo).y + 1 }, (_, i) => String(fromSerial(lo).y + i)) : grp.by === 'quarters' ? ['Τρ1', 'Τρ2', 'Τρ3', 'Τρ4'] : MONTH_NAMES.slice();
    return { labels: [`<${dmy(lo)}`, ...mid, `>${dmy(hi)}`], range: { groupBy: grp.by, startDate: iso(Math.floor(lo)), endDate: iso(Math.floor(hi) + 1) } };
  }
  const { start = 0, step = 10 } = grp; const end = grp.end ?? hi; const out = []; const r = (x) => Math.round(x * 1e9) / 1e9; const intish = Number.isInteger(step) && Number.isInteger(start);
  for (let x = start; x <= end && out.length < 5000; x += step) out.push(`${r(x)}-${r(Math.min(x + step - (intish ? 1 : 0), end))}`);
  return { labels: [`<${start}`, ...out, `>${end}`], range: { startNum: start, endNum: end, groupInterval: step } };
}

/**
 * Δημιουργεί τα μέρη για όλους τους συγκεντρωτικούς πίνακες.
 * Επιστρέφει { files:{path:xml}, sheetRels: Map(si → [{target}]), wbCaches:[{cacheId, target}], types:[{part, type}], warnings }
 */
export function writePivotParts(wb, { fmtIdOf } = {}) {
  const files = {}; const sheetRels = new Map(); const wbCaches = []; const types = []; const warnings = []; let n = 0; const slicerInfo = new Map();
  const allSlicers = wb.sheets.flatMap((s) => s.slicers || []).filter((x) => x.kind === 'pivot');
  wb.sheets.forEach((sh, si) => {
    for (const pv of sh.pivots || []) {
      const src = readSource(wb, pv.source); const res = src && computePivot(wb, pv);
      if (src?.model) { warnings.push(`Ο συγκεντρωτικός πίνακας «${pv.name}» χρησιμοποιεί το μοντέλο δεδομένων· στο Excel εμφανίζεται με τις τιμές του (στο XLS παραμένει πλήρης).`); continue; }
      if (!src || !res || res.error) { warnings.push(`Ο συγκεντρωτικός πίνακας «${pv.name}» δεν αποθηκεύτηκε ως συγκεντρωτικός (μη έγκυρη προέλευση)· μένουν οι τιμές.`); continue; }
      n++; const cacheId = n; const sf = new Set(allSlicers.filter((x) => x.pivot === pv.id).map((x) => x.field)); const sInfo = { cacheId, name: pv.name, tabId: si + 1, items: new Map() };
      // προέλευση
      const t = wb.tables.find((x) => '=' + x.name.toLowerCase() === String(pv.source).toLowerCase());
      const wsSrc = t ? tag('worksheetSource', { name: t.name }) : tag('worksheetSource', { ref: `${colName(src.g.c1)}${src.g.r1 + 1}:${colName(src.g.c2)}${src.g.r2 + 1}`, sheet: wb.sheets[src.g.si].name });
      // πεδία
      const axisOf = (f) => (pv.rows?.includes(f) ? 'axisRow' : pv.cols?.includes(f) ? 'axisCol' : (pv.filters || []).some((x) => x.field === f) ? 'axisPage' : null);
      const shared = []; const groups = [];
      const cacheFields = src.fields.map((f, i) => {
        const vals = src.recs.map((r) => r[i]); const isDate = src.dates.has(f); const grp = pv.groups?.[f]; const axis = axisOf(f);
        const numericOnly = vals.every((v) => v == null || v === '' || typeof v === 'number');
        if (grp) { // όπως το Excel: στοιχεία της βάσης + fieldGroup με τις ετικέτες των ομάδων
          const g = groupLabels(grp, vals); groups[i] = g.labels; const items = fieldItems(src, f, null); shared[i] = items;
          return `<cacheField name="${esc(f)}" numFmtId="${isDate ? 14 : 0}">${tag('sharedItems', { ...sharedAttrs(vals, isDate), count: items.length }, items.map((it) => itemXml(it.v, isDate)).join(''))}<fieldGroup base="${i}">${tag('rangePr', { autoStart: grp.by || grp.start == null ? 1 : 0, autoEnd: grp.by || grp.end == null ? 1 : 0, ...g.range })}<groupItems count="${g.labels.length}">${g.labels.map((l) => tag('s', { v: l })).join('')}</groupItems></fieldGroup></cacheField>`;
        }
        if (numericOnly && !axis && !sf.has(f)) { shared[i] = null; return `<cacheField name="${esc(f)}" numFmtId="${isDate ? 14 : 0}">${tag('sharedItems', sharedAttrs(vals, isDate))}</cacheField>`; }
        const items = fieldItems(src, f, null); shared[i] = items;
        return `<cacheField name="${esc(f)}" numFmtId="${isDate ? 14 : 0}">${tag('sharedItems', { ...sharedAttrs(vals, isDate), count: items.length }, items.map((it) => itemXml(it.v, isDate)).join(''))}</cacheField>`;
      });
      const calcs = (pv.calcFields || []).filter((c) => c.name && !src.fields.includes(c.name));
      for (const c of calcs) cacheFields.push(`<cacheField name="${esc(c.name)}" numFmtId="0" formula="${esc(String(c.formula || '').replace(/^\s*=\s*/, '')).replace(/"/g, '&quot;')}" databaseField="0"/>`);
      const allNames = [...src.fields, ...calcs.map((c) => c.name)];
      const idx = shared.map((items) => (items ? new Map(items.map((it, k) => [it.k, k])) : null));
      const recs = src.recs.map((r) => `<r>${r.map((v, i) => (idx[i] ? `<x v="${idx[i].get(itemKey(v)) ?? 0}"/>` : itemXml(v, src.dates.has(src.fields[i])))).join('')}</r>`).join('');
      const recPath = `xl/pivotCache/pivotCacheRecords${n}.xml`; const defPath = `xl/pivotCache/pivotCacheDefinition${n}.xml`;
      files[defPath] = XML_HEAD + `<pivotCacheDefinition xmlns="${NS}" xmlns:r="${NSR}" r:id="rId1" refreshOnLoad="1" refreshedBy="XLS" refreshedDate="${(Date.now() / 86400000 + 25569).toFixed(6)}" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="${src.recs.length}"><cacheSource type="worksheet">${wsSrc}</cacheSource><cacheFields count="${cacheFields.length}">${cacheFields.join('')}</cacheFields>${sf.size ? `<extLst><ext uri="{725AE2AE-9491-48be-B2B4-4EB974FC3084}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:pivotCacheDefinition pivotCacheId="${cacheId}"/></ext></extLst>` : ''}</pivotCacheDefinition>`;
      files[`xl/pivotCache/_rels/pivotCacheDefinition${n}.xml.rels`] = rels([{ id: 'rId1', type: `${NSR}/pivotCacheRecords`, target: `pivotCacheRecords${n}.xml` }]);
      files[recPath] = XML_HEAD + `<pivotCacheRecords xmlns="${NS}" xmlns:r="${NSR}" count="${src.recs.length}">${recs}</pivotCacheRecords>`;
      types.push({ part: '/' + defPath, type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml' }, { part: '/' + recPath, type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml' });
      wbCaches.push({ cacheId, target: `pivotCache/pivotCacheDefinition${n}.xml` });

      // ορισμός πίνακα
      const o = pv.opts || {}; const tabular = o.layout === 'tabular';
      const pfs = allNames.map((f, i) => {
        if (i >= src.fields.length) return tag('pivotField', { dataField: (pv.values || []).some((v) => v.field === f) ? 1 : null, dragToRow: 0, dragToCol: 0, dragToPage: 0, showAll: 0, defaultSubtotal: 0 });
        const axis = axisOf(f); const isData = (pv.values || []).some((v) => v.field === f);
        const a = { axis, dataField: isData ? 1 : null, compact: tabular ? 0 : null, outline: tabular ? 0 : null, showAll: 0, defaultSubtotal: axis && o.subtotals === false ? 0 : null, sortType: pv.sort?.[f] === 'desc' ? 'descending' : null };
        const labels = groups[i] || shared[i]?.map((it) => it.v);
        if ((!axis && !sf.has(f)) || !labels) return tag('pivotField', a);
        const hidden = new Set((pv.hidden?.[f] || []).map(itemKey)); const flt = (pv.filters || []).find((x) => x.field === f); const allow = flt?.values ? new Set(flt.values.map(itemKey)) : null;
        if (allow && allow.size > 1) a.multipleItemSelectionAllowed = 1;
        const its = labels.map((l, k) => { const kk = itemKey(l); const h = hidden.has(kk) || (allow && allow.size > 1 && !allow.has(kk)); return tag('item', { h: h ? 1 : null, x: k }); });
        if (sf.has(f)) sInfo.items.set(f, labels.map((l, k) => { const kk = itemKey(l); return { x: k, s: !(hidden.has(kk) || (allow && !allow.has(kk))) }; }));
        if (a.defaultSubtotal !== 0) its.push('<item t="default"/>');
        return tag('pivotField', a, `<items count="${its.length}">${its.join('')}</items>`);
      });
      const fi = (f) => allNames.indexOf(f); const multiV = (pv.values || []).length > 1;
      const rowF = (pv.rows || []).map(fi).filter((i) => i >= 0); const colF = (pv.cols || []).map(fi).filter((i) => i >= 0); if (multiV) colF.push(-2);
      const pages = (pv.filters || []).filter((f) => fi(f.field) >= 0).map((f) => { const labels = groups[fi(f.field)] || shared[fi(f.field)]?.map((it) => it.v) || []; const one = f.values?.length === 1 ? labels.findIndex((l) => itemKey(l) === itemKey(f.values[0])) : -1; return tag('pageField', { fld: fi(f.field), item: one >= 0 ? one : null, hier: -1 }); });
      const datas = (pv.values || []).filter((v) => fi(v.field) >= 0).map((v) => {
        const show = v.show || 'normal'; const pct = show.startsWith('pct');
        const a = { name: valueLabel(v), fld: fi(v.field), subtotal: v.fn && v.fn !== 'sum' ? v.fn : null, showDataAs: SHOW_OUT[show] || null, baseField: show === 'running' ? Math.max(0, rowF[0] ?? 0) : 0, baseItem: 0, numFmtId: pct ? 10 : v.numFmt && fmtIdOf ? fmtIdOf(v.numFmt) : null };
        const ext = SHOW_X14[show] ? `<extLst><ext uri="{E15A36E0-9728-4e99-A89B-3F7291B0FE68}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:dataField pivotShowAs="${SHOW_X14[show]}"/></ext></extLst>` : '';
        return tag('dataField', a, ext || undefined);
      });
      const top = res.top || 0; const at = pv.at; const w = Math.max(1, res.w);
      const loc = { ref: `${colName(at.c)}${at.r + top + 1}:${colName(at.c + w - 1)}${at.r + Math.max(top + 1, res.h)}`, firstHeaderRow: 1, firstDataRow: Math.max(1, (res.hdrRow ?? top) - top + 1), firstDataCol: res.nRH ?? 1, rowPageCount: pages.length || null, colPageCount: pages.length ? 1 : null };
      const style = o.style === 'none' ? null : STYLE_OUT[o.style || 'light16'] || 'PivotStyleLight16';
      const xml = XML_HEAD + tag('pivotTableDefinition', {
        xmlns: NS, name: pv.name, cacheId, applyNumberFormats: 0, applyBorderFormats: 0, applyFontFormats: 0, applyPatternFormats: 0, applyAlignmentFormats: 0, applyWidthHeightFormats: 1, dataCaption: 'Τιμές', updatedVersion: 6, minRefreshableVersion: 3, useAutoFormatting: 1, itemPrintTitles: 1, createdVersion: 6, indent: 0,
        compact: tabular ? 0 : null, compactData: tabular ? 0 : null, outline: 1, outlineData: 1, multipleFieldFilters: 0, rowGrandTotals: o.grandRows === false ? 0 : null, colGrandTotals: o.grandCols === false ? 0 : null, showHeaders: o.rowHeaders === false && o.colHeaders === false ? 0 : null,
      }, tag('location', loc) + `<pivotFields count="${pfs.length}">${pfs.join('')}</pivotFields>` + (rowF.length ? `<rowFields count="${rowF.length}">${rowF.map((x) => tag('field', { x })).join('')}</rowFields>` : '') + (colF.length ? `<colFields count="${colF.length}">${colF.map((x) => tag('field', { x })).join('')}</colFields>` : '') + (pages.length ? `<pageFields count="${pages.length}">${pages.join('')}</pageFields>` : '') + (datas.length ? `<dataFields count="${datas.length}">${datas.join('')}</dataFields>` : '') + tag('pivotTableStyleInfo', { name: style, showRowHeaders: o.rowHeaders === false ? 0 : 1, showColHeaders: o.colHeaders === false ? 0 : 1, showRowStripes: o.bandRows ? 1 : 0, showColStripes: 0, showLastColumn: 1 }) + dateFiltersXml(pv, fi));
      const ptPath = `xl/pivotTables/pivotTable${n}.xml`; files[ptPath] = xml;
      files[`xl/pivotTables/_rels/pivotTable${n}.xml.rels`] = rels([{ id: 'rId1', type: `${NSR}/pivotCacheDefinition`, target: `../pivotCache/pivotCacheDefinition${n}.xml` }]);
      types.push({ part: '/' + ptPath, type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml' });
      if (!sheetRels.has(si)) sheetRels.set(si, []); sheetRels.get(si).push({ type: `${NSR}/pivotTable`, target: `../pivotTables/pivotTable${n}.xml` });
      if (sf.size) slicerInfo.set(pv.id, sInfo);
    }
  });
  return { files, sheetRels, wbCaches, types, warnings, slicerInfo };
}
const rels = (list) => XML_HEAD + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map((r) => tag('Relationship', { Id: r.id, Type: r.type, Target: r.target })).join('')}</Relationships>`;

/* ---------- ανάγνωση ---------- */
function cacheValue(el) { const v = el.a.v; switch (String(el.n).replace(/^.*:/, '')) { case 'n': return +v; case 'b': return v === '1' || v === 'true'; case 'd': return isoToSerial(v); case 'm': return null; case 'e': return ERR_BY_CODE[v] || v; default: return v ?? ''; } }
/**
 * Διαβάζει τον ορισμό ενός συγκεντρωτικού πίνακα. getRel(path) → {rId:{type,target}}, get(path) → κείμενο.
 * Επιστρέφει pv ή null.
 */
export function readPivotTable(get, getRels, ptPath, cachePathById, wb, si, fmtCode) {
  const px = get(ptPath); if (!px) return null; const pt = parseXML(px);
  const relCache = Object.values(getRels(ptPath)).find((r) => /pivotCacheDefinition$/.test(r.type));
  const cpath = relCache?.target || cachePathById(pt.a.cacheId); const cx = cpath && get(cpath); if (!cx) return null; const cd = parseXML(cx);
  const ws = kid(kid(cd, 'cacheSource'), 'worksheetSource'); if (!ws) return null;
  let source;
  if (ws.a.name) source = '=' + ws.a.name;
  else { const g = parseRange(String(ws.a.ref || '').replace(/\$/g, '')); if (!g) return null; const sheet = ws.a.sheet || wb.sheets[si].name; source = `=${quoteSheet(sheet)}!$${colName(g.c1)}$${g.r1 + 1}:$${colName(g.c2)}$${g.r2 + 1}`; }
  const cfs = kids(kid(cd, 'cacheFields'), 'cacheField'); const names = cfs.map((c) => c.a.name);
  const calcFields = cfs.filter((c) => c.a.formula != null).map((c) => ({ name: c.a.name, formula: '=' + c.a.formula }));
  const sharedVals = cfs.map((c) => kids(kid(c, 'sharedItems')).map(cacheValue));
  const groupVals = cfs.map((c) => { const fg = kid(c, 'fieldGroup'); return fg ? kids(kid(fg, 'groupItems')).map(cacheValue) : null; });
  const groups = {};
  cfs.forEach((c, i) => { const fg = kid(c, 'fieldGroup'); const rp = fg && kid(fg, 'rangePr'); if (!rp) return; if (rp.a.groupBy && ['years', 'quarters', 'months'].includes(rp.a.groupBy)) groups[c.a.name] = { by: rp.a.groupBy }; else if (!rp.a.groupBy || rp.a.groupBy === 'range') groups[c.a.name] = { start: +rp.a.startNum || 0, end: rp.a.endNum != null ? +rp.a.endNum : undefined, step: +rp.a.groupInterval || 1 }; void i; });
  const pfs = kids(kid(pt, 'pivotFields'), 'pivotField');
  const fieldName = (x) => names[+x];
  const rows = kids(kid(pt, 'rowFields'), 'field').map((f) => +f.a.x).filter((x) => x >= 0).map(fieldName).filter(Boolean);
  const cols = kids(kid(pt, 'colFields'), 'field').map((f) => +f.a.x).filter((x) => x >= 0).map(fieldName).filter(Boolean);
  const hidden = {}; const sort = {}; const filters = [];
  pfs.forEach((pf, i) => {
    const f = names[i]; if (!f) return; const labels = groupVals[i] || sharedVals[i];
    const its = kids(kid(pf, 'items'), 'item').filter((it) => it.a.x != null);
    const hid = its.filter((it) => it.a.h === '1' || it.a.h === 'true').map((it) => labels[+it.a.x]).filter((v) => v !== undefined);
    if (pf.a.sortType === 'descending') sort[f] = 'desc';
    if (pf.a.axis === 'axisPage') { filters.push({ field: f, values: hid.length ? its.filter((it) => !(it.a.h === '1' || it.a.h === 'true')).map((it) => labels[+it.a.x]) : null, _i: i }); return; }
    if (hid.length) hidden[f] = hid;
  });
  for (const pg of kids(kid(pt, 'pageFields'), 'pageField')) { const flt = filters.find((x) => x._i === +pg.a.fld); if (flt && pg.a.item != null) { const labels = groupVals[+pg.a.fld] || sharedVals[+pg.a.fld]; flt.values = [labels[+pg.a.item]]; } }
  const order = kids(kid(pt, 'pageFields'), 'pageField').map((pg) => +pg.a.fld); filters.sort((a, b) => order.indexOf(a._i) - order.indexOf(b._i)); filters.forEach((x) => delete x._i);
  const values = kids(kid(pt, 'dataFields'), 'dataField').map((d) => {
    const v = { field: names[+d.a.fld] }; if (d.a.subtotal && d.a.subtotal !== 'sum' && FN_OK.has(d.a.subtotal)) v.fn = d.a.subtotal;
    if (SHOW_IN[d.a.showDataAs]) v.show = SHOW_IN[d.a.showDataAs];
    const x14 = (function walk(el) { for (const k of (el.c || []).filter((x) => typeof x === 'object')) { if (/dataField$/.test(k.n) && k.a.pivotShowAs) return k.a.pivotShowAs; const r = walk(k); if (r) return r; } return null; })(d); if (x14 && SHOW_X14_IN[x14]) v.show = SHOW_X14_IN[x14];
    if (d.a.name && d.a.name.trim() !== valueLabel(v)) v.name = d.a.name.trim();
    const code = fmtCode?.(d.a.numFmtId); if (code && !(v.show || '').startsWith('pct')) v.numFmt = code;
    return v;
  }).filter((v) => v.field);
  const loc = kid(pt, 'location'); const g = parseRange(String(loc?.a.ref || 'A1').replace(/\$/g, '')) || { r1: 0, c1: 0, r2: 0, c2: 0 };
  const nPages = filters.length; const at = { r: Math.max(0, g.r1 - (nPages ? nPages + 1 : 0)), c: g.c1 };
  const si2 = kid(pt, 'pivotTableStyleInfo');
  const opts = { style: si2 ? STYLE_IN[si2.a.name] || (si2.a.name ? 'light16' : 'none') : 'light16' };
  const dateFilters = {}; for (const fl of kids(kid(pt, 'filters'), 'filter')) { if (!/^date(Between|Equal|NewerThan|OlderThan)/.test(fl.a.type || '')) continue; const f = names[+fl.a.fld]; if (!f) continue; const cfs2 = kids(find(fl, 'customFilters'), 'customFilter'); const d = {}; for (const cf of cfs2) { const v = +cf.a.val; if (/greater/.test(cf.a.operator || '')) d.from = Math.floor(v); else if (/less/.test(cf.a.operator || '')) d.to = Math.floor(v); } if (d.from != null || d.to != null) dateFilters[f] = d; }
  if (pt.a.compact === '0' || pfs.some((pf) => pf.a.axis && pf.a.compact === '0' && pf.a.outline === '0')) opts.layout = 'tabular';
  if (pt.a.rowGrandTotals === '0') opts.grandRows = false; if (pt.a.colGrandTotals === '0') opts.grandCols = false;
  if (pfs.some((pf) => pf.a.axis && pf.a.defaultSubtotal === '0')) opts.subtotals = false;
  if (si2?.a.showRowHeaders === '0') opts.rowHeaders = false; if (si2?.a.showColHeaders === '0') opts.colHeaders = false; if (si2?.a.showRowStripes === '1') opts.bandRows = true;
  return { id: 'pv' + Math.random().toString(36).slice(2, 8), name: pt.a.name || 'ΣυγκεντρωτικόςΠίνακας', source, at, rows, cols, values, filters, hidden, sort, groups, opts, ...(calcFields.length ? { calcFields } : {}), ...(Object.keys(dateFilters).length ? { dateFilters } : {}), out: { r1: Math.min(at.r, g.r1), c1: g.c1, r2: g.r2, c2: g.c2 } };
}
/** Μετά την ανάγνωση: ξαναγράφει την έξοδο με τη δική μας διάταξη (όπως το Excel με refreshOnLoad). */
export function rebuildPivots(wb, warnings) {
  const doc = { put: (si, r, c, d) => wb.setCell(si, r, c, d ? { v: d.v ?? null, f: null, s: d.s || 0 } : { v: null, f: null, s: 0 }) };
  wb.sheets.forEach((sh, si) => { for (const pv of sh.pivots || []) { const res = computePivot(wb, pv); if (res.error) { warnings.add(`Ο συγκεντρωτικός πίνακας «${pv.name}»: ${res.error} Εμφανίζονται οι αποθηκευμένες τιμές.`); continue; } writePivot(doc, wb, si, pv, res); } });
}
/* αναλυτές: JSON σε προσαρμοσμένη ιδιότητα εγγράφου */
/** Φίλτρα ημερομηνιών (χρονολόγια) όπως τα αποθηκεύει το Excel: <filters><filter type="dateBetween">. */
function dateFiltersXml(pv, fi) {
  const list = Object.entries(pv.dateFilters || {}).filter(([f, d]) => fi(f) >= 0 && d && (d.from != null || d.to != null)); if (!list.length) return '';
  return `<filters count="${list.length}">${list.map(([f, d], k) => `<filter fld="${fi(f)}" type="dateBetween" evalOrder="-1" id="${k + 1}" name="${esc(f)}"><autoFilter ref="A1"><filterColumn colId="0"><customFilters and="1"><customFilter operator="greaterThanOrEqual" val="${d.from ?? 1}"/><customFilter operator="lessThanOrEqual" val="${(d.to ?? 2958465) + 0.99998842592592}"/></customFilters></filterColumn></autoFilter></filter>`).join('')}</filters>`;
}
export function slicersJSON(wb) {
  const out = []; wb.sheets.forEach((sh, si) => { for (const x of sh.slicers || []) { const y = { ...x, sheet: si }; if (x.pivot) { const p = wb.sheets.flatMap((s) => s.pivots || []).find((q) => q.id === x.pivot); if (!p) continue; y.pivot = p.name; } out.push(y); } });
  return out.length ? JSON.stringify(out) : null;
}
export function readSlicersJSON(wb, json) {
  let list; try { list = JSON.parse(json); } catch { return; } if (!Array.isArray(list)) return;
  for (const y of list) { const sh = wb.sheets[y.sheet]; if (!sh) continue; const x = { ...y }; delete x.sheet; if (y.kind === 'pivot' || (y.kind === 'timeline' && y.pivot)) { const p = wb.sheets.flatMap((s) => s.pivots || []).find((q) => q.name === y.pivot); if (!p) continue; x.pivot = p.id; } (sh.slicers ||= []).push(x); }
}
