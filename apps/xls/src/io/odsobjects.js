// Γραφήματα (ενσωματωμένα αντικείμενα office:chart) και συγκεντρωτικοί πίνακες (table:data-pilot-table) στο .ods,
// όπως τα γράφει/διαβάζει το LibreOffice Calc. Τα γραφήματα γράφονται με αναφορές στα κελιά και με τοπικό πίνακα τιμών.
import { tag, esc, XML_HEAD, kids, kid, find, parseXML, text } from './xml.js';
import { resolve } from '../charts/model.js';
import { isPie, isXY } from '../charts/render.js';
import { colName } from '../engine/address.js';

const NS_CHART = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:chart="urn:oasis:names:tc:opendocument:xmlns:chart:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0"';
const PAL = ['#4472c4', '#ed7d31', '#a5a5a5', '#ffc000', '#5b9bd5', '#70ad47', '#264478', '#9e480e', '#636363', '#997300'];
const cm = (px) => ((px / 96) * 2.54).toFixed(3) + 'cm';
const qs = (n) => (/^[A-Za-z_][A-Za-z0-9_]*$/.test(n) ? n : `'${n.replace(/'/g, "''")}'`);
/** «='Φύλλο 1'!$B$2:$B$5» → «'Φύλλο 1'.$B$2:'Φύλλο 1'.$B$5» */
export function odfRange(ref) {
  if (!ref || !String(ref).startsWith('=')) return null; const s = String(ref).slice(1);
  const m = /^(?:'((?:[^']|'')+)'|([^!'"]+))!(\$?[A-Z]{1,3}\$?\d+)(?::(\$?[A-Z]{1,3}\$?\d+))?$/i.exec(s.trim()); if (!m) return null;
  const sh = (m[1] ?? m[2]).replace(/''/g, "'"); const a = `${qs(sh)}.${m[3]}`; return m[4] ? `${a}:${qs(sh)}.${m[4]}` : a;
}
/** Αντίστροφα: «'Φύλλο 1'.$B$2:'Φύλλο 1'.$B$5» ή «$'Φύλλο 1'.B2:.B5» → «='Φύλλο 1'!$B$2:$B$5» */
export function excelRange(odf) {
  if (!odf) return null; const first = (str, sep) => { let q = false; for (let i = 0; i < str.length; i++) { if (str[i] === "'") q = !q; else if (!q && str[i] === sep) return [str.slice(0, i), str.slice(i + 1)]; } return [str]; };
  const parts = first(first(String(odf).trim(), ' ')[0], ':');
  const one = (p) => { const m = /^\$?(?:'((?:[^']|'')+)'|([^.']*))\.(\$?[A-Z]{1,3}\$?\d+)$/i.exec(p); return m ? { sh: m[1] != null ? m[1].replace(/''/g, "'") : m[2], a: m[3] } : null; };
  const a = one(parts[0]); if (!a?.sh || a.sh === 'local-table') return null; const b = parts[1] ? one(parts[1]) : null;
  const q = /^[A-Za-z_Ͱ-Ͽ][\w.Ͱ-Ͽ]*$/.test(a.sh) ? a.sh : `'${a.sh.replace(/'/g, "''")}'`;
  return '=' + q + '!' + a.a + (b ? ':' + b.a : '');
}
const CLASS = (t) => (t.startsWith('col') || t.startsWith('bar') || ['histogram', 'pareto', 'waterfall', 'funnel', 'treemap', 'boxWhisker', 'combo'].includes(t) ? 'chart:bar' : t.startsWith('line') ? 'chart:line' : t.startsWith('area') ? 'chart:area' : t === 'pie' ? 'chart:circle' : t === 'doughnut' ? 'chart:ring' : isXY(t) ? (t === 'bubble' ? 'chart:bubble' : 'chart:scatter') : t.startsWith('radar') ? (t === 'radarFilled' ? 'chart:filled-radar' : 'chart:radar') : t.startsWith('stock') ? 'chart:stock' : 'chart:bar');

/** Αντικείμενο γραφήματος: { content, frame } (frame: το draw:frame για το table:shapes του φύλλου). */
export function chartObject(wb, ch, objName, pos) {
  let R; try { R = resolve(wb, ch); } catch { return null; } if (!R?.series?.length) return null;
  const t = ch.type || 'colClustered'; const cls = CLASS(t); const vertical = t.startsWith('bar'); const stacked = /Stacked$/.test(t); const percent = /Percent$/.test(t);
  const styles = []; const st = (name, family, props) => { styles.push(`<style:style style:name="${name}" style:family="${family}">${props}</style:style>`); return name; };
  st('ch1', 'chart', '<style:graphic-properties draw:stroke="none" draw:fill-color="#ffffff"/>');
  st('pa1', 'chart', `<style:chart-properties${vertical ? ' chart:vertical="true"' : ''}${stacked ? ' chart:stacked="true"' : ''}${percent ? ' chart:percentage="true"' : ''}${t === 'lineMarkers' || t === 'scatter' ? ' chart:symbol-type="automatic"' : ' chart:symbol-type="none"'}${t === 'scatter' ? ' chart:lines-used="0"' : ''}/>`);
  st('wa1', 'chart', '<style:graphic-properties draw:fill="solid" draw:fill-color="#ffffff" draw:stroke="none"/>');
  st('ax1', 'chart', '<style:chart-properties chart:display-label="true"/><style:text-properties fo:font-size="9pt"/>');
  const series = R.series; const n = R.cats?.length || Math.max(...series.map((s) => s.vals.length));
  const sers = series.map((s, i) => {
    const src = ch.pivot ? null : ch.series?.[i]; const col = s.color || PAL[i % PAL.length];
    const sn = st('se' + (i + 1), 'chart', `<style:graphic-properties draw:fill-color="${col}" svg:stroke-color="${col}"${/line|scatter|radar/.test(t) && t !== 'radarFilled' ? ' svg:stroke-width="0.07cm"' : ''}/>`);
    const vals = odfRange(src?.val) || `local-table.$${colName(i + 1)}$2:.$${colName(i + 1)}$${n + 1}`;
    const label = odfRange(src?.name) || (ch.pivot ? `local-table.$${colName(i + 1)}$1` : null);
    const kind = t === 'combo' && i === series.length - 1 && series.length > 1 ? ' chart:class="chart:line"' : '';
    const xs = isXY(t) ? `<chart:domain table:cell-range-address="${esc(odfRange(src?.x || src?.cat) || `local-table.$A$2:.$A$${n + 1}`)}"/>` : '';
    return `<chart:series chart:style-name="${sn}" chart:values-cell-range-address="${esc(vals)}" ${label ? `chart:label-cell-address="${esc(label)}"` : ''}${kind}>${xs}</chart:series>`;
  }).join('');
  const catRef = ch.pivot ? null : odfRange(ch.series?.[0]?.cat);
  const cats = isPie(t) || !isXY(t) ? `<chart:categories table:cell-range-address="${esc(catRef || `local-table.$A$2:.$A$${n + 1}`)}"/>` : '';
  const axes = isPie(t) ? `<chart:axis chart:dimension="x" chart:name="primary-x">${cats}</chart:axis>` : `<chart:axis chart:dimension="x" chart:name="primary-x" chart:style-name="ax1">${cats}</chart:axis><chart:axis chart:dimension="y" chart:name="primary-y" chart:style-name="ax1"><chart:grid chart:class="major"/></chart:axis>`;
  // τοπικός πίνακας με τις τιμές (για προγράμματα που δεν διαβάζουν το φύλλο)
  const cell = (v) => (typeof v === 'number' ? `<table:table-cell office:value-type="float" office:value="${v}"><text:p>${v}</text:p></table:table-cell>` : `<table:table-cell office:value-type="string"><text:p>${esc(v ?? '')}</text:p></table:table-cell>`);
  let local = `<table:table table:name="local-table"><table:table-header-columns><table:table-column/></table:table-header-columns><table:table-columns><table:table-column table:number-columns-repeated="${series.length}"/></table:table-columns><table:table-header-rows><table:table-row><table:table-cell><text:p/></table:table-cell>${series.map((s) => cell(String(s.name ?? ''))).join('')}</table:table-row></table:table-header-rows><table:table-rows>`;
  for (let k = 0; k < n; k++) local += `<table:table-row>${cell(R.cats?.[k] ?? (isXY(t) ? series[0].xs?.[k] : String(k + 1)))}${series.map((s) => cell(s.vals[k] ?? null)).join('')}</table:table-row>`;
  local += '</table:table-rows></table:table>';
  const W = ch.w || 480; const H = ch.h || 288;
  const title = R.title ? `<chart:title><text:p>${esc(R.title)}</text:p></chart:title>` : '';
  const legend = ch.opts?.legend === false || ch.opts?.legend === 'none' ? '' : '<chart:legend chart:legend-position="end" style:legend-expansion="high"/>';
  const allRanges = [catRef, ...(ch.pivot ? [] : (ch.series || []).flatMap((s) => [odfRange(s.name), odfRange(s.val)]))].filter(Boolean).join(' ');
  const content = XML_HEAD + `<office:document-content ${NS_CHART} office:version="1.3"><office:automatic-styles>${styles.join('')}</office:automatic-styles><office:body><office:chart><chart:chart svg:width="${cm(W)}" svg:height="${cm(H)}" chart:class="${cls}" chart:style-name="ch1">${title}${legend}<chart:plot-area chart:style-name="pa1"${allRanges && !ch.pivot ? ` table:cell-range-address="${esc(allRanges)}"` : ''} chart:data-source-has-labels="both">${axes}${sers}${isPie(t) ? '' : '<chart:wall chart:style-name="wa1"/>'}</chart:plot-area>${local}</chart:chart></office:chart></office:body></office:document-content>`;
  const frame = `<draw:frame draw:z-index="0" draw:name="${esc(ch.title || objName)}" svg:width="${cm(W)}" svg:height="${cm(H)}" svg:x="${cm(pos.x)}" svg:y="${cm(pos.y)}"><draw:object draw:notify-on-update-of-ranges="${esc(allRanges)}" xlink:href="./${objName}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/></draw:frame>`;
  return { content, frame };
}

/** Γράφημα από ενσωματωμένο αντικείμενο του .ods (για την ανάγνωση). */
export function readChartObject(xml, frame, pos) {
  const d = parseXML(xml); const oc = find(d, 'chart'); const c = oc && kid(oc, 'chart'); if (!c) return null; const cls = (c.a['chart:class'] || '').replace('chart:', '');
  const pa = find(c, 'plot-area'); const stOf = (name) => find(d, 'automatic-styles') && kids(find(d, 'automatic-styles'), 'style').find((s) => s.a['style:name'] === name);
  const paSt = stOf(pa?.a['chart:style-name']); const cp = paSt && kid(paSt, 'chart-properties');
  const vertical = cp?.a['chart:vertical'] === 'true'; const stacked = cp?.a['chart:stacked'] === 'true'; const pct = cp?.a['chart:percentage'] === 'true';
  const type = cls === 'bar' ? (vertical ? 'bar' : 'col') + (pct ? 'Percent' : stacked ? 'Stacked' : 'Clustered') : cls === 'line' ? (stacked ? 'lineStacked' : 'line') : cls === 'area' ? (stacked ? 'areaStacked' : 'area') : cls === 'circle' ? 'pie' : cls === 'ring' ? 'doughnut' : cls === 'scatter' ? 'scatter' : cls === 'bubble' ? 'bubble' : cls === 'radar' ? 'radar' : cls === 'filled-radar' ? 'radarFilled' : cls === 'stock' ? 'stockHLC' : 'colClustered';
  const catEl = find(pa, 'categories'); const cat = excelRange(catEl?.a['table:cell-range-address']);
  const series = kids(pa, 'series').map((s) => { const st = stOf(s.a['chart:style-name']); const g = st && kid(st, 'graphic-properties'); const dom = kid(s, 'domain'); return { name: excelRange(s.a['chart:label-cell-address']) || '', val: excelRange(s.a['chart:values-cell-range-address']), cat: isXY(type) ? excelRange(dom?.a['table:cell-range-address']) || cat : cat, color: g?.a['draw:fill-color'] || undefined }; }).filter((s) => s.val);
  if (!series.length) return null;
  const tt = find(c, 'title'); const title = tt ? kids(tt, 'p').map(text).join(' ') : undefined;
  return { type, title, series, w: pos.w, h: pos.h, anchor: pos.anchor };
}

/* ---------- συγκεντρωτικοί πίνακες ---------- */
const FN_OUT = { sum: 'sum', count: 'count', average: 'average', max: 'max', min: 'min', product: 'product', countNums: 'countnums', stdDev: 'stdev', stdDevp: 'stdevp', var: 'var', varp: 'varp' };
const FN_IN = Object.fromEntries(Object.entries(FN_OUT).map(([k, v]) => [v, k]));
/** <table:data-pilot-tables> για όλους τους συγκεντρωτικούς του βιβλίου. */
export function dataPilotsXml(wb, { readSource, itemLabel }) {
  const out = [];
  wb.sheets.forEach((sh, si) => {
    for (const pv of sh.pivots || []) {
      const src = readSource(wb, pv.source); if (!src || !src.g || !pv.out) continue; const g = src.g; const ssh = wb.sheets[g.si]?.name; if (!ssh) continue;
      const srcAddr = `${qs(ssh)}.${colName(g.c1)}${g.r1 + 1}:${qs(ssh)}.${colName(g.c2)}${g.r2 + 1}`;
      const tgt = `${qs(sh.name)}.${colName(pv.out.c1)}${pv.out.r1 + 1}:${qs(sh.name)}.${colName(pv.out.c2)}${pv.out.r2 + 1}`;
      const members = (f) => { const hidden = pv.hidden?.[f] || []; return hidden.length ? `<table:data-pilot-level table:show-empty="false"><table:data-pilot-members>${hidden.map((h) => tag('table:data-pilot-member', { 'table:name': String(itemLabel(h)), 'table:display': 'false' })).join('')}</table:data-pilot-members></table:data-pilot-level>` : '<table:data-pilot-level table:show-empty="false"/>'; };
      const fields = [];
      for (const f of pv.rows || []) fields.push(tag('table:data-pilot-field', { 'table:source-field-name': f, 'table:orientation': 'row', 'table:used-hierarchy': -1 }, members(f)));
      for (const f of pv.cols || []) fields.push(tag('table:data-pilot-field', { 'table:source-field-name': f, 'table:orientation': 'column', 'table:used-hierarchy': -1 }, members(f)));
      for (const x of pv.filters || []) fields.push(tag('table:data-pilot-field', { 'table:source-field-name': x.field, 'table:orientation': 'page', 'table:used-hierarchy': -1, 'table:selected-page': x.values?.length === 1 ? String(itemLabel(x.values[0])) : null }, members(x.field)));
      for (const v of pv.values || []) fields.push(tag('table:data-pilot-field', { 'table:source-field-name': v.field, 'table:orientation': 'data', 'table:used-hierarchy': -1, 'table:function': FN_OUT[v.fn || 'sum'] || 'sum' }, '<table:data-pilot-level table:show-empty="false"/>'));
      if ((pv.values || []).length > 1) fields.push(tag('table:data-pilot-field', { 'table:source-field-name': '', 'table:is-data-layout-field': 'true', 'table:orientation': 'column', 'table:used-hierarchy': -1 }, '<table:data-pilot-level table:show-empty="false"/>'));
      const o = pv.opts || {};
      out.push(tag('table:data-pilot-table', { 'table:name': pv.name, 'table:target-range-address': tgt, 'table:grand-total': o.grandRows === false && o.grandCols === false ? 'none' : o.grandRows === false ? 'column' : o.grandCols === false ? 'row' : 'both', 'table:show-filter-button': 'true', 'table:drill-down-on-double-click': 'true' }, tag('table:source-cell-range', { 'table:cell-range-address': srcAddr }) + fields.join('')));
    }
  });
  return out.length ? `<table:data-pilot-tables>${out.join('')}</table:data-pilot-tables>` : '';
}
/** Ανάγνωση: λίστα { si, pv } (οι τιμές υπολογίζονται ξανά από το rebuild). */
export function readDataPilots(body, wb) {
  const res = []; const dp = find(body, 'data-pilot-tables'); if (!dp) return res; let n = 0;
  for (const t of kids(dp, 'data-pilot-table')) {
    const tgt = excelRange(t.a['table:target-range-address']); const src = excelRange(kid(t, 'source-cell-range')?.a['table:cell-range-address']); if (!tgt || !src) continue;
    const m = /^=(?:'((?:[^']|'')+)'|([^!]+))!\$?([A-Z]+)\$?(\d+)/.exec(tgt); if (!m) continue; const shName = (m[1] ?? m[2]).replace(/''/g, "'"); const si = wb.sheetIndex(shName); if (si < 0) continue;
    const col = m[3].split('').reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0) - 1; const row = +m[4] - 1;
    const pv = { id: 'o' + (++n) + Math.random().toString(36).slice(2, 6), name: t.a['table:name'] || 'ΣυγκεντρωτικόςΠίνακας' + n, source: src.replace(/\$?([A-Z]+)\$?(\d+)/g, '$$$1$$$2'), at: { r: row, c: col }, rows: [], cols: [], values: [], filters: [], hidden: {}, opts: {} };
    const gt = t.a['table:grand-total']; if (gt === 'none' || gt === 'column') pv.opts.grandRows = false; if (gt === 'none' || gt === 'row') pv.opts.grandCols = false;
    for (const f of kids(t, 'data-pilot-field')) {
      const name = f.a['table:source-field-name']; const or = f.a['table:orientation']; if (f.a['table:is-data-layout-field'] === 'true') continue;
      const hid = kids(find(f, 'data-pilot-members'), 'data-pilot-member').filter((x) => x.a['table:display'] === 'false').map((x) => x.a['table:name']); if (hid.length) pv.hidden[name] = hid;
      if (or === 'row') pv.rows.push(name); else if (or === 'column') pv.cols.push(name);
      else if (or === 'page') pv.filters.push({ field: name, ...(f.a['table:selected-page'] ? { values: [f.a['table:selected-page']] } : {}) });
      else if (or === 'data') pv.values.push({ field: name, ...(FN_IN[f.a['table:function']] && f.a['table:function'] !== 'sum' ? { fn: FN_IN[f.a['table:function']] } : {}) });
    }
    res.push({ si, pv });
  }
  return res;
}
