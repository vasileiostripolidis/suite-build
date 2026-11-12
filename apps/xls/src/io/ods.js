// OpenDocument Spreadsheet (.ods): ανάγνωση και εγγραφή, με μετατροπή τύπων OpenFormula ⇄ Excel.
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';
import { parseXML, kids, kid, text, find, tag, esc, XML_HEAD } from './xml.js';
import { Workbook, safeParse } from '../engine/workbook.js';
import { key, keyRow, keyCol, colName, MAX_ROWS, MAX_COLS } from '../engine/address.js';
import { ERR_BY_CODE, isErr, isArr, dateSerial, fromSerial } from '../engine/values.js';
import { tokenize } from '../engine/parser.js';
import { intern } from '../core/styles.js';
import { needsQuote } from '../engine/refedit.js';
import { expandStructRefs } from './structref.js';
import { chartObject, readChartObject, dataPilotsXml, readDataPilots } from './odsobjects.js';
import { readSource, itemLabel } from '../core/pivot.js';
import { rebuildPivots } from './pivotxml.js';

/* ======================= Τύποι ======================= */
/** OpenFormula («of:=SUM([.A1:.B2])») → Excel («SUM(A1:B2)»). */
export function odfToExcel(f) {
  let s = f.replace(/^(of|oooc|msoxl):/i, '').replace(/^=/, '');
  let out = ''; let i = 0; let brace = 0;
  while (i < s.length) {
    const ch = s[i];
    if (ch === '"') { let j = i + 1; while (j < s.length) { if (s[j] === '"') { if (s[j + 1] === '"') { j += 2; continue; } break; } j++; } out += s.slice(i, j + 1); i = j + 1; continue; }
    if (ch === '[') { let j = i + 1; let q = false; while (j < s.length && (q || s[j] !== ']')) { if (s[j] === "'") q = !q; j++; } out += convRef(s.slice(i + 1, j)); i = j + 1; continue; }
    if (ch === '{') { brace++; out += ch; i++; continue; } if (ch === '}') { brace--; out += ch; i++; continue; }
    if (ch === ';') { out += brace ? ',' : ','; i++; continue; }
    if (ch === '|' && brace) { out += ';'; i++; continue; }
    if (ch === '~') { out += ','; i++; continue; }
    out += ch; i++;
  }
  // ονόματα με χώρο ονομάτων του LibreOffice
  return out.replace(/\b(COM\.MICROSOFT|ORG\.OPENOFFICE|ORG\.LIBREOFFICE)\.([A-Z][A-Z0-9.]*)\s*\(/gi, '$2(').replace(/_xlfn\./gi, '');
}
function convRef(r) {
  if (/#REF!/i.test(r)) return '#REF!';
  const parts = splitColon(r); let sheet = null;
  const conv = parts.map((p) => { const m = /^\$?(?:'((?:[^']|'')*)'|([^.'][^.]*))?\.(.+)$/.exec(p); if (!m) return { cell: p }; const sh = m[1] != null ? m[1].replace(/''/g, "'") : m[2] || null; return { sheet: sh, cell: m[3] }; });
  sheet = conv[0].sheet; const sheet2 = conv[1]?.sheet && conv[1].sheet !== sheet ? conv[1].sheet : null;
  const pre = sheet ? quoteSheet(sheet2 ? sheet + ':' + sheet2 : sheet) + '!' : '';
  return pre + conv.map((c) => c.cell).join(':');
}
function splitColon(r) { const out = []; let cur = ''; let q = false; for (const ch of r) { if (ch === "'") q = !q; if (ch === ':' && !q) { out.push(cur); cur = ''; } else cur += ch; } out.push(cur); return out; }
const quoteSheet = (n) => (needsQuote(n) ? `'${n.replace(/'/g, "''")}'` : n);
const MSFN = new Set(['IFS', 'SWITCH', 'CONCAT', 'TEXTJOIN', 'MAXIFS', 'MINIFS', 'XLOOKUP', 'XMATCH', 'FILTER', 'SORT', 'SORTBY', 'UNIQUE', 'SEQUENCE', 'RANDARRAY', 'LET', 'LAMBDA', 'TEXTBEFORE', 'TEXTAFTER', 'TEXTSPLIT', 'VSTACK', 'HSTACK', 'TAKE', 'DROP', 'CHOOSEROWS', 'CHOOSECOLS', 'TOCOL', 'TOROW', 'WRAPROWS', 'WRAPCOLS', 'EXPAND']);
/** Excel → OpenFormula. */
export function excelToOdf(f) {
  let toks; try { toks = tokenize(f); } catch { return 'of:=' + f; }
  let out = ''; let brace = 0;
  for (let k = 0; k < toks.length; k++) {
    const t = toks[k]; const nx = toks[k + 1];
    if (t.k === 'op' && t.v === '{') { brace++; out += '{'; continue; } if (t.k === 'op' && t.v === '}') { brace--; out += '}'; continue; }
    if (t.k === 'op' && t.v === ',') { out += ';'; continue; } if (t.k === 'op' && t.v === ';' && brace) { out += '|'; continue; }
    if (t.k === 'id' && nx && nx.k === 'op' && nx.v === '(') { const up = t.v.toUpperCase(); out += MSFN.has(up) ? 'COM.MICROSOFT.' + up : up; continue; }
    // αναφορές: [φύλλο.]A1[:B2]
    let sheet = null; let j = k; if (t.k === 'sheet') { sheet = t.v; j = k + 1; }
    const a = toks[j]; const isRef = (x) => x && (x.k === 'id' || x.k === 'num') && /^\$?[A-Za-z]{0,3}\$?\d*$/.test(x.raw) && x.raw !== '' && !(x.k === 'num' && !/^\$?\d+$/.test(x.raw));
    if (a && isRef(a) && (/\d/.test(a.raw) || (toks[j + 1]?.v === ':' && isRef(toks[j + 2]))) && !(toks[j + 1]?.k === 'op' && toks[j + 1]?.v === '(')) {
      const cellLike = /^\$?[A-Za-z]{1,3}\$?\d+$/.test(a.raw); const colon = toks[j + 1] && toks[j + 1].k === 'op' && toks[j + 1].v === ':' && isRef(toks[j + 2]);
      if (cellLike || colon) {
        const [s1, s2] = sheet ? (/^([^:]+):([^:]+)$/.exec(sheet)?.slice(1) || [sheet, null]) : [null, null];
        const p = (x) => (x ? `$${odfSheet(x)}.` : '.');
        out += colon ? `[${p(s1)}${a.raw}:${s2 ? p(s2) : '.'}${toks[j + 2].raw}]` : `[${p(s1)}${a.raw}]`;
        k = colon ? j + 2 : j; continue;
      }
    }
    if (t.k === 'sheet') { out += t.raw; continue; }
    out += t.raw;
  }
  return 'of:=' + out;
}
const odfSheet = (n) => (/^[A-Za-z_][\w]*$/.test(n) ? n : `'${n.replace(/'/g, "''")}'`);

/* ======================= Ανάγνωση ======================= */
const NUMTYPES = { float: 1, percentage: 1, currency: 1 };
function lengthToPx(s) { if (!s) return null; const m = /^([\d.]+)(cm|mm|in|pt|pc|px)$/.exec(s); if (!m) return null; const v = +m[1]; return Math.round(m[2] === 'cm' ? (v / 2.54) * 96 : m[2] === 'mm' ? (v / 25.4) * 96 : m[2] === 'in' ? v * 96 : m[2] === 'pt' ? (v * 96) / 72 : m[2] === 'pc' ? v * 16 : v); }
function pxToCm(px) { return ((px / 96) * 2.54).toFixed(4) + 'cm'; }
function cellText(el) {
  // κείμενο από text:p (πολλές παράγραφοι = πολλές γραμμές), text:s (κενά), text:tab, text:line-break
  const para = (p) => { let s = ''; for (const x of p.c) { if (typeof x === 'string') s += x; else if (x.n === 's') s += ' '.repeat(+x.a['text:c'] || 1); else if (x.n === 'tab') s += '\t'; else if (x.n === 'line-break') s += '\n'; else if (x.n !== 'annotation') s += para(x); } return s; };
  return kids(el, 'p').map(para).join('\n');
}
export function readODS(bytes) {
  let files; try { files = unzipSync(new Uint8Array(bytes)); } catch { throw new Error('Το αρχείο δεν είναι έγκυρο .ods.'); }
  const content = files['content.xml']; if (!content) throw new Error('Το αρχείο δεν είναι έγκυρο .ods.');
  const doc = parseXML(strFromU8(content)); const warnings = new Set();
  const stylesDoc = files['styles.xml'] ? parseXML(strFromU8(files['styles.xml'])) : null;
  const wb = new Workbook(); wb.styles = [{}];
  // στυλ: αυτόματα (content) + κοινά (styles.xml)
  const numStyles = new Map(); const cellStyles = new Map(); const colW = new Map(); const rowH = new Map(); const tableHidden = new Set();
  const collect = (root) => {
    if (!root) return;
    for (const holder of [find(root, 'automatic-styles'), find(root, 'styles')]) {
      if (!holder) continue;
      for (const el of holder.c) {
        if (typeof el !== 'object') continue;
        if (/^(number|percentage|currency|date|time|boolean|text)-style$/.test(el.n)) numStyles.set(el.a['style:name'], numFormat(el));
        if (el.n === 'style') {
          const fam = el.a['style:family']; const name = el.a['style:name'];
          if (fam === 'table-column') { const w = lengthToPx(kid(el, 'table-column-properties')?.a['style:column-width']); if (w) colW.set(name, w); }
          if (fam === 'table-row') { const p = kid(el, 'table-row-properties'); const h = lengthToPx(p?.a['style:row-height']); if (h && p?.a['style:use-optimal-row-height'] !== 'true') rowH.set(name, h); }
          if (fam === 'table-cell') cellStyles.set(name, { el, parent: el.a['style:parent-style-name'] });
          if (fam === 'table' && kid(el, 'table-properties')?.a['table:display'] === 'false') tableHidden.add(name);
        }
      }
    }
  };
  collect(stylesDoc); collect(doc);
  const styleCache = new Map();
  const styleIdx = (name) => {
    if (!name) return 0; if (styleCache.has(name)) return styleCache.get(name);
    const chain = []; let n = name; let guard = 0; while (n && cellStyles.has(n) && guard++ < 10) { chain.unshift(cellStyles.get(n).el); n = cellStyles.get(n).parent; }
    const st = {};
    for (const el of chain) {
      const tp = kid(el, 'text-properties'); const cp = kid(el, 'table-cell-properties'); const pp = kid(el, 'paragraph-properties');
      if (tp) { const f = st.font || {}; if (tp.a['fo:font-weight'] === 'bold') f.b = true; if (tp.a['fo:font-style'] === 'italic') f.i = true; if (tp.a['style:text-underline-style'] && tp.a['style:text-underline-style'] !== 'none') f.u = true; if (tp.a['style:text-line-through-style'] && tp.a['style:text-line-through-style'] !== 'none') f.s = true; if (tp.a['fo:color'] && tp.a['fo:color'] !== '#000000') f.color = tp.a['fo:color'].toUpperCase(); if (tp.a['fo:font-size']) { const z = parseFloat(tp.a['fo:font-size']); if (z && z !== 10 && z !== 11) f.size = z; } if (tp.a['style:font-name'] && !/^(Liberation Sans|Calibri)$/.test(tp.a['style:font-name'])) f.name = tp.a['style:font-name']; if (Object.keys(f).length) st.font = f; }
      if (cp) { const bg = cp.a['fo:background-color']; if (bg && bg !== 'transparent') st.fill = { color: bg.toUpperCase() }; if (cp.a['fo:wrap-option'] === 'wrap') st.align = { ...st.align, wrap: true }; const va = cp.a['style:vertical-align']; if (va && va !== 'automatic') st.align = { ...st.align, v: va === 'middle' ? 'center' : va }; const b = {}; const side = (v) => { if (!v || v === 'none') return null; const m = /([\d.]+)(pt|cm|mm|px)\s+(\w+)\s+(#[0-9a-fA-F]{6})/.exec(v); if (!m) return null; const w = lengthToPx(m[1] + m[2]) || 1; return { style: m[3] === 'double' ? 'double' : m[3] === 'dashed' ? 'dashed' : m[3] === 'dotted' ? 'dotted' : w >= 3 ? 'thick' : w >= 2 ? 'medium' : 'thin', color: m[4].toUpperCase() }; }; const all = side(cp.a['fo:border']); for (const [k, n2] of [['t', 'top'], ['b', 'bottom'], ['l', 'left'], ['r', 'right']]) { const s = side(cp.a['fo:border-' + n2]) || all; if (s) b[k] = s; } if (Object.keys(b).length) st.border = b; }
      if (pp) { const ta = pp.a['fo:text-align']; if (ta && ta !== 'start') st.align = { ...st.align, h: ta === 'end' ? 'right' : ta === 'center' ? 'center' : ta === 'justify' ? 'justify' : 'left' }; }
      const ds = el.a['style:data-style-name']; if (ds && numStyles.get(ds)) st.numFmt = numStyles.get(ds);
    }
    const i = Object.keys(st).length ? intern(wb, st) : 0; styleCache.set(name, i); return i;
  };
  const sheet = find(doc, 'spreadsheet');
  for (const t of kids(sheet, 'table')) {
    const sh = wb.addSheet(uniq(wb, t.a['table:name'] || 'Φύλλο'));
    if (t.a['table:display'] === 'false' || tableHidden.has(t.a['table:style-name'])) sh.hidden = true;
    // στήλες
    let c = 0; const colDefaultStyle = [];
    const visitCols = (el) => { for (const x of el.c) { if (typeof x !== 'object') continue; if (x.n === 'table-column') { const n = +x.a['table:number-columns-repeated'] || 1; const w = colW.get(x.a['table:style-name']); for (let i = 0; i < n && c < MAX_COLS; i++, c++) { const o = {}; if (w && w !== 64) o.w = w; if (x.a['table:visibility'] === 'collapse') o.hidden = true; if (Object.keys(o).length && n < 1000) sh.cols.set(c, o); colDefaultStyle[c] = n < 1000 ? x.a['table:default-cell-style-name'] : null; } } else if (/^table-(column-group|header-columns|columns)$/.test(x.n)) visitCols(x); } };
    visitCols(t);
    let r = 0;
    const visitRows = (el) => {
      for (const row of el.c) {
        if (typeof row !== 'object') continue;
        if (/^table-(row-group|header-rows|rows)$/.test(row.n)) { visitRows(row); continue; }
        if (row.n !== 'table-row') continue;
        const rep = +row.a['table:number-rows-repeated'] || 1; const h = rowH.get(row.a['table:style-name']);
        const cellsOf = []; let cc = 0;
        for (const cell of row.c) {
          if (typeof cell !== 'object' || (cell.n !== 'table-cell' && cell.n !== 'covered-table-cell')) continue;
          const crep = +cell.a['table:number-columns-repeated'] || 1;
          if (cell.n === 'table-cell' && (cell.a['office:value-type'] || cell.a['table:formula'] || kid(cell, 'p') || cell.a['table:style-name'])) cellsOf.push({ cell, cc, crep });
          cc += crep; if (cc > MAX_COLS) break;
        }
        const realRep = cellsOf.length || h ? Math.min(rep, 10000) : rep;
        for (let k = 0; k < realRep; k++, r++) {
          if (r >= MAX_ROWS) break;
          if (h && h !== 20 && rep < 10000) sh.rows.set(r, { h });
          if (row.a['table:visibility'] === 'collapse') sh.rows.set(r, { ...(sh.rows.get(r) || {}), hidden: true });
          for (const { cell, cc: c0, crep } of cellsOf) for (let j = 0; j < Math.min(crep, 2000); j++) putCell(sh, r, c0 + j, cell, styleIdx, colDefaultStyle[c0 + j], warnings);
        }
        if (realRep < rep) r += rep - realRep;
      }
    };
    visitRows(t);
  }
  if (!wb.sheets.length) wb.addSheet('Φύλλο1');
  // ονόματα περιοχών
  for (const ne of kids(kid(sheet, 'named-expressions'), 'named-expression')) { const f = odfToExcel(ne.a['table:expression'] || ''); if (f) wb.names.set(ne.a['table:name'].toLowerCase(), { name: ne.a['table:name'], formula: f, ast: safeParse(f), sheet: null, comment: '' }); }
  // ονόματα με εμβέλεια φύλλου (μέσα σε κάθε table:table)
  kids(sheet, 'table').forEach((t, si) => { for (const nr of kids(kid(t, 'named-expressions'), 'named-range')) { const f = odfToExcel('[' + nr.a['table:cell-range-address'] + ']'); wb.names.set(si + '!' + nr.a['table:name'].toLowerCase(), { name: nr.a['table:name'], formula: f, ast: safeParse(f), sheet: si, comment: '' }); } });
  for (const nr of kids(kid(sheet, 'named-expressions'), 'named-range')) { const ref = nr.a['table:cell-range-address']; if (!ref) continue; const f = odfToExcel('[' + ref.replace(/^\$/, '$') + ']'); wb.names.set(nr.a['table:name'].toLowerCase(), { name: nr.a['table:name'], formula: f.replace(/^([^!]+)!/, (m, s) => m), ast: safeParse(f), sheet: null, comment: '' }); }
  // γραφήματα (ενσωματωμένα αντικείμενα) και συγκεντρωτικοί πίνακες
  kids(sheet, 'table').forEach((t, si) => {
    const sh = wb.sheets[si]; if (!sh) return; const frames = kids(kid(t, 'shapes'), 'frame');
    const cw = (c) => { const o = sh.cols.get(c); return o?.hidden ? 0 : o?.w ?? sh.props.defColW ?? 64; }; const rh = (r) => { const o = sh.rows.get(r); return o?.hidden ? 0 : o?.h ?? sh.props.defRowH ?? 20; };
    const at = (x, y) => { let c = 0; let xx = 0; while (c < 16383 && xx + cw(c) <= x) { xx += cw(c); c++; } let r = 0; let yy = 0; while (r < 1048575 && yy + rh(r) <= y) { yy += rh(r); r++; } return { r, c, dx: Math.round(x - xx), dy: Math.round(y - yy) }; };
    for (const fr of frames) {
      const ob = kid(fr, 'object'); const href = ob?.a['xlink:href']; if (!href) continue; const path = href.replace(/^\.\//, '').replace(/\/$/, '') + '/content.xml'; const x = files[path]; if (!x) continue;
      const pos = { w: lengthToPx(fr.a['svg:width']) || 480, h: lengthToPx(fr.a['svg:height']) || 288, anchor: at(lengthToPx(fr.a['svg:x']) || 0, lengthToPx(fr.a['svg:y']) || 0) };
      let ch = null; try { ch = readChartObject(strFromU8(x), fr, pos); } catch (e) { console.warn('ods γράφημα', e); }
      if (ch) (sh.charts ||= []).push({ id: 'x' + Math.random().toString(36).slice(2, 9), ...ch }); else warnings.add('Κάποια γραφήματα του αρχείου δεν αναγνωρίστηκαν.');
    }
  });
  { const dps = readDataPilots(sheet, wb); for (const { si, pv } of dps) (wb.sheets[si].pivots ||= []).push(pv); if (dps.length) wb._odsPivots = true; }
  if (Object.keys(files).some((n) => /^Pictures\//.test(n))) warnings.add('Το αρχείο περιέχει εικόνες· δεν εμφανίζονται ακόμα.');
  if (/conditional-formats?[ >]/.test(strFromU8(content))) warnings.add('Το αρχείο περιέχει μορφοποίηση υπό όρους, που από αρχεία .ods δεν διαβάζεται ακόμα (από .xlsx διαβάζεται κανονικά).');
  wb.reindexAll(); wb.recalcAll();
  if (wb._odsPivots) { delete wb._odsPivots; try { rebuildPivots(wb, warnings); wb.recalcAll(); } catch (e) { console.warn('ods pivots', e); } }
  return { wb, warnings: [...warnings] };
}
function uniq(wb, n) { let name = n; let i = 2; while (wb.sheetIndex(name) >= 0) name = `${n} (${i++})`; return name; }
function putCell(sh, r, c, cell, styleIdx, colStyle, warnings) {
  const a = cell.a; const t = a['office:value-type']; let v = null;
  if (NUMTYPES[t]) v = +a['office:value'];
  else if (t === 'date') { const d = a['office:date-value']; const m = /^(\d{4})-(\d\d)-(\d\d)(?:T(\d\d):(\d\d):(\d\d(?:\.\d+)?))?/.exec(d); if (m) v = dateSerial(+m[1], +m[2], +m[3]) + (m[4] ? (+m[4] * 3600 + +m[5] * 60 + +m[6]) / 86400 : 0); }
  else if (t === 'time') { const m = /^-?PT(?:(\d+)H)?(?:(\d+)M)?(?:([\d.]+)S)?$/.exec(a['office:time-value'] || ''); if (m) v = ((+m[1] || 0) * 3600 + (+m[2] || 0) * 60 + (+m[3] || 0)) / 86400; }
  else if (t === 'boolean') v = a['office:boolean-value'] === 'true';
  else if (t === 'string' || kid(cell, 'p')) v = a['office:string-value'] ?? cellText(cell);
  let f = null;
  if (a['table:formula']) { f = odfToExcel(a['table:formula']); const ast = safeParse(f); if (ast && ast.code) { warnings.add('Κάποιοι τύποι δεν μετατράπηκαν· κρατήθηκαν οι τιμές τους.'); f = null; } }
  if (t === 'string' && f == null && /^#(N\/A|VALUE!|REF!|DIV\/0!|NUM!|NAME\?|NULL!)$/.test(v)) v = ERR_BY_CODE[v];
  const s = styleIdx(a['table:style-name'] || colStyle);
  if (v == null && f == null && !s && !a['table:number-columns-spanned']) return;
  const o = { v: f != null ? null : v === '' ? null : v, f, s: s || undefined }; if (f != null) { o.ast = safeParse(f); o.cached = v; }
  if (o.v != null || o.f != null || o.s) sh.cells.set(key(r, c), o);
  const cs = +a['table:number-columns-spanned'] || 1; const rs = +a['table:number-rows-spanned'] || 1;
  if (cs > 1 || rs > 1) sh.merges.push({ r1: r, c1: c, r2: r + rs - 1, c2: c + cs - 1 });
}
/** Στυλ αριθμού ODF → μορφή Excel (οι συνήθεις περιπτώσεις). */
function numFormat(el) {
  const n = el.n; const parts = []; let text0 = '';
  for (const x of el.c) {
    if (typeof x !== 'object') continue;
    switch (x.n) {
      case 'number': { const dp = +x.a['number:decimal-places'] || 0; const grp = x.a['number:grouping'] === 'true'; const mi = +x.a['number:min-integer-digits'] || 1; parts.push((grp ? '#,##' + '0'.repeat(Math.max(1, mi)) : '0'.repeat(Math.max(1, mi))) + (dp ? '.' + '0'.repeat(dp) : '')); break; }
      case 'scientific-number': parts.push('0.' + '0'.repeat(+x.a['number:decimal-places'] || 2) + 'E+00'); break;
      case 'fraction': parts.push('# ' + '?'.repeat(+x.a['number:min-numerator-digits'] || 1) + '/' + '?'.repeat(+x.a['number:min-denominator-digits'] || 1)); break;
      case 'text': text0 = text(x); if (text0 === '%' ) parts.push('%'); else if (text0) parts.push(/^[\s\-/:.,]+$/.test(text0) ? text0 : '"' + text0 + '"'); break;
      case 'currency-symbol': parts.push(text(x) === '€' ? '€' : `"${text(x)}"`); break;
      case 'day': parts.push(x.a['number:style'] === 'long' ? 'dd' : 'd'); break;
      case 'month': parts.push(x.a['number:textual'] === 'true' ? (x.a['number:style'] === 'long' ? 'mmmm' : 'mmm') : x.a['number:style'] === 'long' ? 'mm' : 'm'); break;
      case 'year': parts.push(x.a['number:style'] === 'long' ? 'yyyy' : 'yy'); break;
      case 'day-of-week': parts.push(x.a['number:style'] === 'long' ? 'dddd' : 'ddd'); break;
      case 'hours': parts.push(x.a['number:style'] === 'long' ? 'hh' : 'h'); break;
      case 'minutes': parts.push('mm'); break;
      case 'seconds': parts.push('ss'); break;
      case 'am-pm': parts.push('AM/PM'); break;
      case 'boolean': parts.push('"TRUE";"TRUE";"FALSE"'); break;
      case 'text-content': parts.push('@'); break;
      default: break;
    }
  }
  const s = parts.join('');
  if (n === 'percentage-style' && !s.includes('%')) return s + '%';
  if (n === 'boolean-style') return null;
  if (!s || s === '0') return null;
  return s;
}

/* ======================= Εγγραφή ======================= */
const NSDECL = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"';
function numStyleXML(name, fmt) {
  // μορφή Excel → στυλ αριθμού ODF (συνήθεις περιπτώσεις)
  const isDate = /[dmyhs]/i.test(fmt.replace(/"[^"]*"|\[[^\]]*\]/g, ''));
  if (isDate) {
    const toks = fmt.replace(/\\(.)/g, '"$1"').match(/"[^"]*"|yyyy|yy|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s|AM\/PM|[^dmyhs"]+/gi) || [];
    let afterH = false; const inner = toks.map((t) => { const l = t.toLowerCase(); if (l === 'yyyy' || l === 'yy') return tag('number:year', { 'number:style': l === 'yyyy' ? 'long' : null }); if (l === 'dddd' || l === 'ddd') return tag('number:day-of-week', { 'number:style': l === 'dddd' ? 'long' : null }); if (l === 'dd' || l === 'd') return tag('number:day', { 'number:style': l === 'dd' ? 'long' : null }); if (l === 'hh' || l === 'h') { afterH = true; return tag('number:hours', { 'number:style': l === 'hh' ? 'long' : null }); } if (l === 'ss' || l === 's') return tag('number:seconds', { 'number:style': 'long' }); if (l === 'am/pm') return '<number:am-pm/>'; if (/^m+$/.test(l)) { if (afterH && l.length <= 2) return tag('number:minutes', { 'number:style': 'long' }); return tag('number:month', { 'number:style': l === 'mm' || l === 'mmmm' ? 'long' : null, 'number:textual': l.length >= 3 ? 'true' : null }); } return `<number:text>${esc(t.replace(/^"|"$/g, ''))}</number:text>`; }).join('');
    return `<number:date-style style:name="${name}">${inner}</number:date-style>`;
  }
  const sec = fmt.split(';')[0]; const pct = sec.includes('%'); const dp = (/\.(0+)/.exec(sec) || ['', ''])[1].length; const grp = sec.includes(',');
  const pre = (/^"([^"]*)"/.exec(sec) || [])[1] || (sec.match(/^[$€£]/) || [])[0]; const post = (/"([^"]*)"$/.exec(sec) || [])[1] || (/\s?€$/.test(sec) ? ' €' : '');
  const num = tag('number:number', { 'number:decimal-places': dp, 'number:min-decimal-places': dp, 'number:min-integer-digits': 1, 'number:grouping': grp ? 'true' : null });
  if (pct) return `<number:percentage-style style:name="${name}">${num}<number:text>%</number:text></number:percentage-style>`;
  if (/E\+/i.test(sec)) return `<number:number-style style:name="${name}">${tag('number:scientific-number', { 'number:decimal-places': dp, 'number:min-integer-digits': 1, 'number:min-exponent-digits': 2 })}</number:number-style>`;
  return `<number:number-style style:name="${name}">${pre ? `<number:text>${esc(pre)}</number:text>` : ''}${num}${post ? `<number:text>${esc(post)}</number:text>` : ''}</number:number-style>`;
}
export function writeODS(wb) {
  const auto = []; const cellStyleName = new Map(); const numNames = new Map();
  const styleName = (idx) => {
    if (!idx) return null; if (cellStyleName.has(idx)) return cellStyleName.get(idx);
    const st = wb.styles[idx] || {}; const name = 'ce' + (cellStyleName.size + 1);
    let ds = null; if (st.numFmt) { if (!numNames.has(st.numFmt)) { const nn = 'N' + (numNames.size + 100); numNames.set(st.numFmt, nn); auto.push(numStyleXML(nn, st.numFmt)); } ds = numNames.get(st.numFmt); }
    const f = st.font || {}; const al = st.align || {}; const b = st.border || {};
    const bs = (s) => (s ? `${s.style === 'thick' ? '2.5pt' : s.style === 'medium' ? '1.5pt' : '0.75pt'} ${s.style === 'double' ? 'double' : /dash/.test(s.style) ? 'dashed' : /dot/.test(s.style) ? 'dotted' : 'solid'} ${s.color || '#000000'}` : null);
    const cp = tag('style:table-cell-properties', { 'fo:background-color': st.fill?.color || null, 'fo:wrap-option': al.wrap ? 'wrap' : null, 'style:vertical-align': al.v ? (al.v === 'center' ? 'middle' : al.v) : null, 'fo:border-top': bs(b.t), 'fo:border-bottom': bs(b.b), 'fo:border-left': bs(b.l), 'fo:border-right': bs(b.r) });
    const pp = al.h ? tag('style:paragraph-properties', { 'fo:text-align': al.h === 'right' ? 'end' : al.h === 'left' ? 'start' : al.h }) : '';
    const tp = tag('style:text-properties', { 'fo:font-weight': f.b ? 'bold' : null, 'fo:font-style': f.i ? 'italic' : null, 'style:text-underline-style': f.u ? 'solid' : null, 'style:text-underline-width': f.u ? 'auto' : null, 'style:text-underline-color': f.u ? 'font-color' : null, 'style:text-line-through-style': f.s ? 'solid' : null, 'fo:color': f.color || null, 'fo:font-size': f.size ? f.size + 'pt' : null, 'style:font-name': f.name || null });
    auto.push(`<style:style style:name="${name}" style:family="table-cell" style:parent-style-name="Default"${ds ? ` style:data-style-name="${ds}"` : ''}>${cp}${pp}${tp}</style:style>`);
    cellStyleName.set(idx, name); return name;
  };
  const colStyles = new Map(); const rowStyles = new Map();
  const colStyle = (w) => { const k = Math.round(w); if (!colStyles.has(k)) { const n = 'co' + (colStyles.size + 1); colStyles.set(k, n); auto.push(`<style:style style:name="${n}" style:family="table-column"><style:table-column-properties fo:break-before="auto" style:column-width="${pxToCm(k)}"/></style:style>`); } return colStyles.get(k); };
  const rowStyle = (h) => { const k = Math.round(h); if (!rowStyles.has(k)) { const n = 'ro' + (rowStyles.size + 1); rowStyles.set(k, n); auto.push(`<style:style style:name="${n}" style:family="table-row"><style:table-row-properties style:row-height="${pxToCm(k)}" fo:break-before="auto" style:use-optimal-row-height="false"/></style:style>`); } return rowStyles.get(k); };
  colStyle(64); rowStyle(20);
  const objects = [];
  const tables = wb.sheets.map((sh, si) => {
    const u = sh.usedRange(); const lastC = Math.max(u?.c2 ?? 0, ...[...sh.cols.keys()].filter((c) => c < 1000)); const lastR = Math.max(u?.r2 ?? 0, ...[...sh.rows.keys()].filter((r) => r < 100000));
    const def = sh.props.defColW || 64; let cols = '';
    for (let c = 0; c <= lastC; c++) { const o = sh.cols.get(c) || {}; cols += tag('table:table-column', { 'table:style-name': colStyle(o.w ?? def), 'table:visibility': o.hidden ? 'collapse' : null, 'table:default-cell-style-name': 'Default' }); }
    cols += tag('table:table-column', { 'table:style-name': colStyle(def), 'table:number-columns-repeated': MAX_COLS - lastC - 1, 'table:default-cell-style-name': 'Default' });
    const covered = new Set(); const span = new Map();
    for (const m of sh.merges) { span.set(key(m.r1, m.c1), m); for (let r = m.r1; r <= m.r2; r++) for (let c = m.c1; c <= m.c2; c++) if (r !== m.r1 || c !== m.c1) covered.add(key(r, c)); }
    let rows = '';
    for (let r = 0; r <= lastR; r++) {
      const ro = sh.rows.get(r) || {}; let cells = ''; let empty = 0;
      const flush = () => { if (empty) { cells += tag('table:table-cell', { 'table:number-columns-repeated': empty > 1 ? empty : null }); empty = 0; } };
      for (let c = 0; c <= lastC; c++) {
        const k = key(r, c); const cell = sh.cells.get(k); const v = wb.getValue(si, r, c);
        if (covered.has(k)) { flush(); cells += '<table:covered-table-cell/>'; continue; }
        if (!cell && v == null) { empty++; continue; }
        flush();
        const m = span.get(k); const attrs = { 'table:style-name': styleName(cell?.s || 0), 'table:number-columns-spanned': m ? m.c2 - m.c1 + 1 : null, 'table:number-rows-spanned': m ? m.r2 - m.r1 + 1 : null };
        if (cell?.f != null) attrs['table:formula'] = excelToOdf(wb.tables.length ? expandStructRefs(wb, si, r, c, cell.f) : cell.f);
        let inner = '';
        const vv = isArr(v) ? v.get(0, 0) : v;
        if (typeof vv === 'number') { const fmt = wb.styles[cell?.s || 0]?.numFmt || ''; const isDate = fmt && /[dmy]/i.test(fmt.replace(/"[^"]*"|\[[^\]]*\]/g, '')) && !/^\[?h/.test(fmt); if (isDate) { const p = fromSerial(vv); attrs['office:value-type'] = 'date'; attrs['office:date-value'] = `${String(p.y).padStart(4, '0')}-${String(p.m).padStart(2, '0')}-${String(p.d).padStart(2, '0')}` + (vv % 1 ? `T${String(p.h).padStart(2, '0')}:${String(p.mi).padStart(2, '0')}:${String(p.s).padStart(2, '0')}` : ''); } else { attrs['office:value-type'] = fmt.includes('%') ? 'percentage' : 'float'; attrs['office:value'] = String(vv); } inner = `<text:p>${esc(String(vv))}</text:p>`; }
        else if (typeof vv === 'boolean') { attrs['office:value-type'] = 'boolean'; attrs['office:boolean-value'] = vv ? 'true' : 'false'; inner = `<text:p>${vv ? 'TRUE' : 'FALSE'}</text:p>`; }
        else if (isErr(vv)) { attrs['office:value-type'] = 'string'; attrs['office:string-value'] = ''; inner = `<text:p>${esc(vv.code)}</text:p>`; }
        else if (vv != null) { attrs['office:value-type'] = 'string'; inner = String(vv).split('\n').map((p) => `<text:p>${esc(p).replace(/ {2,}/g, (sp) => ' ' + `<text:s text:c="${sp.length - 1}"/>`)}</text:p>`).join(''); }
        cells += tag('table:table-cell', attrs, inner);
      }
      flush();
      rows += tag('table:table-row', { 'table:style-name': rowStyle(ro.h ?? sh.props.defRowH ?? 20), 'table:visibility': ro.hidden ? 'collapse' : null }, cells || '<table:table-cell/>');
    }
    // γραφήματα: ενσωματωμένα αντικείμενα
    const X = (c) => { let x = 0; for (let i = 0; i < c; i++) { const o = sh.cols.get(i); x += o?.hidden ? 0 : o?.w ?? def; } return x; }; const Y = (r) => { let y = 0; for (let i = 0; i < r; i++) { const o = sh.rows.get(i); y += o?.hidden ? 0 : o?.h ?? sh.props.defRowH ?? 20; } return y; };
    const frames = [];
    for (const ch of sh.charts || []) { const name = 'Object ' + (objects.length + 1); const o = chartObject(wb, ch, name, { x: X(ch.anchor?.c || 0) + (ch.anchor?.dx || 0), y: Y(ch.anchor?.r || 0) + (ch.anchor?.dy || 0) }); if (!o) continue; objects.push({ name, content: o.content }); frames.push(o.frame); }
    return tag('table:table', { 'table:name': sh.name, 'table:display': sh.hidden ? 'false' : null }, (frames.length ? `<table:shapes>${frames.join('')}</table:shapes>` : '') + cols + rows);
  });
  const named = [...wb.names.values()].filter((n) => /^'?[^!]+'?!\$?[A-Z]+\$?\d+(:\$?[A-Z]+\$?\d+)?$/.test(n.formula)).map((n) => { const o = excelToOdf(n.formula).replace(/^of:=\[|\]$/g, ''); return tag('table:named-range', { 'table:name': n.name, 'table:base-cell-address': o.split(':')[0], 'table:cell-range-address': o }); }).join('');
  const content = XML_HEAD + `<office:document-content ${NSDECL} office:version="1.3"><office:automatic-styles>${auto.join('')}</office:automatic-styles><office:body><office:spreadsheet>${tables.join('')}${named ? `<table:named-expressions>${named}</table:named-expressions>` : ''}${dataPilotsXml(wb, { readSource, itemLabel })}</office:spreadsheet></office:body></office:document-content>`;
  const styles = XML_HEAD + `<office:document-styles ${NSDECL} office:version="1.3"><office:styles><style:style style:name="Default" style:family="table-cell"><style:text-properties style:font-name="Calibri" fo:font-size="11pt"/></style:style></office:styles></office:document-styles>`;
  const manifest = XML_HEAD + `<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3"><manifest:file-entry manifest:full-path="/" manifest:version="1.3" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/>${objects.map((o) => `<manifest:file-entry manifest:full-path="${o.name}/" manifest:version="1.3" manifest:media-type="application/vnd.oasis.opendocument.chart"/><manifest:file-entry manifest:full-path="${o.name}/content.xml" manifest:media-type="text/xml"/>`).join('')}<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/><manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/><manifest:file-entry manifest:full-path="meta.xml" manifest:media-type="text/xml"/></manifest:manifest>`;
  const meta = XML_HEAD + `<office:document-meta ${NSDECL} office:version="1.3"><office:meta><meta:generator>XLS</meta:generator></office:meta></office:document-meta>`;
  // το «mimetype» πρώτο και χωρίς συμπίεση, όπως απαιτεί το πρότυπο
  return zipSync({ mimetype: [strToU8('application/vnd.oasis.opendocument.spreadsheet'), { level: 0 }], 'content.xml': strToU8(content), 'styles.xml': strToU8(styles), 'meta.xml': strToU8(meta), 'META-INF/manifest.xml': strToU8(manifest), ...Object.fromEntries(objects.map((o) => [o.name + '/content.xml', strToU8(o.content)])) }, { level: 6 });
}
void keyRow; void keyCol; void colName; void text;
