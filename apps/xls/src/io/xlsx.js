// Ανάγνωση και εγγραφή .xlsx (Office Open XML, SpreadsheetML).
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';
import { parseXML, kids, kid, text, find, tag, esc, XML_HEAD, unescX } from './xml.js';
import { Workbook, safeParse } from '../engine/workbook.js';
import { key, keyRow, keyCol, colName, colIndex, parseRange, parseA1, MAX_ROWS, MAX_COLS } from '../engine/address.js';
import { ERR_BY_CODE, isErr, isArr } from '../engine/values.js';
import { BUILTIN } from '../engine/numfmt.js';
import { offsetRefs } from '../engine/refedit.js';
import { tokenize, parse } from '../engine/parser.js';
import { intern } from '../core/styles.js';
import { readDxfs, readCF, dxfXml, cfXml, cfExtXml } from './cfxml.js';
import { readDV, dvXml, readAF, afXml } from './dataxml.js';
import { qualifyStructRefs } from './structref.js';
import { pageXml, readPage } from './pagexml.js';
import { commentParts, personsXml, readComments, readPersons, REL as CREL } from './commentxml.js';
import { ALLOW, pwFromAttrs, pwAttrs, defaultAllow } from '../core/protect.js';
const XML_PROT = { selectLocked: 'selectLockedCells', selectUnlocked: 'selectUnlockedCells' };
const NOFLAG = new Set(['objects', 'scenarios', 'selectLockedCells', 'selectUnlockedCells']); // ιδιότητες με προεπιλογή «όχι προστασία»
import { extractVba, buildVbaBin } from '../vba/ovba.js';
import { writePivotParts, readPivotTable, rebuildPivots, slicersJSON, readSlicersJSON } from './pivotxml.js';
import { drawingXml, chartXml, sparklineExt, readChartXml, readAnchor, readSparklines, chartExXml, readChartExXml, CHARTEX_TYPES } from './chartxml.js';
import { resolve as resolveChart, pivotChartData } from '../charts/model.js';
import { shapeAnchors, controlsVml, readDrawingAnchor, readControlsVml } from './shapexml.js';
import { quoteSheet } from '../engine/address.js';
import { THEMES, themeOf, themeXml } from '../core/themes.js';
import { planSlicers, readSlicerCaches, readSlicerPart, slicerAnchors } from './slicerxml.js';

const b64 = (u8) => { let s = ''; for (let i = 0; i < u8.length; i += 0x8000) s += String.fromCharCode.apply(null, u8.subarray(i, i + 0x8000)); return btoa(s); };
const unb64 = (t) => { const s = atob(t); const u = new Uint8Array(s.length); for (let i = 0; i < s.length; i++) u[i] = s.charCodeAt(i); return u; };
const THEME_NAMES = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
const themeMap = (t) => { const o = {}; (t || DEFAULT_THEME).forEach((h, i) => { o[THEME_NAMES[i]] = '#' + h; }); o.tx1 = o.dk1; o.bg1 = o.lt1; o.tx2 = o.dk2; o.bg2 = o.lt2; return o; };
export { qualifyStructRefs };

/* ======================= Μονάδες ======================= */
export const colWidthToPx = (w) => Math.trunc(((256 * w + Math.trunc(128 / 7)) / 256) * 7);
export const pxToColWidth = (px) => Math.trunc((px / 7) * 256) / 256;
export const ptToPx = (pt) => Math.round((pt * 96) / 72);
export const pxToPt = (px) => Math.round(((px * 72) / 96) * 100) / 100;
// μορφές που το Excel εμφανίζει με τις τοπικές ρυθμίσεις (ελληνικές: ημέρα/μήνας)
const LOCAL_FMT = { 14: 'd/m/yyyy', 22: 'd/m/yyyy h:mm' };
const LOCAL_FMT_REV = { 'd/m/yyyy': 14, 'd/m/yyyy h:mm': 22 };

/* ======================= Χρώματα ======================= */
const INDEXED = ['000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080', '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF', '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF', '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99', '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696', '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333'];
const DEFAULT_THEME = ['FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '0563C1', '954F72'];
function applyTint(hex, tint) {
  if (!tint) return hex;
  let r = parseInt(hex.slice(0, 2), 16) / 255; let g = parseInt(hex.slice(2, 4), 16) / 255; let b = parseInt(hex.slice(4, 6), 16) / 255;
  const max = Math.max(r, g, b); const min = Math.min(r, g, b); let h = 0; let s = 0; let l = (max + min) / 2;
  if (max !== min) { const d = max - min; s = l > 0.5 ? d / (2 - max - min) : d / (max + min); h = max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4; h /= 6; }
  l = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint; // όπως ορίζει το Office για «tint»
  const f = (p, q, t) => { if (t < 0) t += 1; if (t > 1) t -= 1; if (t < 1 / 6) return p + (q - p) * 6 * t; if (t < 1 / 2) return q; if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6; return p; };
  if (s === 0) r = g = b = l; else { const q = l < 0.5 ? l * (1 + s) : l + s - l * s; const p = 2 * l - q; r = f(p, q, h + 1 / 3); g = f(p, q, h); b = f(p, q, h - 1 / 3); }
  return [r, g, b].map((x) => Math.round(x * 255).toString(16).padStart(2, '0')).join('').toUpperCase();
}
function color(el, theme) {
  if (!el) return null; const a = el.a;
  let hex = null;
  if (a.rgb) hex = a.rgb.length === 8 ? a.rgb.slice(2) : a.rgb;
  else if (a.theme != null) { const t = +a.theme; hex = (theme || DEFAULT_THEME)[t] || null; } // 0 = lt1 (φόντο), 1 = dk1 (κείμενο), 2 = lt2, 3 = dk2, 4… = έμφαση
  else if (a.indexed != null) { const i = +a.indexed; if (i === 64 || i === 65) return null; hex = INDEXED[i] || null; }
  else if (a.auto) return null;
  if (!hex) return null;
  if (a.tint) hex = applyTint(hex, +a.tint);
  return '#' + hex.toUpperCase();
}
function readTheme(xml) {
  const scheme = find(xml, 'clrScheme'); if (!scheme) return null;
  const names = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
  const val = (n) => { const e = kid(scheme, n); const c = e && (kid(e, 'srgbClr') || kid(e, 'sysClr')); return c ? (c.a.val && c.n === 'srgbClr' ? c.a.val : c.a.lastClr || (n === 'lt1' ? 'FFFFFF' : '000000')) : null; };
  return names.map(val).map((v, i) => v || DEFAULT_THEME[i]);
}

function scenariosXml(sh) {
  const L = sh.props.scenarios || []; if (!L.length) return '';
  const cellsOf = (txt) => { const out = []; for (const part of String(txt).split(/[,;]/).map((x) => x.trim()).filter(Boolean)) { const g = parseRange(part.replace(/\$/g, '').toUpperCase()); if (g) for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) out.push(colName(c) + (r + 1)); } return out; };
  const sqref = [...new Set(L.flatMap((x) => cellsOf(x.cells)))].join(' ');
  return `<scenarios current="0" show="0" sqref="${sqref}">${L.map((x) => { const cs = cellsOf(x.cells); return tag('scenario', { name: x.name, locked: x.locked === false ? null : 1, hidden: x.hidden ? 1 : null, count: cs.length, user: x.user || null, comment: x.comment || null }, cs.map((rf, i) => tag('inputCells', { r: rf, val: x.values[i] ?? '' })).join('')); }).join('')}</scenarios>`;
}

/* ======================= Ανάγνωση ======================= */
const decoder = (files) => (p) => { const f = files[p.replace(/^\//, '')]; return f ? strFromU8(f) : null; };
function rels(get, path) {
  const dir = path.replace(/[^/]*$/, ''); const file = path.slice(dir.length);
  const x = get(`${dir}_rels/${file}.rels`); if (!x) return {};
  const out = {}; for (const r of kids(parseXML(x), 'Relationship')) { let t = r.a.Target; if (r.a.TargetMode === 'External') { out[r.a.Id] = { target: t, type: r.a.Type, external: true }; continue; } t = t.startsWith('/') ? t.slice(1) : resolve(dir, t); out[r.a.Id] = { target: t, type: r.a.Type }; }
  return out;
}
function resolve(dir, t) { const parts = (dir + t).split('/'); const out = []; for (const p of parts) { if (p === '..') out.pop(); else if (p !== '.') out.push(p); } return out.join('/'); }

/** Ανάγνωση αρχείου .xlsx/.xlsm → { wb, warnings } */
export function readXLSX(bytes) {
  let files; try { files = unzipSync(bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes)); } catch { throw new Error('Το αρχείο δεν είναι έγκυρο .xlsx (κατεστραμμένο ή άλλης μορφής).'); }
  const get = decoder(files); const warnings = new Set();
  const ct = get('[Content_Types].xml'); if (!ct) throw new Error('Το αρχείο δεν είναι έγκυρο .xlsx.');
  const root = rels(get, '');
  const wbPath = Object.values(root).find((r) => /officeDocument$/.test(r.type))?.target || 'xl/workbook.xml';
  const wbXml = parseXML(get(wbPath)); const wbRels = rels(get, wbPath);
  const wb = new Workbook(); wb.styles = [{}]; wb._styleIndex = null;
  const pr = kid(wbXml, 'workbookPr'); if (pr && (pr.a.date1904 === '1' || pr.a.date1904 === 'true')) { wb.props.date1904 = true; warnings.add('Το αρχείο χρησιμοποιεί το σύστημα ημερομηνιών 1904· οι ημερομηνίες μετατράπηκαν στο σύστημα 1900.'); }
  { const wp = kid(wbXml, 'workbookProtection'); const t = (v) => v === '1' || v === 'true'; if (wp && (t(wp.a.lockStructure) || t(wp.a.lockWindows))) wb.props.protection = { structure: t(wp.a.lockStructure), windows: t(wp.a.lockWindows), pw: pwFromAttrs(wp.a, 'workbook') }; }
  const calc = kid(wbXml, 'calcPr'); if (calc?.a.calcMode === 'manual') wb.props.calcMode = 'manual'; if (calc?.a.iterate === '1') { wb.props.iterate = true; wb.props.maxIter = +calc.a.iterateCount || 100; wb.props.maxChange = +calc.a.iterateDelta || 0.001; }
  // θέμα, κοινόχρηστα κείμενα, στυλ
  const themeRel = Object.values(wbRels).find((r) => /theme$/.test(r.type)); const theme = themeRel && get(themeRel.target) ? readTheme(parseXML(get(themeRel.target))) : null;
  if (theme) { const tx = parseXML(get(themeRel.target)); const fs = find(tx, 'fontScheme'); const face = (n) => kid(kid(fs, n), 'latin')?.a.typeface || null; const major = (fs && face('majorFont')) || 'Calibri Light'; const minor = (fs && face('minorFont')) || 'Calibri';
    const known = THEMES.find((t) => t.colors.join() === theme.join() && t.major === major && t.minor === minor);
    if (!known || known.id !== 'office') wb.props.theme = known ? { ...known, colors: known.colors.slice() } : { id: 'custom', custom: true, name: find(tx, 'clrScheme')?.a.name || 'Προσαρμογή', colors: theme.slice(), major, minor }; }
  const ssRel = Object.values(wbRels).find((r) => /sharedStrings$/.test(r.type)); const sst = ssRel && get(ssRel.target) ? readSST(get(ssRel.target)) : [];
  const stRel = Object.values(wbRels).find((r) => /styles$/.test(r.type)); const xfMap = stRel && get(stRel.target) ? readStyles(parseXML(get(stRel.target)), theme, wb) : [0];
  // φύλλα
  const sheetEls = kids(kid(wbXml, 'sheets'), 'sheet'); const dateShift = wb.props.date1904 ? 1462 : 0;
  const tables = [];
  const nfMap = new Map(); if (stRel && get(stRel.target)) for (const nf of kids(kid(parseXML(get(stRel.target)), 'numFmts'), 'numFmt')) nfMap.set(+nf.a.numFmtId, nf.a.formatCode);
  const fmtCode = (id) => (id == null || +id === 0 ? null : nfMap.get(+id) ?? BUILTIN[+id] ?? null);
  const prRel = Object.values(wbRels).find((r) => r.type === CREL.person); const persons = readPersons(prRel && get(prRel.target));
  const pivotCaches = new Map(); for (const pc of kids(kid(wbXml, 'pivotCaches'), 'pivotCache')) { const rid = pc.a['r:id'] || Object.entries(pc.a).find(([k]) => /:id$/.test(k))?.[1]; if (wbRels[rid]) pivotCaches.set(String(pc.a.cacheId), wbRels[rid].target); }
  const sheetTargets = [];
  sheetEls.forEach((se) => {
    const rid = se.a['r:id'] || Object.entries(se.a).find(([k]) => /:id$/.test(k))?.[1]; const rel = wbRels[rid];
    sheetTargets.push(rel && /worksheet$/.test(rel.type) ? rel.target : null);
    const sh = wb.addSheet(uniqueName(wb, se.a.name)); sh.hidden = se.a.state === 'hidden' || se.a.state === 'veryHidden'; if (se.a.state === 'veryHidden') sh.props.veryHidden = true;
    if (!rel || !/worksheet$/.test(rel.type)) { if (rel && /chartsheet$/.test(rel.type)) warnings.add('Τα φύλλα γραφημάτων (ξεχωριστά φύλλα που περιέχουν μόνο γράφημα) δεν υποστηρίζονται ακόμα· εμφανίζονται κενά.'); return; }
    readSheet(get, rel.target, sh, wb, { sst, xfMap, theme, warnings, tables, dateShift, pivotCaches, fmtCode, persons, bin: (p) => files[p.replace(/^\//, '')] });
  });
  if (!wb.sheets.length) wb.addSheet('Φύλλο1');
  // πίνακες
  wb.tables = tables;
  // «Πίνακας[[#This Row],[Στήλη]]» μέσα στον ίδιο πίνακα εμφανίζεται ως «[@Στήλη]» (όπως στο Excel)
  for (const t of tables) { const sh = wb.sheets[t.sheet]; if (!sh) continue; const re = new RegExp(`(?:${t.name.replace(/[.\\]/g, '\\$&')})?\\[\\[#This Row\\],\\[((?:[^\\]']|'.)+)\\]\\]`, 'gi');
    for (const [k, cell] of sh.cells) { if (cell.f == null || !/#This Row/i.test(cell.f)) continue; const r = keyRow(k); const c = keyCol(k); if (r < t.r1 || r > t.r2 || c < t.c1 || c > t.c2) continue; const nf = cell.f.replace(re, (m, col) => (/^[\w\u0370-\u03ff]+$/.test(col) ? `[@${col}]` : `[@[${col}]]`)); if (nf !== cell.f) { cell.f = nf; cell.ast = safeParse(nf); } } }
  for (const t of tables) if (t.filterCols && Object.keys(t.filterCols).length) for (const [r, o] of wb.sheets[t.sheet]?.rows || []) if (o.hidden && r > t.r1 && r <= t.r2) o.filtered = true;
  // καθορισμένα ονόματα
  for (const dn of kids(kid(wbXml, 'definedNames'), 'definedName')) {
    const name = dn.a.name; const f = cleanFormula(text(dn)); const local = dn.a.localSheetId != null ? +dn.a.localSheetId : null;
    if (/^_xlnm\._FilterDatabase$/i.test(name)) continue;
    const k = (local == null ? '' : local + '!') + name.toLowerCase();
    wb.names.set(k, { name, formula: f, ast: safeParse(f), sheet: local, comment: dn.a.comment || '', hidden: dn.a.hidden === '1' });
  }
  const act = kid(kid(wbXml, 'bookViews'), 'workbookView'); wb.active = Math.min(+(act?.a.activeTab || 0), wb.sheets.length - 1);
  // στοιχεία που δεν υποστηρίζονται ακόμα
  const names = Object.keys(files);
  wb.props.lossy = [...warnings].filter((w) => /γραφήματ|συγκεντρωτικούς|εικόνες|σχήματα|σχόλια|μακροεντολές|μορφοποίησης υπό όρους|επικύρωση/.test(w)); delete wb._dxfs;
  // έργο VBA (.xlsm)
  { const vr = Object.values(wbRels).find((r) => /vbaProject$/.test(r.type)); const bin = vr && files[vr.target];
    if (bin) { try { const r = extractVba(bin); wb.vba = { modules: r.modules.map((m) => ({ name: m.name, type: m.type, code: m.code })), enabled: false }; } catch (e) { console.warn('vba', e); warnings.add('Το έργο VBA του αρχείου δεν διαβάστηκε· οι μακροεντολές δεν είναι διαθέσιμες.'); } }
    const cn = kid(wbXml, 'workbookPr')?.a.codeName; if (cn) wb.props.codeName = cn; }
  // ερωτήματα, μοντέλο δεδομένων και συγκεντρωτικοί από το μοντέλο (customXml του XLS)
  for (const r of Object.values(wbRels)) {
    if (!/\/customXml$/.test(r.type)) continue; const x = get(r.target); if (!x || !/urn:xls:data:1/.test(x)) continue;
    try { const j = JSON.parse(x.replace(/^[\s\S]*?<!\[CDATA\[/, '').replace(/\]\]>\s*<\/xls:data>\s*$/, '').replace(/\]\]\]\]><!\[CDATA\[>/g, ']]>'));
      if (Array.isArray(j.queries) && j.queries.length) wb.queries = j.queries; if (j.model) wb.model = j.model;
      for (const m of j.modelPivots || []) { const sh = wb.sheets[m.sheet]; if (sh && m.pv) (sh.pivots ||= []).push(m.pv); }
    } catch (e) { warnings.add('Τα ερωτήματα/μοντέλο δεδομένων του αρχείου δεν διαβάστηκαν.'); console.warn(e); }
  }
  // αναλυτές (αποθηκευμένοι από το XLS ως προσαρμοσμένη ιδιότητα)
  { const cp = Object.values(root).find((r) => /custom-properties$/.test(r.type)); const cx = cp && get(cp.target); if (cx) for (const pr of kids(parseXML(cx), 'property')) { if (pr.a.name === 'XLS.slicers') readSlicersJSON(wb, text(pr)); if (pr.a.name === 'XLS.track') { try { const t = JSON.parse(text(pr)); if (t && Array.isArray(t.revs)) wb.props.track = t; } catch { /* */ } } if (pr.a.name === 'XLS.pivotCharts') { try { for (const x of JSON.parse(text(pr))) { const ch = wb.sheets[x.sheet]?.charts?.[x.i]; const p = wb.sheets.flatMap((q) => q.pivots || []).find((q) => q.name === x.pivot); if (ch && p) { ch.pivot = p.id; ch.series = ch.series.map((z) => ({ color: z.color, trend: z.trend })); } } } catch { /* */ } } } }
  wb.reindexAll(); wb.recalcAll();
  if (wb.sheets.some((sh) => sh.pivots?.length)) { rebuildPivots(wb, warnings); wb.recalcAll(); }
  if (!wb.sheets.some((sh) => sh.slicers?.length) && names.some((n) => /^xl\/slicers\//.test(n))) {
    const caches = readSlicerCaches(get, wbRels); const allPv = wb.sheets.flatMap((q) => q.pivots || []);
    wb.sheets.forEach((sh, si) => {
      const tgt = sheetTargets[si]; if (!tgt) return; const sr = rels(get, tgt);
      const parts = Object.values(sr).filter((r) => /\/slicer$/.test(r.type)).flatMap((r) => { const x = get(r.target); return x ? readSlicerPart(x) : []; }); if (!parts.length) return;
      const anchors = new Map(); for (const r of Object.values(sr)) if (/\/drawing$/.test(r.type)) { const dx = get(r.target); if (dx) for (const [k, v] of slicerAnchors(parseXML(dx))) anchors.set(k, v); }
      const colW = (c) => { const o = sh.cols.get(c); return o?.hidden ? 0 : o?.w ?? sh.props.defColW ?? 64; }; const rowH = (r) => { const o = sh.rows.get(r); return o?.hidden ? 0 : o?.h ?? sh.props.defRowH ?? 20; };
      parts.forEach((p, i) => {
        const c = caches.get(p.cache); if (!c) return; const x = { id: 'x' + Math.random().toString(36).slice(2, 9), field: c.field, cols: p.cols, w: 180, h: 220, anchor: { r: 1, c: 1, dx: i * 24, dy: i * 24 } };
        if (p.caption && p.caption !== c.field) x.caption = p.caption; if (c.desc) x.sort = 'desc';
        if (c.pivotName) { const pv = allPv.find((q) => q.name === c.pivotName); if (!pv) return; x.kind = 'pivot'; x.pivot = pv.id; }
        else if (c.tableId) { const t = wb.tables.find((q) => q.xid === c.tableId); if (!t) return; x.kind = 'table'; x.table = t.name; }
        else return;
        const anc = anchors.get(p.name); if (anc) { try { Object.assign(x, readAnchor(anc, colW, rowH)); } catch { /* */ } }
        (sh.slicers ||= []).push(x);
      });
    });
  }
  return { wb, warnings: [...warnings] };
}
function tableOpts(t, g) {
  const si = kid(t, 'tableStyleInfo')?.a || {}; const on = (v) => v === '1' || v === 'true'; const af = kid(t, 'autoFilter'); const o = { rowStripes: si.showRowStripes == null ? true : on(si.showRowStripes), filter: !!af };
  if (on(si.showColumnStripes)) o.colStripes = true; if (on(si.showFirstColumn)) o.firstCol = true; if (on(si.showLastColumn)) o.lastCol = true;
  if (af) { const a = readAF(af); o.filterCols = a?.cols || {}; } void g; return o;
}
function uniqueName(wb, n) { let name = n || 'Φύλλο'; let i = 2; while (wb.sheetIndex(name) >= 0) name = `${n} (${i++})`; return name; }
function readSST(xml) {
  const out = []; const root = parseXML(xml);
  for (const si of kids(root, 'si')) { const t = kid(si, 't'); if (t) { out.push(unescX(text(t))); continue; } let s = ''; for (const r of kids(si, 'r')) s += text(kid(r, 't')); out.push(unescX(s)); }
  return out;
}
function readStyles(x, theme, wb) {
  const fmts = {}; for (const f of kids(kid(x, 'numFmts'), 'numFmt')) fmts[f.a.numFmtId] = f.a.formatCode;
  const fonts = kids(kid(x, 'fonts'), 'font').map((f) => {
    const o = {}; const v = (n) => kid(f, n);
    if (v('name')) o.name = v('name').a.val; if (v('sz')) o.size = +v('sz').a.val;
    if (v('b') && v('b').a.val !== '0' && v('b').a.val !== 'false') o.b = true; if (v('i') && v('i').a.val !== '0' && v('i').a.val !== 'false') o.i = true;
    if (v('u')) o.u = v('u').a.val === 'double' || v('u').a.val === 'doubleAccounting' ? 'double' : v('u').a.val === 'none' ? undefined : true;
    if (v('strike') && v('strike').a.val !== '0') o.s = true;
    const c = color(v('color'), theme); if (c && c !== '#000000') o.color = c;
    if (v('vertAlign')) o.va = v('vertAlign').a.val;
    return o;
  });
  const fills = kids(kid(x, 'fills'), 'fill').map((f) => { const p = kid(f, 'patternFill'); if (p) { if (!p.a.patternType || p.a.patternType === 'none') return null; const c = color(kid(p, 'fgColor'), theme) || (p.a.patternType === 'solid' ? null : color(kid(p, 'bgColor'), theme)); return c ? { color: c } : p.a.patternType === 'solid' ? { color: '#000000' } : null; } const g = kid(f, 'gradientFill'); if (g) { const st = kids(g, 'stop'); const c = color(kid(st[0], 'color'), theme); return c ? { color: c } : null; } return null; });
  const borders = kids(kid(x, 'borders'), 'border').map((b) => { const o = {}; for (const [k, n] of [['l', 'left'], ['r', 'right'], ['t', 'top'], ['b', 'bottom']]) { const e = kid(b, n) || kid(b, n === 'left' ? 'start' : n === 'right' ? 'end' : '_'); if (e && e.a.style && e.a.style !== 'none') o[k] = { style: e.a.style, color: color(kid(e, 'color'), theme) || '#000000' }; } return Object.keys(o).length ? o : null; });
  const xfs = kids(kid(x, 'cellXfs'), 'xf');
  const map = xfs.map((xf, i) => {
    const a = xf.a; const st = {};
    const font = fonts[+a.fontId || 0]; if (font) { const f = { ...font }; if (f.name === themeOf(wb).minor) delete f.name; if (f.size === 11) delete f.size; if (Object.keys(f).length) st.font = f; }
    const fill = fills[+a.fillId || 0]; if (fill) st.fill = fill;
    const b = borders[+a.borderId || 0]; if (b) st.border = b;
    const id = +a.numFmtId || 0; if (id) { const code = LOCAL_FMT[id] || fmts[id] || BUILTIN[id]; if (code && code !== 'General') st.numFmt = code; }
    const al = kid(xf, 'alignment'); if (al) { const o = {}; if (al.a.horizontal && al.a.horizontal !== 'general') o.h = al.a.horizontal; if (al.a.vertical) o.v = al.a.vertical; if (al.a.wrapText === '1' || al.a.wrapText === 'true') o.wrap = true; if (+al.a.indent) o.indent = +al.a.indent; if (+al.a.textRotation) o.rotate = +al.a.textRotation; if (al.a.shrinkToFit === '1') o.shrink = true; if (Object.keys(o).length) st.align = o; }
    const pr = kid(xf, 'protection'); if (pr) { if (pr.a.locked === '0' || pr.a.locked === 'false') st.locked = false; if (pr.a.hidden === '1') st.hidden = true; }
    if (i === 0) { wb.styles[0] = st; wb._styleIndex = null; return 0; }
    return intern(wb, st);
  });
  wb._dxfs = readDxfs(x, (el) => color(el, theme));
  return map.length ? map : [0];
}
/** Τύπος από το αρχείο → η μορφή του μηχανισμού (χωρίς προθέματα _xlfn. κ.λπ.). */
export function cleanFormula(f) { return f.replace(/_xlfn\._xlws\./gi, '').replace(/_xlfn\./gi, '').replace(/_xlpm\./gi, '').replace(/_xlws\./gi, '').replace(/^=/, ''); }

function readSheet(get, path, sh, wb, ctx) {
  const xml = get(path); if (!xml) return;
  const x = parseXML(xml); const srels = rels(get, path);
  const fmtPr = kid(x, 'sheetFormatPr');
  if (fmtPr?.a.defaultRowHeight && Math.abs(+fmtPr.a.defaultRowHeight - 15) > 0.01) sh.props.defRowH = ptToPx(+fmtPr.a.defaultRowHeight);
  if (fmtPr?.a.defaultColWidth) sh.props.defColW = colWidthToPx(+fmtPr.a.defaultColWidth); else if (fmtPr?.a.baseColWidth && +fmtPr.a.baseColWidth !== 8) sh.props.defColW = +fmtPr.a.baseColWidth * 7 + 5 + 3;
  const pr = kid(x, 'sheetPr'); const tab = color(kid(pr, 'tabColor'), ctx.theme); if (tab) sh.props.tabColor = tab; if (pr?.a.codeName) sh.props.codeName = pr.a.codeName; { const op = kid(pr, 'outlinePr'); if (op?.a.summaryBelow === '0' || op?.a.summaryBelow === 'false') sh.props.summaryBelow = false; if (op?.a.summaryRight === '0' || op?.a.summaryRight === 'false') sh.props.summaryRight = false; }
  const view = kid(kid(x, 'sheetViews'), 'sheetView');
  if (view) {
    if (view.a.showGridLines === '0' || view.a.showGridLines === 'false') sh.props.showGrid = false; if (view.a.showRowColHeaders === '0') sh.props.showHead = false;
    if (view.a.zoomScale && +view.a.zoomScale !== 100) sh.props.zoom = +view.a.zoomScale / 100; if (view.a.rightToLeft === '1') sh.props.rtl = true;
    const pane = kid(view, 'pane'); if (pane && (pane.a.state === 'frozen' || pane.a.state === 'frozenSplit')) sh.props.freeze = { r: Math.round(+pane.a.ySplit || 0), c: Math.round(+pane.a.xSplit || 0) };
    const sel = kid(view, 'selection'); if (sel?.a.activeCell) { const p = parseA1(sel.a.activeCell); if (p) sh.props.active = { r: p.r, c: p.c }; }
  }
  for (const c of kids(kid(x, 'cols'), 'col')) {
    const a = c.a; const o = {}; if (a.width && a.customWidth !== '0' || a.width) o.w = colWidthToPx(+a.width); if (a.hidden === '1' || a.hidden === 'true') o.hidden = true; if (a.style && +a.style) o.s = ctx.xfMap[+a.style] || undefined; if (+a.outlineLevel) o.level = +a.outlineLevel; if (a.collapsed === '1' || a.collapsed === 'true') o.collapsed = true;
    if (o.w === (sh.props.defColW || 64)) delete o.w;
    const lo = +a.min - 1; const hi = Math.min(+a.max - 1, MAX_COLS - 1); if (!Object.keys(o).length) continue;
    if (hi - lo > 2000 && !o.hidden && o.w == null) { /* μορφή ολόκληρων στηλών: κρατάμε μόνο αν έχει στυλ */ }
    for (let i = lo; i <= hi; i++) sh.cols.set(i, { ...o });
  }
  const shared = new Map(); const sd = kid(x, 'sheetData'); let rowIdx = -1;
  for (const row of kids(sd, 'row')) {
    const ra = row.a; const r = ra.r ? +ra.r - 1 : rowIdx + 1; rowIdx = r;
    const ro = {}; if (ra.ht && (ra.customHeight === '1' || Math.abs(+ra.ht - 15) > 0.01)) ro.h = ptToPx(+ra.ht); if (ra.hidden === '1' || ra.hidden === 'true') ro.hidden = true; if (ra.s && (ra.customFormat === '1')) ro.s = ctx.xfMap[+ra.s] || undefined; if (+ra.outlineLevel) ro.level = +ra.outlineLevel; if (ra.collapsed === '1' || ra.collapsed === 'true') ro.collapsed = true;
    if (ro.h === (sh.props.defRowH || 20)) delete ro.h;
    if (Object.keys(ro).length) sh.rows.set(r, ro);
    let colIdx = -1;
    for (const c of row.c) {
      if (typeof c !== 'object' || c.n !== 'c') continue;
      const a = c.a; let cc; let rr = r;
      if (a.r) { const p = parseA1(a.r); cc = p.c; rr = p.r; } else cc = colIdx + 1; colIdx = cc;
      const s = a.s ? ctx.xfMap[+a.s] || 0 : 0; const t = a.t || 'n';
      const vEl = kid(c, 'v'); const fEl = kid(c, 'f'); const raw = vEl ? text(vEl) : null;
      let v = null;
      if (t === 's') v = raw != null ? ctx.sst[+raw] ?? '' : null;
      else if (t === 'inlineStr') v = unescX(text(kid(c, 'is')));
      else if (t === 'str') v = raw != null ? unescX(raw) : '';
      else if (t === 'b') v = raw === '1' || raw === 'true';
      else if (t === 'e') v = ERR_BY_CODE[raw] || ERR_BY_CODE['#VALUE!'];
      else if (t === 'd') v = raw ? isoToSerial(raw) : null;
      else if (raw != null && raw !== '') v = +raw - 0 + 0;
      if (typeof v === 'number' && ctx.dateShift && isDateStyle(wb, s)) v += ctx.dateShift;
      let f = null;
      if (fEl) {
        const ft = fEl.a.t; const ftext = text(fEl);
        if (ft === 'shared') { if (fEl.a.ref != null && ftext) { shared.set(fEl.a.si, { f: cleanFormula(ftext), r: rr, c: cc }); f = cleanFormula(ftext); } else { const m = shared.get(fEl.a.si); if (m) f = offsetRefs(m.f, rr - m.r, cc - m.c); } }
        else if (ftext) f = cleanFormula(ftext);
        if (ft === 'array' && fEl.a.ref) { const g = parseRange(fEl.a.ref); if (g && (g.r1 !== g.r2 || g.c1 !== g.c2)) { /* οι υπόλοιποι κελιά του πίνακα γεμίζουν από το χύσιμο */ ctx.arrays ||= []; ctx.arrays.push({ r: rr, c: cc, ...g }); } }
        if (ft === 'dataTable' && fEl.a.ref) { f = null; const g = parseRange(fEl.a.ref); const two = fEl.a.dt2D === '1' || fEl.a.dt2D === 'true'; const rowT = fEl.a.dtr === '1' || fEl.a.dtr === 'true'; const ab = (t) => (t ? t.replace(/\$/g, '').replace(/^([A-Z]+)(\d+)$/i, (m0, a, b) => `$${a.toUpperCase()}$${b}`) : null); if (g) { const id = 'dt' + (sh.props.dataTables?.length || 0) + Math.random().toString(36).slice(2, 6); (sh.props.dataTables ||= []).push({ id, r1: g.r1 - 1, c1: g.c1 - 1, r2: g.r2, c2: g.c2, row: two ? ab(fEl.a.r1) : rowT ? ab(fEl.a.r1) : null, col: two ? ab(fEl.a.r2) : rowT ? null : ab(fEl.a.r1) }); ctx.dtPending ||= []; ctx.dtPending.push({ id, g }); } }
      }
      const cell = { v: f != null ? null : v, f, s: s || undefined };
      if (f != null) { cell.ast = safeParse(f); cell.cached = v; if (unknownFns(cell.ast, wb)) { cell.keepCached = true; ctx.warnings.add('Κάποιοι τύποι χρησιμοποιούν συναρτήσεις που δεν υπάρχουν ακόμα· κρατήθηκαν οι τιμές που είχε αποθηκεύσει το Excel.'); } }
      if (cell.v == null && cell.f == null && !cell.s) continue;
      sh.cells.set(key(rr, cc), cell);
    }
  }
  // οι παλιοί πίνακες τύπων (Ctrl+Shift+Enter) καλύπτουν όλη την περιοχή τους: τα υπόλοιπα κελιά τους είναι αποτελέσματα
  for (const ar of ctx.arrays || []) for (let r = ar.r1; r <= ar.r2; r++) for (let c = ar.c1; c <= ar.c2; c++) { if (r === ar.r && c === ar.c) continue; const k = key(r, c); const cell = sh.cells.get(k); if (cell && cell.f == null) { if (cell.s) cell.v = null; else sh.cells.delete(k); } }
  ctx.arrays = [];
  for (const m of kids(kid(x, 'mergeCells'), 'mergeCell')) { const g = parseRange(m.a.ref); if (g) sh.merges.push({ r1: g.r1, c1: g.c1, r2: g.r2, c2: g.c2 }); }
  { const sc = kid(x, 'scenarios'); if (sc) { const list = kids(sc, 'scenario').map((e) => { const cells = kids(e, 'inputCells'); return { name: e.a.name || 'Σενάριο', cells: cells.map((ic) => '$' + ic.a.r.replace(/(\d+)/, '$$$1')).join(','), values: cells.map((ic) => ic.a.val ?? ''), comment: e.a.comment || '', user: e.a.user || '', locked: e.a.locked !== '0', hidden: e.a.hidden === '1' || undefined }; }); if (list.length) sh.props.scenarios = list; } }
  const prot = kid(x, 'sheetProtection');
  if (prot && (prot.a.sheet === '1' || prot.a.sheet === 'true')) {
    // στο xlsx η τιμή «1» σημαίνει «προστατεύεται» (δεν επιτρέπεται)
    const allow = {}; for (const [k] of ALLOW) { const xn = XML_PROT[k] || k; const v = prot.a[xn]; const flag = v == null ? !NOFLAG.has(xn) : v === '1' || v === 'true'; allow[k] = !flag; }
    sh.props.protection = { on: true, pw: pwFromAttrs(prot.a), allow };
  }
  if (kid(x, 'conditionalFormatting') || /conditionalFormattings/.test(xml)) sh.cf = readCF(x, wb._dxfs || [], (el) => color(el, ctx.theme), cleanFormula);
  if (kid(x, 'dataValidations') || /dataValidations/.test(xml)) sh.validations = readDV(x, cleanFormula);
  if (kid(x, 'autoFilter')) { const af = readAF(kid(x, 'autoFilter')); if (af) { sh.props.autoFilter = af; if (Object.keys(af.cols).length) for (const [r, o] of sh.rows) if (o.hidden && r > af.r1 && r <= af.r2) o.filtered = true; } }
  for (const hl of kids(kid(x, 'hyperlinks'), 'hyperlink')) { const g = parseRange(hl.a.ref) || (parseA1(hl.a.ref) && { r1: parseA1(hl.a.ref).r, c1: parseA1(hl.a.ref).c }); const target = hl.a['r:id'] && srels[hl.a['r:id']] ? srels[hl.a['r:id']].target : hl.a.location ? '#' + hl.a.location : null; if (g && target) (sh.props.links ||= []).push({ r: g.r1, c: g.c1, target }); }
  // γραφήματα (σχέδιο → chart.xml) και γραφήματα σε κελιά
  for (const rel of Object.values(srels)) {
    if (!/\/drawing$/.test(rel.type)) continue; const dx = get(rel.target); if (!dx) continue; const dr = rels(get, rel.target); const d = parseXML(dx);
    const colW = (c) => { const o = sh.cols.get(c); return o?.hidden ? 0 : o?.w ?? sh.props.defColW ?? 64; }; const rowH = (r) => { const o = sh.rows.get(r); return o?.hidden ? 0 : o?.h ?? sh.props.defRowH ?? 20; };
    for (const anc of d.c.filter((x) => typeof x === 'object' && /Anchor$/.test(x.n))) {
      const gf = find(anc, 'graphicFrame'); const cref = gf && find(gf, 'chart');
      if (!cref) {
        const pos = readAnchor(anc, colW, rowH); const P = { X: (c) => { let x = 0; for (let i = 0; i < c; i++) x += colW(i); return x; }, Y: (r) => { let y = 0; for (let i = 0; i < r; i++) y += rowH(i); return y; } };
        pos.px = P.X(pos.anchor.c) + pos.anchor.dx; pos.py = P.Y(pos.anchor.r) + pos.anchor.dy;
        const posAt = (x, y) => { let c = 0; let xx = 0; while (c < 16383 && xx + colW(c) <= x) { xx += colW(c); c++; } let r = 0; let yy = 0; while (r < 1048575 && yy + rowH(r) <= y) { yy += rowH(r); r++; } return { anchor: { r, c, dx: Math.max(0, Math.round((x - xx) * 100) / 100), dy: Math.max(0, Math.round((y - yy) * 100) / 100) } }; };
        const media = (rid) => { const t = dr[rid]?.target; const u = t && ctx.bin?.(t); if (!u) return null; const ext = (t.split('.').pop() || '').toLowerCase(); const mime = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp' }[ext]; if (!mime) { ctx.warnings.add('Κάποιες εικόνες έχουν μορφή που δεν υποστηρίζεται (π.χ. EMF/WMF) και παραλείφθηκαν.'); return null; } const id = 'm' + t.replace(/[^\w]/g, '_'); wb.media[id] ||= { mime, data: b64(u) }; return { id }; };
        const diagram = () => { const ddr = Object.values(dr).find((r) => /diagramDrawing$/.test(r.type)); const x = ddr && get(ddr.target); if (!x) { ctx.warnings.add('Κάποια γραφικά SmartArt δεν περιέχουν σχέδιο και παραλείφθηκαν.'); return null; } const root = parseXML(x); return (find(root, 'spTree')?.c || []).filter((q) => typeof q === 'object' && /:?sp$/.test(q.n)); };
        let got = []; try { got = readDrawingAnchor(anc, pos, { media, theme: themeMap(ctx.theme), posAt, diagram }); } catch (e) { console.warn('σχήμα', e); }
        if (gf && find(gf, 'relIds') && got.length) ctx.warnings.add('Τα γραφικά SmartArt του Office διαβάστηκαν ως απλά σχήματα (χωρίς τη δυνατότητα αλλαγής διάταξης).');
        for (const sp of got) { sp.id = 'x' + Math.random().toString(36).slice(2, 9); if (sp.textLink && !sp.textLink.includes('!')) sp.textLink = '=' + quoteSheet(sh.name) + '!' + sp.textLink.slice(1); delete sp.px; delete sp.py; sh.shapes.push(sp); }
        continue;
      }
      const crel = dr[cref.a['r:id'] || Object.entries(cref.a).find(([k]) => /:id$/.test(k))?.[1]]; const cx = crel && get(crel.target); if (!cx) continue;
      const lost = new Set(); let ch = null; try { ch = /chartEx$/.test(crel.type) ? readChartExXml(parseXML(cx)) : readChartXml(parseXML(cx), (k) => lost.add(k)); } catch (e) { console.warn('γράφημα', e); }
      if (!ch) { ctx.warnings.add('Κάποια γραφήματα έχουν τύπο που δεν υποστηρίζεται ακόμα (π.χ. μετοχών, επιφάνειας) και παραλείφθηκαν.'); continue; }
      if (lost.has('3d')) ctx.warnings.add('Τα τρισδιάστατα γραφήματα εμφανίζονται ως δισδιάστατα.');
      if (lost.has('extras') || lost.has('type')) ctx.warnings.add('Κάποια στοιχεία γραφημάτων (γραμμές τάσης, ράβδοι σφάλματος, ειδικοί τύποι) δεν υποστηρίζονται.');
      const pos = readAnchor(anc, colW, rowH); sh.charts.push({ id: 'x' + Math.random().toString(36).slice(2, 9), ...ch, ...pos });
      ctx.warnings.add('Τα γραφήματα διαβάστηκαν· οι προσαρμοσμένες μορφοποιήσεις τους (γραμματοσειρές, εφέ, σκιές) δεν διατηρούνται κατά την αποθήκευση.');
    }
  }
  readPage(x, sh);
  for (const { id, g } of ctx.dtPending || []) for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) { const cl = sh.cells.get(key(r, c)); if (cl) cl.dt = id; else sh.cells.set(key(r, c), { v: null, f: null, dt: id }); }
  ctx.dtPending = null;
  { const cm = readComments(get, srels, ctx.persons || new Map()); if (cm.size) sh.comments = cm; }
  { // στοιχεία ελέγχου φόρμας (VML)
    const vRel = Object.values(srels).find((r) => r.type === CREL.vml); const v = vRel && get(vRel.target);
    if (v && /ObjectType="(Button|Checkbox|Radio|Drop|List|Spin|Scroll|Label|GBox)"/.test(v)) {
      const colW = (c) => { const o = sh.cols.get(c); return o?.hidden ? 0 : o?.w ?? sh.props.defColW ?? 64; }; const rowH = (r) => { const o = sh.rows.get(r); return o?.hidden ? 0 : o?.h ?? sh.props.defRowH ?? 20; };
      const fromA = (a) => { let w = -a[1]; for (let c = a[0]; c < a[4]; c++) w += colW(c); w += a[5]; let h = -a[3]; for (let r = a[2]; r < a[6]; r++) h += rowH(r); h += a[7]; return { anchor: { c: a[0], dx: a[1], r: a[2], dy: a[3] }, w: Math.max(8, w), h: Math.max(8, h) }; };
      const q = (f) => (f && !f.includes('!') ? '=' + quoteSheet(sh.name) + '!' + f.slice(1) : f);
      for (const c of readControlsVml(v, fromA)) { c.id = 'x' + Math.random().toString(36).slice(2, 9); c.ctl.link = q(c.ctl.link); c.ctl.range = q(c.ctl.range); if (!c.ctl.link) delete c.ctl.link; if (!c.ctl.range) delete c.ctl.range; sh.shapes.push(c); }
    }
  }
  if (/sparklineGroups/.test(xml)) sh.sparklines = readSparklines(x, (el) => color(el, ctx.theme));
  // συγκεντρωτικοί πίνακες
  for (const rel of Object.values(srels)) {
    if (!/\/pivotTable$/.test(rel.type)) continue;
    try { const pv = readPivotTable(get, (p) => rels(get, p), rel.target, (id) => ctx.pivotCaches?.get(String(id)), wb, wb.sheets.indexOf(sh), ctx.fmtCode); if (pv) (sh.pivots ||= []).push(pv); else ctx.warnings.add('Ένας συγκεντρωτικός πίνακας με εξωτερική προέλευση δεν υποστηρίζεται· εμφανίζονται οι τιμές του.'); }
    catch (e) { console.warn(e); ctx.warnings.add('Ένας συγκεντρωτικός πίνακας δεν διαβάστηκε· εμφανίζονται οι τιμές του.'); }
  }
  // πίνακες (tables)
  for (const tp of kids(kid(x, 'tableParts'), 'tablePart')) {
    const rel = srels[tp.a['r:id']]; const tx = rel && get(rel.target); if (!tx) continue; const t = parseXML(tx); const g = parseRange(t.a.ref); if (!g) continue;
    ctx.tables.push({ xid: +t.a.id || null, name: t.a.displayName || t.a.name, sheet: ctx.tables.length >= 0 ? wb.sheets.indexOf(sh) : 0, r1: g.r1, c1: g.c1, r2: g.r2, c2: g.c2, header: t.a.headerRowCount !== '0', totals: +t.a.totalsRowCount > 0 || t.a.totalsRowShown === '1' && +t.a.totalsRowCount > 0, columns: kids(kid(t, 'tableColumns'), 'tableColumn').map((c) => unescX(c.a.name)), style: kid(t, 'tableStyleInfo')?.a.name, ...tableOpts(t, g) });
  }
}
function isoToSerial(s) { const d = new Date(s.endsWith('Z') || /[+-]\d\d:\d\d$/.test(s) ? s : s + 'Z'); if (isNaN(d)) return null; return d.getTime() / 86400000 + 25569; }
function isDateStyle(wb, s) { const f = wb.styles[s]?.numFmt; return !!f && /[dmyhs]/i.test(f.replace(/"[^"]*"|\[[^\]]*\]/g, '')); }
function unknownFns(ast, wb) {
  let bad = false;
  const walk = (n) => { if (!n || typeof n !== 'object' || bad) return; if (n.t === 'func' && !wb.functions.has(n.name)) { bad = true; return; } for (const k of ['a', 'b', 'e', 'fn']) if (n[k]) walk(n[k]); for (const x of n.args || []) walk(x); for (const x of n.refs || []) walk(x); };
  walk(ast); return bad;
}

/* ======================= Εγγραφή ======================= */
// συναρτήσεις που το Excel αποθηκεύει με πρόθεμα (προστέθηκαν μετά το 2007)
const XLWS = new Set(['FILTER', 'SORT']);
const NEWFN = new Set(['AGGREGATE', 'ARABIC', 'BASE', 'BITAND', 'BITLSHIFT', 'BITOR', 'BITRSHIFT', 'BITXOR', 'BYCOL', 'BYROW', 'CHOOSECOLS', 'CHOOSEROWS', 'COMBINA', 'CONCAT', 'COT', 'COTH', 'CSC', 'CSCH', 'ACOT', 'ACOTH', 'DAYS', 'DECIMAL', 'DROP', 'ENCODEURL', 'EXPAND', 'FILTERXML', 'FORMULATEXT', 'GAMMA', 'GAUSS', 'HSTACK', 'IFNA', 'IFS', 'IMCOSH', 'IMCOT', 'IMCSC', 'IMCSCH', 'IMSEC', 'IMSECH', 'IMSINH', 'IMTAN', 'ISFORMULA', 'ISOMITTED', 'ISOWEEKNUM', 'LAMBDA', 'LET', 'MAKEARRAY', 'MAP', 'MAXIFS', 'MINIFS', 'MUNIT', 'NUMBERVALUE', 'PDURATION', 'PERMUTATIONA', 'PHI', 'RANDARRAY', 'REDUCE', 'RRI', 'SCAN', 'SEC', 'SECH', 'SEQUENCE', 'SHEET', 'SHEETS', 'SINGLE', 'SORTBY', 'SWITCH', 'TAKE', 'TEXTAFTER', 'TEXTBEFORE', 'TEXTJOIN', 'TEXTSPLIT', 'TOCOL', 'TOROW', 'UNICHAR', 'UNICODE', 'UNIQUE', 'VALUETOTEXT', 'ARRAYTOTEXT', 'VSTACK', 'WRAPCOLS', 'WRAPROWS', 'XLOOKUP', 'XMATCH', 'XOR', 'TRIMRANGE', 'REGEXTEST', 'REGEXEXTRACT', 'REGEXREPLACE', 'STOCKHISTORY', 'IMAGE', 'GROUPBY', 'PIVOTBY', 'PERCENTOF', 'ISOMITTED', 'ANCHORARRAY']);
/** Τύπος του μηχανισμού → μορφή αρχείου (_xlfn., _xlws., _xlpm.). */
export function fileFormula(f) {
  let toks; try { toks = tokenize(f); } catch { return f; }
  // ονόματα παραμέτρων LET/LAMBDA
  const params = new Set();
  try { const walk = (n) => { if (!n || typeof n !== 'object') return; if (n.t === 'func' && (n.name === 'LET' || n.name === 'LAMBDA')) { const ps = n.name === 'LET' ? n.args.filter((_, i) => i % 2 === 0 && i < n.args.length - 1) : n.args.slice(0, -1); for (const p of ps) if (p.t === 'name') params.add(p.name.toLowerCase()); } for (const k of ['a', 'b', 'e', 'fn']) if (n[k]) walk(n[k]); for (const x of n.args || []) walk(x); for (const x of n.refs || []) walk(x); }; walk(parse(f)); } catch { /* */ }
  let out = '';
  toks.forEach((t, i) => {
    if (t.k === 'id') {
      const nx = toks[i + 1]; const isCall = nx && nx.k === 'op' && nx.v === '(';
      const up = t.v.toUpperCase();
      if (isCall && (XLWS.has(up))) { out += '_xlfn._xlws.' + up; return; }
      if (isCall && (NEWFN.has(up) || (up.includes('.') && up !== 'ERROR.TYPE'))) { out += '_xlfn.' + up; return; }
      if (params.has(t.v.toLowerCase()) && !/^\$?[A-Za-z]{1,3}\$?\d+$/.test(t.v)) { out += '_xlpm.' + t.v; return; }
      if (isCall && params.has(t.v.toLowerCase())) { out += '_xlpm.' + t.v; return; }
    }
    out += t.raw;
  });
  return out;
}
/** Βιβλίο → bytes .xlsx */
export function writeXLSX(wb, { title, creator = 'XLS', omitCache = false, macros = false, template = false } = {}) {
  const files = {}; const put = (p, s) => { files[p] = strToU8(s); };
  const sst = []; const sstIdx = new Map(); const ss = (s) => { let i = sstIdx.get(s); if (i == null) { i = sst.length; sst.push(s); sstIdx.set(s, i); } return i; };
  const styles = buildStyles(wb);
  let anySpill = false;
  const N = wb.sheets.length;
  let nDrawing = 0; let nChart = 0; const pivotCharts = []; const mediaPaths = new Map(); const mediaExt = new Set();
  const pp = writePivotParts(wb, { fmtIdOf: styles.fmtIdOf }); for (const [k, v] of Object.entries(pp.files)) put(k, v);
  const slp = planSlicers(wb, { tableIdOf: (nm) => wb.tables.findIndex((t) => t.name === nm) + 1, tableColOf: (nm, f) => { const t = wb.tables.find((x) => x.name === nm); if (!t) return 0; let i = (t.columns || []).findIndex((c) => String(c) === String(f)); if (i < 0) for (let c = t.c1; c <= t.c2; c++) if (String(wb.getValue(t.sheet, t.r1, c) ?? '') === String(f)) i = c - t.c1; return i + 1; }, pivotInfo: pp.slicerInfo });
  const persons = new Map(); const ctypes = []; let anyVml = false;
  for (const [k, v] of Object.entries(slp.files)) put(k, v); ctypes.push(...slp.types);
  // μακροεντολές: ονόματα κώδικα για το βιβλίο και τα φύλλα (όπως τα περιμένει το Excel)
  const vbaOn = macros && wb.vba?.modules?.length; const codeNames = [];
  if (vbaOn) { const used = new Set(); wb.sheets.forEach((sh, i) => { let n = sh.props.codeName || `Sheet${i + 1}`; let k = i + 1; while (used.has(n.toLowerCase())) n = `Sheet${++k}`; used.add(n.toLowerCase()); codeNames.push(n); }); }
  const wbCode = vbaOn ? wb.props.codeName || 'ThisWorkbook' : null;
  wb.sheets.forEach((sh, si) => {
    const charts = (sh.charts || []).filter((c) => c.series?.length || c.pivot).map((c) => { if (!c.pivot) return c; let d = null; try { d = pivotChartData(wb, c); } catch { /* */ } if (!d?.series.length) return null; return { ...c, _pv: d.name, series: d.series.map((x, i) => ({ name: x.name, cat: d.cats, val: x.vals, color: c.series?.[i]?.color, trend: c.series?.[i]?.trend })) }; }).filter(Boolean);
    charts.forEach((c, i) => { if (c._pv) pivotCharts.push({ sheet: si, i, pivot: c._pv }); });
    const colW = (c) => { const o = sh.cols.get(c); return o?.hidden ? 0 : o?.w ?? sh.props.defColW ?? 64; }; const rowH = (r) => { const o = sh.rows.get(r); return o?.hidden ? 0 : o?.h ?? sh.props.defRowH ?? 20; };
    const own = quoteSheet(sh.name) + '!'; const local = (f) => (f && f.startsWith('=' + own) ? '=' + f.slice(own.length + 1) : f);
    const shp = (sh.shapes || []).map((x) => (x.kind === 'control' ? { ...x, ctl: { ...x.ctl, link: local(x.ctl.link), range: local(x.ctl.range) } } : x.textLink ? { ...x, textLink: local(x.textLink) } : x));
    const drawn = shp.filter((x) => x.kind !== 'control' && (x.kind !== 'image' || wb.media?.[x.media]));
    const cp = commentParts(sh, si + 1, persons, controlsVml(shp, colW, rowH, si + 1)); if (cp) { for (const [k, v] of Object.entries(cp.files)) put(k, v); ctypes.push(...cp.types); anyVml = true; }
    const slS = slp.sheets.get(si); const res = sheetXML(wb, sh, si, styles, ss, omitCache, { drawing: charts.length > 0 || drawn.length > 0 || !!slS, comments: !!cp, codeName: codeNames[si], extXml: slS?.ext || '' }); if (res.spill) anySpill = true; put(`xl/worksheets/sheet${si + 1}.xml`, res.xml);
    const rl = res.tables.map((t, i) => ({ id: 'rId' + (i + 1), type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/table', target: `../tables/table${t.n}.xml` }));
    for (const t of res.tables) put(`xl/tables/table${t.n}.xml`, t.xml);
    if (charts.length || drawn.length || slS) {
      const dn = ++nDrawing; rl.push({ id: 'rId' + (res.tables.length + 1), type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing', target: `../drawings/drawing${dn}.xml` });
      const imgRels = []; const byMedia = new Map();
      const addImage = (mid) => { const m = wb.media?.[mid]; if (!m) return null; if (byMedia.has(mid)) return byMedia.get(mid); let path = mediaPaths.get(mid); if (!path) { const ext = m.mime === 'image/jpeg' ? 'jpeg' : m.mime === 'image/gif' ? 'gif' : 'png'; path = `xl/media/image${mediaPaths.size + 1}.${ext}`; mediaPaths.set(mid, path); files[path] = unb64(m.data); mediaExt.add(ext); } const id = 'rId' + (charts.length + imgRels.length + 1); imgRels.push({ id, type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image', target: '../' + path.slice(3) }); byMedia.set(mid, id); return id; };
      const extra = shapeAnchors(drawn, colW, rowH, { addImage, firstId: charts.length + 1 }) + (slS ? slS.anchors(colW, rowH, charts.length + drawn.length + 100) : '');
      put(`xl/drawings/drawing${dn}.xml`, drawingXml(charts, colW, rowH, 1, extra));
      const drels = charts.map((ch, i) => { const k = ++nChart; let title; try { title = resolveChart(wb, ch).title; } catch { title = undefined; } if (CHARTEX_TYPES.has(ch.type)) { put(`xl/charts/chartEx${k}.xml`, chartExXml(wb, ch, ch.hideTitle ? '' : title)); ctypes.push([`/xl/charts/chartEx${k}.xml`, 'application/vnd.ms-office.chartex+xml']); return { id: 'rId' + (i + 1), type: 'http://schemas.microsoft.com/office/2014/relationships/chartEx', target: `../charts/chartEx${k}.xml` }; } put(`xl/charts/chart${k}.xml`, chartXml(wb, ch, ch.title == null && ch.series.length === 1 ? undefined : title)); return { id: 'rId' + (i + 1), type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart', target: `../charts/chart${k}.xml` }; });
      put(`xl/drawings/_rels/drawing${dn}.xml.rels`, relsXML([...drels, ...imgRels]));
    }
    for (const x of pp.sheetRels.get(si) || []) rl.push({ id: 'rId' + (rl.length + 1), type: x.type, target: x.target });
    if (cp) rl.push(...cp.rels);
    rl.push(...(res.linkRels || []));
    if (slS) rl.push(...slS.rels);
    if (rl.length) put(`xl/worksheets/_rels/sheet${si + 1}.xml.rels`, relsXML(rl));
  });
  put('xl/sharedStrings.xml', XML_HEAD + tag('sst', { xmlns: NS, count: sst.length, uniqueCount: sst.length }, sst.map((s) => `<si><t${/^\s|\s$|\n/.test(s) ? ' xml:space="preserve"' : ''}>${esc(s)}</t></si>`).join('')));
  put('xl/styles.xml', styles.xml);
  if (anySpill) put('xl/metadata.xml', METADATA);
  // βιβλίο
  const sheetsXml = wb.sheets.map((sh, i) => tag('sheet', { name: sh.name, sheetId: i + 1, state: sh.props.veryHidden ? 'veryHidden' : sh.hidden ? 'hidden' : null, 'r:id': 'rId' + (i + 1) })).join('');
  const names = [...wb.names.values()].filter((n) => !n.hidden || /^_xlnm\./i.test(n.name)).map((n) => tag('definedName', { name: n.name, localSheetId: n.sheet, hidden: n.hidden ? 1 : null, comment: n.comment || null }, esc(fileFormula(n.formula))));
  for (const nm of slp.names) names.push(tag('definedName', { name: nm }, '#N/A'));
  // τα αυτόματα φίλτρα χρειάζονται το κρυφό όνομα _FilterDatabase (το Excel το γράφει πάντα· το LibreOffice το απαιτεί)
  wb.sheets.forEach((sh, i) => { const af = sh.props.autoFilter; if (!af || [...wb.names.values()].some((n) => /_FilterDatabase/i.test(n.name) && n.sheet === i)) return; const q = /^[A-Za-z_\u0370-\u03ff][\w.\u0370-\u03ff]*$/.test(sh.name) ? sh.name : `'${sh.name.replace(/'/g, "''")}'`; names.push(tag('definedName', { name: '_xlnm._FilterDatabase', localSheetId: i, hidden: 1 }, esc(`${q}!$${colName(af.c1)}$${af.r1 + 1}:$${colName(af.c2)}$${af.r2 + 1}`))); });
  const active = Math.min(wb.active || 0, N - 1);
  put('xl/workbook.xml', XML_HEAD + `<workbook xmlns="${NS}" xmlns:r="${NSR}"><fileVersion appName="xl" lastEdited="7" lowestEdited="7" rupBuild="27328"/><workbookPr${wbCode ? ` codeName="${esc(wbCode)}"` : ''} defaultThemeVersion="166925"/>${wb.props.protection?.structure || wb.props.protection?.windows ? tag('workbookProtection', { ...pwAttrs(wb.props.protection.pw, 'workbook'), lockStructure: wb.props.protection.structure ? 1 : null, lockWindows: wb.props.protection.windows ? 1 : null }) : ''}<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="28800" windowHeight="15000" activeTab="${active}"/></bookViews><sheets>${sheetsXml}</sheets>${names.length ? `<definedNames>${names.join('')}</definedNames>` : ''}<calcPr calcId="191029" fullCalcOnLoad="1"${wb.props.calcMode === 'manual' ? ' calcMode="manual"' : ''}${wb.props.iterate ? ` iterate="1" iterateCount="${wb.props.maxIter}" iterateDelta="${wb.props.maxChange}"` : ''}/>${pp.wbCaches.length ? `<pivotCaches>${pp.wbCaches.map((c, i) => `<pivotCache cacheId="${c.cacheId}" r:id="rIdP${i + 1}"/>`).join('')}</pivotCaches>` : ''}${slp.wbExt ? `<extLst>${slp.wbExt}</extLst>` : ''}</workbook>`);
  const wbRels = wb.sheets.map((_, i) => ({ id: 'rId' + (i + 1), type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet', target: `worksheets/sheet${i + 1}.xml` }));
  wbRels.push({ id: 'rId' + (N + 1), type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles', target: 'styles.xml' }, { id: 'rId' + (N + 2), type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings', target: 'sharedStrings.xml' });
  if (anySpill) wbRels.push({ id: 'rId' + (N + 3), type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata', target: 'metadata.xml' });
  if (persons.size) { put('xl/persons/person.xml', personsXml(persons)); wbRels.push({ id: 'rIdPers', type: CREL.person, target: 'persons/person.xml' }); ctypes.push(['/xl/persons/person.xml', 'application/vnd.ms-excel.person+xml']); }
  if (vbaOn) { files['xl/vbaProject.bin'] = buildVbaBin(wb.vba.modules, [wbCode, ...codeNames]); wbRels.push({ id: 'rIdVba', type: 'http://schemas.microsoft.com/office/2006/relationships/vbaProject', target: 'vbaProject.bin' }); }
  pp.wbCaches.forEach((c, i) => wbRels.push({ id: `rIdP${i + 1}`, type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition', target: c.target }));
  { put('xl/theme/theme1.xml', themeXml(themeOf(wb))); wbRels.push({ id: 'rIdTheme', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme', target: 'theme/theme1.xml' }); ctypes.push(['/xl/theme/theme1.xml', 'application/vnd.openxmlformats-officedocument.theme+xml']); }
  wbRels.push(...slp.wbRels);
  { const modelPivots = []; wb.sheets.forEach((sh, si) => { for (const pv of sh.pivots || []) if (/^=?ΜΟΝΤΕΛΟ/i.test(String(pv.source || ''))) modelPivots.push({ sheet: si, pv }); });
    if (wb.queries?.length || wb.model || modelPivots.length) {
      const json = JSON.stringify({ queries: wb.queries || [], model: wb.model || null, modelPivots }).replace(/\]\]>/g, ']]]]><![CDATA[>');
      put('customXml/item1.xml', XML_HEAD + `<xls:data xmlns:xls="urn:xls:data:1"><![CDATA[${json}]]></xls:data>`);
      put('customXml/itemProps1.xml', XML_HEAD + '<ds:datastoreItem ds:itemID="{5B1E3C2A-7D4F-4E8B-9C61-0A2F3B4C5D6E}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="urn:xls:data:1"/></ds:schemaRefs></ds:datastoreItem>');
      put('customXml/_rels/item1.xml.rels', relsXML([{ id: 'rId1', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps', target: 'itemProps1.xml' }]));
      ctypes.push(['/customXml/itemProps1.xml', 'application/vnd.openxmlformats-officedocument.customXmlProperties+xml']);
      wbRels.push({ id: 'rIdXlsData', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml', target: '../customXml/item1.xml' });
    } }
  put('xl/_rels/workbook.xml.rels', relsXML(wbRels));
  const slc0 = slicersJSON(wb); const props = [slc0 && ['XLS.slicers', slc0], pivotCharts.length && ['XLS.pivotCharts', JSON.stringify(pivotCharts)], wb.props.track?.on && ['XLS.track', JSON.stringify(wb.props.track)]].filter(Boolean); const slc = props.length > 0;
  if (slc) put('docProps/custom.xml', XML_HEAD + `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">${props.map(([n, v], i) => `<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="${i + 2}" name="${n}"><vt:lpwstr>${esc(v)}</vt:lpwstr></property>`).join('')}</Properties>`);
  put('_rels/.rels', relsXML([{ id: 'rId1', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument', target: 'xl/workbook.xml' }, { id: 'rId2', type: 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties', target: 'docProps/core.xml' }, { id: 'rId3', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties', target: 'docProps/app.xml' }, ...(slc ? [{ id: 'rId4', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties', target: 'docProps/custom.xml' }] : [])]));
  const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
  put('docProps/core.xml', XML_HEAD + `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">${title ? `<dc:title>${esc(title)}</dc:title>` : ''}<dc:creator>${esc(creator)}</dc:creator><cp:lastModifiedBy>${esc(creator)}</cp:lastModifiedBy><dcterms:created xsi:type="dcterms:W3CDTF">${wb.props.created || now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified></cp:coreProperties>`);
  put('docProps/app.xml', XML_HEAD + `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>Microsoft Excel</Application><DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop><AppVersion>16.0300</AppVersion></Properties>`);
  const tableCount = Object.keys(files).filter((k) => /^xl\/tables\//.test(k)).length;
  put('[Content_Types].xml', XML_HEAD + `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${[...mediaExt].map((e) => `<Default Extension="${e}" ContentType="image/${e}"/>`).join('')}${vbaOn ? '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>' : ''}<Override PartName="/xl/workbook.xml" ContentType="${template ? (vbaOn ? 'application/vnd.ms-excel.template.macroEnabled.main+xml' : 'application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml') : vbaOn ? 'application/vnd.ms-excel.sheet.macroEnabled.main+xml' : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'}"/>${wb.sheets.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}${Array.from({ length: tableCount }, (_, i) => `<Override PartName="/xl/tables/table${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>`).join('')}${Object.keys(files).filter((k) => /^xl\/drawings\/drawing\d+\.xml$/.test(k)).map((k) => `<Override PartName="/${k}" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`).join('')}${Object.keys(files).filter((k) => /^xl\/charts\/chart\d+\.xml$/.test(k)).map((k) => `<Override PartName="/${k}" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`).join('')}<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>${anySpill ? '<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/>' : ''}<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>${pp.types.map((x) => `<Override PartName="${x.part}" ContentType="${x.type}"/>`).join('')}${ctypes.map(([pn, t]) => `<Override PartName="${pn}" ContentType="${t}"/>`).join('')}${anyVml ? '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>' : ''}${slc ? '<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>' : ''}</Types>`);
  return zipSync(files, { level: 6 });
}
const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const NSR = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const TOT_FN = { 101: 'average', 103: 'count', 102: 'countNums', 104: 'max', 105: 'min', 109: 'sum', 107: 'stdDev', 110: 'var' };
/** Στήλη πίνακα με τη συνάρτηση της γραμμής συνόλων (ώστε το Excel να την αναγνωρίζει). */
function tableColumnXml(wb, t, name, i) {
  const a = { id: i + 1, name };
  if (t.totals) { const cell = wb.sheets[t.sheet]?.cells.get(key(t.r2, t.c1 + i)); if (cell?.f != null) { const m = /^SUBTOTAL\((\d+),\[[^\]]+\]\)$/i.exec(cell.f.replace(/\s/g, '')); if (m && TOT_FN[m[1]]) a.totalsRowFunction = TOT_FN[m[1]]; else { a.totalsRowFunction = 'custom'; return tag('tableColumn', a, `<totalsRowFormula>${esc(fileFormula(cell.f))}</totalsRowFormula>`); } } else if (cell?.v != null && cell.v !== '') a.totalsRowLabel = String(cell.v); }
  return tag('tableColumn', a);
}
const relsXML = (list) => XML_HEAD + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map((r) => tag('Relationship', { Id: r.id, Type: r.type, Target: r.target, TargetMode: r.mode || null })).join('')}</Relationships>`;
const METADATA = XML_HEAD + '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>';

function colorAttr(c) { return c ? { rgb: 'FF' + c.replace('#', '').toUpperCase() } : null; }
function buildStyles(wb) {
  const fmtIds = new Map(); const fmtList = []; const builtinRev = new Map(Object.entries(BUILTIN).map(([k, v]) => [v, +k]));
  const fmtId = (code) => { if (!code || code === 'General') return 0; if (LOCAL_FMT_REV[code] != null) return LOCAL_FMT_REV[code]; if (builtinRev.has(code) && builtinRev.get(code) < 50 && ![14, 22].includes(builtinRev.get(code))) return builtinRev.get(code); if (!fmtIds.has(code)) { const id = 164 + fmtList.length; fmtIds.set(code, id); fmtList.push([id, code]); } return fmtIds.get(code); };
  const uniq = (arr, key) => { const m = new Map(); return (o) => { const k = JSON.stringify(o); if (!m.has(k)) { m.set(k, arr.length); arr.push(o); } return m.get(k); }; };
  const fonts = []; const fontId = uniq(fonts); const fills = [null, 'gray125']; const fillId = uniq(fills); fillId(null); fillId('gray125');
  // ώστε τα 0/1 να μείνουν «none»/«gray125»
  const borders = []; const borderId = uniq(borders); borderId(null);
  const base = wb.styles[0] || {};
  fontId({ name: base.font?.name || themeOf(wb).minor, size: base.font?.size || 11, ...base.font });
  const xfs = wb.styles.map((st) => {
    const f = { name: st.font?.name || base.font?.name || themeOf(wb).minor, size: st.font?.size || base.font?.size || 11, ...(st.font || {}) };
    if (!f.name) f.name = 'Calibri'; if (!f.size) f.size = 11;
    return { numFmtId: fmtId(st.numFmt), fontId: fontId(f), fillId: st.fill?.color ? fillId(st.fill.color) : 0, borderId: st.border ? borderId(st.border) : 0, align: st.align, locked: st.locked, hidden: st.hidden };
  });
  const fontXml = (f) => `<font>${f.b ? '<b/>' : ''}${f.i ? '<i/>' : ''}${f.s ? '<strike/>' : ''}${f.u ? `<u${f.u === 'double' ? ' val="double"' : ''}/>` : ''}${f.va ? `<vertAlign val="${f.va}"/>` : ''}<sz val="${f.size}"/>${f.color ? tag('color', colorAttr(f.color)) : '<color theme="1"/>'}<name val="${esc(f.name)}"/><family val="2"/>${f.name === 'Calibri' ? '<scheme val="minor"/>' : ''}</font>`;
  const fillXml = (f) => (f === null ? '<fill><patternFill patternType="none"/></fill>' : f === 'gray125' ? '<fill><patternFill patternType="gray125"/></fill>' : `<fill><patternFill patternType="solid">${tag('fgColor', colorAttr(f))}<bgColor indexed="64"/></patternFill></fill>`);
  const side = (n, s) => (s ? `<${n} style="${s.style}">${tag('color', colorAttr(s.color || '#000000'))}</${n}>` : `<${n}/>`);
  const borderXml = (b) => (b ? `<border>${side('left', b.l)}${side('right', b.r)}${side('top', b.t)}${side('bottom', b.b)}<diagonal/></border>` : '<border><left/><right/><top/><bottom/><diagonal/></border>');
  const xfXml = (x) => { const al = x.align; const alXml = al ? tag('alignment', { horizontal: al.h, vertical: al.v, wrapText: al.wrap ? 1 : null, indent: al.indent || null, textRotation: al.rotate || null, shrinkToFit: al.shrink ? 1 : null }) : ''; const pr = x.locked === false || x.hidden ? tag('protection', { locked: x.locked === false ? 0 : null, hidden: x.hidden ? 1 : null }) : ''; return `<xf numFmtId="${x.numFmtId}" fontId="${x.fontId}" fillId="${x.fillId}" borderId="${x.borderId}" xfId="0"${x.numFmtId ? ' applyNumberFormat="1"' : ''}${x.fontId ? ' applyFont="1"' : ''}${x.fillId ? ' applyFill="1"' : ''}${x.borderId ? ' applyBorder="1"' : ''}${al ? ' applyAlignment="1"' : ''}${pr ? ' applyProtection="1"' : ''}${alXml || pr ? '>' + alXml + pr + '</xf>' : '/>'}`; };
  // μορφές της μορφοποίησης υπό όρους (πριν από τις numFmts, ώστε να καταχωριστούν οι κωδικοί τους)
  const dxfIds = new Map(); const dxfs = [];
  for (const sh of wb.sheets) for (const r of sh.cf || []) if (r.style && !['colorScale', 'dataBar', 'iconSet'].includes(r.type)) { dxfIds.set(r, dxfs.length); dxfs.push(dxfXml(r.style, colorAttr, fmtId)); }
  const xml = XML_HEAD + `<styleSheet xmlns="${NS}">${fmtList.length ? `<numFmts count="${fmtList.length}">${fmtList.map(([id, c]) => tag('numFmt', { numFmtId: id, formatCode: c })).join('')}</numFmts>` : ''}<fonts count="${fonts.length}">${fonts.map(fontXml).join('')}</fonts><fills count="${fills.length}">${fills.map(fillXml).join('')}</fills><borders count="${borders.length}">${borders.map(borderXml).join('')}</borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${xfs.length}">${xfs.map(xfXml).join('')}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>${dxfs.length ? `<dxfs count="${dxfs.length}">${dxfs.join('')}</dxfs>` : '<dxfs count="0"/>'}<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/></styleSheet>`;
  return { xml, dxfIdOf: (r) => dxfIds.get(r) ?? null, fmtIdOf: (code) => { if (!code) return null; const had = fmtList.length; const id = fmtId(code); if (fmtList.length > had) { fmtList.pop(); fmtIds.delete(code); return null; } return id; } };
}
function cellValueXML(v) {
  if (v == null) return { t: null, v: null };
  if (typeof v === 'number') return { t: null, v: Number.isFinite(v) ? String(v) : null };
  if (typeof v === 'boolean') return { t: 'b', v: v ? '1' : '0' };
  if (isErr(v)) return { t: 'e', v: v.code };
  return { t: 'str', v: String(v) };
}
function sheetXML(wb, sh, si, styles, ss, omitCache = false, opts = {}) {
  const rowsMap = new Map(); // r → [[c, xml]]
  const add = (r, c, xml) => { let l = rowsMap.get(r); if (!l) rowsMap.set(r, (l = [])); l.push([c, xml]); };
  let spill = false; const written = new Set();
  const dtHeads = new Map(); for (const t of sh.props.dataTables || []) { const two = !!(t.row && t.col); const a = (x) => x.replace(/\$/g, ''); dtHeads.set(key(t.r1 + 1, t.c1 + 1), `<f t="dataTable" ref="${colName(t.c1 + 1)}${t.r1 + 2}:${colName(t.c2)}${t.r2 + 1}" dt2D="${two ? 1 : 0}" dtr="${!two && t.row ? 1 : 0}" r1="${a(two ? t.row : t.row || t.col)}"${two ? ` r2="${a(t.col)}"` : ''}/>`); }
  for (const [k, cell] of sh.cells) {
    const r = keyRow(k); const c = keyCol(k); const ref = colName(c) + (r + 1); const s = cell.s || null;
    if (cell.f != null) {
      let v = cell.v; let arrAttr = null;
      const ext = sh.spills.get(k);
      if (isArr(v) || (ext && !ext.blocked)) { spill = true; const e = ext || { rows: v.rows, cols: v.cols }; arrAttr = colName(c) + (r + 1) + ':' + colName(c + e.cols - 1) + (r + e.rows); v = isArr(v) ? v.get(0, 0) : v; }
      if (cell.keepCached) v = cell.cached;
      const cv = omitCache ? { t: null, v: null } : cellValueXML(v);
      const tb = cell.f.includes('[') ? wb.tables.find((t) => t.sheet === si && r >= t.r1 && r <= t.r2 && c >= t.c1 && c <= t.c2) : null;
      const f = esc(fileFormula(qualifyStructRefs(cell.f, tb?.name)));
      add(r, c, `<c r="${ref}"${s ? ` s="${s}"` : ''}${cv.t ? ` t="${cv.t}"` : ''}${arrAttr ? ' cm="1"' : ''}>${arrAttr ? `<f t="array" ref="${arrAttr}">${f}</f>` : `<f>${f}</f>`}${cv.v != null ? `<v>${esc(cv.v)}</v>` : ''}</c>`);
      written.add(k);
      continue;
    }
    const v = cell.v;
    const dth = cell.dt && dtHeads.get(k);
    if (dth) { const cv = v == null ? { t: null, v: null } : typeof v === 'string' ? { t: 'str', v } : cellValueXML(v); add(r, c, `<c r="${ref}"${s ? ` s="${s}"` : ''}${cv.t ? ` t="${cv.t}"` : ''}>${dth}${cv.v != null ? `<v>${esc(cv.v)}</v>` : ''}</c>`); written.add(k); continue; }
    if (v == null || v === '') { if (s) add(r, c, `<c r="${ref}" s="${s}"/>`); continue; }
    if (typeof v === 'string') add(r, c, `<c r="${ref}"${s ? ` s="${s}"` : ''} t="s"><v>${ss(v)}</v></c>`);
    else { const cv = cellValueXML(v); add(r, c, `<c r="${ref}"${s ? ` s="${s}"` : ''}${cv.t ? ` t="${cv.t === 'str' ? 'str' : cv.t}"` : ''}><v>${esc(cv.v)}</v></c>`); }
    written.add(k);
  }
  // τιμές χυμένων κελιών (το Excel τις αποθηκεύει)
  for (const [k, anchor] of sh.spill) { if (written.has(k) || omitCache) continue; const a = sh.cells.get(anchor); if (!a || !isArr(a.v)) continue; const r = keyRow(k); const c = keyCol(k); const v = a.v.get(r - keyRow(anchor), c - keyCol(anchor)); const cv = cellValueXML(typeof v === 'string' ? v : v); if (cv.v == null && typeof v !== 'string') continue; const st = sh.cells.get(k)?.s; add(r, c, typeof v === 'string' ? `<c r="${colName(c)}${r + 1}"${st ? ` s="${st}"` : ''} t="str"><v>${esc(v)}</v></c>` : `<c r="${colName(c)}${r + 1}"${st ? ` s="${st}"` : ''}${cv.t ? ` t="${cv.t}"` : ''}><v>${esc(cv.v)}</v></c>`); }
  for (const [r, ro] of sh.rows) if (!rowsMap.has(r) && (ro.h != null || ro.hidden || ro.s || ro.level || ro.collapsed)) rowsMap.set(r, []);
  const rowsXml = [...rowsMap.keys()].sort((a, b) => a - b).map((r) => { const ro = sh.rows.get(r) || {}; const cells = rowsMap.get(r).sort((a, b) => a[0] - b[0]).map((x) => x[1]).join(''); const attrs = { r: r + 1, s: ro.s || null, customFormat: ro.s ? 1 : null, ht: ro.h != null ? pxToPt(ro.h) : null, customHeight: ro.h != null ? 1 : null, hidden: ro.hidden ? 1 : null, outlineLevel: ro.level || null, collapsed: ro.collapsed ? 1 : null }; return tag('row', attrs, cells || null); }).join('');
  // στήλες: συνεχόμενες ίδιες ομαδοποιούνται
  const colKeys = [...sh.cols.keys()].sort((a, b) => a - b); const colsXml = []; let i = 0;
  while (i < colKeys.length) { const c0 = colKeys[i]; const o = sh.cols.get(c0); const sig = JSON.stringify(o); let j = i; while (j + 1 < colKeys.length && colKeys[j + 1] === colKeys[j] + 1 && JSON.stringify(sh.cols.get(colKeys[j + 1])) === sig) j++; const w = o.w != null ? o.w : sh.props.defColW || 64; colsXml.push(tag('col', { min: c0 + 1, max: colKeys[j] + 1, width: pxToColWidth(w), style: o.s || null, hidden: o.hidden ? 1 : null, customWidth: o.w != null ? 1 : null, outlineLevel: o.level || null, collapsed: o.collapsed ? 1 : null })); i = j + 1; }
  const u = sh.usedRange(); const dim = u ? `${colName(u.c1)}${u.r1 + 1}:${colName(u.c2)}${u.r2 + 1}` : 'A1';
  const fz = sh.props.freeze; const act = sh.props.active || { r: 0, c: 0 };
  let pane = '';
  if (fz && (fz.r || fz.c)) { const tl = colName(fz.c) + (fz.r + 1); const ap = fz.r && fz.c ? 'bottomRight' : fz.r ? 'bottomLeft' : 'topRight'; pane = tag('pane', { xSplit: fz.c || null, ySplit: fz.r || null, topLeftCell: tl, activePane: ap, state: 'frozen' }) + tag('selection', { pane: ap, activeCell: colName(act.c) + (act.r + 1), sqref: colName(act.c) + (act.r + 1) }); }
  else pane = tag('selection', { activeCell: colName(act.c) + (act.r + 1), sqref: colName(act.c) + (act.r + 1) });
  const view = tag('sheetView', { tabSelected: si === (wb.active || 0) ? 1 : null, showGridLines: sh.props.showGrid === false ? 0 : null, showRowColHeaders: sh.props.showHead === false ? 0 : null, zoomScale: sh.props.zoom && sh.props.zoom !== 1 ? Math.round(sh.props.zoom * 100) : null, rightToLeft: sh.props.rtl ? 1 : null, workbookViewId: 0 }, pane);
  const merges = sh.merges.length ? `<mergeCells count="${sh.merges.length}">${sh.merges.map((m) => `<mergeCell ref="${colName(m.c1)}${m.r1 + 1}:${colName(m.c2)}${m.r2 + 1}"/>`).join('')}</mergeCells>` : '';
  const P = sh.props.protection; let prot = '';
  if (P?.on) { const al = { ...defaultAllow(), ...(P.allow || {}) }; const a = { ...pwAttrs(P.pw), sheet: 1 };
    for (const [k] of ALLOW) { const xn = XML_PROT[k] || k; const flag = !al[k]; if (flag !== !NOFLAG.has(xn)) a[xn] = flag ? 1 : 0; }
    prot = tag('sheetProtection', a); }
  const af = sh.props.autoFilter ? afXml(sh.props.autoFilter) : '';
  // πίνακες αυτού του φύλλου
  const tables = []; let tn = 0;
  wb.tables.forEach((t, ti) => { if (t.sheet !== si) return; tn++; const n = ti + 1; const ref = `${colName(t.c1)}${t.r1 + 1}:${colName(t.c2)}${t.r2 + 1}`; tables.push({ n, xml: XML_HEAD + tag('table', { xmlns: NS, id: n, name: t.name, displayName: t.name, ref, headerRowCount: t.header === false ? 0 : null, totalsRowCount: t.totals ? 1 : null }, (t.header !== false && t.filter !== false ? afXml({ r1: t.r1, c1: t.c1, r2: t.totals ? t.r2 - 1 : t.r2, c2: t.c2, cols: t.filterCols || {} }) : '') + tag('tableColumns', { count: t.columns.length }, t.columns.map((c, i) => tableColumnXml(wb, t, c, i)).join('')) + tag('tableStyleInfo', { name: t.style || 'TableStyleMedium2', showFirstColumn: t.firstCol ? 1 : 0, showLastColumn: t.lastCol ? 1 : 0, showRowStripes: t.rowStripes === false ? 0 : 1, showColumnStripes: t.colStripes ? 1 : 0 })) }); });
  const exts = (sh.cf?.length ? cfExtXml(sh) : '') + sparklineExt(sh) + (opts.extXml || ''); const extXml = exts ? `<extLst>${exts}</extLst>` : '';
  const tparts = tables.length ? `<tableParts count="${tables.length}">${tables.map((_, i) => `<tablePart r:id="rId${i + 1}"/>`).join('')}</tableParts>` : '';
  const pg = pageXml(sh);
  const olPr = sh.props.summaryBelow === false || sh.props.summaryRight === false ? tag('outlinePr', { summaryBelow: sh.props.summaryBelow === false ? 0 : null, summaryRight: sh.props.summaryRight === false ? 0 : null }) : '';
  let olR = 0; let olC = 0; for (const o of sh.rows.values()) if (o.level > olR) olR = o.level; for (const o of sh.cols.values()) if (o.level > olC) olC = o.level;
  const scen = scenariosXml(sh);
  // σύνδεσμοι: εξωτερικοί με σχέση (rIdHl…), εσωτερικοί με location
  const links = { xml: '', rels: [] };
  if (sh.props.links?.length) {
    links.xml = `<hyperlinks>${sh.props.links.map((l, i) => { const ref = `${colName(l.c)}${l.r + 1}`; if (String(l.target).startsWith('#')) return tag('hyperlink', { ref, location: l.target.slice(1), display: l.text || null }); const id = `rIdHl${i + 1}`; links.rels.push({ id, type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink', target: l.target, mode: 'External' }); return tag('hyperlink', { ref, 'r:id': id, display: l.text || null }); }).join('')}</hyperlinks>`;
  }
  const xml = XML_HEAD + `<worksheet xmlns="${NS}" xmlns:r="${NSR}">${sh.props.tabColor || pg.pr || opts.codeName || olPr ? `<sheetPr${opts.codeName ? ` codeName="${esc(opts.codeName)}"` : ''}>${sh.props.tabColor ? tag('tabColor', colorAttr(sh.props.tabColor)) : ''}${olPr}${pg.pr}</sheetPr>` : ''}<dimension ref="${dim}"/><sheetViews>${view}</sheetViews><sheetFormatPr defaultRowHeight="${sh.props.defRowH ? pxToPt(sh.props.defRowH) : 15}"${sh.props.defColW ? ` defaultColWidth="${pxToColWidth(sh.props.defColW)}"` : ''}${olR ? ` outlineLevelRow="${olR}"` : ''}${olC ? ` outlineLevelCol="${olC}"` : ''}/>${colsXml.length ? `<cols>${colsXml.join('')}</cols>` : ''}<sheetData>${rowsXml}</sheetData>${prot}${scen}${af}${merges}${sh.cf?.length ? cfXml(sh, styles.dxfIdOf, fileFormula, colorAttr) : ''}${sh.validations?.length ? dvXml(sh, fileFormula) : ''}${links.xml}${pg.tail}${opts.drawing ? `<drawing r:id="rId${tables.length + 1}"/>` : ''}${opts.comments ? '<legacyDrawing r:id="rIdVml"/>' : ''}${tparts}${extXml}</worksheet>`;
  void tn; void MAX_ROWS; void colIndex;
  return { xml, spill, tables, linkRels: links.rels };
}
