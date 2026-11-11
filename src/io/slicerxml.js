// Αναλυτές (slicers) συμβατοί με το Excel 2010+/2013+: slicerCache (βιβλίο), slicer (φύλλο), sle:slicer στο σχέδιο,
// ονόματα Slicer_…, επεκτάσεις x14/x15. Τα χρονολόγια μένουν στην ιδιότητα XLS.slicers (το Excel τα γράφει αλλιώς).
import { tag, esc, XML_HEAD, kids, kid, find, parseXML } from './xml.js';
import { anchorXml } from './chartxml.js';

const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const X15 = 'http://schemas.microsoft.com/office/spreadsheetml/2010/11/main';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
export const SLICER_REL = { cache: 'http://schemas.microsoft.com/office/2007/relationships/slicerCache', slicer: 'http://schemas.microsoft.com/office/2007/relationships/slicer' };
const CT = { cache: 'application/vnd.ms-excel.slicerCache+xml', slicer: 'application/vnd.ms-excel.slicer+xml' };
const nameSafe = (s) => String(s).replace(/[^\p{L}\p{N}_]/gu, '_').replace(/^(\d)/, '_$1') || 'Field';

/**
 * Σχέδιο εγγραφής. tableIdOf(name) → id πίνακα (1…), tableColOf(table, field) → id στήλης (1…), pivotInfo: Map από writePivotParts.
 * Επιστρέφει { files, types, wbRels, wbExt, names, sheets: Map(si → { rels, ext, anchors(colW,rowH,firstId) }) }.
 */
export function planSlicers(wb, { tableIdOf, tableColOf, pivotInfo }) {
  const files = {}; const types = []; const wbRels = []; const names = []; const sheets = new Map();
  const pivCaches = []; const tblCaches = []; const usedCache = new Set(); const usedName = new Set(); let nc = 0; let ns = 0;
  const uniq = (set, base) => { let n = base; let i = 2; while (set.has(n.toLowerCase())) n = base + i++; set.add(n.toLowerCase()); return n; };
  for (const n of wb.names.values()) usedCache.add(n.name.toLowerCase());
  wb.sheets.forEach((sh, si) => {
    const list = (sh.slicers || []).filter((x) => x.kind === 'pivot' || x.kind === 'table'); if (!list.length) return;
    const parts = { pivot: [], table: [] };
    for (const x of list) {
      let cacheXml;
      const cacheName = uniq(usedCache, 'Slicer_' + nameSafe(x.field));
      if (x.kind === 'pivot') {
        const info = pivotInfo?.get(x.pivot); const items = info?.items.get(x.field); if (!info || !items) continue;
        cacheXml = tag('slicerCacheDefinition', { xmlns: X14, 'xmlns:mc': MC, 'mc:Ignorable': 'x', 'xmlns:x': NS, name: cacheName, sourceName: x.field },
          `<pivotTables>${tag('pivotTable', { tabId: info.tabId, name: info.name })}</pivotTables><data>${tag('tabular', { pivotCacheId: info.cacheId, sortOrder: x.sort === 'desc' ? 'descending' : null }, `<items count="${items.length}">${items.map((it) => tag('i', { x: it.x, s: it.s ? 1 : null })).join('')}</items>`)}</data>`);
      } else {
        const tid = tableIdOf(x.table); const col = tid ? tableColOf(x.table, x.field) : 0; if (!tid || !col) continue;
        cacheXml = tag('slicerCacheDefinition', { xmlns: X14, 'xmlns:mc': MC, 'mc:Ignorable': 'x', 'xmlns:x': NS, 'xmlns:x15': X15, name: cacheName, sourceName: x.field },
          `<extLst><x:ext uri="{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}" xmlns:x15="${X15}">${tag('x15:tableSlicerCache', { tableId: tid, column: col, sortOrder: x.sort === 'desc' ? 'descending' : null })}</x:ext></extLst>`);
      }
      nc++; const path = `xl/slicerCaches/slicerCache${nc}.xml`; files[path] = XML_HEAD + cacheXml; types.push(['/' + path, CT.cache]);
      const rid = 'rIdSC' + nc; wbRels.push({ id: rid, type: SLICER_REL.cache, target: `slicerCaches/slicerCache${nc}.xml` });
      (x.kind === 'pivot' ? pivCaches : tblCaches).push(rid); names.push(cacheName);
      const sName = uniq(usedName, x.caption || x.field);
      parts[x.kind].push({ x, sName, cacheName });
    }
    const rels = []; let ext = ''; const anchors = [];
    for (const kind of ['pivot', 'table']) {
      if (!parts[kind].length) continue; ns++; const path = `xl/slicers/slicer${ns}.xml`; const rid = 'rIdSlc' + ns;
      files[path] = XML_HEAD + tag('slicers', { xmlns: X14, 'xmlns:mc': MC, 'mc:Ignorable': 'x', 'xmlns:x': NS },
        parts[kind].map((p) => tag('slicer', { name: p.sName, cache: p.cacheName, caption: p.x.caption || p.x.field, columnCount: p.x.cols > 1 ? p.x.cols : null, rowHeight: 241300 })).join(''));
      types.push(['/' + path, CT.slicer]); rels.push({ id: rid, type: SLICER_REL.slicer, target: `../slicers/slicer${ns}.xml` });
      ext += kind === 'pivot' ? `<ext uri="{A8765BA9-456A-4dab-B4F3-ACF838C121DE}" xmlns:x14="${X14}"><x14:slicerList><x14:slicer r:id="${rid}"/></x14:slicerList></ext>`
        : `<ext uri="{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}" xmlns:x15="${X15}"><x14:slicerList xmlns:x14="${X14}"><x14:slicer r:id="${rid}"/></x14:slicerList></ext>`;
      for (const p of parts[kind]) anchors.push({ ...p, kind });
    }
    sheets.set(si, { rels, ext, anchors: (colW, rowH, firstId) => anchors.map((p, i) => slicerAnchor(p, colW, rowH, firstId + i)).join('') });
  });
  let wbExt = '';
  if (pivCaches.length) wbExt += `<ext uri="{BBE1A952-AA13-448e-AADC-164F8A28A991}" xmlns:x14="${X14}"><x14:slicerCaches>${pivCaches.map((r) => `<x14:slicerCache r:id="${r}"/>`).join('')}</x14:slicerCaches></ext>`;
  if (tblCaches.length) wbExt += `<ext uri="{46BE6895-7355-4a93-B00E-2C351335B9C9}" xmlns:x15="${X15}"><x15:slicerCaches xmlns:x14="${X14}">${tblCaches.map((r) => `<x14:slicerCache r:id="${r}"/>`).join('')}</x15:slicerCaches></ext>`;
  return { files, types, wbRels, wbExt, names, sheets };
}
function slicerAnchor(p, colW, rowH, id) {
  const pos = anchorXml(p.x, colW, rowH); const req = p.kind === 'table' ? ['sle15', 'http://schemas.microsoft.com/office/drawing/2012/slicer'] : ['a14', 'http://schemas.microsoft.com/office/drawing/2010/main'];
  const frame = `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${id}" name="${esc(p.sName)}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/drawing/2010/slicer"><sle:slicer xmlns:sle="http://schemas.microsoft.com/office/drawing/2010/slicer" name="${esc(p.sName)}"/></a:graphicData></a:graphic></xdr:graphicFrame>`;
  const fb = `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="0" name=""/><xdr:cNvSpPr><a:spLocks noTextEdit="1"/></xdr:cNvSpPr></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${Math.round(p.x.w * 9525)}" cy="${Math.round(p.x.h * 9525)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:prstClr val="white"/></a:solidFill><a:ln w="1"><a:solidFill><a:prstClr val="green"/></a:solidFill></a:ln></xdr:spPr><xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip"/><a:lstStyle/><a:p><a:r><a:rPr lang="el-GR" sz="1100"/><a:t>Αυτό το σχήμα αντιπροσωπεύει έναν αναλυτή. Οι αναλυτές υποστηρίζονται στο Excel 2010 και νεότερες εκδόσεις.</a:t></a:r></a:p></xdr:txBody></xdr:sp>`;
  return `<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice xmlns:${req[0]}="${req[1]}" Requires="${req[0]}"><xdr:twoCellAnchor editAs="oneCell">${pos}${frame}<xdr:clientData/></xdr:twoCellAnchor></mc:Choice><mc:Fallback><xdr:twoCellAnchor editAs="oneCell">${pos}${fb}<xdr:clientData/></xdr:twoCellAnchor></mc:Fallback></mc:AlternateContent>`;
}

/* ---------- ανάγνωση (αρχεία του Excel) ---------- */
/** Κρυφές μνήμες αναλυτών: Map(όνομα → { field, pivotName?, tableId?, column? }) */
export function readSlicerCaches(get, wbRels) {
  const out = new Map();
  for (const r of Object.values(wbRels)) {
    if (!/slicerCache$/.test(r.type)) continue; const xml = get(r.target); if (!xml) continue; const d = parseXML(xml);
    const pt = find(d, 'pivotTable'); const tsc = find(d, 'tableSlicerCache');
    out.set(d.a.name, { field: d.a.sourceName, pivotName: pt?.a.name || null, tableId: tsc ? +tsc.a.tableId : null, column: tsc ? +tsc.a.column : null, desc: (find(d, 'tabular')?.a.sortOrder || tsc?.a.sortOrder) === 'descending' });
  }
  return out;
}
/** Αναλυτές ενός φύλλου: [{ name, cache, caption, cols }] */
export function readSlicerPart(xml) { return kids(parseXML(xml), 'slicer').map((s) => ({ name: s.a.name, cache: s.a.cache, caption: s.a.caption, cols: +s.a.columnCount || 1 })); }
/** Θέσεις αναλυτών στο σχέδιο: Map(όνομα → στοιχείο anchor) */
export function slicerAnchors(drawing) {
  const m = new Map();
  for (const ac of drawing.c.filter((x) => typeof x === 'object' && /AlternateContent$/.test(x.n))) {
    const ch = kid(ac, 'Choice'); const anc = ch && ch.c.find((x) => typeof x === 'object' && /Anchor$/.test(x.n)); const sl = anc && find(anc, 'slicer');
    if (sl?.a.name) m.set(sl.a.name, anc);
  }
  return m;
}
export { kid };
