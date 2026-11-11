// Γραφήματα και γραφήματα σε κελιά σε OOXML (.xlsx): DrawingML chart (c:), σχέδιο (xdr:) και επέκταση x14 για sparklines.
import { kids, kid, text, find, tag, esc, XML_HEAD } from './xml.js';
import { colName, parseRange } from '../engine/address.js';
import { readRef } from '../charts/model.js';
import { isPie, isXY, PALETTES } from '../charts/render.js';

const EMU = 9525; // EMU ανά pixel (96 dpi)
const NS_C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'; const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const NS_XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'; const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const fref = (f) => String(f || '').replace(/^=/, '');
const hex = (c) => String(c || '').replace('#', '').toUpperCase();

/* ======================= Εγγραφή ======================= */
/** Θέση γωνιών σε κελιά (για το twoCellAnchor). colW(c)/rowH(r) σε px. */
function anchorXml(ch, colW, rowH) {
  const from = { c: ch.anchor.c, r: ch.anchor.r, dx: Math.round(ch.anchor.dx || 0), dy: Math.round(ch.anchor.dy || 0) };
  let c = from.c; let x = from.dx + ch.w; while (x > colW(c) && c < 16383) { x -= colW(c); c++; }
  let r = from.r; let y = from.dy + ch.h; while (y > rowH(r) && r < 1048575) { y -= rowH(r); r++; }
  const pt = (n, cc, off, rr, offr) => `<xdr:${n}><xdr:col>${cc}</xdr:col><xdr:colOff>${Math.round(off * EMU)}</xdr:colOff><xdr:row>${rr}</xdr:row><xdr:rowOff>${Math.round(offr * EMU)}</xdr:rowOff></xdr:${n}>`;
  return pt('from', from.c, from.dx, from.r, from.dy) + pt('to', c, x, r, y);
}
export function drawingXml(charts, colW, rowH, firstRid = 1, extra = '') {
  return XML_HEAD + `<xdr:wsDr xmlns:xdr="${NS_XDR}" xmlns:a="${NS_A}">${charts.map((ch, i) => `<xdr:twoCellAnchor editAs="oneCell">${anchorXml(ch, colW, rowH)}<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${i + 2}" name="${esc('Γράφημα ' + (i + 1))}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${NS_C}"><c:chart xmlns:c="${NS_C}" xmlns:r="${NS_R}" r:id="rId${firstRid + i}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`).join('')}${extra}</xdr:wsDr>`;
}
const rich = (t, size = 1400, b = true) => `<c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${size}" b="${b ? 1 : 0}"/></a:pPr><a:r><a:rPr lang="el-GR" sz="${size}" b="${b ? 1 : 0}"/><a:t>${esc(t)}</a:t></a:r></a:p></c:rich></c:tx>`;
const titleXml = (t, size) => (t ? `<c:title>${rich(t, size)}<c:overlay val="0"/></c:title>` : '');
/** Τιμές για την κρυφή μνήμη (ώστε προγράμματα που δεν υπολογίζουν να δείχνουν το γράφημα). */
function cache(wb, ref, num) {
  const r = readRef(wb, ref); const vals = r.vals;
  if (num) return `<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${vals.length}"/>${vals.map((v, i) => (typeof v === 'number' ? `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>` : '')).join('')}</c:numCache>`;
  return `<c:strCache><c:ptCount val="${vals.length}"/>${vals.map((v, i) => (v == null ? '' : `<c:pt idx="${i}"><c:v>${esc(v)}</c:v></c:pt>`)).join('')}</c:strCache>`;
}
const numericRef = (wb, ref) => readRef(wb, ref).vals.every((v) => v == null || typeof v === 'number');
function dataRef(wb, el, ref, forceNum) {
  if (!ref) return '';
  if (!String(ref).startsWith('=')) return `<c:${el}><c:strLit><c:ptCount val="1"/><c:pt idx="0"><c:v>${esc(ref)}</c:v></c:pt></c:strLit></c:${el}>`;
  const num = forceNum || numericRef(wb, ref);
  return `<c:${el}>${num ? `<c:numRef><c:f>${esc(fref(ref))}</c:f>${cache(wb, ref, true)}</c:numRef>` : `<c:strRef><c:f>${esc(fref(ref))}</c:f>${cache(wb, ref, false)}</c:strRef>`}</c:${el}>`;
}
function serXml(wb, ch, s, i, kind) {
  const pal = PALETTES[ch.opts?.palette] || PALETTES.office;
  const tx = s.name == null ? '' : String(s.name).startsWith('=') ? `<c:tx><c:strRef><c:f>${esc(fref(s.name))}</c:f>${cache(wb, s.name, false)}</c:strRef></c:tx>` : `<c:tx><c:v>${esc(s.name)}</c:v></c:tx>`;
  const col = hex(s.color || pal[i % pal.length]); // πάντα ρητό χρώμα: χωρίς θέμα, άλλα προγράμματα δείχνουν κενές σειρές
  const sp = kind === 'line' || kind === 'scatterLines' || kind === 'radar' ? (col ? `<c:spPr><a:ln w="28575" cap="rnd"><a:solidFill><a:srgbClr val="${col}"/></a:solidFill><a:round/></a:ln></c:spPr>` : '')
    : kind === 'scatter' ? `<c:spPr><a:ln w="25400"><a:noFill/></a:ln></c:spPr>` : col ? `<c:spPr><a:solidFill><a:srgbClr val="${col}"/></a:solidFill></c:spPr>` : '';
  const marker = kind === 'line' ? `<c:marker><c:symbol val="${ch.type === 'lineMarkers' || s.markers ? 'circle' : 'none'}"/>${ch.type === 'lineMarkers' || s.markers ? '<c:size val="5"/>' : ''}</c:marker>` : kind === 'scatter' || kind === 'scatterLines' ? '<c:marker><c:symbol val="circle"/><c:size val="5"/></c:marker>' : kind === 'radar' ? `<c:marker><c:symbol val="none"/></c:marker>` : '';
  const dPt = kind === 'pie' ? readRef(wb, s.val).vals.map((_, k) => `<c:dPt><c:idx val="${k}"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr val="${hex(s.pointColors?.[k] || pal[k % pal.length])}"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln></c:spPr></c:dPt>`).join('') : '';
  const mk = (sym) => `<c:marker><c:symbol val="${sym}"/>${sym === 'none' ? '' : `<c:size val="5"/><c:spPr><a:solidFill><a:srgbClr val="${col}"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="${col}"/></a:solidFill></a:ln></c:spPr>`}</c:marker>`;
  const head = `<c:idx val="${i}"/><c:order val="${i}"/>${tx}${kind === 'pie' ? '' : sp}${kind === 'line' ? mk(ch.type === 'lineMarkers' || s.markers ? 'circle' : 'none') : kind === 'scatter' || kind === 'scatterLines' ? mk('circle') : kind === 'radar' ? mk('none') : ''}`;
  if (kind === 'scatter' || kind === 'scatterLines' || kind === 'bubble') return `<c:ser>${head}${dataRef(wb, 'xVal', s.x || s.cat)}${dataRef(wb, 'yVal', s.val, true)}${kind === 'bubble' ? dataRef(wb, 'bubbleSize', s.size || s.val, true) + '<c:bubble3D val="0"/>' : '<c:smooth val="0"/>'}</c:ser>`;
  return `<c:ser>${head}${kind === 'bar' ? '<c:invertIfNegative val="0"/>' : ''}${dPt}${dataRef(wb, 'cat', s.cat)}${dataRef(wb, 'val', s.val, true)}${kind === 'line' ? '<c:smooth val="0"/>' : ''}</c:ser>`;
}
function dLbls(o, pie) {
  if (pie ? o.labels === false : !o.labels) return '';
  const pct = pie && o.labels !== 'value';
  return `<c:dLbls><c:showLegendKey val="0"/><c:showVal val="${pct ? 0 : 1}"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="${pct ? 1 : 0}"/><c:showBubbleSize val="0"/></c:dLbls>`;
}
function axes(o, { catId, valId, bar, xy, sec, delCat }) {
  const t = (x) => (x ? `<c:title>${rich(x, 1000, true)}<c:overlay val="0"/></c:title>` : '');
  const catAx = xy
    ? `<c:valAx><c:axId val="${catId}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/>${o.xgrid ? '<c:majorGridlines/>' : ''}${t(o.xTitle)}<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="${valId}"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/></c:valAx>`
    : `<c:catAx><c:axId val="${catId}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="${delCat ? 1 : 0}"/><c:axPos val="${bar ? 'l' : 'b'}"/>${delCat ? '' : t(o.xTitle)}<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="${valId}"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>`;
  const valAx = `<c:valAx><c:axId val="${valId}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${sec ? 'r' : bar ? 'b' : 'l'}"/>${o.grid !== false && !sec ? '<c:majorGridlines/>' : ''}${t(sec ? o.y2Title : o.yTitle)}<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="${catId}"/><c:crosses val="${sec ? 'max' : 'autoZero'}"/><c:crossBetween val="between"/></c:valAx>`;
  return catAx + valAx;
}
export function chartXml(wb, ch, resolvedTitle) {
  const t = ch.type; const o = ch.opts || {}; const S = ch.series || [];
  const grouping = /Percent$/.test(t) ? 'percentStacked' : /Stacked$/.test(t) ? 'stacked' : null;
  const ids = ['111111111', '222222222', '333333333', '444444444'];
  let plot = '';
  if (t.startsWith('col') || t.startsWith('bar')) {
    plot = `<c:barChart><c:barDir val="${t.startsWith('bar') ? 'bar' : 'col'}"/><c:grouping val="${grouping || 'clustered'}"/><c:varyColors val="0"/>${S.map((s, i) => serXml(wb, ch, s, i, 'bar')).join('')}${dLbls(o)}<c:gapWidth val="${grouping ? 150 : 219}"/>${grouping ? '<c:overlap val="100"/>' : '<c:overlap val="-27"/>'}<c:axId val="${ids[0]}"/><c:axId val="${ids[1]}"/></c:barChart>` + axes(o, { catId: ids[0], valId: ids[1], bar: t.startsWith('bar') });
  } else if (t.startsWith('line')) {
    plot = `<c:lineChart><c:grouping val="${t === 'lineStacked' ? 'stacked' : 'standard'}"/><c:varyColors val="0"/>${S.map((s, i) => serXml(wb, ch, s, i, 'line')).join('')}${dLbls(o)}<c:marker val="1"/><c:axId val="${ids[0]}"/><c:axId val="${ids[1]}"/></c:lineChart>` + axes(o, { catId: ids[0], valId: ids[1] });
  } else if (t.startsWith('area')) {
    plot = `<c:areaChart><c:grouping val="${t === 'areaStacked' ? 'stacked' : 'standard'}"/><c:varyColors val="0"/>${S.map((s, i) => serXml(wb, ch, s, i, 'area')).join('')}${dLbls(o)}<c:axId val="${ids[0]}"/><c:axId val="${ids[1]}"/></c:areaChart>` + axes(o, { catId: ids[0], valId: ids[1] });
  } else if (isPie(t)) {
    const s = S.slice(0, 1).map((x, i) => serXml(wb, ch, x, i, 'pie')).join('');
    plot = t === 'pie' ? `<c:pieChart><c:varyColors val="1"/>${s}${dLbls(o, true)}<c:firstSliceAng val="0"/></c:pieChart>` : `<c:doughnutChart><c:varyColors val="1"/>${s}${dLbls(o, true)}<c:firstSliceAng val="0"/><c:holeSize val="55"/></c:doughnutChart>`;
  } else if (t === 'bubble') {
    plot = `<c:bubbleChart><c:varyColors val="0"/>${S.map((s, i) => serXml(wb, ch, s, i, 'bubble')).join('')}${dLbls(o)}<c:bubbleScale val="100"/><c:showNegBubbles val="0"/><c:axId val="${ids[0]}"/><c:axId val="${ids[1]}"/></c:bubbleChart>` + axes(o, { catId: ids[0], valId: ids[1], xy: true });
  } else if (isXY(t)) {
    plot = `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${S.map((s, i) => serXml(wb, ch, s, i, t === 'scatterLines' ? 'scatterLines' : 'scatter')).join('')}${dLbls(o)}<c:axId val="${ids[0]}"/><c:axId val="${ids[1]}"/></c:scatterChart>` + axes(o, { catId: ids[0], valId: ids[1], xy: true });
  } else if (t.startsWith('radar')) {
    plot = `<c:radarChart><c:radarStyle val="${t === 'radarFilled' ? 'filled' : 'marker'}"/><c:varyColors val="0"/>${S.map((s, i) => serXml(wb, ch, s, i, t === 'radarFilled' ? 'area' : 'radar')).join('')}${dLbls(o)}<c:axId val="${ids[0]}"/><c:axId val="${ids[1]}"/></c:radarChart>` + axes(o, { catId: ids[0], valId: ids[1] });
  } else if (t === 'combo') {
    const idx = S.map((s, i) => [s, i]); const cols = idx.filter(([s]) => s.kind !== 'line'); const lines = idx.filter(([s]) => s.kind === 'line');
    const grp = (list, sec) => list.filter(([s]) => (s.axis === 'secondary') === sec);
    let x = ''; let needSec = false;
    for (const sec of [false, true]) {
      const c = grp(cols, sec); const l = grp(lines, sec); if (sec && (c.length || l.length)) needSec = true;
      const a1 = sec ? ids[2] : ids[0]; const a2 = sec ? ids[3] : ids[1];
      if (c.length) x += `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${c.map(([s, i]) => serXml(wb, ch, s, i, 'bar')).join('')}${dLbls(o)}<c:gapWidth val="219"/><c:overlap val="-27"/><c:axId val="${a1}"/><c:axId val="${a2}"/></c:barChart>`;
      if (l.length) x += `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${l.map(([s, i]) => serXml(wb, ch, s, i, 'line')).join('')}${dLbls(o)}<c:marker val="1"/><c:axId val="${a1}"/><c:axId val="${a2}"/></c:lineChart>`;
    }
    plot = x + axes(o, { catId: ids[0], valId: ids[1] }) + (needSec ? axes(o, { catId: ids[2], valId: ids[3], sec: true, delCat: true }) : '');
  }
  const lp = { right: 'r', left: 'l', top: 't', bottom: 'b' }[o.legend];
  const title = ch.hideTitle ? '' : ch.titleRef ? `<c:title><c:tx><c:strRef><c:f>${esc(fref(ch.titleRef))}</c:f></c:strRef></c:tx><c:overlay val="0"/></c:title>` : titleXml(ch.title ?? resolvedTitle, 1400);
  // χωρίς τίτλο: σε γράφημα μίας σειράς το Excel δείχνει αυτόματα το όνομά της (όπως και εδώ)
  const autoTitle = !title && !ch.hideTitle && ch.title == null && !ch.titleRef && S.length === 1 && !isPie(t) ? 0 : title ? 0 : 1;
  return XML_HEAD + `<c:chartSpace xmlns:c="${NS_C}" xmlns:a="${NS_A}" xmlns:r="${NS_R}"><c:roundedCorners val="0"/><c:chart>${title}<c:autoTitleDeleted val="${autoTitle}"/><c:plotArea><c:layout/>${plot}</c:plotArea>${lp ? `<c:legend><c:legendPos val="${lp}"/><c:overlay val="0"/></c:legend>` : ''}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart><c:spPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900"/></a:pPr><a:endParaRPr lang="el-GR"/></a:p></c:txPr></c:chartSpace>`;
}

/* ---------- γραφήματα σε κελιά (x14) ---------- */
export function sparklineExt(sh) {
  if (!sh.sparklines?.length) return '';
  const c = (n, v) => (v ? `<x14:${n} rgb="FF${hex(v)}"/>` : '');
  return `<ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">${sh.sparklines.map((g) => `<x14:sparklineGroup${g.type && g.type !== 'line' ? ` type="${g.type}"` : ''} displayEmptyCellsAs="gap"${g.markers ? ' markers="1"' : ''}${g.high ? ' high="1"' : ''}${g.low ? ' low="1"' : ''}${g.type === 'line' ? '' : ' negative="1"'}>${c('colorSeries', g.color || '#376092')}${c('colorNegative', g.negColor || '#D00000')}<x14:colorAxis rgb="FF000000"/>${c('colorMarkers', g.color || '#376092')}<x14:colorFirst rgb="FFD00000"/><x14:colorLast rgb="FFD00000"/>${c('colorHigh', '#2E9E44')}${c('colorLow', g.negColor || '#D00000')}<x14:sparklines>${g.items.map((it) => `<x14:sparkline><xm:f>${esc(fref(it.data))}</xm:f><xm:sqref>${colName(it.c)}${it.r + 1}</xm:sqref></x14:sparkline>`).join('')}</x14:sparklines></x14:sparklineGroup>`).join('')}</x14:sparklineGroups></ext>`;
}

/* ======================= Ανάγνωση ======================= */
const vAttr = (el) => el?.a.val;
const refOf = (el) => { const f = find(el, 'f'); if (f) return '=' + text(f); const v = find(el, 'v'); return v ? text(v) : undefined; };
/** chart.xml → μοντέλο γραφήματος (ή null αν ο τύπος δεν υποστηρίζεται). */
export function readChartXml(root, warn) {
  const chart = kid(root, 'chart'); if (!chart) return null; const plot = kid(chart, 'plotArea'); if (!plot) return null;
  const groups = plot.c.filter((x) => typeof x === 'object' && /Chart$/.test(x.n));
  if (!groups.length) return null;
  const valAxes = kids(plot, 'valAx');
  const series = []; let type = null; const kinds = new Set();
  for (const g of groups) {
    let gt; const n = g.n;
    if (/^(bar|bar3D)Chart$/.test(n)) { const dir = vAttr(kid(g, 'barDir')) || 'col'; const gr = vAttr(kid(g, 'grouping')) || 'clustered'; gt = (dir === 'bar' ? 'bar' : 'col') + (gr === 'stacked' ? 'Stacked' : gr === 'percentStacked' ? 'Percent' : 'Clustered'); kinds.add('col'); if (n === 'bar3DChart') warn('3d'); }
    else if (/^(line|line3D)Chart$/.test(n)) { const gr = vAttr(kid(g, 'grouping')); const anyMarker = kids(g, 'ser').some((s) => vAttr(kid(kid(s, 'marker'), 'symbol')) !== 'none'); gt = gr === 'stacked' || gr === 'percentStacked' ? 'lineStacked' : anyMarker && vAttr(kid(g, 'marker')) !== '0' ? 'lineMarkers' : 'line'; kinds.add('line'); }
    else if (/^(area|area3D)Chart$/.test(n)) { const gr = vAttr(kid(g, 'grouping')); gt = gr === 'stacked' || gr === 'percentStacked' ? 'areaStacked' : 'area'; kinds.add('area'); }
    else if (/^(pie|pie3D|ofPie)Chart$/.test(n)) { gt = 'pie'; kinds.add('pie'); }
    else if (n === 'doughnutChart') { gt = 'doughnut'; kinds.add('pie'); }
    else if (n === 'scatterChart') { const st = vAttr(kid(g, 'scatterStyle')); const lines = kids(g, 'ser').some((s) => { const ln = kid(kid(s, 'spPr'), 'ln'); return !(ln && kid(ln, 'noFill')); }); gt = st === 'marker' || !lines ? 'scatter' : 'scatterLines'; kinds.add('xy'); }
    else if (n === 'bubbleChart') { gt = 'bubble'; kinds.add('xy'); }
    else if (n === 'radarChart') { gt = vAttr(kid(g, 'radarStyle')) === 'filled' ? 'radarFilled' : 'radar'; kinds.add('radar'); }
    else { warn('type'); continue; }
    const axIds = kids(g, 'axId').map(vAttr); const sec = valAxes.length > 1 && axIds.includes(valAxes[1]?.c.find((x) => x.n === 'axId')?.a.val);
    for (const s of kids(g, 'ser')) {
      const o = { name: refOf(kid(s, 'tx')), val: refOf(kid(s, 'val') || kid(s, 'yVal')) };
      const cat = refOf(kid(s, 'cat')); const xv = refOf(kid(s, 'xVal')); if (cat) o.cat = cat; if (xv) o.x = xv; const bs = refOf(kid(s, 'bubbleSize')); if (bs) o.size = bs;
      const fill = find(kid(s, 'spPr') || { c: [] }, 'srgbClr'); if (fill?.a.val) o.color = '#' + fill.a.val.toLowerCase();
      if (gt.startsWith('line')) o.kind = 'line'; else if (gt.startsWith('col')) o.kind = 'col';
      if (sec) o.axis = 'secondary';
      if (o.val == null) continue; if (o.name == null) delete o.name;
      series.push({ ...o, _gt: gt });
    }
    type = type || gt;
  }
  if (!series.length) return null;
  const isCombo = kinds.size > 1 && [...kinds].every((k) => k === 'col' || k === 'line');
  if (isCombo) type = 'combo';
  for (const s of series) { if (!isCombo) { delete s.kind; delete s.axis; } delete s._gt; }
  const ch = { type, series, opts: {} };
  // τίτλος
  const tEl = kid(chart, 'title'); const atd = vAttr(kid(chart, 'autoTitleDeleted'));
  if (tEl) { const f = find(tEl, 'f'); if (f) ch.titleRef = '=' + text(f); else { const ts = []; const walk = (e) => { for (const x of e.c) if (typeof x === 'object') { if (x.n === 't') ts.push(text(x)); else walk(x); } }; walk(tEl); if (ts.length) ch.title = ts.join(''); } }
  else if (atd === '1' || series.length > 1) ch.hideTitle = true;
  const lg = kid(chart, 'legend'); ch.opts.legend = lg ? { r: 'right', l: 'left', t: 'top', b: 'bottom', tr: 'right' }[vAttr(kid(lg, 'legendPos')) || 'r'] : 'none';
  const dl = groups.map((g) => kid(g, 'dLbls')).find(Boolean); if (dl && (vAttr(kid(dl, 'showVal')) === '1' || vAttr(kid(dl, 'showPercent')) === '1')) ch.opts.labels = vAttr(kid(dl, 'showPercent')) === '1' ? true : true;
  if (isPie(type) && (!dl || vAttr(kid(dl, 'showPercent')) !== '1')) ch.opts.labels = dl && vAttr(kid(dl, 'showVal')) === '1' ? 'value' : false;
  const va = valAxes[0]; if (va && !kid(va, 'majorGridlines') && !isPie(type)) ch.opts.grid = false;
  const axTitle = (ax) => { const te = kid(ax, 'title'); if (!te) return undefined; const ts = []; const walk = (e) => { for (const x of e.c) if (typeof x === 'object') { if (x.n === 't') ts.push(text(x)); else walk(x); } }; walk(te); return ts.join('') || undefined; };
  const cx = kid(plot, 'catAx') || (isXY(type) ? valAxes.find((a) => vAttr(kid(a, 'axPos')) === 'b') : null); const vy = isXY(type) ? valAxes.find((a) => vAttr(kid(a, 'axPos')) !== 'b') : va;
  if (cx) { const x = axTitle(cx); if (x) ch.opts.xTitle = x; } if (vy) { const y = axTitle(vy); if (y) ch.opts.yTitle = y; }
  if (find(plot, 'trendline') || find(plot, 'errBars')) warn('extras');
  return ch;
}
/** Θέση από το twoCellAnchor (σε κελιά και px). */
export function readAnchor(anc, colW, rowH) {
  const pt = (e) => ({ c: +text(kid(e, 'col')), dx: +text(kid(e, 'colOff')) / EMU, r: +text(kid(e, 'row')), dy: +text(kid(e, 'rowOff')) / EMU });
  const f = kid(anc, 'from'); if (!f) { const ext = kid(anc, 'ext'); const p = kid(anc, 'pos'); return { anchor: { r: 0, c: 0, dx: p ? +p.a.x / EMU : 0, dy: p ? +p.a.y / EMU : 0 }, w: ext ? +ext.a.cx / EMU : 480, h: ext ? +ext.a.cy / EMU : 288 }; }
  const a = pt(f); const t = kid(anc, 'to'); let w; let h;
  if (t) { const b = pt(t); w = -a.dx; for (let c = a.c; c < b.c; c++) w += colW(c); w += b.dx; h = -a.dy; for (let r = a.r; r < b.r; r++) h += rowH(r); h += b.dy; }
  else { const ext = kid(anc, 'ext'); w = ext ? +ext.a.cx / EMU : 480; h = ext ? +ext.a.cy / EMU : 288; }
  return { anchor: { r: a.r, c: a.c, dx: Math.round(a.dx), dy: Math.round(a.dy) }, w: Math.max(40, Math.round(w)), h: Math.max(30, Math.round(h)) };
}
/** <x14:sparklineGroups> → ομάδες. */
export function readSparklines(sheetRoot, color) {
  const out = [];
  for (const ext of kids(kid(sheetRoot, 'extLst'), 'ext')) for (const gs of kids(ext, 'sparklineGroups')) for (const g of kids(gs, 'sparklineGroup')) {
    const items = []; for (const sp of kids(kid(g, 'sparklines'), 'sparkline')) { const f = text(kid(sp, 'f')); const loc = parseRange(text(kid(sp, 'sqref'))); if (f && loc) items.push({ r: loc.r1, c: loc.c1, data: '=' + f }); }
    if (!items.length) continue; const cl = (n) => color(kid(g, n))?.toLowerCase();
    out.push({ type: g.a.type || 'line', color: cl('colorSeries') || '#376092', negColor: cl('colorNegative') || '#d00000', markers: g.a.markers === '1' || undefined, high: g.a.high === '1' || undefined, low: g.a.low === '1' || undefined, items });
  }
  return out;
}
