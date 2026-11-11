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
export function anchorXml(ch, colW, rowH) {
  const from = { c: ch.anchor.c, r: ch.anchor.r, dx: Math.round(ch.anchor.dx || 0), dy: Math.round(ch.anchor.dy || 0) };
  let c = from.c; let x = from.dx + ch.w; while (x > colW(c) && c < 16383) { x -= colW(c); c++; }
  let r = from.r; let y = from.dy + ch.h; while (y > rowH(r) && r < 1048575) { y -= rowH(r); r++; }
  const pt = (n, cc, off, rr, offr) => `<xdr:${n}><xdr:col>${cc}</xdr:col><xdr:colOff>${Math.round(off * EMU)}</xdr:colOff><xdr:row>${rr}</xdr:row><xdr:rowOff>${Math.round(offr * EMU)}</xdr:rowOff></xdr:${n}>`;
  return pt('from', from.c, from.dx, from.r, from.dy) + pt('to', c, x, r, y);
}
export function drawingXml(charts, colW, rowH, firstRid = 1, extra = '') {
  return XML_HEAD + `<xdr:wsDr xmlns:xdr="${NS_XDR}" xmlns:a="${NS_A}">${charts.map((ch, i) => CHARTEX_TYPES.has(ch.type) ? `<xdr:twoCellAnchor editAs="oneCell">${anchorXml(ch, colW, rowH)}${chartExFrame(i + 2, 'Γράφημα ' + (i + 1), 'rId' + (firstRid + i), ch.type)}<xdr:clientData/></xdr:twoCellAnchor>` : `<xdr:twoCellAnchor editAs="oneCell">${anchorXml(ch, colW, rowH)}<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${i + 2}" name="${esc('Γράφημα ' + (i + 1))}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${NS_C}"><c:chart xmlns:c="${NS_C}" xmlns:r="${NS_R}" r:id="rId${firstRid + i}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`).join('')}${extra}</xdr:wsDr>`;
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
  if (Array.isArray(ref)) { const num = forceNum || ref.every((v) => v == null || typeof v === 'number'); return num ? `<c:${el}><c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="${ref.length}"/>${ref.map((v, i) => (typeof v === 'number' ? `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>` : '')).join('')}</c:numLit></c:${el}>` : `<c:${el}><c:strLit><c:ptCount val="${ref.length}"/>${ref.map((v, i) => (v == null ? '' : `<c:pt idx="${i}"><c:v>${esc(v)}</c:v></c:pt>`)).join('')}</c:strLit></c:${el}>`; }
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
  if (kind === 'scatter' || kind === 'scatterLines' || kind === 'bubble') return `<c:ser>${head}${trendXml(s)}${dataRef(wb, 'xVal', s.x || s.cat)}${dataRef(wb, 'yVal', s.val, true)}${kind === 'bubble' ? dataRef(wb, 'bubbleSize', s.size || s.val, true) + '<c:bubble3D val="0"/>' : '<c:smooth val="0"/>'}</c:ser>`;
  return `<c:ser>${head}${kind === 'bar' ? '<c:invertIfNegative val="0"/>' : ''}${dPt}${trendXml(s)}${dataRef(wb, 'cat', s.cat)}${dataRef(wb, 'val', s.val, true)}${kind === 'line' ? '<c:smooth val="0"/>' : ''}</c:ser>`;
}
function trendXml(s) {
  const t = s.trend; if (!t) return '';
  return `<c:trendline><c:spPr><a:ln w="19050" cap="rnd"><a:solidFill><a:srgbClr val="${hex(t.color || s.color || '595959')}"/></a:solidFill><a:prstDash val="sysDash"/></a:ln></c:spPr><c:trendlineType val="${t.type}"/>${t.type === 'poly' ? `<c:order val="${t.order || 2}"/>` : ''}${t.type === 'movingAvg' ? `<c:period val="${t.period || 2}"/>` : ''}${t.forward ? `<c:forward val="${t.forward}"/>` : ''}${t.backward ? `<c:backward val="${t.backward}"/>` : ''}<c:dispRSqr val="${t.showR2 ? 1 : 0}"/><c:dispEq val="${t.showEq ? 1 : 0}"/></c:trendline>`;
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
  } else if (t === 'stockHLC' || t === 'stockOHLC') {
    plot = `<c:stockChart>${S.map((x, i) => `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${x.name == null ? '' : String(x.name).startsWith('=') ? `<c:tx><c:strRef><c:f>${esc(fref(x.name))}</c:f></c:strRef></c:tx>` : `<c:tx><c:v>${esc(x.name)}</c:v></c:tx>`}<c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr><c:marker><c:symbol val="${t === 'stockHLC' && i === 2 ? 'dot' : 'none'}"/>${t === 'stockHLC' && i === 2 ? '<c:size val="3"/>' : ''}</c:marker>${dataRef(wb, 'cat', x.cat)}${dataRef(wb, 'val', x.val, true)}<c:smooth val="0"/></c:ser>`).join('')}<c:hiLowLines><c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="404040"/></a:solidFill></a:ln></c:spPr></c:hiLowLines>${t === 'stockOHLC' ? '<c:upDownBars><c:gapWidth val="150"/><c:upBars><c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="404040"/></a:solidFill></a:ln></c:spPr></c:upBars><c:downBars><c:spPr><a:solidFill><a:srgbClr val="404040"/></a:solidFill></c:spPr></c:downBars></c:upDownBars>' : ''}<c:axId val="${ids[0]}"/><c:axId val="${ids[1]}"/></c:stockChart>` + axes(o, { catId: ids[0], valId: ids[1] });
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
    else if (n === 'stockChart') { gt = kids(g, 'ser').length >= 4 || kid(g, 'upDownBars') ? 'stockOHLC' : 'stockHLC'; kinds.add('stock'); }
    else if (n === 'radarChart') { gt = vAttr(kid(g, 'radarStyle')) === 'filled' ? 'radarFilled' : 'radar'; kinds.add('radar'); }
    else { warn('type'); continue; }
    const axIds = kids(g, 'axId').map(vAttr); const sec = valAxes.length > 1 && axIds.includes(valAxes[1]?.c.find((x) => x.n === 'axId')?.a.val);
    for (const s of kids(g, 'ser')) {
      const o = { name: refOf(kid(s, 'tx')), val: refOf(kid(s, 'val') || kid(s, 'yVal')) };
      const cat = refOf(kid(s, 'cat')); const xv = refOf(kid(s, 'xVal')); if (cat) o.cat = cat; if (xv) o.x = xv; const bs = refOf(kid(s, 'bubbleSize')); if (bs) o.size = bs;
      const fill = find(kid(s, 'spPr') || { c: [] }, 'srgbClr'); if (fill?.a.val) o.color = '#' + fill.a.val.toLowerCase();
      if (gt.startsWith('line')) o.kind = 'line'; else if (gt.startsWith('col')) o.kind = 'col';
      if (sec) o.axis = 'secondary';
      const tl = kid(s, 'trendline'); if (tl) { const tt = vAttr(kid(tl, 'trendlineType')) || 'linear'; o.trend = { type: tt }; const ord = vAttr(kid(tl, 'order')); const per = vAttr(kid(tl, 'period')); if (tt === 'poly' && ord) o.trend.order = +ord; if (tt === 'movingAvg' && per) o.trend.period = +per; const fw = vAttr(kid(tl, 'forward')); const bw = vAttr(kid(tl, 'backward')); if (+fw) o.trend.forward = +fw; if (+bw) o.trend.backward = +bw; if (vAttr(kid(tl, 'dispEq')) === '1') o.trend.showEq = true; if (vAttr(kid(tl, 'dispRSqr')) === '1') o.trend.showR2 = true; }
      if (o.val == null) continue; if (o.name == null) delete o.name;
      series.push({ ...o, _gt: gt });
    }
    type = type || gt;
  }
  if (!series.length) return null;
  const isCombo = kinds.size > 1 && [...kinds].every((k) => k === 'col' || k === 'line'); if (kinds.has('stock')) type = series.length >= 4 ? 'stockOHLC' : 'stockHLC';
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
  if (find(plot, 'errBars')) warn('extras');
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

/* ======================= Νέοι τύποι γραφημάτων (chartex, Excel 2016+) ======================= */
export const NS_CX = 'http://schemas.microsoft.com/office/drawing/2014/chartex';
export const CHARTEX_TYPES = new Set(['waterfall', 'histogram', 'pareto', 'boxWhisker', 'treemap', 'funnel']);
const LAYOUT = { waterfall: 'waterfall', histogram: 'clusteredColumn', pareto: 'clusteredColumn', boxWhisker: 'boxWhisker', treemap: 'treemap', funnel: 'funnel' };
const guidish = (i) => `{${(0x10000000 + i).toString(16).toUpperCase()}-0000-4000-8000-${String(100000000000 + i).padStart(12, '0')}}`;
export function chartExXml(wb, ch, title) {
  const S = ch.series || []; const t = ch.type;
  const strDim = (ref) => { const r = readRef(wb, ref); return `<cx:strDim type="cat"><cx:f>${esc(fref(ref))}</cx:f><cx:lvl ptCount="${r.vals.length}">${r.vals.map((v, i) => `<cx:pt idx="${i}">${esc(v ?? '')}</cx:pt>`).join('')}</cx:lvl></cx:strDim>`; };
  const numDim = (ref) => { const r = readRef(wb, ref); return `<cx:numDim type="val"><cx:f>${esc(fref(ref))}</cx:f><cx:lvl ptCount="${r.vals.length}" formatCode="General">${r.vals.map((v, i) => (typeof v === 'number' ? `<cx:pt idx="${i}">${v}</cx:pt>` : '')).join('')}</cx:lvl></cx:numDim>`; };
  const list = t === 'boxWhisker' ? S : S.slice(0, 1);
  const data = list.map((s, i) => `<cx:data id="${i}">${s.cat && t !== 'histogram' && t !== 'boxWhisker' ? strDim(s.cat) : ''}${numDim(s.val)}</cx:data>`).join('');
  const tx = (s) => (s.name == null ? '' : String(s.name).startsWith('=') ? `<cx:tx><cx:txData><cx:f>${esc(fref(s.name))}</cx:f><cx:v>${esc(readRef(wb, s.name).vals[0] ?? '')}</cx:v></cx:txData></cx:tx>` : `<cx:tx><cx:txData><cx:v>${esc(s.name)}</cx:v></cx:txData></cx:tx>`);
  const o = ch.opts || {};
  const layoutPr = (s) => {
    if (t === 'waterfall') { const cats = s.cat ? readRef(wb, s.cat).vals : []; const tot = (o.totals || cats.map((c, i) => (/σύνολο|total|υπόλοιπο/i.test(String(c)) ? i : -1)).filter((i) => i >= 0)); return `<cx:layoutPr>${tot.length ? `<cx:subtotals>${tot.map((i) => `<cx:idx val="${i}"/>`).join('')}</cx:subtotals>` : ''}</cx:layoutPr>`; }
    if (t === 'histogram' || (t === 'pareto' && !s.cat)) return `<cx:layoutPr><cx:binning intervalClosed="r">${o.binWidth ? `<cx:binSize val="${o.binWidth}"/>` : o.bins ? `<cx:binCount val="${o.bins}"/>` : ''}</cx:binning></cx:layoutPr>`;
    if (t === 'pareto') return '<cx:layoutPr><cx:aggregation/></cx:layoutPr>';
    if (t === 'boxWhisker') return '<cx:layoutPr><cx:visibility meanLine="0" meanMarker="1" nonoutliers="0" outliers="1"/><cx:statistics quartileMethod="exclusive"/></cx:layoutPr>';
    if (t === 'treemap') return '<cx:layoutPr><cx:parentLabelLayout val="overlapping"/></cx:layoutPr>';
    return '';
  };
  let series = list.map((s, i) => `<cx:series layoutId="${LAYOUT[t]}" uniqueId="${guidish(i)}">${tx(s)}${o.labels !== false && (t === 'waterfall' || t === 'funnel' || t === 'treemap') ? '<cx:dataLabels pos="outEnd"><cx:visibility seriesName="0" categoryName="0" value="1"/></cx:dataLabels>' : ''}<cx:dataId val="${i}"/>${layoutPr(s)}</cx:series>`).join('');
  if (t === 'pareto') series += `<cx:series layoutId="paretoLine" ownerIdx="0" uniqueId="${guidish(9)}"><cx:axisId val="2"/></cx:series>`;
  const axes = t === 'treemap' ? '' : t === 'funnel' ? '<cx:axis id="0"><cx:catScaling gapWidth="0.06"/><cx:tickLabels/></cx:axis>' : `<cx:axis id="0"><cx:catScaling gapWidth="${t === 'histogram' || (t === 'pareto' && !S[0]?.cat) ? 0 : 0.5}"/><cx:tickLabels/></cx:axis><cx:axis id="1"><cx:valScaling/><cx:majorGridlines/><cx:tickLabels/></cx:axis>${t === 'pareto' ? '<cx:axis id="2"><cx:valScaling max="1" min="0"/><cx:units unit="percentage"/><cx:tickLabels/></cx:axis>' : ''}`;
  const ttl = title ? `<cx:title pos="t" align="ctr" overlay="0"><cx:tx><cx:txData><cx:v>${esc(title)}</cx:v></cx:txData></cx:tx></cx:title>` : '';
  const legend = (o.legend && o.legend !== 'none') || t === 'boxWhisker' || t === 'pareto' ? `<cx:legend pos="${{ right: 'r', left: 'l', top: 't', bottom: 'b' }[o.legend] || 't'}" align="ctr" overlay="0"/>` : '';
  return XML_HEAD + `<cx:chartSpace xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:cx="${NS_CX}"><cx:chartData>${data}</cx:chartData><cx:chart>${ttl}<cx:plotArea><cx:plotAreaRegion>${series}</cx:plotAreaRegion>${axes}</cx:plotArea>${legend}</cx:chart></cx:chartSpace>`;
}
/** Πλαίσιο γραφήματος chartex στο σχέδιο (με εναλλακτικό περιεχόμενο για παλιά προγράμματα). */
export function chartExFrame(id, name, rid, t) {
  const req = t === 'funnel' ? ['cx2', 'http://schemas.microsoft.com/office/drawing/2015/10/21/chartex'] : ['cx1', 'http://schemas.microsoft.com/office/drawing/2015/9/8/chartex'];
  return `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:${req[0]}="${req[1]}" Requires="${req[0]}"><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${id}" name="${esc(name)}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${NS_CX}"><cx:chart xmlns:cx="${NS_CX}" xmlns:r="${NS_R}" r:id="${rid}"/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice><mc:Fallback><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${id}" name="${esc(name)}"/><xdr:cNvSpPr><a:spLocks noTextEdit="1"/></xdr:cNvSpPr></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="4572000" cy="2743200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:prstClr val="white"/></a:solidFill><a:ln w="1"><a:solidFill><a:prstClr val="green"/></a:solidFill></a:ln></xdr:spPr><xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip"/><a:lstStyle/><a:p><a:r><a:rPr lang="el-GR" sz="1100"/><a:t>Αυτό το γράφημα δεν είναι διαθέσιμο στην έκδοσή σας του Excel.</a:t></a:r></a:p></xdr:txBody></xdr:sp></mc:Fallback></mc:AlternateContent>`;
}
export function readChartExXml(root) {
  const plot = find(root, 'plotAreaRegion'); if (!plot) return null; const sers = kids(plot, 'series'); if (!sers.length) return null;
  const lay = sers[0].a.layoutId; const hasPareto = sers.some((x) => x.a.layoutId === 'paretoLine');
  const data = new Map(kids(find(root, 'chartData'), 'data').map((d) => [d.a.id, d]));
  const fOf = (d, tag) => { const e = kids(d, tag)[0]; const f = e && kid(e, 'f'); return f ? '=' + text(f) : null; };
  let type = { waterfall: 'waterfall', boxWhisker: 'boxWhisker', treemap: 'treemap', sunburst: 'treemap', funnel: 'funnel', regionMap: null }[lay] || (lay === 'clusteredColumn' ? (hasPareto ? 'pareto' : 'histogram') : null);
  if (!type) return null;
  const series = [];
  for (const s of sers) {
    if (s.a.layoutId === 'paretoLine') continue; const d = data.get(kid(s, 'dataId')?.a.val); if (!d) continue;
    const o = { val: fOf(d, 'numDim') }; const c = fOf(d, 'strDim'); if (c) o.cat = c;
    const txf = find(kid(s, 'tx') || { c: [] }, 'f'); const txv = find(kid(s, 'tx') || { c: [] }, 'v'); if (txf) o.name = '=' + text(txf); else if (txv) o.name = text(txv);
    if (o.val) series.push(o);
  }
  if (!series.length) return null;
  const ch = { type, series, opts: {} };
  const tv = find(kid(find(root, 'chart'), 'title') || { c: [] }, 'v'); if (tv) ch.title = text(tv); else ch.hideTitle = series.length > 1;
  const st = find(sers[0], 'subtotals'); if (st) ch.opts.totals = kids(st, 'idx').map((x) => +x.a.val);
  const bs = find(sers[0], 'binSize'); const bc = find(sers[0], 'binCount'); if (bs) ch.opts.binWidth = +bs.a.val; if (bc) ch.opts.bins = +bc.a.val;
  ch.opts.legend = find(root, 'legend') ? { r: 'right', l: 'left', t: 'top', b: 'bottom' }[find(root, 'legend').a.pos || 't'] : 'none';
  if (type === 'pareto' && !series[0].cat) { /* Pareto με κάδους: όπως στο ιστόγραμμα */ }
  return ch;
}
