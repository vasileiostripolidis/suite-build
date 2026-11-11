// Σχήματα, πλαίσια κειμένου, εικόνες και SmartArt σε DrawingML (xdr:sp, xdr:pic, xdr:grpSp) και στοιχεία ελέγχου φόρμας σε VML.
import { kids, kid, find, text, esc as esc0 } from './xml.js';
import { PRESET_SET, isLine, smartChildren } from '../core/shapes.js';
import { colName, parseRange, parseA1 } from '../engine/address.js';

const EMU = 9525; const PT = 12700;
const esc = (t) => esc0(t).replace(/"/g, '&quot;');
const hex = (c) => String(c || '000000').replace('#', '').toUpperCase().slice(0, 6);
const SMART = 'XLS-SmartArt:';

/* ======================= Εγγραφή ======================= */
/** Θέση σε px από την αρχή του φύλλου. */
function makePos(colW, rowH) {
  const cx = new Map(); const ry = new Map();
  const X = (c) => { if (cx.has(c)) return cx.get(c); let x = 0; for (let i = 0; i < c; i++) x += colW(i); cx.set(c, x); return x; };
  const Y = (r) => { if (ry.has(r)) return ry.get(r); let y = 0; for (let i = 0; i < r; i++) y += rowH(i); ry.set(r, y); return y; };
  return { X, Y };
}
function anchorXml(s, colW, rowH) {
  const from = { c: s.anchor.c, r: s.anchor.r, dx: s.anchor.dx || 0, dy: s.anchor.dy || 0 };
  let c = from.c; let x = from.dx + s.w; while (x > colW(c) && c < 16383) { x -= colW(c); c++; }
  let r = from.r; let y = from.dy + s.h; while (y > rowH(r) && r < 1048575) { y -= rowH(r); r++; }
  const pt = (n, cc, off, rr, offr) => `<xdr:${n}><xdr:col>${cc}</xdr:col><xdr:colOff>${Math.round(off * EMU)}</xdr:colOff><xdr:row>${rr}</xdr:row><xdr:rowOff>${Math.round(offr * EMU)}</xdr:rowOff></xdr:${n}>`;
  return pt('from', from.c, from.dx, from.r, from.dy) + pt('to', c, x, r, y);
}
const xfrm = (s, x, y, w, h, tag = 'a:xfrm', extra = '') => `<${tag}${s.rot ? ` rot="${Math.round(s.rot * 60000)}"` : ''}${s.flipH ? ' flipH="1"' : ''}${s.flipV ? ' flipV="1"' : ''}><a:off x="${Math.round(x * EMU)}" y="${Math.round(y * EMU)}"/><a:ext cx="${Math.max(0, Math.round(w * EMU))}" cy="${Math.max(0, Math.round(h * EMU))}"/>${extra}</${tag}>`;
function geomXml(s) {
  if (s.geom === 'custom' && s.pts?.length) {
    const W = Math.max(1, Math.round(s.w * EMU)); const H = Math.max(1, Math.round(s.h * EMU)); const p = (x, y) => `<a:pt x="${Math.round(x * W)}" y="${Math.round(y * H)}"/>`;
    return `<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="${W}" h="${H}"><a:moveTo>${p(...s.pts[0])}</a:moveTo>${s.pts.slice(1).map((q) => `<a:lnTo>${p(...q)}</a:lnTo>`).join('')}<a:close/></a:path></a:pathLst></a:custGeom>`;
  }
  const g = s.geom === 'lineDouble' ? 'line' : PRESET_SET.has(s.geom) ? s.geom : 'rect';
  return `<a:prstGeom prst="${g}"><a:avLst/></a:prstGeom>`;
}
const fillXml = (c, alpha) => (c ? `<a:solidFill><a:srgbClr val="${hex(c)}">${alpha != null ? `<a:alpha val="${Math.round(alpha * 100000)}"/>` : ''}</a:srgbClr></a:solidFill>` : '<a:noFill/>');
function lnXml(s) {
  if (!s.line) return '<a:ln><a:noFill/></a:ln>';
  return `<a:ln w="${Math.round((s.lineW || 1) * PT)}">${fillXml(s.line)}${s.dash ? `<a:prstDash val="${s.dash === 'dot' ? 'sysDot' : 'dash'}"/>` : ''}${s.arrowStart ? '<a:headEnd type="triangle"/>' : ''}${s.arrowEnd ? '<a:tailEnd type="triangle"/>' : ''}</a:ln>`;
}
const shadowXml = (s) => (s.shadow ? '<a:effectLst><a:outerShdw blurRad="38100" dist="38100" dir="2700000" algn="tl" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="40000"/></a:srgbClr></a:outerShdw></a:effectLst>' : '');
function txBody(s, txt) {
  const f = s.font || {}; const sz = Math.round((f.size || 11) * 100);
  const rpr = `<a:rPr lang="el-GR" sz="${sz}"${f.b ? ' b="1"' : ''}${f.i ? ' i="1"' : ''}${f.u ? ' u="sng"' : ''}>${fillXml(f.color || '#000000')}<a:latin typeface="${esc(f.name || 'Calibri')}"/><a:cs typeface="${esc(f.name || 'Calibri')}"/></a:rPr>`;
  const paras = String(txt ?? '').split('\n').map((l) => `<a:p><a:pPr algn="${s.align === 'l' ? 'l' : s.align === 'r' ? 'r' : 'ctr'}"/>${l ? `<a:r>${rpr}<a:t>${esc(l)}</a:t></a:r>` : `<a:endParaRPr lang="el-GR" sz="${sz}"/>`}</a:p>`).join('');
  return `<xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip" wrap="square" lIns="72000" tIns="36000" rIns="72000" bIns="36000" rtlCol="0" anchor="${s.valign === 't' ? 't' : s.valign === 'b' ? 'b' : 'ctr'}"/><a:lstStyle/>${paras || '<a:p><a:endParaRPr lang="el-GR"/></a:p>'}</xdr:txBody>`;
}
function spXml(s, id, x, y, name) {
  const line = isLine(s.geom);
  return `<xdr:sp macro="${esc(s.macro ? `[0]!${s.macro}` : '')}" textlink="${esc((s.textLink || '').replace(/^=/, ''))}"><xdr:nvSpPr><xdr:cNvPr id="${id}" name="${esc(name || s.name || 'Σχήμα ' + id)}"${s.alt ? ` descr="${esc(s.alt)}"` : ''}/><xdr:cNvSpPr${s.kind === 'textbox' ? ' txBox="1"' : ''}/></xdr:nvSpPr><xdr:spPr>${xfrm(s, x, y, s.w, s.h)}${geomXml(s)}${line ? '<a:noFill/>' : fillXml(s.fill, s.alpha)}${lnXml(s)}${shadowXml(s)}</xdr:spPr>${line ? '' : txBody(s, s.text || '')}</xdr:sp>`;
}
/**
 * Αγκυρώσεις για τα σχήματα ενός φύλλου. addImage(mediaId) → rId (σχέση του σχεδίου).
 * Επιστρέφει XML που μπαίνει μέσα στο <xdr:wsDr> (μετά τα γραφήματα).
 */
export function shapeAnchors(shapes, colW, rowH, { addImage, firstId = 1000 }) {
  const P = makePos(colW, rowH); let id = firstId; const out = [];
  for (const s of shapes || []) {
    if (s.kind === 'control') continue; // σε VML
    const x = P.X(s.anchor.c) + (s.anchor.dx || 0); const y = P.Y(s.anchor.r) + (s.anchor.dy || 0);
    const anc = (body) => out.push(`<xdr:twoCellAnchor editAs="oneCell">${anchorXml(s, colW, rowH)}${body}<xdr:clientData${s.noPrint ? ' fPrintsWithSheet="0"' : ''}/></xdr:twoCellAnchor>`);
    if (s.kind === 'image') {
      const rid = addImage(s.media); if (!rid) continue;
      anc(`<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${++id}" name="${esc(s.name || 'Εικόνα ' + id)}"${s.alt ? ` descr="${esc(s.alt)}"` : ''}/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr>${xfrm(s, x, y, s.w, s.h)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${s.line ? lnXml(s) : ''}</xdr:spPr></xdr:pic>`);
    } else if (s.kind === 'smartart') {
      const kidsXml = smartChildren(s).map((c, i) => spXml({ ...c, kind: 'shape' }, ++id, x + c.x, y + c.y, `Σχήμα ${i + 1}`)).join('');
      const meta = JSON.stringify({ layout: s.layout, items: s.items, style: s.style });
      anc(`<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="${++id}" name="${esc(s.name || 'Γραφικό SmartArt')}" descr="${esc(SMART + meta)}"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr>${xfrm(s, x, y, s.w, s.h, 'a:xfrm', `<a:chOff x="${Math.round(x * EMU)}" y="${Math.round(y * EMU)}"/><a:chExt cx="${Math.round(s.w * EMU)}" cy="${Math.round(s.h * EMU)}"/>`)}</xdr:grpSpPr>${kidsXml}</xdr:grpSp>`);
    } else anc(spXml(s, ++id, x, y));
  }
  return out.join('');
}

/** Στοιχεία ελέγχου φόρμας σε VML (κοινό αρχείο με τις σημειώσεις). n: αριθμός φύλλου. */
export function controlsVml(shapes, colW, rowH, n) {
  const list = (shapes || []).filter((s) => s.kind === 'control'); if (!list.length) return null;
  const P = makePos(colW, rowH); const pt = (px) => +(px * 0.75).toFixed(2);
  const OT = { button: 'Button', checkbox: 'Checkbox', option: 'Radio', combo: 'Drop', list: 'List', spin: 'Spin', scroll: 'Scroll', label: 'Label', group: 'GBox' };
  const ref = (f) => esc(String(f || '').replace(/^=/, ''));
  const firstRadio = new Set(); const seen = new Set(); for (const s of list) if (s.ctl.type === 'option') { const k = s.ctl.link || ''; if (!seen.has(k)) { seen.add(k); firstRadio.add(s.id); } }
  const shapesXml = list.map((s, i) => {
    const c = s.ctl; const x = P.X(s.anchor.c) + (s.anchor.dx || 0); const y = P.Y(s.anchor.r) + (s.anchor.dy || 0);
    let c2 = s.anchor.c; let ox = (s.anchor.dx || 0) + s.w; while (ox > colW(c2) && c2 < 16383) { ox -= colW(c2); c2++; }
    let r2 = s.anchor.r; let oy = (s.anchor.dy || 0) + s.h; while (oy > rowH(r2) && r2 < 1048575) { oy -= rowH(r2); r2++; }
    const anchor = `${s.anchor.c}, ${Math.round(s.anchor.dx || 0)}, ${s.anchor.r}, ${Math.round(s.anchor.dy || 0)}, ${c2}, ${Math.round(ox)}, ${r2}, ${Math.round(oy)}`;
    const btn = c.type === 'button';
    const tb = ['button', 'checkbox', 'option', 'label', 'group'].includes(c.type) ? `<v:textbox style="mso-direction-alt:auto" o:singleclick="f"><div style="text-align:${btn ? 'center' : 'left'}"><font face="Calibri" size="220" color="#000000">${esc(s.text || '')}</font></div></v:textbox>` : '';
    const cd = [`<x:Anchor>${anchor}</x:Anchor>`, '<x:AutoFill>False</x:AutoFill>', s.noPrint ? '<x:PrintObject>False</x:PrintObject>' : '',
      c.macro ? `<x:FmlaMacro>[0]!${esc(c.macro)}</x:FmlaMacro>` : '', btn ? '<x:TextHAlign>Center</x:TextHAlign><x:TextVAlign>Center</x:TextVAlign>' : '',
      ['checkbox', 'option'].includes(c.type) ? `${c.checked ? '<x:Checked>1</x:Checked>' : ''}<x:NoThreeD/>` : '', c.type === 'option' && firstRadio.has(s.id) ? '<x:FirstButton/>' : '',
      c.link && c.type !== 'button' ? `<x:FmlaLink>${ref(c.link)}</x:FmlaLink>` : '', c.range ? `<x:FmlaRange>${ref(c.range)}</x:FmlaRange>` : '',
      c.type === 'combo' ? `<x:DropStyle>Combo</x:DropStyle><x:DropLines>${c.lines || 8}</x:DropLines>` : '', c.type === 'list' ? '<x:SelType>Single</x:SelType>' : '',
      ['combo', 'list'].includes(c.type) && c.val ? `<x:Sel>${c.val}</x:Sel>` : '',
      ['spin', 'scroll'].includes(c.type) ? `<x:Val>${c.val || 0}</x:Val><x:Min>${c.min ?? 0}</x:Min><x:Max>${c.max ?? 100}</x:Max><x:Inc>${c.inc ?? 1}</x:Inc><x:Page>${c.page ?? 10}</x:Page>${c.type === 'scroll' && s.w >= s.h ? '<x:Horiz/>' : ''}` : ''].join('');
    return `<v:shape id="_x0000_s${n * 1024 + 1025 + 512 + i}" type="#_x0000_t201" style="position:absolute;margin-left:${pt(x)}pt;margin-top:${pt(y)}pt;width:${pt(s.w)}pt;height:${pt(s.h)}pt;z-index:${100 + i};mso-wrap-style:tight" ${btn ? 'o:button="t" fillcolor="buttonFace [67]" strokecolor="windowText [64]"' : 'filled="f" stroked="f"'} o:insetmode="auto">${btn ? '<v:fill color2="buttonFace [67]" o:detectmouseclick="t"/>' : ''}<o:lock v:ext="edit" rotation="t"/>${tb}<x:ClientData ObjectType="${OT[c.type] || 'Label'}">${cd}</x:ClientData></v:shape>`;
  }).join('');
  const types = '<v:shapetype id="_x0000_t201" coordsize="21600,21600" o:spt="201" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path shadowok="f" o:extrusionok="f" strokeok="f" fillok="f" o:connecttype="rect"/><o:lock v:ext="edit" shapetype="t"/></v:shapetype>';
  return { types, shapes: shapesXml };
}

/* ======================= Ανάγνωση ======================= */
const SCHEME = { accent1: '#4472C4', accent2: '#ED7D31', accent3: '#A5A5A5', accent4: '#FFC000', accent5: '#5B9BD5', accent6: '#70AD47', dk1: '#000000', lt1: '#FFFFFF', dk2: '#44546A', lt2: '#E7E6E6', tx1: '#000000', bg1: '#FFFFFF', tx2: '#44546A', bg2: '#E7E6E6' };
function colorOf(el, theme) {
  if (!el) return null; const s = kid(el, 'srgbClr'); if (s) return '#' + s.a.val;
  const sc = kid(el, 'schemeClr'); if (sc) { const base = theme?.[sc.a.val] || SCHEME[sc.a.val] || '#4472C4'; const lm = kid(sc, 'lumMod'); const lo = kid(sc, 'lumOff'); if (!lm && !lo) return base; return adjust(base, lm ? +lm.a.val / 100000 : 1, lo ? +lo.a.val / 100000 : 0); }
  const sys = kid(el, 'sysClr'); if (sys) return '#' + (sys.a.lastClr || '000000');
  const pr = kid(el, 'prstClr'); if (pr) return { black: '#000000', white: '#FFFFFF', red: '#FF0000', blue: '#0000FF', green: '#008000', yellow: '#FFFF00' }[pr.a.val] || '#000000';
  return null;
}
function adjust(hx, mod, off) { const n = parseInt(hx.slice(1), 16); const f = (v) => Math.max(0, Math.min(255, Math.round(v * mod + 255 * off))); const r = f(n >> 16); const g = f((n >> 8) & 255); const b = f(n & 255); return '#' + [r, g, b].map((v) => v.toString(16).padStart(2, '0')).join('').toUpperCase(); }
const alphaOf = (el) => { const s = el && (kid(el, 'srgbClr') || kid(el, 'schemeClr')); const a = s && kid(s, 'alpha'); return a ? +a.a.val / 100000 : null; };

function readSp(sp, theme) {
  const nv = find(sp, 'cNvPr'); const spPr = kid(sp, 'spPr'); const style = kid(sp, 'style'); const xf = spPr && kid(spPr, 'xfrm');
  const prst = spPr && kid(spPr, 'prstGeom')?.a.prst; const cust = spPr && kid(spPr, 'custGeom');
  const s = { kind: find(sp, 'cNvSpPr')?.a.txBox === '1' ? 'textbox' : 'shape', name: nv?.a.name, alt: nv?.a.descr || undefined };
  if (prst === 'line' || prst === 'straightConnector1' || /Connector/.test(prst || '')) s.geom = 'line';
  else if (prst && PRESET_SET.has(prst)) s.geom = prst; else if (cust) { s.geom = 'custom'; s.pts = custPts(cust); } else s.geom = 'rect';
  // γέμισμα
  const sf = spPr && kid(spPr, 'solidFill'); const nf = spPr && kid(spPr, 'noFill');
  if (sf) { s.fill = colorOf(sf, theme); const a = alphaOf(sf); if (a != null && a < 1) s.alpha = a; }
  else if (nf || isLine(s.geom)) s.fill = null;
  else if (spPr && kid(spPr, 'gradFill')) { const gs = find(kid(spPr, 'gradFill'), 'gs'); s.fill = colorOf(gs, theme) || '#4472C4'; }
  else if (style) s.fill = colorOf(kid(style, 'fillRef'), theme) || '#4472C4'; else s.fill = s.kind === 'textbox' ? '#FFFFFF' : null;
  // περίγραμμα
  const ln = spPr && kid(spPr, 'ln');
  if (ln && kid(ln, 'noFill')) s.line = null;
  else if (ln && kid(ln, 'solidFill')) s.line = colorOf(kid(ln, 'solidFill'), theme);
  else if (style) s.line = colorOf(kid(style, 'lnRef'), theme) ? adjust(colorOf(kid(style, 'lnRef'), theme), 0.75, 0) : '#2F528F'; else s.line = s.kind === 'textbox' ? '#BFBFBF' : null;
  if (ln?.a.w) s.lineW = +(+ln.a.w / PT).toFixed(2); else s.lineW = 0.75;
  const dash = ln && kid(ln, 'prstDash')?.a.val; if (dash && dash !== 'solid') s.dash = /dot/i.test(dash) ? 'dot' : 'dash';
  const he = ln && kid(ln, 'headEnd'); const te = ln && kid(ln, 'tailEnd'); if (he && he.a.type && he.a.type !== 'none') s.arrowStart = true; if (te && te.a.type && te.a.type !== 'none') s.arrowEnd = true;
  if (s.geom === 'line' && (s.arrowStart || s.arrowEnd)) s.geom = s.arrowStart && s.arrowEnd ? 'lineDouble' : 'straightConnector1';
  if (s.geom === 'straightConnector1' && s.arrowStart && !s.arrowEnd) { s.flipH = !s.flipH; }
  if (spPr && find(spPr, 'outerShdw')) s.shadow = true;
  if (xf) { if (xf.a.rot) s.rot = Math.round(+xf.a.rot / 60000) % 360 || undefined; if (xf.a.flipH === '1') s.flipH = true; if (xf.a.flipV === '1') s.flipV = true; }
  // κείμενο
  const tb = kid(sp, 'txBody');
  if (tb) {
    const paras = kids(tb, 'p'); const lines = paras.map((p) => kids(p, 'r').map((r) => text(kid(r, 't'))).join('') + kids(p, 'fld').map((r) => text(kid(r, 't'))).join(''));
    s.text = lines.join('\n').replace(/\n+$/, '');
    const r0 = find(tb, 'rPr') || find(tb, 'defRPr') || find(tb, 'endParaRPr'); const font = { size: r0?.a.sz ? +r0.a.sz / 100 : 11 };
    if (r0?.a.b === '1') font.b = true; if (r0?.a.i === '1') font.i = true; if (r0?.a.u && r0.a.u !== 'none') font.u = true;
    const col = r0 && colorOf(kid(r0, 'solidFill'), theme); font.color = col || (style && colorOf(kid(style, 'fontRef'), theme)) || (s.kind === 'textbox' || !s.fill ? '#000000' : '#FFFFFF');
    const lat = r0 && kid(r0, 'latin')?.a.typeface; if (lat && !/^\+/.test(lat)) font.name = lat; s.font = font;
    const al = kid(paras[0] || {}, 'pPr')?.a.algn; s.align = al === 'ctr' ? 'ctr' : al === 'r' ? 'r' : al === 'just' ? 'l' : s.kind === 'textbox' ? 'l' : al ? 'l' : 'l';
    if (!al && s.kind === 'shape') s.align = 'l';
    const anc = kid(tb, 'bodyPr')?.a.anchor; s.valign = anc === 'ctr' ? 'ctr' : anc === 'b' ? 'b' : 't';
  } else { s.text = ''; s.font = { size: 11, color: '#000000' }; s.align = 'ctr'; s.valign = 'ctr'; }
  const mac = sp.a.macro; if (mac) s.macro = mac.replace(/^\[\d+\]!/, '').replace(/^.*!/, '') || undefined;
  if (sp.a.textlink) s.textLink = '=' + sp.a.textlink;
  return s;
}
function custPts(cust) {
  const path = find(cust, 'path'); if (!path) return null; const W = +path.a.w || 1; const H = +path.a.h || 1; const pts = [];
  for (const el of path.c.filter((x) => typeof x === 'object')) { const p = find(el, 'pt'); if (p && /moveTo|lnTo/.test(el.n)) pts.push([+p.a.x / W, +p.a.y / H]); }
  return pts.length >= 3 ? pts : null;
}
/** Θέση/μέγεθος από xfrm (EMU) → px. */
const box = (xf) => { const off = kid(xf, 'off'); const ext = kid(xf, 'ext'); return { x: +(off?.a.x || 0) / EMU, y: +(off?.a.y || 0) / EMU, w: +(ext?.a.cx || 0) / EMU, h: +(ext?.a.cy || 0) / EMU }; };

/**
 * Σχήματα/εικόνες/ομάδες από μια αγκύρωση του σχεδίου. pos: { anchor, w, h } (από readAnchor).
 * media(rId) → { mime, data } · posAt(xpx, ypx) → anchor. Επιστρέφει λίστα σχημάτων (μία ομάδα μπορεί να δώσει πολλά).
 */
export function readDrawingAnchor(anc, pos, { media, theme, posAt, diagram }) {
  const out = []; const el = anc.c.find((x) => typeof x === 'object' && /^(sp|pic|grpSp|cxnSp|graphicFrame)$/.test(x.n.replace(/^.*:/, '')));
  if (!el) return out; const tag = el.n.replace(/^.*:/, '');
  const fromFlags = (s) => { const cd = kid(anc, 'clientData'); if (cd?.a.fPrintsWithSheet === '0') s.noPrint = true; return s; };
  if (tag === 'pic') {
    const blip = find(el, 'blip'); const rid = blip && (blip.a['r:embed'] || Object.entries(blip.a).find(([k]) => /:embed$/.test(k))?.[1]); const m = rid && media(rid); if (!m) return out;
    const nv = find(el, 'cNvPr'); const xf = find(kid(el, 'spPr') || el, 'xfrm'); const ln = find(el, 'ln');
    const s = { kind: 'image', media: m.id, name: nv?.a.name, alt: nv?.a.descr || undefined, ...pos };
    if (xf?.a.rot) s.rot = Math.round(+xf.a.rot / 60000) % 360 || undefined; if (xf?.a.flipH === '1') s.flipH = true; if (xf?.a.flipV === '1') s.flipV = true;
    if (ln && kid(ln, 'solidFill')) { s.line = colorOf(kid(ln, 'solidFill'), theme); s.lineW = ln.a.w ? +(+ln.a.w / PT).toFixed(2) : 0.75; }
    out.push(fromFlags(s)); return out;
  }
  if (tag === 'sp' || tag === 'cxnSp') { out.push(fromFlags({ ...readSp(el, theme), ...pos })); return out; }
  if (tag === 'grpSp') {
    const nv = find(el, 'cNvPr'); const d = nv?.a.descr || '';
    if (d.startsWith(SMART)) { try { const j = JSON.parse(d.slice(SMART.length)); out.push(fromFlags({ kind: 'smartart', name: nv.a.name, layout: j.layout, items: j.items, style: j.style, ...pos })); return out; } catch { /* συνέχεια ως ομάδα */ } }
    flattenGroup(el, null, theme, posAt, out, media); return out;
  }
  if (tag === 'graphicFrame' && find(el, 'relIds') && diagram) { // SmartArt του Office: διαβάζονται τα σχήματα του «σχεδίου διαγράμματος»
    const dsp = diagram(); if (!dsp) return out; const gx = find(el, 'xfrm'); void gx;
    const base = { x: pos.px, y: pos.py };
    for (const sp of dsp) { const s = readSp(sp, theme); const xf = find(kid(sp, 'spPr') || sp, 'xfrm'); if (!xf) continue; const b = box(xf); if (!b.w && !b.h) continue; out.push({ ...s, ...posAt(base.x + b.x, base.y + b.y), w: Math.max(1, b.w), h: Math.max(1, b.h) }); }
  }
  return out;
}
function flattenGroup(g, parentMap, theme, posAt, out, media) {
  const gp = kid(g, 'grpSpPr'); const xf = gp && kid(gp, 'xfrm'); const b = xf ? box(xf) : { x: 0, y: 0, w: 1, h: 1 };
  const chOff = xf && kid(xf, 'chOff'); const chExt = xf && kid(xf, 'chExt');
  const co = { x: +(chOff?.a.x || 0) / EMU, y: +(chOff?.a.y || 0) / EMU }; const ce = { w: +(chExt?.a.cx || 0) / EMU || b.w || 1, h: +(chExt?.a.cy || 0) / EMU || b.h || 1 };
  const sx = (b.w || 1) / ce.w; const sy = (b.h || 1) / ce.h;
  const map = (x, y) => { let X = b.x + (x - co.x) * sx; let Y = b.y + (y - co.y) * sy; if (parentMap) [X, Y] = parentMap(X, Y); return [X, Y]; };
  const scale = parentMap ? parentMap.scale : [1, 1]; const tot = [sx * scale[0], sy * scale[1]]; map.scale = tot;
  for (const ch of g.c.filter((x) => typeof x === 'object')) {
    const t = ch.n.replace(/^.*:/, '');
    if (t === 'grpSp') { flattenGroup(ch, map, theme, posAt, out, media); continue; }
    if (t !== 'sp' && t !== 'cxnSp' && t !== 'pic') continue;
    const cx = find(kid(ch, 'spPr') || ch, 'xfrm'); if (!cx) continue; const cb = box(cx); const [X, Y] = map(cb.x, cb.y);
    const w = Math.max(0.01, cb.w * tot[0]); const h = Math.max(0.01, cb.h * tot[1]);
    if (t === 'pic') { const sub = readDrawingAnchor({ c: [ch] }, { ...posAt(X, Y), w, h }, { media, theme, posAt }); out.push(...sub); continue; }
    out.push({ ...readSp(ch, theme), ...posAt(X, Y), w, h });
  }
}

/** Στοιχεία ελέγχου φόρμας από το VML του φύλλου. */
export function readControlsVml(vml, posFromAnchor) {
  const out = []; if (!vml) return out;
  const T = { Button: 'button', Checkbox: 'checkbox', Radio: 'option', Drop: 'combo', List: 'list', Spin: 'spin', Scroll: 'scroll', Label: 'label', GBox: 'group' };
  for (const m of vml.matchAll(/<v:shape\b([^>]*)>([\s\S]*?)<\/v:shape>/g)) {
    const cd = /<x:ClientData\s+ObjectType="(\w+)"\s*>([\s\S]*?)<\/x:ClientData>/.exec(m[2]); if (!cd || !T[cd[1]]) continue; const body = cd[2];
    const tagv = (n) => { const r = new RegExp(`<x:${n}>([^<]*)</x:${n}>`).exec(body); return r ? r[1].trim() : null; }; const has = (n) => new RegExp(`<x:${n}\\s*/>|<x:${n}>`).test(body);
    const a = (tagv('Anchor') || '').split(',').map((x) => +x.trim()); if (a.length < 8) continue;
    const type = T[cd[1]]; const ctl = { type };
    const link = tagv('FmlaLink'); if (link) ctl.link = '=' + absRef(link); const range = tagv('FmlaRange'); if (range) ctl.range = '=' + absRef(range);
    const mac = tagv('FmlaMacro'); if (mac) ctl.macro = mac.replace(/^\[\d+\]!/, '').replace(/^.*!/, '');
    if (type === 'checkbox' || type === 'option') { const ck = tagv('Checked'); if (ck && ck !== '0') ctl.checked = true; }
    if (type === 'combo') ctl.lines = +(tagv('DropLines') || 8);
    if (type === 'combo' || type === 'list') { const sel = tagv('Sel'); if (sel) ctl.val = +sel; }
    if (type === 'spin' || type === 'scroll') { ctl.val = +(tagv('Val') || 0); ctl.min = +(tagv('Min') || 0); ctl.max = +(tagv('Max') ?? 100); ctl.inc = +(tagv('Inc') || 1); ctl.page = +(tagv('Page') || 10); }
    void has;
    const txt = /<v:textbox[^>]*>([\s\S]*?)<\/v:textbox>/.exec(m[2]); const label = txt ? txt[1].replace(/<br\s*\/?>/gi, '\n').replace(/<[^>]+>/g, '').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&amp;/g, '&').trim() : '';
    const pos = posFromAnchor(a);
    out.push({ kind: 'control', ctl, text: label, ...pos, ...(tagv('PrintObject') === 'False' ? { noPrint: true } : {}) });
  }
  return out;
}
/** «A1» / «Φύλλο1!A1:B3» → με απόλυτες αναφορές και όνομα φύλλου όπου υπάρχει. */
function absRef(t) {
  const m = /^(.*)!(.+)$/.exec(t); const a = (m ? m[2] : t).replace(/\$?([A-Za-z]{1,3})\$?(\d+)/g, (x, c, r) => `$${c.toUpperCase()}$${r}`);
  return m ? `${m[1]}!${a}` : a;
}
export { colName, parseRange, parseA1 };
