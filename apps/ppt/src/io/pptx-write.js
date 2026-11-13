// Εγγραφή παρουσίασης σε .pptx (Office Open XML / PresentationML), συμβατό με το PowerPoint.
// Γράφονται: θέμα, «αφεντικό» διαφανειών, διατάξεις, διαφάνειες (σχήματα, εικόνες, πίνακες, κείμενο),
// σημειώσεις ομιλητή, μεταβάσεις, ιδιότητες εγγράφου.
import { zipSync, strToU8 } from 'fflate';
import { timingXml } from '../core/anim.js';
import { parseColorRef, layoutOf, textDefaults, levelDefaults, resolveColor } from '../core/model.js';
import { bulletOf } from '../core/text.js';

const EMU = 12700; const E = (pt) => Math.round((pt || 0) * EMU);
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const esc = (s) => String(s ?? '').replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, '').replace(/[&<>]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' })[c]);
const escA = (s) => esc(s).replace(/"/g, '&quot;').replace(/\n/g, '&#10;');
const hx = (c) => c.replace('#', '').toUpperCase().padEnd(6, '0').slice(0, 6);

/* ---------- χρώματα, γεμίσματα, γραμμές ---------- */
export function clr(c) {
  if (!c) return '';
  if (c[0] === '#') return `<a:srgbClr val="${hx(c)}"/>`;
  const { key, mods } = parseColorRef(c);
  const val = { dk1: 'tx1', lt1: 'bg1', dk2: 'tx2', lt2: 'bg2' }[key] || key;
  const m = Object.entries({ lumMod: mods.lm, lumOff: mods.lo, shade: mods.shade, tint: mods.tint, alpha: mods.alpha }).filter(([, v]) => v != null).map(([k, v]) => `<a:${k} val="${v}"/>`).join('');
  if (/^[0-9a-f]{6}$/i.test(key)) return m ? `<a:srgbClr val="${key.toUpperCase()}">${m}</a:srgbClr>` : `<a:srgbClr val="${key.toUpperCase()}"/>`;
  return m ? `<a:schemeClr val="${val}">${m}</a:schemeClr>` : `<a:schemeClr val="${val}"/>`;
}
function fillXml(f, rels) {
  if (f === undefined) return '';
  if (!f) return '<a:noFill/>';
  if (typeof f === 'object' && f.grad) {
    const stops = f.stops || f.grad.map((c, i, a) => [i / Math.max(1, a.length - 1), c]);
    return `<a:gradFill rotWithShape="1"><a:gsLst>${stops.map(([o, c]) => `<a:gs pos="${Math.round(o * 100000)}">${clr(c)}</a:gs>`).join('')}</a:gsLst><a:lin ang="${Math.round(((f.ang ?? 90) % 360) * 60000)}" scaled="0"/></a:gradFill>`;
  }
  if (typeof f === 'object' && f.img) { const rid = rels.media(f.img); return `<a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="${rid}"/><a:srcRect/><a:stretch><a:fillRect/></a:stretch></a:blipFill>`; }
  return `<a:solidFill>${clr(f)}</a:solidFill>`;
}
function lnXml(l) {
  if (l === undefined) return '';
  if (!l || !l.color) return '<a:ln><a:noFill/></a:ln>';
  return `<a:ln w="${E(l.w ?? 1)}">${fillXml(l.color)}${l.dash && l.dash !== 'solid' ? `<a:prstDash val="${l.dash}"/>` : ''}${l.head ? '<a:headEnd type="triangle"/>' : ''}${l.tail ? '<a:tailEnd type="triangle"/>' : ''}</a:ln>`;
}
const xfrm = (s, tag = 'a:xfrm') => `<${tag}${s.rot ? ` rot="${Math.round(s.rot * 60000)}"` : ''}${s.flipH ? ' flipH="1"' : ''}${s.flipV ? ' flipV="1"' : ''}><a:off x="${E(s.x)}" y="${E(s.y)}"/><a:ext cx="${E(Math.max(0, s.w))}" cy="${E(Math.max(0, s.h))}"/></${tag}>`;
const tf = (f, slot) => (f === 'major' ? `+mj-${slot}` : f === 'minor' ? `+mn-${slot}` : f);
const SHADOW = '<a:effectLst><a:outerShdw blurRad="50800" dist="38100" dir="2700000" algn="tl" rotWithShape="0"><a:prstClr val="black"><a:alpha val="40000"/></a:prstClr></a:outerShdw></a:effectLst>';

/* ---------- κείμενο ---------- */
function rPr(r, tag = 'a:rPr') {
  const at = [`lang="${r.lang || 'el-GR'}"`];
  if (r.sz) at.push(`sz="${Math.round(r.sz * 100)}"`); if (r.b != null) at.push(`b="${r.b ? 1 : 0}"`); if (r.i) at.push('i="1"');
  if (r.u) at.push('u="sng"'); if (r.s) at.push('strike="sngStrike"'); if (r.sup) at.push(`baseline="${Math.round(r.sup * 1000)}"`);
  at.push('dirty="0"');
  const inner = (r.color ? `<a:solidFill>${clr(r.color)}</a:solidFill>` : '') + (r.hl ? `<a:highlight>${clr(r.hl)}</a:highlight>` : '') + (r.font ? `<a:latin typeface="${escA(tf(r.font, 'lt'))}"/><a:ea typeface="${escA(tf(r.font, 'ea'))}"/><a:cs typeface="${escA(tf(r.font, 'cs'))}"/>` : '') + (r.linkRid ? `<a:hlinkClick r:id="${r.linkRid}"/>` : '');
  return inner ? `<${tag} ${at.join(' ')}>${inner}</${tag}>` : `<${tag} ${at.join(' ')}/>`;
}
function pPr(p, def) {
  const at = [];
  if (p.marL != null) at.push(`marL="${E(p.marL)}"`); if (p.indent != null) at.push(`indent="${E(p.indent)}"`);
  if (p.lvl) at.push(`lvl="${p.lvl}"`); if (p.algn) at.push(`algn="${p.algn}"`);
  let inner = '';
  if (p.lnPts) inner += `<a:lnSpc><a:spcPts val="${Math.round(p.lnPts * 100)}"/></a:lnSpc>`; else if (p.lnSpc) inner += `<a:lnSpc><a:spcPct val="${Math.round(p.lnSpc * 1000)}"/></a:lnSpc>`;
  if (p.spcBef != null) inner += `<a:spcBef><a:spcPts val="${Math.round(p.spcBef * 100)}"/></a:spcBef>`;
  if (p.spcAft != null) inner += `<a:spcAft><a:spcPts val="${Math.round(p.spcAft * 100)}"/></a:spcAft>`;
  if (p.bullet === 'none') inner += '<a:buNone/>';
  else if (p.bullet) {
    const b = p.bullet;
    if (b.color) inner += `<a:buClr>${clr(b.color)}</a:buClr>`; if (b.size) inner += `<a:buSzPct val="${Math.round(b.size * 1000)}"/>`;
    if (b.num) inner += `<a:buFont typeface="+mj-lt"/><a:buAutoNum type="${b.num}"${b.start > 1 ? ` startAt="${b.start}"` : ''}/>`;
    else inner += `<a:buFont typeface="${escA(b.font || 'Arial')}"/><a:buChar char="${escA(b.char || '•')}"/>`;
    if (!def?.bullets && p.marL == null) { const ld = levelDefaults({ ...def, bullets: true }, p.lvl || 0); at.push(`marL="${E(ld.marL)}"`, `indent="${E(ld.indent)}"`); }
  }
  return at.length || inner ? `<a:pPr${at.length ? ' ' + at.join(' ') : ''}${inner ? `>${inner}</a:pPr>` : '/>'}` : '';
}
function txBody(text, def, rels, tag = 'p:txBody') {
  const t = text || { paras: [{ runs: [{ t: '' }] }] };
  const [l, tp, r, b] = t.inset || [7.2, 3.6, 7.2, 3.6];
  const fit = t.autofit === 'norm' ? '<a:normAutofit/>' : t.autofit === 'shape' ? '<a:spAutoFit/>' : '<a:noAutofit/>';
  const body = `<a:bodyPr wrap="${t.wrap === false ? 'none' : 'square'}" lIns="${E(l)}" tIns="${E(tp)}" rIns="${E(r)}" bIns="${E(b)}" rtlCol="0" anchor="${t.anchor || 't'}"${t.vert ? ` vert="${t.vert}"` : ''}>${fit}</a:bodyPr>`;
  const paras = (t.paras?.length ? t.paras : [{ runs: [{ t: '' }] }]).map((p) => {
    const runs = p.runs.filter((x) => x.br || x.t).map((x) => {
      if (x.br) return `<a:br>${rPr(x)}</a:br>`;
      const y = { ...x }; if (x.link) y.linkRid = rels.link(x.link);
      return `<a:r>${rPr(y)}<a:t>${esc(x.t)}</a:t></a:r>`;
    }).join('');
    const end = p.end || p.runs.at(-1) || {};
    return `<a:p>${pPr(p, def)}${runs}${rPr({ sz: end.sz, lang: 'el-GR' }, 'a:endParaRPr')}</a:p>`;
  }).join('');
  return `<${tag}>${body}<a:lstStyle/>${paras}</${tag}>`;
}

/* ---------- σχήματα ---------- */
const PH = { ctrTitle: 'ctrTitle', title: 'title', subTitle: 'subTitle', body: 'body', pic: 'pic', obj: 'obj', dt: 'dt', ftr: 'ftr', sldNum: 'sldNum' };
function phXml(ph) { if (!ph) return '<p:nvPr/>'; const t = PH[ph.type] || 'body'; return `<p:nvPr><p:ph${t !== 'obj' ? ` type="${t}"` : ''}${ph.idx ? ` idx="${ph.idx}"` : ''}${ph.sz ? ` sz="${ph.sz}"` : ''}/></p:nvPr>`; }

function shapeXml(s, id, ctx) {
  const name = escA(s.name || `Σχήμα ${id}`); const descr = s.alt ? ` descr="${escA(s.alt)}"` : '';
  if (s.kind === 'pic') {
    const rid = ctx.rels.media(s.media); const c = s.crop;
    const src = c ? `<a:srcRect${c.l ? ` l="${Math.round(c.l * 100000)}"` : ''}${c.t ? ` t="${Math.round(c.t * 100000)}"` : ''}${c.r ? ` r="${Math.round(c.r * 100000)}"` : ''}${c.b ? ` b="${Math.round(c.b * 100000)}"` : ''}/>` : '';
    return `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="${name}"${descr}/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>${phXml(s.ph)}</p:nvPicPr><p:blipFill><a:blip r:embed="${rid}"/>${src}<a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrm(s)}<a:prstGeom prst="${s.geom || 'rect'}"><a:avLst/></a:prstGeom>${s.line?.color ? lnXml(s.line) : ''}${s.shadow ? SHADOW : ''}</p:spPr></p:pic>`;
  }
  if (s.kind === 'table') return tableXml(s, id, name, ctx);
  if (s.kind === 'other') return '';
  const def = ctx.def(s);
  const isPh = !!s.ph;
  const geom = isPh && (!s.geom || s.geom === 'rect') ? '' : `<a:prstGeom prst="${s.geom || 'rect'}"><a:avLst/></a:prstGeom>`;
  const sp = `<p:spPr>${isPh && s.inheritPos ? '' : xfrm(s)}${geom || (isPh ? '' : '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>')}${isPh && s.fill == null ? '' : fillXml(s.fill, ctx.rels)}${isPh && s.line == null ? '' : lnXml(s.line)}${s.shadow ? SHADOW : ''}</p:spPr>`;
  const style = !isPh && !s.textbox ? `<p:style><a:lnRef idx="2"><a:schemeClr val="accent1"><a:shade val="15000"/></a:schemeClr></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>` : '';
  const txt = s.text || (!isPh && !s.textbox && !s.decor) ? txBody(bake(s.text, def), def, ctx.rels) : '';
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"${descr}/><p:cNvSpPr${s.textbox ? ' txBox="1"' : ''}>${isPh ? '<a:spLocks noGrp="1"/>' : ''}</p:cNvSpPr>${phXml(s.ph)}</p:nvSpPr>${sp}${style}${txt}</p:sp>`;
}
/** Οι προεπιλογές της διάταξης γράφονται ρητά στο κείμενο (ώστε το αρχείο να εμφανίζεται ίδιο παντού). */
function bake(text, def) {
  if (!text) return text;
  return { ...text, paras: text.paras.map((p) => {
    const ld = levelDefaults(def, p.lvl || 0); const bul = bulletOf(p, def);
    const q = { ...p, algn: p.algn || (def.algn !== 'l' ? def.algn : undefined), runs: p.runs.map((r) => ({ ...r, sz: r.sz ?? p.sz ?? ld.sz, font: r.font ?? def.font, color: r.color ?? def.color, b: r.b ?? (def.b || undefined) })) };
    if (def.lnSpc && def.lnSpc !== 100 && p.lnSpc == null && !p.lnPts) q.lnSpc = def.lnSpc;
    if (!bul) q.bullet = 'none'; else if (!p.bullet) q.bullet = { char: '•' };
    if (bul && p.marL == null) { q.marL = ld.marL; q.indent = ld.indent; }
    if (p.spcBef == null && def.bullets) q.spcBef = 10;
    q.end = { sz: (p.end?.sz) ?? q.runs.at(-1)?.sz ?? ld.sz };
    return q;
  }) };
}
function tableXml(s, id, name, ctx) {
  const t = s.table; const sw = t.cols.reduce((a, b) => a + b, 0) || 1; const kx = s.w / sw; const st = t.style || {}; const acc = st.accent || 'accent1';
  const rows = t.rows.map((row, r) => {
    const header = st.firstRow !== false && r === 0; const band = st.bandRow !== false && !header && (r - (st.firstRow !== false ? 1 : 0)) % 2 === 0;
    const def = { sz: 18, font: 'minor', color: header ? 'bg1' : 'tx1', algn: 'l', b: header, bullets: false };
    const cells = row.cells.map((c) => {
      const fill = c.fill !== undefined ? c.fill : header ? acc : band ? `${acc}/lm20000/lo80000` : `${acc}/lm10000/lo90000`;
      const ln = (side) => `<a:${side} w="12700"><a:solidFill>${clr(c.border || '#FFFFFF')}</a:solidFill></a:${side}>`;
      const attrs = `${c.gridSpan > 1 ? ` gridSpan="${c.gridSpan}"` : ''}${c.rowSpan > 1 ? ` rowSpan="${c.rowSpan}"` : ''}${c.hMerge ? ' hMerge="1"' : ''}${c.vMerge ? ' vMerge="1"' : ''}`;
      return `<a:tc${attrs}>${txBody(bake(c.text || { paras: [{ runs: [{ t: '' }] }] }, def), def, ctx.rels, 'a:txBody').replace(/<a:bodyPr[^>]*>.*?<\/a:bodyPr>/, '<a:bodyPr/>')}<a:tcPr${c.anchor ? ` anchor="${c.anchor}"` : ''}>${ln('lnL')}${ln('lnR')}${ln('lnT')}${ln('lnB')}${fillXml(fill, ctx.rels)}</a:tcPr></a:tc>`;
    }).join('');
    return `<a:tr h="${E(row.h)}">${cells}</a:tr>`;
  }).join('');
  return `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="${name}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>${xfrm(s, 'p:xfrm')}<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="${st.firstRow !== false ? 1 : 0}" bandRow="${st.bandRow !== false ? 1 : 0}"/><a:tblGrid>${t.cols.map((w) => `<a:gridCol w="${E(w * kx)}"/>`).join('')}</a:tblGrid>${rows}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
}
function bgXml(bg, rels) { if (!bg) return ''; if (typeof bg === 'string' && /^(bg1|lt1)$/.test(bg)) return ''; return `<p:bg><p:bgPr>${fillXml(bg, rels)}<a:effectLst/></p:bgPr></p:bg>`; }
const TRANS = { fade: '<p:fade/>', push: (d) => `<p:push dir="${d || 'u'}"/>`, wipe: (d) => `<p:wipe dir="${d || 'r'}"/>`, split: (d) => `<p:split orient="${d === 'vert' ? 'vert' : 'horz'}" dir="out"/>`, cover: (d) => `<p:cover dir="${d || 'l'}"/>`, pull: (d) => `<p:pull dir="${d || 'l'}"/>`, cut: '<p:cut/>', zoom: '<p:zoom/>', dissolve: '<p:dissolve/>', randomBar: '<p:randomBar dir="vert"/>', circle: '<p:circle/>', wheel: '<p:wheel spokes="4"/>', blinds: '<p:blinds dir="horz"/>', checker: '<p:checker dir="horz"/>', newsflash: '<p:newsflash/>', plus: '<p:plus/>', diamond: '<p:diamond/>' };
function transXml(t) {
  if (!t || !t.type || t.type === 'none') return t?.advAfter != null ? `<p:transition advTm="${Math.round(t.advAfter * 1000)}"${t.advClick === false ? ' advClick="0"' : ''}/>` : '';
  const x = TRANS[t.type]; const el = typeof x === 'function' ? x(t.dir) : x || '<p:fade/>';
  const dur = t.dur ?? 0.7; const spd = dur <= 0.5 ? 'fast' : dur >= 1 ? 'slow' : 'med';
  return `<p:transition spd="${spd}"${t.advClick === false ? ' advClick="0"' : ''}${t.advAfter != null ? ` advTm="${Math.round(t.advAfter * 1000)}"` : ''}>${el}</p:transition>`;
}

/* ---------- σχέσεις ---------- */
class Rels {
  constructor(pres, pkg, path) { this.pres = pres; this.pkg = pkg; this.list = []; this.byMedia = new Map(); this.path = path; }
  add(type, target, mode) { const id = `rId${this.list.length + 1}`; this.list.push({ id, type, target, mode }); return id; }
  media(mediaId) {
    if (this.byMedia.has(mediaId)) return this.byMedia.get(mediaId);
    const m = this.pres.media[mediaId]; if (!m) return this.add(`${R}/image`, '../media/missing.png');
    const file = this.pkg.mediaFile(mediaId, m); const id = this.add(`${R}/image`, `../media/${file}`); this.byMedia.set(mediaId, id); return id;
  }
  link(url) { return this.add(`${R}/hyperlink`, url, 'External'); }
  xml() { return `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${this.list.map((r) => `<Relationship Id="${r.id}" Type="${r.type}" Target="${escA(r.target)}"${r.mode ? ` TargetMode="${r.mode}"` : ''}/>`).join('')}</Relationships>`; }
}
const EXT = { 'image/png': 'png', 'image/jpeg': 'jpeg', 'image/gif': 'gif', 'image/svg+xml': 'svg', 'image/webp': 'png', 'image/bmp': 'bmp' };

/* ---------- θέμα ---------- */
function themeXml(th, name = 'Θέμα του Office') {
  const c = th.colors; const sys = (k, v) => `<a:${k}><a:srgbClr val="${hx(v)}"/></a:${k}>`;
  const fmt = `<a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:lumMod val="110000"/><a:satMod val="105000"/><a:tint val="67000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:lumMod val="105000"/><a:satMod val="109000"/><a:tint val="81000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill><a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:satMod val="103000"/><a:lumMod val="102000"/><a:tint val="94000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:lumMod val="99000"/><a:satMod val="120000"/><a:shade val="78000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill></a:fillStyleLst><a:lnStyleLst><a:ln w="12700" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln><a:ln w="19050" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln><a:ln w="25400" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst><a:outerShdw blurRad="57150" dist="19050" dir="5400000" algn="ctr" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="63000"/></a:srgbClr></a:outerShdw></a:effectLst></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"><a:tint val="95000"/><a:satMod val="170000"/></a:schemeClr></a:solidFill><a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:tint val="93000"/><a:satMod val="150000"/><a:shade val="98000"/><a:lumMod val="102000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:shade val="63000"/><a:satMod val="120000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill></a:bgFillStyleLst></a:fmtScheme>`;
  return `${HEAD}<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="${escA(th.name || name)}"><a:themeElements><a:clrScheme name="${escA(th.name || 'Office')}">${sys('dk1', c.dk1)}${sys('lt1', c.lt1)}${sys('dk2', c.dk2)}${sys('lt2', c.lt2)}${['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'].map((k) => sys(k, c[k])).join('')}</a:clrScheme><a:fontScheme name="${escA(th.name || 'Office')}"><a:majorFont><a:latin typeface="${escA(th.fonts.major)}"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="${escA(th.fonts.minor)}"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>${fmt}</a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>`;
}
const CLRMAP = '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>';
function lvlStyles(kind) {
  const out = [];
  for (let l = 0; l < 9; l++) {
    if (kind === 'title') { out.push(`<a:lvl${l + 1}pPr algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:spcBef><a:spcPct val="0"/></a:spcBef><a:buNone/><a:defRPr sz="4400" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mj-lt"/><a:ea typeface="+mj-ea"/><a:cs typeface="+mj-cs"/></a:defRPr></a:lvl${l + 1}pPr>`); break; }
    const ld = levelDefaults({ sz: 28, bullets: kind === 'body' }, l);
    out.push(`<a:lvl${l + 1}pPr marL="${E(kind === 'body' ? ld.marL : l * 36)}" indent="${E(kind === 'body' ? ld.indent : 0)}" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:lnSpc><a:spcPct val="${kind === 'body' ? 90000 : 100000}"/></a:lnSpc><a:spcBef><a:spcPts val="${kind === 'body' ? 1000 : 0}"/></a:spcBef>${kind === 'body' ? '<a:buFont typeface="Arial" panose="020B0604020202020204" pitchFamily="34" charset="0"/><a:buChar char="•"/>' : ''}<a:defRPr sz="${kind === 'body' ? ld.sz * 100 : 1800}" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl${l + 1}pPr>`);
  }
  return out.join('');
}

/* ---------- πακέτο ---------- */
/**
 * Παρουσίαση → bytes .pptx. opts: { kind: 'pptx'|'ppsx'|'potx' }
 * Επιστρέφει { bytes, losses } (losses: όσα δεν γράφτηκαν).
 */
export function writePptx(pres, opts = {}) {
  const files = {}; const ct = []; const losses = new Set();
  const put = (path, s, type) => { files[path] = typeof s === 'string' ? strToU8(s) : s; if (type) ct.push([`/${path}`, type]); };
  const mediaFiles = new Map(); let mediaN = 0;
  const pkg = { mediaFile(id, m) { if (!mediaFiles.has(id)) { const ext = EXT[m.mime] || 'png'; const name = `image${++mediaN}.${ext}`; mediaFiles.set(id, name); put(`ppt/media/${name}`, b64(m.data)); } return mediaFiles.get(id); } };
  const T = 'application/vnd.openxmlformats-officedocument.presentationml';
  // θέμα
  put('ppt/theme/theme1.xml', themeXml(pres.theme), 'application/vnd.openxmlformats-officedocument.theme+xml');
  // αφεντικό και διατάξεις
  const layouts = pres.layouts; const objL = layouts.find((l) => l.type === 'obj') || layouts[0];
  const mRels = new Rels(pres, pkg); const layoutRids = layouts.map((L, i) => mRels.add(`${R}/slideLayout`, `../slideLayouts/slideLayout${i + 1}.xml`)); mRels.add(`${R}/theme`, '../theme/theme1.xml');
  const mCtx = { rels: mRels, def: (s) => s.def || {} };
  let nid = 2; const msp = objL.phs.map((p) => shapeXml({ ...p, text: { ...p.text, paras: [{ runs: [{ t: p.ph.type === 'title' ? 'Επεξεργασία στυλ τίτλου' : 'Επεξεργασία στυλ κειμένου' }] }] } }, nid++, mCtx)).join('');
  const masterBg = pres.theme.bg && pres.theme.bg !== 'bg1' ? bgXml(pres.theme.bg, mRels) : '<p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>';
  put('ppt/slideMasters/slideMaster1.xml', `${HEAD}<p:sldMaster ${NS}><p:cSld>${masterBg}<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>${msp}</p:spTree></p:cSld>${CLRMAP}<p:sldLayoutIdLst>${layouts.map((_, i) => `<p:sldLayoutId id="${2147483649 + i}" r:id="${layoutRids[i]}"/>`).join('')}</p:sldLayoutIdLst><p:txStyles><p:titleStyle>${lvlStyles('title')}</p:titleStyle><p:bodyStyle>${lvlStyles('body')}</p:bodyStyle><p:otherStyle>${lvlStyles('other')}</p:otherStyle></p:txStyles></p:sldMaster>`, `${T}.slideMaster+xml`);
  put('ppt/slideMasters/_rels/slideMaster1.xml.rels', mRels.xml());
  const LTYPE = { title: 'title', obj: 'obj', secHead: 'secHead', twoObj: 'twoObj', twoTxTwoObj: 'twoTxTwoObj', titleOnly: 'titleOnly', blank: 'blank', objTx: 'objTx', picTx: 'picTx' };
  layouts.forEach((L, i) => {
    const rels = new Rels(pres, pkg); rels.add(`${R}/slideMaster`, '../slideMasters/slideMaster1.xml');
    const ctx = { rels, def: (s) => s.def || {} }; let id = 2;
    const decor = L.decor.map((d) => shapeXml({ ...d, decor: true }, id++, ctx)).join('');
    const phs = L.phs.map((p) => {
      const lst = p.def ? `<a:lstStyle><a:lvl1pPr${p.def.algn && p.def.algn !== 'l' ? ` algn="${p.def.algn}"` : ''}>${p.def.bullets ? '' : '<a:buNone/>'}<a:defRPr sz="${Math.round((p.def.sz || 18) * 100)}"${p.def.b ? ' b="1"' : ''}>${p.def.color ? `<a:solidFill>${clr(p.def.color)}</a:solidFill>` : ''}</a:defRPr></a:lvl1pPr></a:lstStyle>` : '<a:lstStyle/>';
      const xml = shapeXml({ ...p, text: p.ph.type === 'pic' ? null : { ...p.text, paras: [{ runs: [{ t: p.ph.type === 'title' || p.ph.type === 'ctrTitle' ? 'Κάντε κλικ για να επεξεργαστείτε τον τίτλο' : 'Κάντε κλικ για να επεξεργαστείτε το κείμενο' }] }] } }, id++, { ...ctx, def: () => ({ ...p.def, bullets: p.def?.bullets }) });
      return xml.replace('<a:lstStyle/>', lst);
    }).join('');
    put(`ppt/slideLayouts/slideLayout${i + 1}.xml`, `${HEAD}<p:sldLayout ${NS} type="${LTYPE[L.type] || 'cust'}" preserve="1"><p:cSld name="${escA(L.name)}">${bgXml(L.bg, rels)}<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>${decor}${phs}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`, `${T}.slideLayout+xml`);
    put(`ppt/slideLayouts/_rels/slideLayout${i + 1}.xml.rels`, rels.xml());
  });
  // διαφάνειες
  const hasNotes = pres.slides.some((s) => s.notes?.trim());
  const presRels = new Rels(pres, pkg); presRels.add(`${R}/slideMaster`, 'slideMasters/slideMaster1.xml');
  const sldIds = []; const cmAuthors = new Map();
  pres.slides.forEach((sl, i) => {
    const n = i + 1; const rels = new Rels(pres, pkg); const L = layoutOf(pres, sl);
    rels.add(`${R}/slideLayout`, `../slideLayouts/slideLayout${layouts.indexOf(L) + 1}.xml`);
    if (sl.comments?.length) {
      // σχόλια (κλασική μορφή PowerPoint· οι απαντήσεις συνδέονται με p15:threadingInfo)
      const aid = (name) => { if (!cmAuthors.has(name)) cmAuthors.set(name, { id: cmAuthors.size, last: 0 }); return cmAuthors.get(name); };
      const dt = (d) => { try { return new Date(d).toISOString().replace('Z', ''); } catch { return new Date().toISOString().replace('Z', ''); } };
      let x = ''; for (const c of sl.comments) {
        if (!c.text && !c.replies?.length) continue;
        const a = aid(c.author || 'Χρήστης'); const idx = ++a.last; const pos = `<p:pos x="${Math.round(c.x * 8)}" y="${Math.round(c.y * 8)}"/>`;
        x += `<p:cm authorId="${a.id}" dt="${dt(c.date)}" idx="${idx}">${pos}<p:text>${esc(c.text || '')}</p:text></p:cm>`;
        for (const r of c.replies || []) { const ra = aid(r.author || 'Χρήστης'); const ri = ++ra.last; x += `<p:cm authorId="${ra.id}" dt="${dt(r.date)}" idx="${ri}">${pos}<p:text>${esc(r.text)}</p:text><p:extLst><p:ext uri="{C676402C-5697-4E1C-873F-D02D1690AC5C}"><p15:threadingInfo xmlns:p15="http://schemas.microsoft.com/office/powerpoint/2012/main" timeZoneBias="0"><p15:parentCm authorId="${a.id}" idx="${idx}"/></p15:threadingInfo></p:ext></p:extLst></p:cm>`; }
      }
      if (x) { put(`ppt/comments/comment${n}.xml`, `${HEAD}<p:cmLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">${x}</p:cmLst>`, `${T}.comments+xml`); rels.add(`${R}/comments`, `../comments/comment${n}.xml`); }
    }
    const ctx = { rels, def: (s) => textDefaults(pres, sl, s) }; let id = 2;
    const spids = new Map(sl.shapes.map((s, i) => [s.id, 2 + i]));
    const shapes = sl.shapes.map((s) => { if (s.kind === 'other') losses.add(s.label || 'αντικείμενα'); return shapeXml(s, id++, ctx); }).join('');
    if (sl.notes?.trim()) {
      rels.add(`${R}/notesSlide`, `../notesSlides/notesSlide${n}.xml`);
      const nr = new Rels(pres, pkg); nr.add(`${R}/notesMaster`, '../notesMasters/notesMaster1.xml'); nr.add(`${R}/slide`, `../slides/slide${n}.xml`);
      const paras = sl.notes.split('\n').map((t) => `<a:p>${t ? `<a:r><a:rPr lang="el-GR" dirty="0"/><a:t>${esc(t)}</a:t></a:r>` : ''}<a:endParaRPr lang="el-GR"/></a:p>`).join('');
      put(`ppt/notesSlides/notesSlide${n}.xml`, `${HEAD}<p:notes ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Εικόνα διαφάνειας"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="Σημειώσεις"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${paras}</p:txBody></p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>`, `${T}.notesSlide+xml`);
      put(`ppt/notesSlides/_rels/notesSlide${n}.xml.rels`, nr.xml());
    }
    put(`ppt/slides/slide${n}.xml`, `${HEAD}<p:sld ${NS}${sl.hidden ? ' show="0"' : ''}${sl.hideDecor ? ' showMasterSp="0"' : ''}><p:cSld>${bgXml(sl.bg, rels)}<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>${shapes}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>${transXml(sl.transition)}${timingXml(sl, (sp) => spids.get(sp), (sp) => { const x = sl.shapes.find((q) => q.id === sp); return x?.kind === 'sp' && x.text?.paras?.some((p) => p.runs?.some((r) => r.t)); })}</p:sld>`, `${T}.slide+xml`);
    put(`ppt/slides/_rels/slide${n}.xml.rels`, rels.xml());
    sldIds.push(presRels.add(`${R}/slide`, `slides/slide${n}.xml`));
  });
  if (cmAuthors.size) {
    const ini = (n) => String(n).split(/\s+/).map((w) => w[0] || '').join('').slice(0, 3).toUpperCase();
    put('ppt/commentAuthors.xml', `${HEAD}<p:cmAuthorLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">${[...cmAuthors].map(([name, a]) => `<p:cmAuthor id="${a.id}" name="${escA(name)}" initials="${escA(ini(name))}" lastIdx="${a.last}" clrIdx="${a.id % 8}"/>`).join('')}</p:cmAuthorLst>`, `${T}.commentAuthors+xml`);
    presRels.add(`${R}/commentAuthors`, 'commentAuthors.xml');
  }
  let notesRid = '';
  if (hasNotes) {
    put('ppt/theme/theme2.xml', themeXml(pres.theme), 'application/vnd.openxmlformats-officedocument.theme+xml');
    const nr = new Rels(pres, pkg); nr.add(`${R}/theme`, '../theme/theme2.xml');
    put('ppt/notesMasters/notesMaster1.xml', `${HEAD}<p:notesMaster ${NS}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Εικόνα διαφάνειας"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg" idx="2"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="685800" y="1143000"/><a:ext cx="5486400" cy="3086100"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln w="12700"><a:solidFill><a:prstClr val="black"/></a:solidFill></a:ln></p:spPr></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="Σημειώσεις"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" sz="quarter" idx="3"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="685800" y="4400550"/><a:ext cx="5486400" cy="3600450"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="el-GR"/><a:t>Σημειώσεις</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld>${CLRMAP}<p:notesStyle><a:lvl1pPr marL="0" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1200" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl1pPr></p:notesStyle></p:notesMaster>`, `${T}.notesMaster+xml`);
    put('ppt/notesMasters/_rels/notesMaster1.xml.rels', nr.xml());
    notesRid = presRels.add(`${R}/notesMaster`, 'notesMasters/notesMaster1.xml');
  }
  presRels.add(`${R}/presProps`, 'presProps.xml'); presRels.add(`${R}/viewProps`, 'viewProps.xml'); presRels.add(`${R}/theme`, 'theme/theme1.xml'); presRels.add(`${R}/tableStyles`, 'tableStyles.xml');
  const kind = opts.kind || 'pptx';
  const mainType = kind === 'ppsx' ? `${T}.slideshow.main+xml` : kind === 'potx' ? `${T}.template.main+xml` : kind === 'pptm' ? 'application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml' : `${T}.presentation.main+xml`;
  const { w, h } = pres.size;
  put('ppt/presentation.xml', `${HEAD}<p:presentation ${NS} saveSubsetFonts="1"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>${notesRid ? `<p:notesMasterIdLst><p:notesMasterId r:id="${notesRid}"/></p:notesMasterIdLst>` : ''}${sldIds.length ? `<p:sldIdLst>${sldIds.map((rid, i) => `<p:sldId id="${256 + i}" r:id="${rid}"/>`).join('')}</p:sldIdLst>` : ''}<p:sldSz cx="${E(w)}" cy="${E(h)}"${Math.abs(w / h - 16 / 9) < 0.01 ? '' : Math.abs(w / h - 4 / 3) < 0.01 ? ' type="screen4x3"' : ''}/><p:notesSz cx="6858000" cy="9144000"/><p:defaultTextStyle><a:defPPr><a:defRPr lang="el-GR"/></a:defPPr>${lvlStyles('other')}</p:defaultTextStyle></p:presentation>`, mainType);
  put('ppt/_rels/presentation.xml.rels', presRels.xml());
  put('ppt/presProps.xml', `${HEAD}<p:presentationPr ${NS}${pres.loop ? '><p:showPr loop="1" showNarration="1"><p:present/><p:sldAll/><p:penClr><a:prstClr val="red"/></p:penClr></p:showPr></p:presentationPr>' : '/>'}`, `${T}.presProps+xml`);
  put('ppt/viewProps.xml', `${HEAD}<p:viewPr ${NS}><p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr><p:gridSpacing cx="76200" cy="76200"/></p:viewPr>`, `${T}.viewProps+xml`);
  put('ppt/tableStyles.xml', `${HEAD}<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>`, `${T}.tableStyles+xml`);
  const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
  put('docProps/core.xml', `${HEAD}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>${esc(pres.props?.title || '')}</dc:title><dc:creator>${esc(pres.props?.author || '')}</dc:creator><cp:lastModifiedBy>${esc(pres.props?.author || '')}</cp:lastModifiedBy><dcterms:created xsi:type="dcterms:W3CDTF">${pres.props?.created || now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified></cp:coreProperties>`, 'application/vnd.openxmlformats-package.core-properties+xml');
  put('docProps/app.xml', `${HEAD}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>PPT</Application><PresentationFormat>${w / h > 1.7 ? 'Ευρεία οθόνη' : 'Προβολή στην οθόνη (4:3)'}</PresentationFormat><Slides>${pres.slides.length}</Slides><Notes>${pres.slides.filter((s) => s.notes?.trim()).length}</Notes><HiddenSlides>${pres.slides.filter((s) => s.hidden).length}</HiddenSlides></Properties>`, 'application/vnd.openxmlformats-officedocument.extended-properties+xml');
  put('_rels/.rels', `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="ppt/presentation.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="${R}/extended-properties" Target="docProps/app.xml"/></Relationships>`);
  const defaults = [['rels', 'application/vnd.openxmlformats-package.relationships+xml'], ['xml', 'application/xml'], ['png', 'image/png'], ['jpeg', 'image/jpeg'], ['jpg', 'image/jpeg'], ['gif', 'image/gif'], ['svg', 'image/svg+xml'], ['bmp', 'image/bmp']];
  put('[Content_Types].xml', `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${defaults.map(([e, t]) => `<Default Extension="${e}" ContentType="${t}"/>`).join('')}${ct.map(([p, t]) => `<Override PartName="${p}" ContentType="${t}"/>`).join('')}</Types>`);
  // σειρά: [Content_Types].xml πρώτο
  const ordered = { '[Content_Types].xml': files['[Content_Types].xml'] }; for (const k of Object.keys(files)) if (k !== '[Content_Types].xml') ordered[k] = files[k];
  return { bytes: zipSync(ordered, { level: 6 }), losses: [...losses] };
}
function b64(s) { const bin = atob(s); const u = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); return u; }
export { resolveColor };
