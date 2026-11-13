// Ανάγνωση .pptx/.ppsx/.potx/.pptm σε μοντέλο παρουσίασης.
// Οι ιδιότητες που κληρονομούνται (αφεντικό → διάταξη → σύμβολο κράτησης θέσης → σχήμα) «ψήνονται» ρητά στο κείμενο,
// ώστε η εμφάνιση να μένει ίδια. Ό,τι δεν υποστηρίζεται ακόμα (γραφήματα, SmartArt, ενσωματωμένα αντικείμενα)
// εμφανίζεται ως πλαίσιο και αναφέρεται στον χρήστη.
import { unzipSync, strFromU8 } from 'fflate';
import { readTiming } from '../core/anim.js';
import { parseXML, kids, kid, text as xtext } from '../../../../shared/xml/xml.js';
import { uid, SIZES } from '../core/model.js';

const EMU = 12700; const pt = (v) => (v == null || v === '' ? undefined : +v / EMU);
const RT = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const dirname = (p) => p.slice(0, p.lastIndexOf('/') + 1);
function resolvePath(base, target) {
  if (target.startsWith('/')) return target.slice(1);
  const parts = (dirname(base) + target).split('/'); const out = [];
  for (const x of parts) { if (x === '..') out.pop(); else if (x !== '.') out.push(x); }
  return out.join('/');
}
const MIME = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml', emf: 'image/emf', wmf: 'image/wmf', tif: 'image/tiff', tiff: 'image/tiff', webp: 'image/webp' };
function toB64(u8) { let s = ''; const CH = 0x8000; for (let i = 0; i < u8.length; i += CH) s += String.fromCharCode.apply(null, u8.subarray(i, i + CH)); return btoa(s); }
const PRST = { black: '#000000', white: '#ffffff', red: '#ff0000', green: '#008000', blue: '#0000ff', yellow: '#ffff00', gray: '#808080', grey: '#808080', darkGray: '#a9a9a9', lightGray: '#d3d3d3', orange: '#ffa500' };
const PHMAP = { obj: 'body', body: 'body', title: 'title', ctrTitle: 'ctrTitle', subTitle: 'subTitle', pic: 'pic', dt: 'dt', ftr: 'ftr', sldNum: 'sldNum', chart: 'body', tbl: 'body', media: 'body', clipArt: 'pic', dgm: 'body', hdr: 'ftr' };
const LTYPES = new Set(['title', 'obj', 'secHead', 'twoObj', 'twoTxTwoObj', 'titleOnly', 'blank', 'objTx', 'picTx']);

export function readPptx(bytes) {
  const zip = unzipSync(bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes));
  const has = (p) => !!zip[p]; const str = (p) => (zip[p] ? strFromU8(zip[p]) : null);
  const xmlCache = new Map(); const xml = (p) => { if (!xmlCache.has(p)) { const s = str(p); xmlCache.set(p, s ? { n: '#root', a: {}, c: [parseXML(s)] } : null); } return xmlCache.get(p); };
  const relsOf = (p) => { const rp = `${dirname(p)}_rels/${p.slice(p.lastIndexOf('/') + 1)}.rels`; const x = xml(rp); const m = new Map(); for (const r of kids(kid(x, 'Relationships'), 'Relationship')) m.set(r.a.Id, { type: r.a.Type, target: r.a.TargetMode === 'External' ? r.a.Target : resolvePath(p, r.a.Target), external: r.a.TargetMode === 'External' }); return m; };
  const relOfType = (rels, t) => [...rels.values()].find((r) => r.type === `${RT}/${t}`);
  if (!has('ppt/presentation.xml')) {
    const ct = str('[Content_Types].xml') || ''; const main = /PartName="\/([^"]+)"[^>]*presentation(?:ml)?\.(?:main|slideshow\.main|template\.main|presentation\.macroEnabled\.main)/.exec(ct);
    if (!main) throw new Error('Το αρχείο δεν είναι παρουσίαση PowerPoint (.pptx).');
  }
  const presPath = 'ppt/presentation.xml'; const P = kid(xml(presPath), 'presentation'); const presRels = relsOf(presPath);
  const sz = kid(P, 'sldSz'); const size = sz ? { w: +sz.a.cx / EMU, h: +sz.a.cy / EMU } : { ...SIZES['16:9'] };
  delete size.label;
  // θέμα (από το πρώτο αφεντικό)
  const masterPath = relOfType(presRels, 'slideMaster')?.target; const masterRels = masterPath ? relsOf(masterPath) : new Map();
  const themePath = relOfType(masterRels, 'theme')?.target || relOfType(presRels, 'theme')?.target;
  const theme = readTheme(xml(themePath));
  const media = {}; const mediaByPath = new Map(); const losses = new Set();
  const addMedia = (path) => {
    if (!path || !zip[path]) return null; if (mediaByPath.has(path)) return mediaByPath.get(path);
    const ext = path.split('.').pop().toLowerCase(); const mime = MIME[ext] || 'application/octet-stream';
    if (mime === 'image/emf' || mime === 'image/wmf' || mime === 'image/tiff') { losses.add('εικόνες EMF/WMF/TIFF'); mediaByPath.set(path, null); return null; }
    const id = uid('m'); media[id] = { mime, data: toB64(zip[path]) }; mediaByPath.set(path, id); return id;
  };

  /* ---------- χρώματα / γεμίσματα ---------- */
  const clrMap = { tx1: 'dk1', bg1: 'lt1', tx2: 'dk2', bg2: 'lt2' };
  function color(el, phClr) {
    if (!el) return undefined;
    const c = el.c.find((x) => typeof x === 'object' && /Clr$/.test(x.n)); if (!c) return undefined;
    const mods = {}; for (const m of kids(c)) { const v = +m.a.val; if (m.n === 'lumMod') mods.lm = v; else if (m.n === 'lumOff') mods.lo = v; else if (m.n === 'shade') mods.shade = v; else if (m.n === 'tint') mods.tint = v; else if (m.n === 'alpha') mods.alpha = v; }
    const suffix = Object.entries(mods).map(([k, v]) => `/${k}${v}`).join('');
    if (c.n === 'srgbClr') return suffix ? `${c.a.val.toLowerCase()}${suffix}` : `#${c.a.val.toLowerCase()}`;
    if (c.n === 'schemeClr') { if (c.a.val === 'phClr') return phClr ? phClr + suffix : undefined; const k = c.a.val; return (clrMap[k] ? k : k) + suffix; }
    if (c.n === 'sysClr') return `#${(c.a.lastClr || (c.a.val === 'window' ? 'ffffff' : '000000')).toLowerCase()}`;
    if (c.n === 'prstClr') return PRST[c.a.val] || '#000000';
    if (c.n === 'scrgbClr') { const f = (v) => Math.round(Math.min(1, (+v || 0) / 100000) * 255).toString(16).padStart(2, '0'); return `#${f(c.a.r)}${f(c.a.g)}${f(c.a.b)}`; }
    if (c.n === 'hslClr') return '#808080';
    return undefined;
  }
  function fillOf(spPr, rels, phClr) {
    if (!spPr) return undefined;
    for (const x of kids(spPr)) {
      if (x.n === 'noFill') return null;
      if (x.n === 'solidFill') return color(x, phClr) ?? null;
      if (x.n === 'gradFill') { const stops = kids(kid(x, 'gsLst'), 'gs').map((g) => [(+g.a.pos || 0) / 100000, color(g, phClr) || '#ffffff']).sort((a, b) => a[0] - b[0]); const lin = kid(x, 'lin'); return stops.length ? { grad: stops.map((s) => s[1]), stops, ang: lin ? (+lin.a.ang || 0) / 60000 : 90 } : null; }
      if (x.n === 'blipFill') { const b = kid(x, 'blip'); const r = rels?.get(b?.a['r:embed']); const id = r ? addMedia(r.target) : null; return id ? { img: id } : null; }
      if (x.n === 'pattFill') return color(kid(x, 'fgClr'), phClr) ?? null;
      if (x.n === 'grpFill') return undefined;
    }
    return undefined;
  }
  function lineOf(spPr, phClr) {
    const ln = kid(spPr, 'ln'); if (!ln) return undefined;
    if (kid(ln, 'noFill')) return null;
    const c = kid(ln, 'solidFill') ? color(kid(ln, 'solidFill'), phClr) : kid(ln, 'gradFill') ? color(kid(kid(kid(ln, 'gradFill'), 'gsLst'), 'gs'), phClr) : undefined;
    const out = { w: ln.a.w != null ? +ln.a.w / EMU : undefined, color: c, dash: kid(ln, 'prstDash')?.a.val };
    const he = kid(ln, 'headEnd'); const te = kid(ln, 'tailEnd'); if (he && he.a.type && he.a.type !== 'none') out.head = true; if (te && te.a.type && te.a.type !== 'none') out.tail = true;
    return out;
  }
  function styleRefs(sp) {
    const st = kid(sp, 'style'); if (!st) return {};
    const fr = kid(st, 'fillRef'); const lr = kid(st, 'lnRef'); const fo = kid(st, 'fontRef');
    return { fill: fr && +fr.a.idx > 0 ? color(fr) : undefined, line: lr && +lr.a.idx > 0 ? color(lr) : undefined, lineW: lr ? [0, 0.75, 1.5, 2.25][+lr.a.idx] : undefined, font: fo ? color(fo) : undefined, fontIdx: fo?.a.idx };
  }

  /* ---------- στυλ κειμένου ---------- */
  function lvlProps(lvlEl) {
    if (!lvlEl) return null; const o = {};
    const a = lvlEl.a; if (a.algn) o.algn = a.algn; if (a.marL != null) o.marL = pt(a.marL); if (a.indent != null) o.indent = pt(a.indent);
    const ls = kid(lvlEl, 'lnSpc'); if (ls) { const p = kid(ls, 'spcPct'); const q = kid(ls, 'spcPts'); if (p) o.lnSpc = +p.a.val / 1000; else if (q) o.lnPts = +q.a.val / 100; }
    const sb = kid(lvlEl, 'spcBef'); if (sb) { const p = kid(sb, 'spcPts'); const q = kid(sb, 'spcPct'); if (p) { o.spcBef = +p.a.val / 100; o.spcBefPct = undefined; } else if (q) { o.spcBef = undefined; o.spcBefPct = +q.a.val / 100000; } }
    const sa = kid(lvlEl, 'spcAft'); if (sa) { const p = kid(sa, 'spcPts'); o.spcAft = p ? +p.a.val / 100 : 0; }
    if (kid(lvlEl, 'buNone')) o.bullet = 'none';
    else if (kid(lvlEl, 'buChar')) o.bullet = { char: kid(lvlEl, 'buChar').a.char || '•' };
    else if (kid(lvlEl, 'buAutoNum')) { const n = kid(lvlEl, 'buAutoNum'); o.bullet = { num: n.a.type || 'arabicPeriod', start: n.a.startAt ? +n.a.startAt : undefined }; }
    else if (kid(lvlEl, 'buBlip')) o.bullet = { char: '•' };
    if (o.bullet && typeof o.bullet === 'object') { const bc = kid(lvlEl, 'buClr'); if (bc) o.bullet.color = color(bc); const bs = kid(lvlEl, 'buSzPct'); if (bs) o.bullet.size = +bs.a.val / 1000; const bf = kid(lvlEl, 'buFont'); if (bf && o.bullet.char) o.bullet.font = bf.a.typeface; }
    const d = kid(lvlEl, 'defRPr'); if (d) o.run = runProps(d);
    return o;
  }
  function runProps(rp, rels) {
    const o = {}; if (!rp) return o; const a = rp.a;
    if (a.sz) o.sz = +a.sz / 100; if (a.b != null) o.b = a.b === '1' || a.b === 'true'; if (a.i != null) o.i = a.i === '1' || a.i === 'true';
    if (a.u && a.u !== 'none') o.u = true; if (a.strike && a.strike !== 'noStrike') o.s = true; if (a.baseline && +a.baseline) o.sup = +a.baseline / 1000;
    const f = kid(rp, 'solidFill') || kid(rp, 'gradFill'); if (f) o.color = f.n === 'solidFill' ? color(f) : color(kid(kid(f, 'gsLst'), 'gs'));
    const hl = kid(rp, 'highlight'); if (hl) o.hl = color(hl);
    const lat = kid(rp, 'latin') || kid(rp, 'ea'); if (lat?.a.typeface) { const t = lat.a.typeface; o.font = t.startsWith('+mj') ? 'major' : t.startsWith('+mn') ? 'minor' : t; }
    const h = kid(rp, 'hlinkClick'); if (h && rels) { const r = rels.get(h.a['r:id']); if (r?.external) o.link = r.target; }
    return o;
  }
  const levelsOf = (lst) => { const out = []; for (let i = 0; i < 9; i++) out.push(lvlProps(kid(lst, `lvl${i + 1}pPr`))); return out; };
  const mergeLevels = (...sets) => { const out = []; for (let i = 0; i < 9; i++) { let o = { run: {} }; for (const s of sets) { const x = s?.[i]; if (x) o = { ...o, ...x, run: { ...o.run, ...(x.run || {}) }, bullet: x.bullet !== undefined ? x.bullet : o.bullet }; } out.push(o); } return out; };
  function bodyPrOf(bp) {
    if (!bp) return {}; const a = bp.a; const o = {};
    if (a.anchor) o.anchor = a.anchor; if (a.wrap) o.wrap = a.wrap !== 'none'; if (a.vert && a.vert !== 'horz') o.vert = a.vert;
    for (const [k, i] of [['lIns', 0], ['tIns', 1], ['rIns', 2], ['bIns', 3]]) if (a[k] != null) { o.inset ||= [undefined, undefined, undefined, undefined]; o.inset[i] = +a[k] / EMU; }
    if (kid(bp, 'normAutofit')) o.autofit = 'norm'; else if (kid(bp, 'spAutoFit')) o.autofit = 'shape'; else if (kid(bp, 'noAutofit')) o.autofit = 'none';
    return o;
  }
  const mergeBody = (...xs) => { const o = { inset: [7.2, 3.6, 7.2, 3.6] }; for (const x of xs) { if (!x) continue; for (const [k, v] of Object.entries(x)) { if (k === 'inset') v.forEach((y, i) => { if (y != null) o.inset[i] = y; }); else o[k] = v; } } return o; };

  /* ---------- αφεντικό ---------- */
  const masters = new Map();
  function readMaster(path) {
    if (masters.has(path)) return masters.get(path);
    const x = kid(xml(path), 'sldMaster'); const rels = relsOf(path);
    const tx = kid(x, 'txStyles');
    const m = { path, rels, styles: { title: levelsOf(kid(tx, 'titleStyle')), body: levelsOf(kid(tx, 'bodyStyle')), other: levelsOf(kid(tx, 'otherStyle')) }, bg: bgOf(kid(x, 'cSld'), rels) };
    m.tree = kid(kid(x, 'cSld'), 'spTree'); m.phs = phIndex(m.tree);
    masters.set(path, m); return m;
  }
  function phIndex(tree) {
    const list = [];
    const walk = (t) => { for (const el of kids(t)) { if (el.n === 'grpSp') walk(el); const nv = kid(el, 'nvSpPr') || kid(el, 'nvPicPr') || kid(el, 'nvGraphicFramePr'); const ph = kid(kid(nv, 'nvPr'), 'ph'); if (ph) list.push({ type: PHMAP[ph.a.type || 'obj'] || ph.a.type, rawType: ph.a.type || 'obj', idx: ph.a.idx != null ? +ph.a.idx : 0, el }); } };
    walk(tree); return list;
  }
  const findPh = (list, ph) => (ph.idx ? list.find((p) => p.idx === ph.idx && (p.type === ph.type || ph.type === 'body' || p.type === 'body')) : null) || list.find((p) => p.type === ph.type) || (ph.type === 'ctrTitle' ? list.find((p) => p.type === 'title') : ph.type === 'subTitle' ? list.find((p) => p.type === 'body') : ph.type === 'title' ? list.find((p) => p.type === 'ctrTitle') : null);
  function bgOf(cSld, rels) {
    const bg = kid(cSld, 'bg'); if (!bg) return undefined;
    const pr = kid(bg, 'bgPr'); if (pr) return fillOf(pr, rels);
    const ref = kid(bg, 'bgRef'); if (ref) { const c = color(ref); const idx = +ref.a.idx; if (idx >= 1001 && theme.bgStyles?.[idx - 1001]) { const st = theme.bgStyles[idx - 1001]; if (st.grad) return { ...st, grad: st.grad.map((g) => (g === 'phClr' ? c : g)), stops: st.stops?.map(([o, g]) => [o, g === 'phClr' ? c : g]) }; } return c; }
    return undefined;
  }

  /* ---------- διατάξεις ---------- */
  const layouts = new Map();
  function readLayout(path) {
    if (layouts.has(path)) return layouts.get(path);
    const x = kid(xml(path), 'sldLayout'); const rels = relsOf(path); const m = readMaster(relOfType(rels, 'slideMaster')?.target || masterPath);
    const tree = kid(kid(x, 'cSld'), 'spTree');
    const L = { id: `I${layouts.size + 1}`, name: kid(x, 'cSld')?.a.name || 'Διάταξη', type: LTYPES.has(x.a.type) ? x.a.type : 'cust', imported: true, master: m, rels, tree, phList: phIndex(tree), bg: bgOf(kid(x, 'cSld'), rels) ?? m.bg, decor: [], phs: [], showMaster: x.a.showMasterSp !== '0' };
    layouts.set(path, L);
    // διακοσμητικά: πρώτα του αφεντικού, μετά της διάταξης
    const ctxM = { rels: m.rels, master: m, layout: null, decor: true }; const ctxL = { rels, master: m, layout: L, decor: true };
    if (L.showMaster) L.decor.push(...readTree(m.tree, ctxM).filter((s) => !s.ph));
    L.decor.push(...readTree(tree, ctxL).filter((s) => !s.ph));
    for (const s of L.decor) { s.decor = true; s.id = uid('d'); }
    // σύμβολα κράτησης θέσης της διάταξης (για νέες διαφάνειες με αυτή τη διάταξη)
    for (const p of L.phList) {
      if (['dt', 'ftr', 'sldNum'].includes(p.type)) continue;
      const shp = readShape(p.el, ctxL); if (!shp) continue;
      const lv = shp._levels?.[0] || {}; const run = lv.run || {};
      L.phs.push({ id: uid('p'), kind: 'sp', name: shp.name, geom: 'rect', ph: { type: p.type, idx: p.idx }, x: shp.x, y: shp.y, w: shp.w, h: shp.h, text: shp.text ? { ...shp.text, paras: undefined } : { anchor: 't', inset: [7.2, 3.6, 7.2, 3.6], wrap: true, autofit: 'norm' },
        def: { sz: run.sz || 18, font: run.font || (p.type === 'title' || p.type === 'ctrTitle' ? 'major' : 'minor'), color: run.color || 'tx1', algn: lv.algn || 'l', bullets: !!(lv.bullet && lv.bullet !== 'none'), b: run.b, lnSpc: lv.lnSpc || 100 } });
      delete L.phs.at(-1).text.paras;
    }
    return L;
  }

  /* ---------- σχήματα ---------- */
  function xfrmOf(el) {
    const x = kid(el, 'xfrm'); if (!x) return null; const off = kid(x, 'off'); const ext = kid(x, 'ext');
    return { x: pt(off?.a.x) ?? 0, y: pt(off?.a.y) ?? 0, w: pt(ext?.a.cx) ?? 0, h: pt(ext?.a.cy) ?? 0, rot: x.a.rot ? +x.a.rot / 60000 : 0, flipH: x.a.flipH === '1', flipV: x.a.flipV === '1', chOff: kid(x, 'chOff'), chExt: kid(x, 'chExt') };
  }
  function readTree(tree, ctx, tf = null) {
    const out = [];
    for (let el of kids(tree)) {
      if (el.n === 'AlternateContent') { const fb = kid(el, 'Fallback'); const ch = kid(el, 'Choice'); const inner = (fb && kids(fb)[0]) || (ch && kids(ch)[0]); if (!inner) continue; el = inner; }
      if (el.n === 'grpSp') {
        const g = xfrmOf(kid(el, 'grpSpPr'));
        let t2 = tf;
        if (g && g.chOff && g.chExt) { const sx = (+g.chExt.a.cx ? g.w / (+g.chExt.a.cx / EMU) : 1); const sy = (+g.chExt.a.cy ? g.h / (+g.chExt.a.cy / EMU) : 1); const ox = +g.chOff.a.x / EMU; const oy = +g.chOff.a.y / EMU; const inner = (s) => ({ ...s, x: g.x + (s.x - ox) * sx, y: g.y + (s.y - oy) * sy, w: s.w * sx, h: s.h * sy }); t2 = tf ? (s) => tf(inner(s)) : inner; }
        out.push(...readTree(el, ctx, t2)); continue;
      }
      if (!['sp', 'pic', 'cxnSp', 'graphicFrame'].includes(el.n)) continue;
      const s = readShape(el, ctx); if (!s) continue;
      if (tf) Object.assign(s, tf(s));
      out.push(s);
    }
    return out;
  }
  function readShape(el, ctx) {
    const nv = kid(el, 'nvSpPr') || kid(el, 'nvPicPr') || kid(el, 'nvCxnSpPr') || kid(el, 'nvGraphicFramePr');
    const cNv = kid(nv, 'cNvPr'); const phEl = kid(kid(nv, 'nvPr'), 'ph');
    const ph = phEl ? { type: PHMAP[phEl.a.type || 'obj'] || 'body', idx: phEl.a.idx != null ? +phEl.a.idx : 0 } : null;
    if (cNv?.a.hidden === '1') return null;
    // κληρονομιά από διάταξη/αφεντικό
    const lp = ph && ctx.layout ? findPh(ctx.layout.phList, ph) : null; const mp = ph ? findPh(ctx.master.phs, ph) : null;
    const spPr = kid(el, 'spPr') || kid(el, 'grpSpPr');
    let xf = el.n === 'graphicFrame' ? xfrmOf(el) : xfrmOf(spPr);
    if (!xf || (!xf.w && !xf.h && ph)) xf = (lp && xfrmOf(kid(lp.el, 'spPr'))) || (mp && xfrmOf(kid(mp.el, 'spPr'))) || xf;
    if (!xf) return null;
    const base = { id: uid('sh'), _spid: cNv?.a.id, name: cNv?.a.name || '', alt: cNv?.a.descr || undefined, x: xf.x, y: xf.y, w: xf.w, h: xf.h, rot: xf.rot || 0, flipH: xf.flipH || undefined, flipV: xf.flipV || undefined, ph: ph || undefined };
    if (el.n === 'pic') {
      const bf = kid(el, 'blipFill'); const blip = kid(bf, 'blip'); const r = ctx.rels.get(blip?.a['r:embed']); const id = r ? addMedia(r.target) : null;
      const sr = kid(bf, 'srcRect'); const crop = sr && (sr.a.l || sr.a.t || sr.a.r || sr.a.b) ? { l: (+sr.a.l || 0) / 100000, t: (+sr.a.t || 0) / 100000, r: (+sr.a.r || 0) / 100000, b: (+sr.a.b || 0) / 100000 } : undefined;
      if (kid(kid(nv, 'nvPr'), 'videoFile') || kid(kid(nv, 'nvPr'), 'audioFile')) losses.add('βίντεο και ήχος');
      const geom = kid(spPr, 'prstGeom')?.a.prst;
      return { ...base, kind: 'pic', media: id, crop, geom: geom && geom !== 'rect' ? geom : undefined, line: lineOf(spPr) || undefined };
    }
    if (el.n === 'graphicFrame') {
      const gd = kid(kid(el, 'graphic'), 'graphicData'); const uri = gd?.a.uri || '';
      if (/table$/.test(uri)) return { ...base, kind: 'table', table: readTable(kid(gd, 'tbl'), ctx) };
      const label = /chart/.test(uri) ? 'Γράφημα' : /diagram/.test(uri) ? 'SmartArt' : /ole/.test(uri) ? 'Ενσωματωμένο αντικείμενο' : 'Αντικείμενο';
      losses.add(label === 'Γράφημα' ? 'γραφήματα' : label === 'SmartArt' ? 'SmartArt' : 'ενσωματωμένα αντικείμενα');
      return { ...base, kind: 'other', label: `${label} (δεν υποστηρίζεται ακόμα)` };
    }
    // sp / cxnSp
    const refs = styleRefs(el);
    const prst = kid(spPr, 'prstGeom')?.a.prst; const cust = kid(spPr, 'custGeom');
    let fill = fillOf(spPr, ctx.rels); if (fill === undefined) fill = ph ? (lp ? fillOf(kid(lp.el, 'spPr'), ctx.layout?.rels) : undefined) ?? null : refs.fill ?? null;
    let line = lineOf(spPr); if (line === undefined) line = refs.line && !ph ? { color: refs.line, w: refs.lineW || 0.75 } : null; else if (line && !line.color && refs.line) line.color = refs.line;
    if (line && line.w == null) line.w = refs.lineW || 0.75; if (line && !line.color) line = null;
    const geom = cust ? custGeom(cust, base.w, base.h) : null;
    const s = { ...base, kind: 'sp', geom: geom ? 'custom' : prst || 'rect', pts: geom || undefined, fill, line, textbox: kid(kid(nv, 'cNvSpPr'), 'spLocks') ? undefined : kid(nv, 'cNvSpPr')?.a.txBox === '1' || undefined, shadow: !!kid(kid(spPr, 'effectLst'), 'outerShdw') || undefined };
    if (el.n === 'cxnSp' && !['line', 'straightConnector1'].includes(s.geom)) s.geom = 'line';
    if (cust && !geom) s.geom = 'rect';
    // κείμενο
    const tb = kid(el, 'txBody');
    const kind = ph ? (ph.type === 'title' || ph.type === 'ctrTitle' ? 'title' : ['body', 'subTitle', 'obj'].includes(ph.type) ? 'body' : 'other') : 'other';
    const levels = mergeLevels(ctx.master.styles[kind], mp ? levelsOf(kid(kid(mp.el, 'txBody'), 'lstStyle')) : null, lp ? levelsOf(kid(kid(lp.el, 'txBody'), 'lstStyle')) : null, levelsOf(kid(tb, 'lstStyle')));
    if (!ph && refs.font) for (const l of levels) l.run = { color: refs.font, ...l.run, ...(l.run.color ? {} : { color: refs.font }) };
    s._levels = levels;
    const body = mergeBody(mp ? bodyPrOf(kid(kid(mp.el, 'txBody'), 'bodyPr')) : null, lp ? bodyPrOf(kid(kid(lp.el, 'txBody'), 'bodyPr')) : null, bodyPrOf(kid(tb, 'bodyPr')));
    if (!body.anchor) body.anchor = 't';
    if (body.wrap == null) body.wrap = true;
    if (tb || ph) s.text = { ...body, autofit: body.autofit || (ph ? 'norm' : 'none'), paras: tb ? readParas(tb, levels, ctx) : [{ runs: [{ t: '' }] }] };
    if (s.text && !ph && !s.textbox && s.fill) s.def = { sz: 18, font: 'minor', color: levels[0].run.color || 'bg1', algn: 'ctr', bullets: false };
    if (ctx.decor && s.text && !s.text.paras.some((p) => p.runs.some((r) => r.t))) delete s.text;
    return s;
  }
  function custGeom(cust, w, h) {
    // μόνο απλά πολύγωνα (moveTo/lnTo)· αλλιώς ορθογώνιο
    const path = kid(kid(cust, 'pathLst'), 'path'); if (!path) return null; const pw = +path.a.w || 1; const phh = +path.a.h || 1; const pts = [];
    for (const c of kids(path)) { if (c.n === 'moveTo' || c.n === 'lnTo') { const p = kid(c, 'pt'); pts.push([(+p.a.x || 0) / pw, (+p.a.y || 0) / phh]); } else if (c.n === 'close') continue; else if (c.n !== 'close') return null; }
    return pts.length >= 3 ? pts : null;
  }
  function readParas(tb, levels, ctx) {
    return kids(tb, 'p').map((p) => {
      const pp = kid(p, 'pPr'); const lvl = pp?.a.lvl ? +pp.a.lvl : 0; const L = levels[lvl] || { run: {} };
      const own = lvlProps(pp) || { run: {} };
      const eff = { ...L, ...own, bullet: own.bullet !== undefined ? own.bullet : L.bullet };
      const runs = [];
      for (const r of kids(p)) {
        if (r.n === 'r' || r.n === 'fld') { const rp = runProps(kid(r, 'rPr'), ctx.rels); const t = xtext(kid(r, 't')); runs.push(clean({ t, ...L.run, ...rp })); }
        else if (r.n === 'br') runs.push(clean({ br: true, t: '', ...L.run, ...runProps(kid(r, 'rPr'), ctx.rels) }));
      }
      const end = { ...L.run, ...runProps(kid(p, 'endParaRPr')) };
      if (!runs.length) runs.push(clean({ t: '', ...end }));
      const sz = runs.find((x) => x.sz)?.sz || end.sz || 18;
      return clean({ runs, lvl: lvl || undefined, algn: eff.algn && eff.algn !== 'l' ? eff.algn : undefined, marL: eff.marL ?? 0, indent: eff.indent ?? 0, bullet: eff.bullet && eff.bullet !== 'none' ? eff.bullet : 'none',
        lnSpc: eff.lnSpc, lnPts: eff.lnPts, spcBef: eff.spcBef ?? (eff.spcBefPct ? eff.spcBefPct * sz * 1.2 : 0), spcAft: eff.spcAft ?? 0, end: { sz: end.sz } });
    });
  }
  const clean = (o) => { for (const k of Object.keys(o)) if (o[k] === undefined) delete o[k]; return o; };
  function readTable(tbl, ctx) {
    const cols = kids(kid(tbl, 'tblGrid'), 'gridCol').map((g) => +g.a.w / EMU);
    const pr = kid(tbl, 'tblPr');
    const lv = mergeLevels(); // οι πίνακες παίρνουν τη μορφή τους από το στυλ πίνακα
    const rows = kids(tbl, 'tr').map((tr) => ({ h: +tr.a.h / EMU, cells: kids(tr, 'tc').map((tc) => {
      const tcPr = kid(tc, 'tcPr'); const f = fillOf(tcPr, ctx.rels);
      return clean({ text: kid(tc, 'txBody') ? { paras: readParas(kid(tc, 'txBody'), lv, ctx) } : undefined, fill: f, gridSpan: +tc.a.gridSpan || undefined, rowSpan: +tc.a.rowSpan || undefined, hMerge: tc.a.hMerge === '1' || undefined, vMerge: tc.a.vMerge === '1' || undefined, anchor: tcPr?.a.anchor });
    }) }));
    return { cols, rows, style: { firstRow: pr?.a.firstRow === '1', bandRow: pr?.a.bandRow === '1' } };
  }

  /* ---------- διαφάνειες ---------- */
  // όλες οι διατάξεις του αφεντικού (με τη σειρά του), ώστε να είναι διαθέσιμες για νέες διαφάνειες
  if (masterPath) { const mx = kid(xml(masterPath), 'sldMaster'); for (const l of kids(kid(mx, 'sldLayoutIdLst'), 'sldLayoutId')) { const t = masterRels.get(l.a['r:id'])?.target; if (t && has(t)) readLayout(t); } }
  const slides = [];
  const cmAuthors = new Map(); { const ap = relOfType(presRels, 'commentAuthors')?.target; if (ap && has(ap)) for (const a of kids(kid(xml(ap), 'cmAuthorLst'), 'cmAuthor')) cmAuthors.set(a.a.id, a.a.name); }
  for (const sid of kids(kid(P, 'sldIdLst'), 'sldId')) {
    const path = presRels.get(sid.a['r:id'])?.target; if (!path || !has(path)) continue;
    const x = kid(xml(path), 'sld'); const rels = relsOf(path);
    const L = readLayout(relOfType(rels, 'slideLayout')?.target);
    const ctx = { rels, master: L.master, layout: L };
    const shapes = readTree(kid(kid(x, 'cSld'), 'spTree'), ctx).map((s) => { delete s._levels; return s; });
    // σημειώσεις
    let notes = ''; const np = relOfType(rels, 'notesSlide')?.target;
    if (np && has(np)) { const nx = xml(np); const body = phIndex(kid(kid(kid(nx, 'notes'), 'cSld'), 'spTree')).find((p) => p.type === 'body'); if (body) notes = kids(kid(body.el, 'txBody'), 'p').map((p) => xtext(p).replace(/\s+$/, '')).join('\n').trim(); }
    const tr = readTransition(x);
    const spidMap = new Map(); const strip = (list) => { for (const s of list) { if (s._spid != null) spidMap.set(String(s._spid), s.id); delete s._spid; if (s.children) strip(s.children); if (s.shapes) strip(s.shapes); } }; strip(shapes);
    const anims = readTiming(kid(x, 'timing'), spidMap, { kid, kids }); if (anims.unknown) losses.add('ορισμένες κινήσεις (αντικαταστάθηκαν με παρόμοιες)');
    // σχόλια (κλασική μορφή· οι απαντήσεις έχουν p15:parentCm)
    let comments; const cp = relOfType(rels, 'comments')?.target;
    if (cp && has(cp)) {
      const byKey = new Map(); comments = [];
      for (const cm of kids(kid(xml(cp), 'cmLst'), 'cm')) {
        const pos = kid(cm, 'pos'); const author = cmAuthors.get(cm.a.authorId) || 'Χρήστης'; const text = xtext(kid(cm, 'text'));
        let parent = null; const scanP = (e) => { if (!e || typeof e !== 'object') return; if (e.n === 'parentCm') parent = `${e.a.authorId}:${e.a.idx}`; for (const c of e.c || []) scanP(c); }; scanP(kid(cm, 'extLst'));
        const date = cm.a.dt ? (/Z|[+-]\d\d:?\d\d$/.test(cm.a.dt) ? cm.a.dt : cm.a.dt + 'Z') : undefined;
        if (parent && byKey.has(parent)) { byKey.get(parent).replies.push({ id: uid('cr'), author, text, date }); continue; }
        const c = { id: uid('cm'), author, text, date, x: (+pos?.a.x || 0) / 8, y: (+pos?.a.y || 0) / 8, replies: [] }; comments.push(c); byKey.set(`${cm.a.authorId}:${cm.a.idx}`, c);
      }
      if (!comments.length) comments = undefined;
    }
    slides.push({ id: uid('sl'), layout: L.id, shapes, notes, bg: bgOf(kid(x, 'cSld'), rels), transition: tr, anims: anims.length ? [...anims] : undefined, comments, hidden: x.a.show === '0', hideDecor: x.a.showMasterSp === '0' || undefined });
  }
  for (const L of layouts.values()) { for (const s of L.decor) { delete s._levels; delete s._spid; } for (const s of L.phs || []) delete s._spid; delete L.master; delete L.rels; delete L.tree; delete L.phList; }
  // ιδιότητες εγγράφου
  const core = xml('docProps/core.xml'); const cp = core ? kid(core, 'coreProperties') : null;
  const props = { title: xtext(kid(cp, 'title')), author: xtext(kid(cp, 'creator')), created: xtext(kid(cp, 'created')) || undefined };
  const presProps = xml('ppt/presProps.xml'); const loop = presProps ? kid(kid(kid(presProps, 'presentationPr'), 'showPr'), 'present') !== undefined && kid(kid(presProps, 'presentationPr'), 'showPr')?.a.loop === '1' : false;
  return { pres: { size, theme, layouts: [...layouts.values()], slides, media, props, loop: loop || undefined }, losses: [...losses] };

  function readTransition(x) {
    let t = kid(x, 'transition'); const ac = kid(x, 'AlternateContent');
    if (!t && ac) t = kid(kid(ac, 'Fallback'), 'transition') || kid(kid(ac, 'Choice'), 'transition');
    let dur; if (ac) { const ct = kid(kid(ac, 'Choice'), 'transition'); if (ct?.a['p14:dur']) dur = +ct.a['p14:dur'] / 1000; }
    if (!t) return null;
    const e = kids(t)[0]; const type = e ? ({ fade: 'fade', push: 'push', wipe: 'wipe', split: 'split', cover: 'cover', pull: 'pull', cut: 'cut', zoom: 'zoom', dissolve: 'dissolve', randomBar: 'randomBar', circle: 'circle', wheel: 'wheel', blinds: 'blinds', checker: 'checker', newsflash: 'newsflash', plus: 'plus', diamond: 'diamond' }[e.n] || 'fade') : 'none';
    return clean({ type, dir: e?.a.dir || (e?.n === 'split' && e.a.orient === 'vert' ? 'vert' : undefined), dur: dur ?? (t.a.spd === 'fast' ? 0.5 : t.a.spd === 'slow' ? 1 : 0.75), advClick: t.a.advClick === '0' ? false : undefined, advAfter: t.a.advTm ? +t.a.advTm / 1000 : undefined });
  }
}

function readTheme(x) {
  const th = { id: 'imported', name: 'Θέμα', colors: { dk1: '#000000', lt1: '#ffffff', dk2: '#44546a', lt2: '#e7e6e6', accent1: '#4472c4', accent2: '#ed7d31', accent3: '#a5a5a5', accent4: '#ffc000', accent5: '#5b9bd5', accent6: '#70ad47', hlink: '#0563c1', folHlink: '#954f72' }, fonts: { major: 'Calibri Light', minor: 'Calibri' }, bg: 'bg1', bgStyles: [] };
  const t = kid(x, 'theme'); if (!t) return th; th.name = t.a.name || 'Θέμα';
  const el = kid(t, 'themeElements'); const cs = kid(el, 'clrScheme');
  for (const c of kids(cs)) { const v = kids(c)[0]; if (!v) continue; th.colors[c.n] = v.n === 'srgbClr' ? `#${v.a.val.toLowerCase()}` : v.n === 'sysClr' ? `#${(v.a.lastClr || '000000').toLowerCase()}` : th.colors[c.n]; }
  const fs = kid(el, 'fontScheme'); const maj = kid(kid(fs, 'majorFont'), 'latin')?.a.typeface; const min = kid(kid(fs, 'minorFont'), 'latin')?.a.typeface;
  if (maj) th.fonts.major = maj; if (min) th.fonts.minor = min;
  const bgl = kid(kid(el, 'fmtScheme'), 'bgFillStyleLst');
  for (const f of kids(bgl)) {
    if (f.n === 'gradFill') { const stops = kids(kid(f, 'gsLst'), 'gs').map((g) => [(+g.a.pos || 0) / 100000, 'phClr']); const lin = kid(f, 'lin'); th.bgStyles.push({ grad: stops.map((s) => s[1]), stops, ang: lin ? +lin.a.ang / 60000 : 90 }); }
    else th.bgStyles.push(null);
  }
  return th;
}
