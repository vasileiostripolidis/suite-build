// Αποθήκευση σε Word 97–2003 (.doc), σύμφωνα με τις ανοιχτές προδιαγραφές [MS-CFB] και [MS-DOC].
// Γράφει κείμενο Unicode, μορφοποίηση χαρακτήρων (έντονα, πλάγια, υπογράμμιση, διακριτή διαγραφή, εκθέτες,
// μέγεθος, χρώμα, γραμματοσειρά, επισήμανση), παραγράφους (στοίχιση, εσοχές, διαστήματα), επικεφαλίδες ως στυλ,
// λίστες (με κουκκίδες/αρίθμηση ως κείμενο), πίνακες, αλλαγές γραμμής/σελίδας και διαστάσεις σελίδας.
// Οι εικόνες γράφονται ως ενσωματωμένες εικόνες (PICF + OfficeArt BLIP, PNG/JPEG) στη ροή Data.

/* ---------------- βοηθητικά ---------------- */
class Buf {
  constructor() { this.a = []; }
  get length() { return this.a.length; }
  u8(v) { this.a.push(v & 255); return this; }
  u16(v) { this.a.push(v & 255, (v >> 8) & 255); return this; }
  i16(v) { return this.u16(v < 0 ? v + 65536 : v); }
  i32(v) { return this.u32(v < 0 ? v + 4294967296 : v); }
  u32(v) { this.a.push(v & 255, (v >>> 8) & 255, (v >>> 16) & 255, (v >>> 24) & 255); return this; }
  bytes(b) { for (const x of b) this.a.push(x); return this; }
  pad(n, v = 0) { while (this.a.length < n) this.a.push(v); return this; }
  utf16(s) { for (let i = 0; i < s.length; i++) this.u16(s.charCodeAt(i)); return this; }
  out() { return Uint8Array.from(this.a); }
}
const sprm = { bold: 0x0835, italic: 0x0836, strike: 0x0837, kul: 0x2a3e, hps: 0x4a43, cv: 0x6870, ftc0: 0x4a4f, ftc1: 0x4a50, ftc2: 0x4a51, iss: 0x2a48, highlight: 0x2a0c, caps: 0x083b, smallCaps: 0x083a,
  jc80: 0x2403, jc: 0x2461, dxaLeft: 0x840f, dxaRight: 0x840e, dxaLeft1: 0x8411, dyaBefore: 0xa413, dyaAfter: 0xa414, dyaLine: 0x6412, inTable: 0x2416, ttp: 0x2417, itap: 0x6649, outLvl: 0x2640, keepFollow: 0x2406, pageBreakBefore: 0x2407,
  tDefTable: 0xd608, tJc: 0x5400 };
const tw = (px) => Math.round((+px || 0) * 15); // px (96 dpi) → twips
const ptToTw = (pt) => Math.round(pt * 20);
function parseLen(v, base = 16) { // CSS μήκος → px
  if (v == null || v === '') return null; const m = String(v).match(/^(-?[\d.]+)\s*(px|pt|cm|mm|in|em)?$/); if (!m) return null; const n = +m[1];
  return { px: n, pt: n * (96 / 72), cm: n * (96 / 2.54), mm: n * (96 / 25.4), in: n * 96, em: n * base }[m[2] || 'px'];
}
function color(c) {
  if (!c) return null; let m = String(c).match(/^#([0-9a-f]{6})$/i); if (m) return [parseInt(m[1].slice(0, 2), 16), parseInt(m[1].slice(2, 4), 16), parseInt(m[1].slice(4), 16)];
  m = String(c).match(/^#([0-9a-f]{3})$/i); if (m) return [...m[1]].map((x) => parseInt(x + x, 16));
  m = String(c).match(/rgba?\((\d+),\s*(\d+),\s*(\d+)/); if (m) return [+m[1], +m[2], +m[3]]; return null;
}
const ICO = [[0, 0, 0], [0, 0, 255], [0, 255, 255], [0, 255, 0], [255, 0, 255], [255, 0, 0], [255, 255, 0], [255, 255, 255], [0, 0, 128], [0, 128, 128], [0, 128, 0], [128, 0, 128], [128, 0, 0], [128, 128, 0], [128, 128, 128], [192, 192, 192]];
const nearestIco = (rgb) => { let b = 7; let d = 1e9; ICO.forEach((c, i) => { const e = (c[0] - rgb[0]) ** 2 + (c[1] - rgb[1]) ** 2 + (c[2] - rgb[2]) ** 2; if (e < d) { d = e; b = i; } }); return b + 1; };

/* ---------------- εικόνες (PICF + OfficeArt BLIP στη ροή Data) ---------------- */
function picBlock(img, dataOffset) {
  const isJpg = img.type === 'jpg'; const data = img.bytes;
  const uid = new Uint8Array(16); crypto.getRandomValues(uid);
  const blip = new Buf(); blip.u16(isJpg ? 0x46a0 : 0x6e00).u16(isJpg ? 0xf01d : 0xf01e).u32(17 + data.length).bytes(uid).u8(0xff).bytes(data);
  const blipB = blip.out();
  const fbse = new Buf(); fbse.u16(0x0002 | ((isJpg ? 5 : 6) << 4)).u16(0xf007).u32(36 + blipB.length).u8(isJpg ? 5 : 6).u8(isJpg ? 5 : 6).bytes(uid).u16(0xff).u32(blipB.length).u32(1).u32(0).u8(0).u8(0).u8(0).u8(0).bytes(blipB);
  const fsp = new Buf(); fsp.u16(0x0002 | (75 << 4)).u16(0xf00a).u32(8).u32(1025 + dataOffset % 1000).u32(0x0a00);
  const fopt = new Buf(); fopt.u16(0x0003 | (1 << 4)).u16(0xf00b).u32(6).u16(0x4104).u32(1);
  const spBody = [...fsp.out(), ...fopt.out()];
  const sp = new Buf(); sp.u16(0x000f).u16(0xf004).u32(spBody.length).bytes(spBody);
  const art = [...sp.out(), ...fbse.out()];
  const dxa = Math.round(img.w * 15); const dya = Math.round(img.h * 15);
  const picf = new Buf(); const lcb = 68 + art.length;
  picf.i32(lcb).u16(0x44).u16(0x64).u16(0).u16(0).u16(0); // lcb, cbHeader, mfpf (MM_SHAPE)
  picf.pad(picf.length + 14); // innerHeader
  picf.i16(dxa).i16(dya).u16(1000).u16(1000).i16(0).i16(0).i16(0).i16(0).u8(0).u8(0); // picmid
  for (let k = 0; k < 4; k++) picf.u32(0); picf.i16(0).i16(0); picf.u16(0); // borders, reserved, cProps
  return Uint8Array.from([...picf.out(), ...art]);
}
/** Μετατρέπει κάθε εικόνα του εγγράφου σε PNG/JPEG (ό,τι δέχεται το Word 97). */
export async function prepareImages(json) {
  const map = new Map(); const srcs = new Set();
  const walk = (n) => { if (n.type === 'image' && n.attrs?.src) srcs.add(n.attrs.src); for (const c of n.content || []) walk(c); };
  walk(json);
  for (const src of srcs) {
    try {
      const im = new Image(); im.crossOrigin = 'anonymous'; im.src = src; await im.decode();
      const w = im.naturalWidth || 300; const h = im.naturalHeight || 200;
      let bytes; let type;
      if (/^data:image\/jpe?g/i.test(src)) { bytes = Uint8Array.from(atob(src.split(',')[1]), (c) => c.charCodeAt(0)); type = 'jpg'; }
      else if (/^data:image\/png/i.test(src)) { bytes = Uint8Array.from(atob(src.split(',')[1]), (c) => c.charCodeAt(0)); type = 'png'; }
      else { const k = Math.min(2, 2000 / Math.max(w, h)); const c = document.createElement('canvas'); c.width = Math.max(1, Math.round(w * k)); c.height = Math.max(1, Math.round(h * k)); c.getContext('2d').drawImage(im, 0, 0, c.width, c.height); const b = await new Promise((r) => c.toBlob(r, 'image/png')); bytes = new Uint8Array(await b.arrayBuffer()); type = 'png'; }
      map.set(src, { bytes, type, w, h });
    } catch { /* η εικόνα παραλείπεται */ }
  }
  return map;
}

/* ---------------- από το έγγραφο σε κείμενο + ιδιότητες ---------------- */
function flatten(json, page, images = new Map()) {
  const data = []; // ροή Data (εικόνες)
  const fonts = ['Times New Roman', 'Symbol', 'Arial'];
  const fontIdx = (f) => { if (!f) return null; const name = String(f).split(',')[0].replace(/["']/g, '').trim(); if (!name) return null; let i = fonts.indexOf(name); if (i < 0) { fonts.push(name); i = fonts.length - 1; } return i; };
  const defFont = fontIdx(page?.font || 'Calibri');
  const text = []; const runs = []; const paras = []; const lists = []; // runs: {start,end,grpprl}; paras: {end (cp of \r inclusive), istd, grpprl}
  let cp = 0;
  const push = (s, g) => { if (!s) return; text.push(s); runs.push({ start: cp, end: cp + s.length, g }); cp += s.length; };
  const charProps = (marks = [], extra = {}) => {
    const b = new Buf(); const has = (t) => marks.find((m) => m.type === t);
    if (has('bold') || extra.bold) b.u16(sprm.bold).u8(1);
    if (has('italic')) b.u16(sprm.italic).u8(1);
    if (has('strike')) b.u16(sprm.strike).u8(1);
    if (has('underline') || has('link')) b.u16(sprm.kul).u8(1);
    if (has('superscript')) b.u16(sprm.iss).u8(1); else if (has('subscript')) b.u16(sprm.iss).u8(2);
    const ts = has('textStyle')?.attrs || {};
    let size = parseLen(ts.fontSize); if (extra.size && !size) size = extra.size * (96 / 72);
    if (size) b.u16(sprm.hps).u16(Math.round(size * 0.75 * 2));
    const col = color(ts.color) || (has('link') ? [5, 99, 193] : null); if (col) b.u16(sprm.cv).u8(col[0]).u8(col[1]).u8(col[2]).u8(0);
    const fi = fontIdx(ts.fontFamily) ?? defFont; if (fi != null) { b.u16(sprm.ftc0).u16(fi); b.u16(sprm.ftc1).u16(fi); b.u16(sprm.ftc2).u16(fi); }
    const hl = has('highlight'); if (hl) { const c = color(hl.attrs?.color) || [255, 255, 0]; b.u16(sprm.highlight).u8(nearestIco(c)); }
    if (ts.textTransform === 'uppercase') b.u16(sprm.caps).u8(1);
    return b.out();
  };
  const paraProps = (node, ctx) => {
    const a = node.attrs || {}; const b = new Buf();
    const jc = { center: 1, right: 2, justify: 3 }[a.textAlign]; if (jc) { b.u16(sprm.jc80).u8(jc); b.u16(sprm.jc).u8(jc); }
    const left = (ctx.indent || 0) + (+a.indent || 0) * 36; if (left) b.u16(sprm.dxaLeft).i16(tw(left));
    if (ctx.hanging) b.u16(sprm.dxaLeft1).i16(-tw(ctx.hanging));
    else if (a.firstLine) { const f = parseLen(a.firstLine); if (f) b.u16(sprm.dxaLeft1).i16(tw(f)); }
    const sb = parseLen(a.spaceBefore); if (sb != null) b.u16(sprm.dyaBefore).u16(tw(sb));
    const sa = parseLen(a.spaceAfter); if (sa != null) b.u16(sprm.dyaAfter).u16(tw(sa));
    if (a.lineHeight && +a.lineHeight) b.u16(sprm.dyaLine).i16(Math.round(240 * +a.lineHeight)).i16(1);
    if (a.keepNext) b.u16(sprm.keepFollow).u8(1); if (a.pageBreakBefore) b.u16(sprm.pageBreakBefore).u8(1);
    if (ctx.inTable) { b.u16(sprm.inTable).u8(1); b.u16(sprm.itap).u32(1); }
    if (ctx.list) { if (ctx.list.item) { b.u16(0x460b).u16(ctx.list.id); b.u16(0x260a).u8(ctx.list.lvl); } b.u16(sprm.dxaLeft).i16(720 * (ctx.list.lvl + 1)); if (ctx.list.item) b.u16(sprm.dxaLeft1).i16(-360); }
    if (ctx.level) b.u16(sprm.outLvl).u8(ctx.level - 1);
    return b.out();
  };
  const pic = (a, extra) => { const im = images.get(a?.src); if (!im) { push('[' + (a?.alt || 'εικόνα') + ']', charProps([], extra)); return; } const w = +a.width || im.w; const h = +a.height || Math.round((im.h / im.w) * w); const off = data.length; data.push(...picBlock({ ...im, w, h }, off)); const g = new Buf().u16(0x0855).u8(1).u16(0x6a03).i32(off).out(); push('\x01', g); };
  const endPara = (istd, g, mark = '\r') => { push(mark, runs.length ? runs[runs.length - 1].g : new Uint8Array()); paras.push({ end: cp, istd, g }); };
  const inline = (node, extra) => {
    for (const c of node.content || []) {
      if (c.type === 'text') { const t = c.text.replace(/\r?\n/g, '\v').replace(/[\x00-\x08\x0e-\x1f]/g, ''); push(t, charProps(c.marks, extra)); }
      else if (c.type === 'hardBreak') push('\v', charProps(c.marks, extra));
      else if (c.type === 'image') pic(c.attrs, extra);
      else if (c.type === 'tab') push('\t', charProps(c.marks, extra));
      else if (c.content) inline(c, extra);
      else if (c.attrs?.latex) push(c.attrs.latex, charProps(c.marks, extra));
      else if (c.text) push(c.text, charProps(c.marks, extra));
    }
  };
  const HSIZE = { 1: 16, 2: 13, 3: 12, 4: 11, 5: 11, 6: 11 };
  const block = (n, ctx = {}) => {
    switch (n.type) {
      case 'paragraph': case 'heading': {
        const lvl = n.type === 'heading' ? Math.min(9, n.attrs?.level || 1) : 0;
        if (ctx.prefix) { push(ctx.prefix, charProps([], {})); ctx = { ...ctx, prefix: null }; }
        inline(n, lvl ? { bold: true, size: HSIZE[lvl] || 11 } : {});
        endPara(lvl, paraProps(n, { ...ctx, level: lvl }), ctx.cellEnd ? '\x07' : '\r');
        return;
      }
      case 'bulletList': case 'orderedList': case 'taskList': {
        if (n.type === 'taskList') { for (const li of n.content || []) (li.content || []).forEach((c, i) => block(c, { ...ctx, indent: (ctx.indent || 0) + 24, hanging: 18, prefix: i === 0 ? (li.attrs?.checked ? '☒\t' : '☐\t') : null })); return; }
        // πραγματική λίστα του Word: νέα λίστα για κάθε λίστα πρώτου επιπέδου, επίπεδο +1 για τις εμφωλευμένες
        const lvl = ctx.list ? ctx.list.lvl + 1 : 0;
        let L = ctx.list?.id; if (L == null) { lists.push({ kinds: {}, start: +(n.attrs?.start || 1) }); L = lists.length; }
        lists[L - 1].kinds[Math.min(8, lvl)] = n.type === 'orderedList' ? 'num' : 'bullet';
        for (const li of n.content || []) {
          (li.content || []).forEach((c, i) => { if (c.type === 'paragraph' || c.type === 'heading') block(c, { ...ctx, list: { id: L, lvl: Math.min(8, lvl), item: i === 0 } }); else block(c, { ...ctx, list: { id: L, lvl: Math.min(8, lvl) } }); });
        }
        return;
      }
      case 'table': {
        for (const row of n.content || []) {
          const cells = row.content || []; const widths = [];
          for (const cell of cells) {
            const w = (cell.attrs?.colwidth?.[0]) || null; widths.push(w);
            const kids = (cell.content || []).filter(Boolean); if (!kids.length) kids.push({ type: 'paragraph' });
            kids.forEach((c, i) => {
              const last = i === kids.length - 1;
              if (c.type === 'paragraph' || c.type === 'heading') block(c, { ...ctx, inTable: true, cellEnd: last });
              else { block(c, { ...ctx, inTable: true }); if (last) { push('\x07', new Uint8Array()); paras.push({ end: cp, istd: 0, g: paraProps({ attrs: {} }, { inTable: true }) }); } }
            });
          }
          // τέλος γραμμής: χαρακτήρας \x07 με ιδιότητες TTP και ορισμό κελιών
          const total = tw(page?.contentWidthPx || 624); const known = widths.filter(Boolean).reduce((a, b) => a + tw(b), 0); const unk = widths.filter((w) => !w).length;
          const cw = widths.map((w) => (w ? tw(w) : Math.max(300, Math.round((total - known) / Math.max(1, unk)))));
          const g = new Buf(); g.u16(sprm.inTable).u8(1); g.u16(sprm.ttp).u8(1); g.u16(sprm.itap).u32(1);
          const def = new Buf(); def.u8(cells.length); let x = 0; def.i16(0); for (const w of cw) { x += w; def.i16(x); }
          for (let i = 0; i < cells.length; i++) { def.u16(0).u16(0); for (let s = 0; s < 4; s++) def.u8(4).u8(1).u8(0).u8(0); }
          g.u16(sprm.tDefTable).u16(def.length + 1).bytes(def.out());
          push('\x07', new Uint8Array()); paras.push({ end: cp, istd: 0, g: g.out() });
        }
        return;
      }
      case 'blockquote': for (const c of n.content || []) block(c, { ...ctx, indent: (ctx.indent || 0) + 36 }); return;
      case 'codeBlock': { const lines = (n.content || []).map((t) => t.text || '').join('').split('\n'); for (const l of lines) { push(l, charProps([{ type: 'textStyle', attrs: { fontFamily: 'Courier New' } }])); endPara(0, paraProps({ attrs: {} }, ctx)); } return; }
      case 'horizontalRule': push('―'.repeat(30), charProps([])); endPara(0, paraProps({ attrs: { textAlign: 'center' } }, ctx)); return;
      case 'pageBreak': push('\f', new Uint8Array()); endPara(0, paraProps({ attrs: {} }, ctx)); return;
      case 'image': pic(n.attrs); endPara(0, paraProps({ attrs: { textAlign: n.attrs?.align === 'center' ? 'center' : n.attrs?.align === 'right' ? 'right' : null } }, ctx)); return;
      default:
        if (n.content?.length && n.content.some((c) => c.type !== 'text')) { for (const c of n.content) block(c, ctx); return; }
        if (n.content?.length) { inline(n, {}); endPara(0, paraProps({ attrs: {} }, ctx)); }
    }
  };
  for (const n of json.content || []) block(n);
  if (!paras.length || text.join('').slice(-1) !== '\r') { push('\r', charProps([])); paras.push({ end: cp, istd: 0, g: new Uint8Array() }); }
  return { text: text.join(''), runs, paras, fonts, lists, data: Uint8Array.from(data) };
}

/* ---------------- FKP ---------------- */
function chpxPages(runs, fcOf) {
  const pages = []; let i = 0;
  while (i < runs.length) {
    const pg = new Uint8Array(512); const fcs = []; const offs = []; let top = 511; let n = 0;
    while (i < runs.length) {
      const g = runs[i].g; const need = g.length ? g.length + 1 + (((top - (g.length + 1)) & 1) ? 1 : 0) : 0;
      const headEnd = (n + 2) * 4 + (n + 1);
      if (n >= 101 || top - need < headEnd + 1) break;
      let off = 0;
      if (g.length) { let p = top - (g.length + 1); if (p & 1) p--; pg[p] = g.length; pg.set(g, p + 1); top = p; off = p / 2; }
      fcs.push(fcOf(runs[i].start)); offs.push(off); n++; i++;
    }
    fcs.push(fcOf(runs[i - 1].end));
    const dv = new DataView(pg.buffer); fcs.forEach((f, k) => dv.setUint32(k * 4, f, true)); offs.forEach((o, k) => { pg[(n + 1) * 4 + k] = o; }); pg[511] = n;
    pages.push({ pg, first: fcs[0], last: fcs[fcs.length - 1] });
  }
  return pages;
}
function papxPages(paras, fcOf) {
  const pages = []; let i = 0; let prevEnd = 0;
  while (i < paras.length) {
    const pg = new Uint8Array(512); const fcs = [fcOf(prevEnd)]; const offs = []; let top = 511; let n = 0;
    while (i < paras.length) {
      const body = new Buf().u16(paras[i].istd || 0).bytes(paras[i].g).out(); // GrpPrlAndIstd
      const papx = body.length % 2 ? new Buf().u8((body.length + 1) / 2).bytes(body).out() : new Buf().u8(0).u8(body.length / 2).bytes(body).out();
      const headEnd = (n + 2) * 4 + (n + 1) * 13;
      let p = top - papx.length; if (p & 1) p--;
      if (p < headEnd + 1) break;
      pg.set(papx, p); top = p; offs.push(p / 2); fcs.push(fcOf(paras[i].end)); prevEnd = paras[i].end; n++; i++;
    }
    const dv = new DataView(pg.buffer); fcs.forEach((f, k) => dv.setUint32(k * 4, f, true)); offs.forEach((o, k) => { pg[(n + 1) * 4 + k * 13] = o; }); pg[511] = n;
    pages.push({ pg, first: fcs[0], last: fcs[fcs.length - 1] });
  }
  return pages;
}

/* ---------------- στυλ, γραμματοσειρές ---------------- */
function stsh(fonts) {
  const b = new Buf(); const cstd = 15;
  b.u16(18); // cbStshi
  b.u16(cstd).u16(10).u16(1).u16(0x5b).u16(15).u16(0).u16(0).u16(0).u16(2); // Stshif + rgftcStandardChpStsh (ftc 0,0,2)
  const std = (sti, stk, base, next, name, upxP, upxC) => {
    const s = new Buf(); s.u16(sti & 0x0fff).u16((stk & 0xf) | (base << 4)).u16((stk === 1 ? 2 : 1) | (next << 4)).u16(0).u16(0);
    s.u16(name.length).utf16(name).u16(0);
    const upx = (g) => { if (s.length & 1) s.u8(0); s.u16(g.length).bytes(g); if (s.length & 1) s.u8(0); };
    if (stk === 1) upx(upxP); upx(upxC);
    return s.out();
  };
  for (let i = 0; i < cstd; i++) {
    let s = null;
    if (i === 0) s = std(0, 1, 0xfff, 0, 'Normal', new Buf().u16(0).out(), new Buf().u16(sprm.hps).u16(22).out());
    else if (i >= 1 && i <= 9) { const sz = [32, 26, 24, 22, 22, 22, 22, 22, 22][i - 1]; s = std(i, 1, 0, 0, 'heading ' + i, new Buf().u16(i).u16(sprm.outLvl).u8(i - 1).u16(sprm.keepFollow).u8(1).u16(sprm.dyaBefore).u16(240).u16(sprm.dyaAfter).u16(60).out(), new Buf().u16(sprm.bold).u8(1).u16(sprm.hps).u16(sz).out()); }
    else if (i === 10) s = std(65, 2, 0xfff, 10, 'Default Paragraph Font', null, new Uint8Array());
    if (s) b.u16(s.length).bytes(s); else b.u16(0);
  }
  return b.out();
}
function sttbfFfn(fonts) {
  const b = new Buf(); b.u16(fonts.length).u16(0);
  for (const f of fonts) {
    const e = new Buf(); const sym = f === 'Symbol';
    e.u8(sym ? 0x16 : 0x26).u16(400).u8(sym ? 2 : 0xa1).u8(0); e.pad(e.length + 10); e.pad(e.length + 24); e.utf16(f).u16(0);
    b.u8(e.length).bytes(e.out());
  }
  return b.out();
}

/* ---------------- CFB ---------------- */
function cfb(streams) { // streams: [{name, data}] — τομείς 512 B, χωρίς mini stream (όλα ≥ 4096 ή γεμίζουν)
  const S = 512; const ENDC = 0xfffffffe; const FREE = 0xffffffff; const FATSECT = 0xfffffffd;
  const items = streams.map((s) => { let d = s.data; if (d.length < 4096) { const x = new Uint8Array(4096); x.set(d); d = x; } return { ...s, data: d, size: s.data.length < 4096 ? 4096 : s.data.length }; });
  const dirEntries = 1 + items.length; const dirSecs = Math.ceil((dirEntries * 128) / S);
  const dataSecs = items.reduce((a, s) => a + Math.ceil(s.data.length / S), 0);
  let fatSecs = 1; while ((dataSecs + dirSecs + fatSecs) > fatSecs * 128) fatSecs++;
  if (fatSecs > 109) throw new Error('Το έγγραφο είναι πολύ μεγάλο για αποθήκευση σε .doc.');
  const total = fatSecs + dirSecs + dataSecs; const fat = new Uint32Array(fatSecs * 128).fill(FREE);
  for (let i = 0; i < fatSecs; i++) fat[i] = FATSECT;
  let sec = fatSecs; const dirStart = sec; for (let i = 0; i < dirSecs; i++) { fat[sec] = i === dirSecs - 1 ? ENDC : sec + 1; sec++; }
  for (const it of items) { it.start = sec; const n = Math.ceil(it.data.length / S); for (let i = 0; i < n; i++) { fat[sec] = i === n - 1 ? ENDC : sec + 1; sec++; } }
  const out = new Uint8Array(S * (1 + total)); const dv = new DataView(out.buffer);
  out.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]); dv.setUint16(0x18, 0x3e, true); dv.setUint16(0x1a, 3, true); dv.setUint16(0x1c, 0xfffe, true); dv.setUint16(0x1e, 9, true); dv.setUint16(0x20, 6, true);
  dv.setUint32(0x2c, fatSecs, true); dv.setUint32(0x30, dirStart, true); dv.setUint32(0x38, 4096, true); dv.setUint32(0x3c, ENDC, true); dv.setUint32(0x40, 0, true); dv.setUint32(0x44, ENDC, true); dv.setUint32(0x48, 0, true);
  for (let i = 0; i < 109; i++) dv.setUint32(0x4c + i * 4, i < fatSecs ? i : FREE, true);
  const at = (s) => S * (1 + s);
  for (let i = 0; i < fat.length; i++) dv.setUint32(at(0) + i * 4, fat[i], true);
  // κατάλογος: ρίζα + ροές (δυαδικό δέντρο: απλή αλυσίδα δεξιών παιδιών, ταξινομημένη κατά μήκος/όνομα)
  const sorted = items.map((it, i) => ({ it, i })).sort((a, b) => a.it.name.length - b.it.name.length || a.it.name.toUpperCase().localeCompare(b.it.name.toUpperCase()));
  const entry = (idx, name, type, left, right, child, start, size) => {
    const o = at(dirStart) + idx * 128; for (let k = 0; k < name.length; k++) dv.setUint16(o + k * 2, name.charCodeAt(k), true);
    dv.setUint16(o + 64, (name.length + 1) * 2, true); out[o + 66] = type; out[o + 67] = 1;
    dv.setUint32(o + 68, left, true); dv.setUint32(o + 72, right, true); dv.setUint32(o + 76, child, true); dv.setUint32(o + 116, start, true); dv.setUint32(o + 120, size, true);
  };
  for (let k = dirEntries; k < dirSecs * 4; k++) { const o = at(dirStart) + k * 128; dv.setUint32(o + 68, FREE, true); dv.setUint32(o + 72, FREE, true); dv.setUint32(o + 76, FREE, true); }
  entry(0, 'Root Entry', 5, FREE, FREE, 1 + sorted[0].i, ENDC, 0);
  out.set([0x06, 0x09, 0x02, 0x00, 0, 0, 0, 0, 0xc0, 0, 0, 0, 0, 0, 0, 0x46], at(dirStart) + 80); // CLSID εγγράφου Word
  sorted.forEach((s, k) => entry(1 + s.i, s.it.name, 2, FREE, k + 1 < sorted.length ? 1 + sorted[k + 1].i : FREE, FREE, s.it.start, s.it.size));
  for (const it of items) out.set(it.data, at(it.start));
  return out;
}

/* ---------------- κύρια συνάρτηση ---------------- */
export function jsonToDoc(json, page = {}, images = new Map()) {
  const { text, runs, paras, fonts, lists, data } = flatten(json, page, images);
  const FC0 = 1024; const fcOf = (cp) => FC0 + cp * 2;
  const wd = new Buf(); wd.pad(FC0); wd.utf16(text); const textEnd = wd.length;
  // Sepx (ιδιότητες ενότητας)
  wd.pad(Math.ceil(wd.length / 2) * 2); const fcSepx = wd.length;
  const sep = new Buf();
  const wTw = page.wTw || 11906; const hTw = page.hTw || 16838; const m = page.margins || { t: 1440, b: 1440, l: 1440, r: 1440 };
  sep.u16(0xb01f).u16(wTw).u16(0xb020).u16(hTw).u16(0xb021).u16(m.l).u16(0xb022).u16(m.r).u16(0x9023).i16(m.t).u16(0x9024).i16(m.b); if (page.landscape) sep.u16(0x301d).u8(2);
  wd.i16(sep.length).bytes(sep.out());
  // FKP
  wd.pad(Math.ceil(wd.length / 512) * 512);
  const cp = chpxPages(runs.length ? runs : [{ start: 0, end: text.length, g: new Uint8Array() }], fcOf); const cpN = []; for (const p of cp) { cpN.push(wd.length / 512); wd.bytes(p.pg); }
  const pp = papxPages(paras, fcOf); const ppN = []; for (const p of pp) { ppN.push(wd.length / 512); wd.bytes(p.pg); }
  // πίνακας (1Table)
  const tb = new Buf(); const pos = {};
  const put = (k, data) => { pos[k] = [tb.length, data.length]; tb.bytes(data); };
  put('stsh', stsh(fonts));
  const plc = (pages, nums) => { const b = new Buf(); for (const p of pages) b.u32(p.first); b.u32(pages[pages.length - 1].last); for (const n of nums) b.u32(n); return b.out(); };
  put('chpx', plc(cp, cpN)); put('papx', plc(pp, ppN));
  put('sed', new Buf().u32(0).u32(text.length).u16(0).u32(fcSepx).u16(0).u32(0xffffffff).out());
  put('ffn', sttbfFfn(fonts));
  if (lists.length) {
    const lb = new Buf(); lb.i16(lists.length);
    const lsid = (i) => 0x1000 + i * 7;
    lists.forEach((l, i) => { lb.u32(lsid(i)).u32(0x04090001 + i); for (let k = 0; k < 9; k++) lb.u16(0x0fff); lb.u8(0).u8(0); });
    const lvlsLen = lb.length; void lvlsLen;
    const NFC = [0, 4, 2]; // δεκαδικός, πεζά γράμματα, πεζοί λατινικοί
    lists.forEach((l) => {
      const base = l.kinds[0] || 'bullet';
      for (let k = 0; k < 9; k++) {
        const kind = l.kinds[k] || base; const isNum = kind === 'num';
        const papx = new Buf().u16(sprm.dxaLeft).i16(720 * (k + 1)).u16(sprm.dxaLeft1).i16(-360).out();
        const chpx = isNum ? new Uint8Array() : new Buf().u16(sprm.ftc0).u16(1).u16(sprm.ftc1).u16(1).u16(sprm.ftc2).u16(1).out();
        const xst = isNum ? [k, 0x2e] : [0xf0b7];
        lb.i32(k === 0 ? l.start : 1).u8(isNum ? NFC[k % 3] : 23).u8(0);
        for (let j = 0; j < 9; j++) lb.u8(isNum && j === 0 ? 1 : 0);
        lb.u8(0).i32(0).i32(0).u8(chpx.length).u8(papx.length).u8(0).u8(0);
        lb.bytes(papx).bytes(chpx); lb.u16(xst.length); for (const c of xst) lb.u16(c);
      }
    });
    const plfLstLen = 2 + lists.length * 28;
    pos.lst = [tb.length, plfLstLen]; tb.bytes(lb.out());
    const lf = new Buf(); lf.i32(lists.length); lists.forEach((l, i) => { lf.u32(0x1000 + i * 7).u32(0).u32(0).u8(0).u8(0).u8(0).u8(0); }); lists.forEach(() => lf.u32(0xffffffff));
    put('lfo', lf.out());
  }
  const dop = new Buf(); dop.u16(0).u16(0).u16(0).u16(0).u16(0).u16(720); dop.pad(500); put('dop', dop.out());
  put('clx', new Buf().u8(2).u32(16).u32(0).u32(text.length).u16(0).u32(FC0).u16(0).out());
  // FIB
  const fib = new Buf();
  fib.u16(0xa5ec).u16(0x00c1).u16(0).u16(0x0408).u16(0).u16(data.length ? 0x1208 : 0x1200).u16(0x00bf).u32(0).u8(0).u8(0).u16(0).u16(0).u32(FC0).u32(textEnd);
  fib.u16(14); for (let i = 0; i < 14; i++) fib.u16(i === 13 ? 0x0408 : 0);
  const lw = new Array(22).fill(0); lw[0] = 0; lw[3] = text.length;
  fib.u16(22); const lwAt = fib.length; for (const v of lw) fib.u32(v);
  const fl = new Array(93 * 2).fill(0);
  const set = (i, k) => { fl[i * 2] = pos[k][0]; fl[i * 2 + 1] = pos[k][1]; };
  set(0, 'stsh'); set(1, 'stsh'); set(6, 'sed'); if (pos.lst) { set(73, 'lst'); set(74, 'lfo'); } set(12, 'chpx'); set(13, 'papx'); set(15, 'ffn'); set(31, 'dop'); set(33, 'clx');
  fib.u16(93); for (const v of fl) fib.u32(v); fib.u16(0);
  const wdBytes = wd.out(); wdBytes.set(fib.out(), 0);
  new DataView(wdBytes.buffer).setUint32(lwAt, wdBytes.length, true); // cbMac
  return cfb([{ name: 'WordDocument', data: wdBytes }, { name: '1Table', data: tb.out() }, ...(data.length ? [{ name: 'Data', data }] : [])]);
}
