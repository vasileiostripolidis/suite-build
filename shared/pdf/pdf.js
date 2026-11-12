// Παραγωγή PDF χωρίς εξωτερικές βιβλιοθήκες: διανυσματικά γραφικά και κείμενο με ενσωματωμένες γραμματοσειρές TrueType (υποσύνολα).
// Το PdfContext μιμείται το CanvasRenderingContext2D (όσα χρησιμοποιούν το πλέγμα και τα γραφήματα), ώστε
// ο ίδιος κώδικας σχεδίασης να βγάζει και προεπισκόπηση (canvas) και PDF.
// Η συμπίεση (zlib) δίνεται από την εφαρμογή (fflate), ώστε ο κοινός κώδικας να μην έχει δικές του εξαρτήσεις.
let zlibSync = null;
/** Ορίζει τη συνάρτηση συμπίεσης zlib (π.χ. το zlibSync του fflate). Χωρίς αυτήν, οι ροές γράφονται ασυμπίεστες. */
export function setDeflate(fn) { zlibSync = fn; }
const enc = new TextEncoder();
const strToU8 = (s) => enc.encode(s);

const fmt = (n) => (Math.abs(n) < 1e-6 ? '0' : (Math.round(n * 1000) / 1000).toString());
const NAMED = { black: '#000000', white: '#ffffff', red: '#ff0000', green: '#008000', blue: '#0000ff', gray: '#808080', grey: '#808080', transparent: 'rgba(0,0,0,0)' };
/** Χρώμα CSS → { r,g,b (0..1), a } */
export function parseColor(c) {
  if (c && typeof c === 'object' && c.stops) { const s = c.stops[Math.floor(c.stops.length / 2)] || c.stops[0]; return parseColor(s?.[1] || '#000'); }
  let s = String(c || '#000').trim().toLowerCase(); s = NAMED[s] || s;
  let m = /^#([0-9a-f]{3,8})$/.exec(s);
  if (m) { let h = m[1]; if (h.length === 3 || h.length === 4) h = [...h].map((x) => x + x).join(''); const v = (i) => parseInt(h.slice(i, i + 2), 16) / 255; return { r: v(0), g: v(2), b: v(4), a: h.length === 8 ? v(6) : 1 }; }
  m = /^rgba?\(([^)]+)\)$/.exec(s);
  if (m) { const p = m[1].split(/[\s,/]+/).filter(Boolean).map((x) => (x.endsWith('%') ? (parseFloat(x) * 2.55) : parseFloat(x))); return { r: (p[0] || 0) / 255, g: (p[1] || 0) / 255, b: (p[2] || 0) / 255, a: p[3] == null ? 1 : m[1].includes('%') && p[3] > 1 ? p[3] / 255 : p[3] }; }
  m = /^hsla?\(([^)]+)\)$/.exec(s);
  if (m) { const p = m[1].split(/[\s,/]+/).filter(Boolean).map(parseFloat); const h = (p[0] % 360) / 360; const sat = p[1] / 100; const l = p[2] / 100; const q = l < 0.5 ? l * (1 + sat) : l + sat - l * sat; const pp = 2 * l - q; const f = (t) => { t = (t + 1) % 1; return t < 1 / 6 ? pp + (q - pp) * 6 * t : t < 0.5 ? q : t < 2 / 3 ? pp + (q - pp) * (2 / 3 - t) * 6 : pp; }; return { r: f(h + 1 / 3), g: f(h), b: f(h - 1 / 3), a: p[3] ?? 1 }; }
  return { r: 0, g: 0, b: 0, a: 1 };
}
/** «italic bold 14.67px "Calibri", Carlito, sans-serif» → { size, bold, italic, families } */
export function parseFont(css) {
  const m = /^(.*?)([\d.]+)px\s*(?:\/[\d.]+\S*)?\s+(.+)$/.exec(String(css || '').trim());
  if (!m) return { size: 10, bold: false, italic: false, families: ['sans-serif'] };
  const pre = m[1]; const bold = /\bbold\b|\b(6|7|8|9)00\b/.test(pre); const italic = /\b(italic|oblique)\b/.test(pre);
  const families = m[3].split(',').map((x) => x.trim().replace(/^["']|["']$/g, '')).filter(Boolean);
  return { size: parseFloat(m[2]), bold, italic, families };
}
const mul = (a, b) => [a[0] * b[0] + a[2] * b[1], a[1] * b[0] + a[3] * b[1], a[0] * b[2] + a[2] * b[3], a[1] * b[2] + a[3] * b[3], a[0] * b[4] + a[2] * b[5] + a[4], a[1] * b[4] + a[3] * b[5] + a[5]];

/** Έγγραφο PDF. fonts.resolve(families[], bold, italic) → { ttf, key, synthBold, synthItalic } (σύγχρονα· προφορτωμένα) */
export class PdfDoc {
  constructor({ fonts, title = '', author = 'XLS' } = {}) { this.fonts = fonts; this.pages = []; this.fontUse = new Map(); this.alphas = new Map(); this.title = title; this.author = author; this.images = []; }
  addPage(wPx, hPx) { const p = new PdfContext(this, wPx, hPx); this.pages.push(p); return p; }
  useFont(face) { let u = this.fontUse.get(face.key); if (!u) { u = { face, id: 'F' + (this.fontUse.size + 1), glyphs: new Map() }; this.fontUse.set(face.key, u); } return u; }
  alphaName(ca, CA) { const k = `${fmt(ca)}|${fmt(CA)}`; if (!this.alphas.has(k)) this.alphas.set(k, { name: 'GS' + (this.alphas.size + 1), ca, CA }); return this.alphas.get(k).name; }
  addImage(img) { const id = 'Im' + (this.images.length + 1); this.images.push({ id, ...img }); return id; }
  /** Τελική συναρμολόγηση: Uint8Array */
  build() {
    const objs = []; const add = (s) => { objs.push(s); return objs.length; };
    const catalog = add(null); const pagesId = add(null);
    // γραμματοσειρές
    const fontRefs = {};
    for (const u of this.fontUse.values()) {
      const t = u.face.ttf; const k = 1000 / t.upm; const gl = [...u.glyphs.keys()].sort((a, b) => a - b);
      const file = t.subset(gl); const fileId = add({ dict: `/Length1 ${file.length}`, data: file });
      const n = [...this.fontUse.values()].indexOf(u); const name = `XLS${String.fromCharCode(65 + Math.floor(n / 26) % 26)}${String.fromCharCode(65 + n % 26)}A+${(u.face.name || 'Font').replace(/[^A-Za-z0-9-]/g, '')}`;
      const flags = 32 + (u.face.italic || t.italicAngle ? 64 : 0);
      const desc = add(`<< /Type /FontDescriptor /FontName /${name} /Flags ${flags} /FontBBox [${t.bbox.map((x) => Math.round(x * k)).join(' ')}] /ItalicAngle ${fmt(t.italicAngle || (u.face.synthItalic ? -12 : 0))} /Ascent ${Math.round(t.ascent * k)} /Descent ${Math.round(t.descent * k)} /CapHeight ${Math.round(t.capHeight * k)} /StemV ${t.weight >= 600 || u.face.synthBold ? 140 : 80} /FontFile2 ${fileId} 0 R >>`);
      const W = gl.map((g) => `${g} [${Math.round(t.advance(g) * k)}]`).join(' ');
      const cid = add(`<< /Type /Font /Subtype /CIDFontType2 /BaseFont /${name} /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> /FontDescriptor ${desc} 0 R /W [${W}] /CIDToGIDMap /Identity >>`);
      const hex = (n, l = 4) => n.toString(16).padStart(l, '0').toUpperCase();
      const u16 = (s) => [...s].map((ch) => { const cp = ch.codePointAt(0); if (cp < 0x10000) return hex(cp); const v = cp - 0x10000; return hex(0xd800 + (v >> 10)) + hex(0xdc00 + (v & 0x3ff)); }).join('');
      const pairs = gl.filter((g) => u.glyphs.get(g)).map((g) => `<${hex(g)}> <${u16(u.glyphs.get(g))}>`);
      let bf = ''; for (let i = 0; i < pairs.length; i += 100) { const ch = pairs.slice(i, i + 100); bf += `${ch.length} beginbfchar\n${ch.join('\n')}\nendbfchar\n`; }
      const cmap = `/CIDInit /ProcSet findresource begin 12 dict begin begincmap /CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def /CMapName /Adobe-Identity-UCS def /CMapType 2 def 1 begincodespacerange <0000> <FFFF> endcodespacerange\n${bf}endcmap CMapName currentdict /CMap defineresource pop end end`;
      const tu = add({ dict: '', data: strToU8(cmap) });
      fontRefs[u.id] = add(`<< /Type /Font /Subtype /Type0 /BaseFont /${name} /Encoding /Identity-H /DescendantFonts [${cid} 0 R] /ToUnicode ${tu} 0 R >>`);
    }
    const gs = [...this.alphas.values()].map((a) => `/${a.name} << /Type /ExtGState /ca ${fmt(a.ca)} /CA ${fmt(a.CA)} >>`).join(' ');
    const imgRefs = {};
    for (const im of this.images) imgRefs[im.id] = add({ dict: `/Type /XObject /Subtype /Image /Width ${im.w} /Height ${im.h} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /${im.filter}${im.smask ? ` /SMask ${add({ dict: `/Type /XObject /Subtype /Image /Width ${im.w} /Height ${im.h} /ColorSpace /DeviceGray /BitsPerComponent 8 /Filter /FlateDecode`, data: im.smask, raw: true })} 0 R` : ''}`, data: im.data, raw: true });
    const fontDict = Object.entries(fontRefs).map(([k, v]) => `/${k} ${v} 0 R`).join(' ');
    const xo = Object.entries(imgRefs).map(([k, v]) => `/${k} ${v} 0 R`).join(' ');
    const kids = [];
    for (const p of this.pages) {
      const content = add({ dict: '', data: strToU8(p.finish()) });
      kids.push(add(`<< /Type /Page /Parent ${pagesId} 0 R /MediaBox [0 0 ${fmt(p.w * 0.75)} ${fmt(p.h * 0.75)}] /Resources << /Font << ${fontDict} >> /ExtGState << ${gs} >> /XObject << ${xo} >> /ProcSet [/PDF /Text /ImageC] >> /Contents ${content} 0 R >>`));
    }
    objs[pagesId - 1] = `<< /Type /Pages /Kids [${kids.map((k) => k + ' 0 R').join(' ')}] /Count ${kids.length} >>`;
    objs[catalog - 1] = `<< /Type /Catalog /Pages ${pagesId} 0 R >>`;
    const info = add(`<< /Producer (XLS) /Creator (XLS) ${this.title ? `/Title <FEFF${[...this.title].map((c) => c.charCodeAt(0).toString(16).padStart(4, '0')).join('')}>` : ''} /CreationDate (D:${new Date().toISOString().replace(/[-:T]/g, '').slice(0, 14)}) >>`);
    // σειριοποίηση
    const chunks = []; let len = 0; const offsets = [];
    const push = (x) => { const b = typeof x === 'string' ? strToU8(x) : x; chunks.push(b); len += b.length; };
    push('%PDF-1.7\n%\xe2\xe3\xcf\xd3\n'.replace(/[\u0080-ÿ]/g, (c) => c)); // δυαδικό σχόλιο
    objs.forEach((o, i) => {
      offsets.push(len); push(`${i + 1} 0 obj\n`);
      if (typeof o === 'string') push(o + '\n');
      else { const raw = o.raw || !zlibSync; const data = raw ? o.data : zlibSync(o.data, { level: 6 }); push(`<< ${o.dict} /Length ${data.length}${raw ? '' : ' /Filter /FlateDecode'} >>\nstream\n`); push(data); push('\nendstream\n'); }
      push('endobj\n');
    });
    const xref = len; push(`xref\n0 ${objs.length + 1}\n0000000000 65535 f \n${offsets.map((o) => String(o).padStart(10, '0') + ' 00000 n \n').join('')}`);
    push(`trailer\n<< /Size ${objs.length + 1} /Root ${catalog} 0 R /Info ${info} 0 R >>\nstartxref\n${xref}\n%%EOF\n`);
    const out = new Uint8Array(len); let q = 0; for (const c of chunks) { out.set(c, q); q += c.length; } return out;
  }
}

/** Επιφάνεια σχεδίασης μιας σελίδας με API όπως το Canvas 2D (μονάδες: px σε 96 dpi). */
export class PdfContext {
  constructor(doc, w, h) {
    this.doc = doc; this.w = w; this.h = h; this.ops = [`0.75 0 0 -0.75 0 ${fmt(h * 0.75)} cm`];
    this.st = { m: [1, 0, 0, 1, 0, 0], fillStyle: '#000000', strokeStyle: '#000000', lineWidth: 1, font: '10px sans-serif', textAlign: 'start', textBaseline: 'alphabetic', globalAlpha: 1, dash: [], dashOffset: 0, lineJoin: 'miter', lineCap: 'butt' };
    this.stack = []; this.path = []; this.canvas = { width: w, height: h };
  }
  // ιδιότητες
  get fillStyle() { return this.st.fillStyle; } set fillStyle(v) { this.st.fillStyle = v; }
  get strokeStyle() { return this.st.strokeStyle; } set strokeStyle(v) { this.st.strokeStyle = v; }
  get lineWidth() { return this.st.lineWidth; } set lineWidth(v) { if (v > 0) this.st.lineWidth = v; }
  get font() { return this.st.font; } set font(v) { this.st.font = v; }
  get textAlign() { return this.st.textAlign; } set textAlign(v) { this.st.textAlign = v; }
  get textBaseline() { return this.st.textBaseline; } set textBaseline(v) { this.st.textBaseline = v; }
  get globalAlpha() { return this.st.globalAlpha; } set globalAlpha(v) { this.st.globalAlpha = Math.max(0, Math.min(1, v)); }
  get lineDashOffset() { return this.st.dashOffset; } set lineDashOffset(v) { this.st.dashOffset = v; }
  get lineJoin() { return this.st.lineJoin; } set lineJoin(v) { this.st.lineJoin = v; }
  get lineCap() { return this.st.lineCap; } set lineCap(v) { this.st.lineCap = v; }
  setLineDash(a) { this.st.dash = [...(a || [])]; } getLineDash() { return [...this.st.dash]; }
  // κατάσταση και μετασχηματισμοί (κρατιούνται εδώ· τα σημεία γράφονται ήδη μετασχηματισμένα)
  save() { this.stack.push({ ...this.st, m: [...this.st.m], dash: [...this.st.dash] }); this.ops.push('q'); }
  restore() { if (!this.stack.length) return; this.st = this.stack.pop(); this.ops.push('Q'); }
  setTransform(a, b, c, d, e, f) { if (typeof a === 'object') ({ a, b, c, d, e, f } = a); this.st.m = [a, b, c, d, e, f]; }
  resetTransform() { this.st.m = [1, 0, 0, 1, 0, 0]; }
  transform(a, b, c, d, e, f) { this.st.m = mul(this.st.m, [a, b, c, d, e, f]); }
  translate(x, y) { this.transform(1, 0, 0, 1, x, y); } scale(x, y) { this.transform(x, 0, 0, y, 0, 0); }
  rotate(a) { const c = Math.cos(a); const s = Math.sin(a); this.transform(c, s, -s, c, 0, 0); }
  pt(x, y) { const m = this.st.m; return [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]]; }
  lw() { const m = this.st.m; return this.st.lineWidth * Math.sqrt(Math.abs(m[0] * m[3] - m[1] * m[2])); }
  // διαδρομές
  beginPath() { this.path = []; }
  moveTo(x, y) { this.path.push(['m', ...this.pt(x, y)]); }
  lineTo(x, y) { if (!this.path.length) return this.moveTo(x, y); this.path.push(['l', ...this.pt(x, y)]); }
  closePath() { this.path.push(['h']); }
  rect(x, y, w, h) { this.moveTo(x, y); this.lineTo(x + w, y); this.lineTo(x + w, y + h); this.lineTo(x, y + h); this.closePath(); }
  bezierCurveTo(a, b, c, d, e, f) { this.path.push(['c', ...this.pt(a, b), ...this.pt(c, d), ...this.pt(e, f)]); }
  quadraticCurveTo(cx, cy, x, y) { const last = this.lastPt(); if (!last) return this.moveTo(x, y); const inv = this.inv(last); this.bezierCurveTo(inv[0] + 2 / 3 * (cx - inv[0]), inv[1] + 2 / 3 * (cy - inv[1]), x + 2 / 3 * (cx - x), y + 2 / 3 * (cy - y), x, y); }
  lastPt() { for (let i = this.path.length - 1; i >= 0; i--) { const p = this.path[i]; if (p[0] !== 'h') return p.slice(-2); } return null; }
  inv([X, Y]) { const [a, b, c, d, e, f] = this.st.m; const det = a * d - b * c || 1; return [(d * (X - e) - c * (Y - f)) / det, (-b * (X - e) + a * (Y - f)) / det]; }
  arc(x, y, r, a0, a1, ccw = false) {
    let da = a1 - a0; if (!ccw && da < 0) da = (da % (2 * Math.PI)) + 2 * Math.PI; if (ccw && da > 0) da = (da % (2 * Math.PI)) - 2 * Math.PI; if (Math.abs(a1 - a0) >= 2 * Math.PI) da = ccw ? -2 * Math.PI : 2 * Math.PI;
    const n = Math.max(1, Math.ceil(Math.abs(da) / (Math.PI / 2))); const step = da / n; const k = (4 / 3) * Math.tan(step / 4);
    const sx = x + r * Math.cos(a0); const sy = y + r * Math.sin(a0); if (this.path.length && this.path[this.path.length - 1][0] !== 'h') this.lineTo(sx, sy); else this.moveTo(sx, sy);
    for (let i = 0; i < n; i++) { const t0 = a0 + i * step; const t1 = t0 + step; const c0 = Math.cos(t0); const s0 = Math.sin(t0); const c1 = Math.cos(t1); const s1 = Math.sin(t1); this.bezierCurveTo(x + r * (c0 - k * s0), y + r * (s0 + k * c0), x + r * (c1 + k * s1), y + r * (s1 - k * c1), x + r * c1, y + r * s1); }
  }
  ellipse(x, y, rx, ry, rot, a0, a1, ccw) { this.save(); this.translate(x, y); this.rotate(rot || 0); this.scale(rx, ry || rx); const p0 = this.path; this.arc(0, 0, 1, a0, a1, ccw); const seg = this.path; this.restore(); this.path = seg.length ? seg : p0; this.ops.pop(); this.ops.pop(); }
  pathOps() { return this.path.map((p) => (p[0] === 'h' ? 'h' : p[0] === 'c' ? `${p.slice(1).map(fmt).join(' ')} c` : `${fmt(p[1])} ${fmt(p[2])} ${p[0]}`)).join('\n'); }
  color(c, stroke) { const k = parseColor(c); const a = k.a * this.st.globalAlpha; return { op: `${fmt(k.r)} ${fmt(k.g)} ${fmt(k.b)} ${stroke ? 'RG' : 'rg'}`, a }; }
  paint(kind) {
    if (!this.path.length) return;
    const fill = kind !== 'S'; const c = this.color(fill ? this.st.fillStyle : this.st.strokeStyle, !fill); if (c.a <= 0) return;
    const pre = ['q']; if (c.a < 1) pre.push(`/${this.doc.alphaName(c.a, c.a)} gs`);
    pre.push(c.op); if (!fill) pre.push(...this.strokeState());
    this.ops.push(pre.join(' '), this.pathOps(), kind, 'Q');
  }
  strokeState() { const lw = this.lw(); const m = this.st.m; const s = Math.sqrt(Math.abs(m[0] * m[3] - m[1] * m[2])); const dash = this.st.dash.length ? `[${this.st.dash.map((x) => fmt(x * s)).join(' ')}] ${fmt(this.st.dashOffset * s)} d` : '[] 0 d'; return [`${fmt(lw)} w`, dash, `${{ miter: 0, round: 1, bevel: 2 }[this.st.lineJoin] ?? 0} j`, `${{ butt: 0, round: 1, square: 2 }[this.st.lineCap] ?? 0} J`]; }
  fill(rule) { this.paint(rule === 'evenodd' ? 'f*' : 'f'); }
  stroke() { this.paint('S'); }
  clip(rule) { if (!this.path.length) return; this.ops.push(this.pathOps(), rule === 'evenodd' ? 'W* n' : 'W n'); }
  fillRect(x, y, w, h) { const p = this.path; this.beginPath(); this.rect(x, y, w, h); this.fill(); this.path = p; }
  strokeRect(x, y, w, h) { const p = this.path; this.beginPath(); this.rect(x, y, w, h); this.stroke(); this.path = p; }
  clearRect(x, y, w, h) { const f = this.st.fillStyle; const a = this.st.globalAlpha; this.st.fillStyle = '#ffffff'; this.st.globalAlpha = 1; this.fillRect(x, y, w, h); this.st.fillStyle = f; this.st.globalAlpha = a; }
  createLinearGradient() { const g = { stops: [], addColorStop(o, c) { this.stops.push([o, c]); } }; return g; }
  createRadialGradient() { return this.createLinearGradient(); }
  // κείμενο
  face() { const f = parseFont(this.st.font); return { f, face: this.doc.fonts.resolve(f.families, f.bold, f.italic) }; }
  measureText(text) { const { f, face } = this.face(); const w = face ? face.ttf.width(String(text)) * f.size / face.ttf.upm : String(text).length * f.size * 0.5; return { width: w, actualBoundingBoxAscent: f.size * 0.75, actualBoundingBoxDescent: f.size * 0.25 }; }
  fillText(text, x, y, maxWidth) { this.drawText(String(text ?? ''), x, y, maxWidth, false); }
  strokeText(text, x, y) { this.drawText(String(text ?? ''), x, y, undefined, true); }
  drawText(text, x, y, maxWidth, strokeOnly) {
    if (!text) return; const { f, face } = this.face(); if (!face) return; const t = face.ttf; const sz = f.size;
    let w = t.width(text) * sz / t.upm; let sx = 1; if (maxWidth && w > maxWidth) { sx = maxWidth / w; w = maxWidth; }
    const al = this.st.textAlign; const dir = al === 'center' ? -w / 2 : al === 'right' || al === 'end' ? -w : 0;
    const asc = t.ascent / t.upm * sz; const desc = -t.descent / t.upm * sz; const bl = this.st.textBaseline;
    const dy = bl === 'top' || bl === 'hanging' ? asc : bl === 'middle' ? (asc - desc) / 2 : bl === 'bottom' || bl === 'ideographic' ? -desc : 0;
    const u = this.doc.useFont(face); let hex = '';
    for (const ch of text) { const cp = ch.codePointAt(0); const g = t.glyph(cp); if (!u.glyphs.has(g)) u.glyphs.set(g, ch); hex += g.toString(16).padStart(4, '0'); }
    const c = this.color(strokeOnly ? this.st.strokeStyle : this.st.fillStyle, strokeOnly); if (c.a <= 0) return;
    // πίνακας κειμένου: μετασχηματισμός × μετατόπιση × αναστροφή (το PDF έχει τον άξονα y προς τα πάνω)
    const skew = face.synthItalic ? 0.21 : 0;
    const tm = mul(this.st.m, [sz * sx, 0, sz * skew, -sz, x + dir, y + dy]);
    const ops = ['q']; if (c.a < 1) ops.push(`/${this.doc.alphaName(c.a, c.a)} gs`);
    ops.push(c.op, c.op.replace(/rg$/, 'RG'));
    const mode = strokeOnly ? 1 : face.synthBold ? 2 : 0; if (mode) ops.push(`${fmt(sz * 0.035 * Math.sqrt(Math.abs(this.st.m[0] * this.st.m[3])))} w`);
    ops.push(`BT /${u.id} 1 Tf ${mode} Tr ${tm.map(fmt).join(' ')} Tm <${hex}> Tj ET Q`);
    this.ops.push(ops.join(' '));
  }
  /** Εικόνα: img = { id από doc.addImage } ή canvas (μετατρέπεται σε εικόνα JPEG/Flate) */
  drawImage(img, x, y, w, h) {
    let id = img.pdfId; if (!id && img.getContext) { const c = img; const d = c.getContext('2d').getImageData(0, 0, c.width, c.height).data; const rgb = new Uint8Array(c.width * c.height * 3); const al = new Uint8Array(c.width * c.height); let anyA = false; for (let i = 0, j = 0; i < d.length; i += 4, j++) { rgb[j * 3] = d[i]; rgb[j * 3 + 1] = d[i + 1]; rgb[j * 3 + 2] = d[i + 2]; al[j] = d[i + 3]; if (d[i + 3] < 255) anyA = true; } id = this.doc.addImage({ w: c.width, h: c.height, filter: 'FlateDecode', data: zlibSync(rgb, { level: 6 }), smask: anyA ? zlibSync(al, { level: 6 }) : null }); img.pdfId = id; }
    if (!id) return; w ??= img.width; h ??= img.height;
    const m = mul(this.st.m, [w, 0, 0, -h, x, y + h]);
    this.ops.push(`q ${this.st.globalAlpha < 1 ? `/${this.doc.alphaName(this.st.globalAlpha, this.st.globalAlpha)} gs ` : ''}${m.map(fmt).join(' ')} cm /${id} Do Q`);
  }
  finish() { while (this.stack.length) this.restore(); return this.ops.join('\n'); }
}
