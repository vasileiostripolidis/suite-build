// Ανάγνωση γραμματοσειρών TrueType (και συλλογών .ttc) για μετρήσεις κειμένου και ενσωμάτωση σε PDF.
// Μόνο ό,τι χρειάζεται: cmap (4/12), hmtx, head/hhea/OS-2/post, και υποσύνολο glyf (οι αχρησιμοποίητοι χαρακτήρες αδειάζουν).

const tagAt = (d, o) => String.fromCharCode(d.getUint8(o), d.getUint8(o + 1), d.getUint8(o + 2), d.getUint8(o + 3));

export class TTF {
  /** bytes: Uint8Array του αρχείου· index: θέση μέσα σε συλλογή .ttc */
  constructor(bytes, index = 0) {
    this.bytes = bytes; const d = (this.d = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength));
    let off = 0;
    if (tagAt(d, 0) === 'ttcf') { const n = d.getUint32(8); off = d.getUint32(12 + 4 * Math.min(index, n - 1)); }
    const ver = d.getUint32(off); if (ver !== 0x00010000 && tagAt(d, off) !== 'true') throw new Error('Μη υποστηριζόμενη γραμματοσειρά (μόνο TrueType).');
    const nt = d.getUint16(off + 4); this.tables = {};
    for (let i = 0; i < nt; i++) { const p = off + 12 + i * 16; this.tables[tagAt(d, p)] = { off: d.getUint32(p + 8), len: d.getUint32(p + 12) }; }
    for (const t of ['head', 'hhea', 'hmtx', 'maxp', 'cmap', 'loca', 'glyf']) if (!this.tables[t]) throw new Error('Ελλιπής γραμματοσειρά: ' + t);
    const h = this.tables.head.off; this.upm = d.getUint16(h + 18); this.bbox = [d.getInt16(h + 36), d.getInt16(h + 38), d.getInt16(h + 40), d.getInt16(h + 42)]; this.locFmt = d.getInt16(h + 50);
    const hh = this.tables.hhea.off; this.ascent = d.getInt16(hh + 4); this.descent = d.getInt16(hh + 6); this.nHM = d.getUint16(hh + 34);
    this.numGlyphs = d.getUint16(this.tables.maxp.off + 4);
    const os2 = this.tables['OS/2']; this.capHeight = this.ascent * 0.7; this.fsType = 0; this.weight = 400;
    if (os2) { this.fsType = d.getUint16(os2.off + 8); this.weight = d.getUint16(os2.off + 4); const v = d.getUint16(os2.off); if (v >= 2 && os2.len >= 90) this.capHeight = d.getInt16(os2.off + 88); }
    this.italicAngle = this.tables.post ? d.getInt32(this.tables.post.off + 4) / 65536 : 0;
    this.cmap = this.readCmap(); this.widthCache = new Map();
  }
  /** Επιτρέπεται η ενσωμάτωση; (bit 1 του fsType = «περιορισμένη άδεια») */
  get embeddable() { return (this.fsType & 0x000f) !== 0x0002; }
  readCmap() {
    const d = this.d; const base = this.tables.cmap.off; const n = d.getUint16(base + 2); let best = null; let fmt12 = null;
    for (let i = 0; i < n; i++) { const pid = d.getUint16(base + 4 + i * 8); const eid = d.getUint16(base + 6 + i * 8); const off = base + d.getUint32(base + 8 + i * 8); const f = d.getUint16(off); if (f === 12 && (pid === 3 && eid === 10 || pid === 0)) fmt12 = off; if (f === 4 && (pid === 3 && (eid === 1 || eid === 0) || pid === 0)) best = best ?? off; }
    const map = new Map();
    if (fmt12 != null) { const ng = d.getUint32(fmt12 + 12); for (let i = 0; i < ng; i++) { const p = fmt12 + 16 + i * 12; const s = d.getUint32(p); const e = d.getUint32(p + 4); const g = d.getUint32(p + 8); for (let c = s; c <= e && c - s < 70000; c++) map.set(c, g + c - s); } return map; }
    if (best == null) return map;
    const segX2 = d.getUint16(best + 6); const ends = best + 14; const starts = ends + segX2 + 2; const deltas = starts + segX2; const ranges = deltas + segX2;
    for (let i = 0; i < segX2 / 2; i++) {
      const e = d.getUint16(ends + i * 2); const s = d.getUint16(starts + i * 2); const delta = d.getInt16(deltas + i * 2); const ro = d.getUint16(ranges + i * 2);
      for (let c = s; c <= e && c !== 0xffff; c++) { let g; if (!ro) g = (c + delta) & 0xffff; else { const gp = ranges + i * 2 + ro + (c - s) * 2; g = d.getUint16(gp); if (g) g = (g + delta) & 0xffff; } if (g) map.set(c, g); }
    }
    return map;
  }
  glyph(cp) { return this.cmap.get(cp) || 0; }
  advance(g) { const d = this.d; const o = this.tables.hmtx.off; return g < this.nHM ? d.getUint16(o + g * 4) : d.getUint16(o + (this.nHM - 1) * 4); }
  /** Πλάτος κειμένου σε μονάδες της γραμματοσειράς. */
  width(text) { let w = 0; for (const ch of text) { const cp = ch.codePointAt(0); let a = this.widthCache.get(cp); if (a == null) { a = this.advance(this.glyph(cp)); this.widthCache.set(cp, a); } w += a; } return w; }
  has(cp) { return this.cmap.has(cp); }
  glyphRange(g) { const d = this.d; const lo = this.tables.loca.off; if (this.locFmt === 0) return [d.getUint16(lo + g * 2) * 2, d.getUint16(lo + g * 2 + 2) * 2]; return [d.getUint32(lo + g * 4), d.getUint32(lo + g * 4 + 4)]; }
  /** Υποσύνολο: ίδιοι αριθμοί χαρακτήρων, αλλά μόνο οι χρησιμοποιούμενοι έχουν περίγραμμα. Επιστρέφει νέο αρχείο TrueType. */
  subset(used) {
    const d = this.d; const glyf = this.tables.glyf.off; const keep = new Set([0, ...used]);
    // σύνθετοι χαρακτήρες: προστίθενται τα συστατικά τους
    const stack = [...keep];
    while (stack.length) {
      const g = stack.pop(); if (g >= this.numGlyphs) continue; const [a, b] = this.glyphRange(g); if (b <= a) continue;
      if (d.getInt16(glyf + a) >= 0) continue; let p = glyf + a + 10;
      for (;;) { const flags = d.getUint16(p); const gi = d.getUint16(p + 2); if (!keep.has(gi)) { keep.add(gi); stack.push(gi); } p += 4 + (flags & 1 ? 4 : 2) + (flags & 8 ? 2 : flags & 0x40 ? 4 : flags & 0x80 ? 8 : 0); if (!(flags & 0x20)) break; }
    }
    const parts = []; const loca = new Uint32Array(this.numGlyphs + 1); let pos = 0;
    for (let g = 0; g < this.numGlyphs; g++) { loca[g] = pos; if (!keep.has(g)) continue; const [a, b] = this.glyphRange(g); if (b > a) { const len = b - a; parts.push(this.bytes.subarray(glyf + a, glyf + b)); pos += len; if (len % 4) { parts.push(new Uint8Array(4 - (len % 4))); pos += 4 - (len % 4); } } }
    loca[this.numGlyphs] = pos;
    const glyfBytes = new Uint8Array(pos); let q = 0; for (const p of parts) { glyfBytes.set(p, q); q += p.length; }
    const locaBytes = new Uint8Array((this.numGlyphs + 1) * 4); const lv = new DataView(locaBytes.buffer); for (let i = 0; i <= this.numGlyphs; i++) lv.setUint32(i * 4, loca[i]);
    const copy = (t) => (this.tables[t] ? this.bytes.slice(this.tables[t].off, this.tables[t].off + this.tables[t].len) : null);
    const head = copy('head'); new DataView(head.buffer).setInt16(50, 1); new DataView(head.buffer).setUint32(8, 0);
    const tables = { head, hhea: copy('hhea'), hmtx: copy('hmtx'), maxp: copy('maxp'), loca: locaBytes, glyf: glyfBytes, 'cvt ': copy('cvt '), fpgm: copy('fpgm'), prep: copy('prep'), 'OS/2': copy('OS/2') };
    return buildFont(tables);
  }
}
function buildFont(tables) {
  const tags = Object.keys(tables).filter((t) => tables[t]).sort(); const n = tags.length;
  let off = 12 + n * 16; const layout = tags.map((t) => { const o = off; off += (tables[t].length + 3) & ~3; return o; });
  const out = new Uint8Array(off); const d = new DataView(out.buffer);
  d.setUint32(0, 0x00010000); d.setUint16(4, n); let sr = 1; let es = 0; while (sr * 2 <= n) { sr *= 2; es++; } d.setUint16(6, sr * 16); d.setUint16(8, es); d.setUint16(10, n * 16 - sr * 16);
  tags.forEach((t, i) => {
    const p = 12 + i * 16; for (let k = 0; k < 4; k++) d.setUint8(p + k, t.charCodeAt(k));
    const data = tables[t]; out.set(data, layout[i]); let sum = 0; const pad = new DataView(out.buffer, layout[i], (data.length + 3) & ~3); for (let k = 0; k < pad.byteLength; k += 4) sum = (sum + pad.getUint32(k)) >>> 0;
    d.setUint32(p + 4, sum); d.setUint32(p + 8, layout[i]); d.setUint32(p + 12, data.length);
  });
  return out;
}
