// Εγγραφή .xls (Excel 97–2003, BIFF8) — «λειτουργία συμβατότητας» όπως στο Excel.
// Γράφονται: φύλλα (ορατά/κρυφά, χρώμα καρτέλας όχι), τιμές, τύποι (μεταγλώττιση σε ptg· όσοι δεν εκφράζονται σε BIFF8
// κρατούν την τιμή τους), στυλ (γραμματοσειρές, μορφές αριθμών, στοίχιση, γέμισμα, περιγράμματα, κλείδωμα), συγχωνεύσεις,
// πλάτη/ύψη/απόκρυψη/διάρθρωση γραμμών-στηλών, σταθεροποίηση, ζουμ, προστασία φύλλου, ονόματα.
// Όρια BIFF8: 65.536 γραμμές × 256 στήλες, κείμενα έως 32.767 χαρακτήρες, τύποι έως 255 χαρακτήρες σε κείμενο.
import { writeCfb } from './cfb.js';
import { FTAB, DEFAULT_PALETTE, FIXED_ARGS } from './xls.js';
import { BUILTIN } from '../engine/numfmt.js';
import { keyRow, keyCol } from '../engine/address.js';
import { isErr, isArr } from '../engine/values.js';

const XROWS = 65536; const XCOLS = 256;
const ERRCODE = { '#NULL!': 0x00, '#DIV/0!': 0x07, '#VALUE!': 0x0f, '#REF!': 0x17, '#NAME?': 0x1d, '#NUM!': 0x24, '#N/A': 0x2a, '#GETTING_DATA': 0x2b };
const errCode = (e) => ERRCODE[e?.code] ?? 0x0f;
const FIDX = new Map(FTAB.map((n, i) => [n, i]).filter(([n]) => n));
// λειτουργίες του Analysis ToolPak: στο BIFF8 είναι συναρτήσεις πρόσθετου (όπως τις γράφει το Excel)
const ATP = new Set('EDATE EOMONTH NETWORKDAYS WORKDAY YEARFRAC WEEKNUM ISEVEN ISODD GCD LCM MROUND QUOTIENT RANDBETWEEN SERIESSUM SQRTPI FACTDOUBLE MULTINOMIAL CONVERT DEC2BIN DEC2HEX DEC2OCT BIN2DEC BIN2HEX BIN2OCT HEX2BIN HEX2DEC HEX2OCT OCT2BIN OCT2DEC OCT2HEX DELTA GESTEP ERF ERFC BESSELI BESSELJ BESSELK BESSELY COMPLEX IMABS IMAGINARY IMARGUMENT IMCONJUGATE IMCOS IMDIV IMEXP IMLN IMLOG10 IMLOG2 IMPOWER IMPRODUCT IMREAL IMSIN IMSQRT IMSUB IMSUM ACCRINT ACCRINTM AMORDEGRC AMORLINC COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD COUPNUM COUPPCD CUMIPMT CUMPRINC DISC DOLLARDE DOLLARFR DURATION EFFECT FVSCHEDULE INTRATE MDURATION NOMINAL ODDFPRICE ODDFYIELD ODDLPRICE ODDLYIELD PRICE PRICEDISC PRICEMAT RECEIVED TBILLEQ TBILLPRICE TBILLYIELD XIRR XNPV YIELD YIELDDISC YIELDMAT'.split(' '));
const REF_FUNCS = new Set(['OFFSET', 'INDIRECT', 'INDEX', 'CHOOSE', 'IF']);

/* ---------- βοηθητικά bytes ---------- */
class Buf {
  constructor() { this.a = []; }
  u8(v) { this.a.push(v & 0xff); return this; }
  u16(v) { this.a.push(v & 0xff, (v >> 8) & 0xff); return this; }
  u32(v) { this.a.push(v & 0xff, (v >>> 8) & 0xff, (v >>> 16) & 0xff, (v >>> 24) & 0xff); return this; }
  f64(v) { const b = new DataView(new ArrayBuffer(8)); b.setFloat64(0, v, true); for (let i = 0; i < 8; i++) this.a.push(b.getUint8(i)); return this; }
  bytes(x) { for (const v of x) this.a.push(v); return this; }
  utf16(s) { for (let i = 0; i < s.length; i++) this.u16(s.charCodeAt(i)); return this; }
  /** ShortXLUnicodeString (cch 1 byte) */ sstr(s) { s = s.slice(0, 255); return this.u8(s.length).u8(1).utf16(s); }
  /** XLUnicodeString (cch 2 bytes) */ lstr(s) { s = s.slice(0, 32767); return this.u16(s.length).u8(1).utf16(s); }
  get length() { return this.a.length; }
}
const rec = (type, body) => { const b = body instanceof Buf ? body.a : body || []; const out = new Buf().u16(type).u16(b.length); out.a.push(...b); return out.a; };
function concat(chunks) { let n = 0; for (const c of chunks) n += c.length; const out = new Uint8Array(n); let o = 0; for (const c of chunks) { out.set(c, o); o += c.length; } return out; }

/** Στοιχεία που χάνονται ή αλλάζουν στο .xls (για τον «Έλεγχο συμβατότητας»). */
export function xlsLosses(wb) {
  const L = []; const any = (fn) => wb.sheets.some(fn);
  const big = any((sh) => { for (const k of sh.cells.keys()) if (keyRow(k) >= XROWS || keyCol(k) >= XCOLS) return true; return false; });
  if (big) L.push('Κελιά πέρα από τη γραμμή 65.536 ή τη στήλη IV (256) δεν αποθηκεύονται.');
  if (any((sh) => sh.charts?.length)) L.push('Γραφήματα');
  if (any((sh) => sh.pivots?.length)) L.push('Συγκεντρωτικοί πίνακες (κρατούνται ως τιμές)');
  if (any((sh) => sh.slicers?.length)) L.push('Αναλυτές και χρονολόγια');
  if (any((sh) => sh.shapes?.length)) L.push('Σχήματα, εικόνες, SmartArt και στοιχεία ελέγχου');
  if (any((sh) => sh.sparklines?.length)) L.push('Γραφήματα sparkline');
  if (any((sh) => sh.cf?.length)) L.push('Μορφοποίηση υπό όρους');
  if (any((sh) => sh.validations?.length)) L.push('Επικύρωση δεδομένων');
  if (any((sh) => sh.comments?.size)) L.push('Σχόλια και σημειώσεις');
  if (wb.tables?.length) L.push('Οι πίνακες γίνονται απλές περιοχές (χωρίς στυλ πίνακα και δομημένες αναφορές)');
  if (any((sh) => sh.spill?.size)) L.push('Οι δυναμικοί πίνακες (χύσιμο) αποθηκεύονται ως τιμές');
  if (wb.vba?.modules?.length) L.push('Μακροεντολές VBA');
  if (wb.props.track?.on) L.push('Το ιστορικό της παρακολούθησης αλλαγών');
  if (wb.queries?.length || wb.model?.tables?.length) L.push('Ερωτήματα (Power Query) και μοντέλο δεδομένων (μένουν τα δεδομένα)');
  return L;
}

/* ---------- στυλ ---------- */
function buildStyles(wb, usedStyles) {
  // παλέτα: οι 56 θέσεις του Excel· τα χρώματα που λείπουν μπαίνουν από το τέλος προς την αρχή
  const pal = DEFAULT_PALETTE.slice(8, 64).map((x) => x.toUpperCase()); let free = 55; const fixed = new Set();
  const hex = (c) => (c ? String(c).replace('#', '').toUpperCase().slice(0, 6) : null);
  const want = (c) => { const h = hex(c); if (!h || !/^[0-9A-F]{6}$/.test(h)) return; const i = pal.indexOf(h); if (i >= 0) { fixed.add(i); return; } while (free >= 8 && fixed.has(free)) free--; if (free >= 8) { pal[free] = h; fixed.add(free); free--; } };
  for (const s of usedStyles) { const st = wb.styles[s] || {}; want(st.font?.color); want(st.fill?.color); for (const k of ['l', 'r', 't', 'b']) want(st.border?.[k]?.color); }
  const icv = (c, dflt) => {
    const h = hex(c); if (!h) return dflt; const i = pal.indexOf(h); if (i >= 0) return i + 8;
    const rgb = (x) => [0, 2, 4].map((j) => parseInt(x.slice(j, j + 2), 16)); const [r, g, b] = rgb(h); let best = 8; let bd = Infinity;
    pal.forEach((p, j) => { const [R, G, B] = rgb(p); const d = (R - r) ** 2 + (G - g) ** 2 + (B - b) ** 2; if (d < bd) { bd = d; best = j + 8; } }); return best;
  };
  // γραμματοσειρές (ο δείκτης 4 δεν χρησιμοποιείται στο BIFF)
  const fonts = []; const fontKey = new Map();
  const font = (f = {}) => {
    const o = { name: f.name || 'Calibri', size: f.size || 11, b: !!f.b, i: !!f.i, u: f.u === 'double' ? 2 : f.u ? 1 : 0, s: !!f.s, color: f.color ? icv(f.color, 0x7fff) : 0x7fff, sup: f.vert === 'superscript' ? 1 : f.vert === 'subscript' ? 2 : 0 };
    const k = JSON.stringify(o); if (fontKey.has(k)) return fontKey.get(k);
    fonts.push(o); let idx = fonts.length - 1; if (idx >= 4) idx++; fontKey.set(k, idx); return idx;
  };
  font({}); font({ b: true }); font({ i: true }); font({ b: true, i: true }); // 0–3 όπως στο Excel
  // μορφές αριθμών
  const builtin = new Map(Object.entries(BUILTIN).map(([id, f]) => [f, +id])); builtin.set('d/m/yyyy', 14); builtin.set('d/m/yyyy h:mm', 22); builtin.delete('m/d/yyyy'); builtin.delete('m/d/yyyy h:mm');
  const formats = []; const fmtId = new Map();
  const fmt = (f) => { if (!f || f === 'General') return 0; if (builtin.has(f)) return builtin.get(f); if (fmtId.has(f)) return fmtId.get(f); const id = 164 + formats.length; formats.push([id, f]); fmtId.set(f, id); return id; };
  const H = { left: 1, center: 2, right: 3, fill: 4, justify: 5, centerContinuous: 6, distributed: 7 }; const V = { top: 0, center: 1, middle: 1, bottom: 2, justify: 3, distributed: 4 };
  const BSTY = { thin: 1, medium: 2, dashed: 3, dotted: 4, thick: 5, double: 6, hair: 7, mediumDashed: 8, dashDot: 9, mediumDashDot: 10, dashDotDot: 11, mediumDashDotDot: 12, slantDashDot: 13 };
  const xfBody = (st, isStyle) => {
    const b = new Buf(); const ifnt = font(st.font); const ifmt = fmt(st.numFmt);
    const locked = st.locked !== false; const hidden = !!st.hidden;
    b.u16(ifnt).u16(ifmt).u16((locked ? 1 : 0) | (hidden ? 2 : 0) | (isStyle ? 4 | (0xfff << 4) : 0));
    const al = st.align || {}; b.u8((H[al.h] || 0) | (al.wrap ? 8 : 0) | ((V[al.v] ?? 2) << 4));
    const rot = al.rotate === 'vertical' || al.rotate === 255 ? 255 : al.rotate < 0 ? Math.min(180, 90 - al.rotate) : Math.max(0, Math.min(90, al.rotate || 0)); b.u8(rot);
    b.u8(Math.min(15, al.indent || 0) | (al.shrink ? 0x10 : 0)); b.u8(isStyle ? 0 : 0xfc);
    const bd = st.border || {}; const dg = (k) => BSTY[bd[k]?.style] || 0; const bc = (k) => (dg(k) ? icv(bd[k]?.color || '#000000', 8) : 0);
    b.u32((dg('l') | (dg('r') << 4) | (dg('t') << 8) | (dg('b') << 12) | (bc('l') << 16) | (bc('r') << 23)) >>> 0);
    const fill = st.fill?.color; b.u32((bc('t') | (bc('b') << 7) | ((fill ? 1 : 0) << 26)) >>> 0);
    b.u16(fill ? icv(fill, 64) | (65 << 7) : 64 | (65 << 7));
    return b;
  };
  const xfs = []; for (let i = 0; i < 15; i++) xfs.push(xfBody({}, true)); xfs.push(xfBody({}, false)); // 0–14 στυλ, 15 προεπιλογή κελιού
  const xfOf = new Map([[0, 15]]);
  for (const s of usedStyles) if (s && !xfOf.has(s)) { if (xfs.length >= 4050) { xfOf.set(s, 15); continue; } xfs.push(xfBody(wb.styles[s] || {}, false)); xfOf.set(s, xfs.length - 1); }
  const out = [];
  for (const f of fonts) { const b = new Buf().u16(Math.round(f.size * 20)).u16((f.i ? 2 : 0) | (f.s ? 8 : 0)).u16(f.color).u16(f.b ? 700 : 400).u16(f.sup).u8(f.u).u8(0).u8(1).u8(0).sstr(f.name); out.push(rec(0x0031, b)); }
  for (const [id, f] of formats) out.push(rec(0x041e, new Buf().u16(id).lstr(f)));
  for (const x of xfs) out.push(rec(0x00e0, x));
  out.push(rec(0x0293, new Buf().u16(0x8000).u8(0).u8(0xff))); // στυλ «Κανονικό»
  const p = new Buf().u16(56); for (const h of pal) p.u8(parseInt(h.slice(0, 2), 16)).u8(parseInt(h.slice(2, 4), 16)).u8(parseInt(h.slice(4, 6), 16)).u8(0); out.push(rec(0x0092, p));
  return { records: out, xf: (s) => xfOf.get(s || 0) ?? 15 };
}

/* ---------- μεταγλώττιση τύπων σε ptg ---------- */
class Unsupported extends Error {}
function compiler(wb, X) {
  const sheetIdx = (name, cur) => { if (name == null) return cur; const i = wb.sheets.findIndex((s) => s.name.toLowerCase() === String(name).toLowerCase()); if (i < 0) throw new Unsupported('φύλλο'); return i; };
  const sheetRange = (name, cur) => { if (name == null) return [cur, cur]; const m = String(name).split(':'); return m.length === 2 ? [sheetIdx(m[0], cur), sheetIdx(m[1], cur)] : [sheetIdx(name, cur), sheetIdx(name, cur)]; };
  const colField = (c, absC, absR) => { if (c >= XCOLS || c < 0) throw new Unsupported('στήλη'); return c | (absC ? 0 : 0x4000) | (absR ? 0 : 0x8000); };
  const rowField = (r) => { if (r >= XROWS || r < 0) throw new Unsupported('γραμμή'); return r; };
  return function compile(ast, si, { force3d = false } = {}) {
    const o = new Buf(); const extra = new Buf();
    const cls = (base, k) => base | (k === 'R' ? 0x20 : k === 'A' ? 0x60 : 0x40);
    const refEnc = (n, k, sheet) => {
      const [a, b] = sheetRange(sheet ?? n.sheet, si); const use3d = force3d || (sheet ?? n.sheet) != null;
      if (use3d) o.u8(cls(0x1a, k)).u16(X(a, b)); else o.u8(cls(0x04, k));
      o.u16(rowField(n.r)).u16(colField(n.c, n.absC, n.absR));
    };
    const areaEnc = (a, b, k, sheet) => {
      const [s1, s2] = sheetRange(sheet, si); const use3d = force3d || sheet != null;
      if (use3d) o.u8(cls(0x1b, k)).u16(X(s1, s2)); else o.u8(cls(0x05, k));
      const ra = Math.min(a.r, XROWS - 1); const rb = Math.min(b.r, XROWS - 1); const ca = Math.min(a.c, XCOLS - 1); const cb = Math.min(b.c, XCOLS - 1);
      if (a.r >= XROWS || (b.c >= XCOLS && b.c < 16383) || (b.r >= XROWS && b.r < 1048575) || a.c >= XCOLS) throw new Unsupported('περιοχή');
      o.u16(ra).u16(rb).u16(colField(ca, a.absC, a.absR)).u16(colField(cb, b.absC, b.absR));
    };
    const range = (n, k) => {
      const A = n.a; const B = n.b; const end = (x, isA) => (x.t === 'ref' ? x : x.t === 'colref' ? { r: isA ? 0 : XROWS - 1, c: x.c, absR: true, absC: x.absC } : x.t === 'rowref' ? { r: x.r, c: isA ? 0 : XCOLS - 1, absR: x.absR, absC: true } : null);
      const a = end(A, true); const b = end(B, false); if (!a || !b) { node(A, 'R'); node(B, 'R'); o.u8(0x11); return; }
      areaEnc(a, b, k, n.sheet ?? A.sheet);
    };
    const num = (v) => { if (Number.isInteger(v) && v >= 0 && v <= 65535) o.u8(0x1e).u16(v); else o.u8(0x1f).f64(v); };
    const BIN = { '+': 3, '-': 4, '*': 5, '/': 6, '^': 7, '&': 8, '<': 9, '<=': 10, '=': 11, '>=': 12, '>': 13, '<>': 14 };
    function node(n, k = 'V') {
      switch (n.t) {
        case 'num': return num(n.v);
        case 'str': { if (n.v.length > 255) throw new Unsupported('κείμενο'); o.u8(0x17).u8(n.v.length).u8(1).utf16(n.v); return; }
        case 'bool': o.u8(0x1d).u8(n.v ? 1 : 0); return;
        case 'err': { const c = ERRCODE[n.v?.code]; if (c == null) throw new Unsupported('σφάλμα'); o.u8(0x1c).u8(c); return; }
        case 'missing': o.u8(0x16); return;
        case 'paren': node(n.e, k); o.u8(0x15); return;
        case 'un': node(n.e, k); o.u8(n.op === '-' ? 0x13 : 0x12); return;
        case 'pct': node(n.e, k); o.u8(0x14); return;
        case 'at': return node(n.e, k);
        case 'bin': { const op = BIN[n.op]; if (!op) throw new Unsupported('τελεστής'); node(n.a, 'V'); node(n.b, 'V'); o.u8(op); return; }
        case 'isect': node(n.a, 'R'); node(n.b, 'R'); o.u8(0x0f); return;
        case 'rangeop': node(n.a, 'R'); node(n.b, 'R'); o.u8(0x11); return;
        case 'ref': return refEnc(n, k);
        case 'range': return range(n, k === 'V' ? 'V' : 'R');
        case 'name': {
          if (n.sheet) throw new Unsupported('όνομα φύλλου');
          const i = X.nameOf(n.name, si); if (!i) throw new Unsupported('όνομα'); o.u8(cls(0x03, k === 'V' ? 'V' : 'R')).u32(i); return;
        }
        case 'arr': {
          o.u8(0x60).bytes([0, 0, 0, 0, 0, 0, 0]); const rows = n.v; const nc = rows[0]?.length || 1; extra.u8(nc - 1).u16(rows.length - 1);
          for (const row of rows) for (const x of row) {
            const v = x?.t ? x : { t: typeof x === 'number' ? 'num' : typeof x === 'string' ? 'str' : 'bool', v: x };
            if (v.t === 'num') extra.u8(1).f64(v.v); else if (v.t === 'str') extra.u8(2).lstr(v.v); else if (v.t === 'bool') extra.u8(4).u8(v.v ? 1 : 0).bytes([0, 0, 0, 0, 0, 0, 0]); else if (v.t === 'err') extra.u8(16).u8(errCode(v.v)).bytes([0, 0, 0, 0, 0, 0, 0]); else if (v.t === 'un' && v.e?.t === 'num') extra.u8(1).f64(-v.e.v); else throw new Unsupported('πίνακας');
          }
          return;
        }
        case 'func': {
          const name = n.name; const args = n.args || []; const idx = FIDX.get(name);
          const argK = (i) => (REF_FUNCS.has(name) && i === 0 && name !== 'IF' && name !== 'CHOOSE' ? 'R' : 'R');
          const fk = REF_FUNCS.has(name) && k === 'R' ? 'R' : 'V';
          if (idx == null || name === '') {
            // συνάρτηση πρόσθετου/νεότερη: tNameX + tFuncVar 255
            const ni = X.addin((ATP.has(name) ? '' : '_xlfn.') + name); o.u8(0x39).u16(X.addinXti()).u32(ni);
            for (const a of args) node(a, 'R');
            if (args.length + 1 > 255) throw new Unsupported('ορίσματα');
            o.u8(cls(0x02, fk)).u8(args.length + 1).u16(255); return;
          }
          if (name === 'IF' || name === 'CHOOSE') { for (let i = 0; i < args.length; i++) node(args[i], i === 0 ? 'V' : k === 'R' ? 'R' : 'V'); }
          else for (let i = 0; i < args.length; i++) node(args[i], argK(i));
          const def = wb.functions.get(name); const fixedN = FIXED_ARGS[name] ?? (def && def.min === def.max ? def.min : null);
          if (fixedN != null && fixedN === args.length) o.u8(cls(0x01, fk)).u16(idx);
          else { if (args.length > 30) throw new Unsupported('ορίσματα'); o.u8(cls(0x02, fk)).u8(args.length).u16(idx); }
          return;
        }
        default: throw new Unsupported(n.t);
      }
    }
    node(ast, 'V');
    if (o.length > 1800) throw new Unsupported('μέγεθος');
    return { rgce: o.a, extra: extra.a };
  };
}

/* ---------- βιβλίο ---------- */
export function writeXLS(wb, { user = 'XLS' } = {}) {
  const warnings = new Set();
  // στυλ που χρησιμοποιούνται
  const used = new Set([0]); for (const sh of wb.sheets) { for (const c of sh.cells.values()) if (c.s) used.add(c.s); for (const [, x] of sh.rows) if (x.s) used.add(x.s); for (const [, x] of sh.cols) if (x.s) used.add(x.s); }
  const styles = buildStyles(wb, used);
  // EXTERNSHEET (αναφορές σε φύλλα) και πρόσθετα
  const xti = []; const xtiKey = new Map(); const addinNames = []; const addinMap = new Map();
  const X = (a, b) => { const k = a + ':' + b; if (!xtiKey.has(k)) { xti.push([0, a, b]); xtiKey.set(k, xti.length - 1); } return xtiKey.get(k); };
  X.addinXti = () => { const k = 'addin'; if (!xtiKey.has(k)) { xti.push([1, 0xfffe, 0xfffe]); xtiKey.set(k, xti.length - 1); } return xtiKey.get(k); };
  X.addin = (nm) => { if (!addinMap.has(nm)) { addinNames.push(nm); addinMap.set(nm, addinNames.length); } return addinMap.get(nm); };
  // ονόματα
  const names = [...wb.names.values()].filter((n) => n.ast && !n.ast.code && /^[A-Za-z_\\Ͱ-Ͽ][\w.Ͱ-Ͽ]*$/.test(n.name) && n.name.length <= 255);
  const nameIdx = new Map(); names.forEach((n, i) => nameIdx.set((n.sheet == null ? '' : n.sheet) + '!' + n.name.toLowerCase(), i + 1));
  X.nameOf = (nm, si) => nameIdx.get(si + '!' + nm.toLowerCase()) || nameIdx.get('!' + nm.toLowerCase()) || 0;
  const compile = compiler(wb, X);
  const nameRecs = [];
  for (const n of names) {
    let f; try { f = compile(n.ast, n.sheet ?? 0, { force3d: true }); } catch { f = { rgce: [0x1c, 0x17], extra: [] }; warnings.add('Κάποια ονόματα δεν εκφράζονται σε .xls και γράφτηκαν ως #REF!.'); }
    const b = new Buf().u16(n.hidden ? 1 : 0).u8(0).u8(n.name.length).u16(f.rgce.length).u16(0).u16(n.sheet == null ? 0 : n.sheet + 1).u8(0).u8(0).u8(0).u8(0).u8(1).utf16(n.name).bytes(f.rgce).bytes(f.extra);
    nameRecs.push(b);
  }
  // SST
  const sst = []; const sstIdx = new Map(); let sstTotal = 0;
  const sstOf = (s) => { sstTotal++; if (!sstIdx.has(s)) { sstIdx.set(s, sst.length); sst.push(s); } return sstIdx.get(s); };
  // φύλλα (πρώτα, ώστε να γεμίσουν το SST και το EXTERNSHEET)
  const sheetStreams = wb.sheets.map((sh, si) => sheetStream(wb, sh, si, styles, compile, sstOf, warnings));
  // ---- καθολικές εγγραφές ----
  const head = [];
  head.push(rec(0x0809, new Buf().u16(0x0600).u16(0x0005).u16(0x0dbb).u16(0x07cc).u32(0x000080c9).u32(0x00000206)));
  head.push(rec(0x00e1, new Buf().u16(0x04b0)), rec(0x00c1, [0, 0]), rec(0x00e2, []));
  { const b = new Buf().lstr(String(user).slice(0, 50)); while (b.length < 112) b.u8(0x20); head.push(rec(0x005c, b)); }
  head.push(rec(0x0042, new Buf().u16(0x04b0)), rec(0x0161, [0, 0]));
  if (wb.props.protection?.structure) head.push(rec(0x0012, [1, 0]));
  head.push(rec(0x003d, new Buf().u16(0x0168).u16(0x001e).u16(0x5000).u16(0x3000).u16(0x0038).u16(Math.min(wb.active || 0, wb.sheets.length - 1)).u16(0).u16(1).u16(0x0258)));
  head.push(rec(0x0022, [0, 0]), rec(0x000e, [1, 0]), rec(0x01b7, [0, 0]), rec(0x00da, [0, 0]));
  if (wb.props.calcMode === 'manual') void 0;
  head.push(...styles.records);
  const boundsheetAt = []; const bs = [];
  wb.sheets.forEach((sh) => { const b = new Buf().u32(0).u8(sh.props.veryHidden ? 2 : sh.hidden ? 1 : 0).u8(0).sstr(sh.name.slice(0, 31)); bs.push(rec(0x0085, b)); });
  head.push(rec(0x008c, new Buf().u16(30).u16(30)));
  // SUPBOOK (αυτό το βιβλίο) + πρόσθετα + EXTERNSHEET + NAME
  const tail = [];
  tail.push(rec(0x01ae, new Buf().u16(wb.sheets.length).u16(0x0401)));
  if (addinNames.length) { tail.push(rec(0x01ae, new Buf().u16(1).u16(0x3a01))); for (const nm of addinNames) tail.push(rec(0x0023, new Buf().u16(0).u32(0).sstr(nm).u16(2).u8(0x1c).u8(0x17))); }
  if (xti.length || nameRecs.length) { if (!xti.length) X(0, 0); const b = new Buf().u16(xti.length); for (const [sup, a, c] of xti) b.u16(sup).u16(a).u16(c); tail.push(rec(0x0017, b)); }
  for (const b of nameRecs) tail.push(rec(0x0018, b));
  // SST με CONTINUE
  const sstRecs = sstRecords(sst, sstTotal);
  tail.push(...sstRecs.records);
  tail.push(rec(0x000a, []));
  // θέσεις φύλλων
  const pre = concat(head.map((x) => Uint8Array.from(x))); let pos = pre.length;
  for (const b of bs) pos += b.length; let globalsTail = 0; for (const t of tail) globalsTail += t.length;
  // το EXTSST χρειάζεται τις απόλυτες θέσεις των κειμένων: τις υπολογίζουμε τώρα
  const sstStart = pos + tail.slice(0, tail.length - sstRecs.records.length - 1).reduce((a, t) => a + t.length, 0);
  const ext = new Buf().u16(8); for (const [off, recOff] of sstRecs.buckets) ext.u32(sstStart + off).u16(recOff).u16(0);
  const extRec = rec(0x00ff, ext); tail.splice(tail.length - 1, 0, extRec);
  globalsTail += extRec.length;
  let sheetPos = pos + globalsTail;
  wb.sheets.forEach((sh, i) => { const b = bs[i]; const v = sheetPos; b[4] = v & 0xff; b[5] = (v >>> 8) & 0xff; b[6] = (v >>> 16) & 0xff; b[7] = (v >>> 24) & 0xff; sheetPos += sheetStreams[i].length; boundsheetAt.push(v); });
  const stream = concat([pre, ...bs.map((x) => Uint8Array.from(x)), ...tail.map((x) => Uint8Array.from(x)), ...sheetStreams]);
  // CFB: ροή «Workbook» (ελάχιστο μέγεθος 4096 ώστε να μην μπει στο mini stream, όπως κάνει το Excel)
  const data = stream.length < 4096 ? concat([stream, new Uint8Array(4096 - stream.length)]) : stream;
  const out = writeCfb([{ name: 'Workbook', data }]);
  out.warnings = [...warnings];
  return out;
}

function sstRecords(strings, total) {
  const records = []; const buckets = []; const MAX = 8224;
  let cur = new Buf().u32(total).u32(strings.length); let curStart = 0; let streamOff = 0; // streamOff: θέση της αρχής της τρέχουσας εγγραφής από την αρχή του SST
  const flush = (type) => { const r = rec(type, cur); records.push(r); streamOff += r.length; cur = new Buf(); curStart = streamOff; };
  let type = 0x00fc;
  strings.forEach((s0, i) => {
    const s = s0.slice(0, 32767);
    if (cur.length + 3 + 2 > MAX) { flush(type); type = 0x003c; }
    if (i % 8 === 0) buckets.push([curStart + 4 + cur.length, 4 + cur.length]);
    cur.u16(s.length).u8(1); let j = 0;
    while (j < s.length) {
      const room = Math.floor((MAX - cur.length) / 2);
      if (room <= 0) { flush(type); type = 0x003c; cur.u8(1); continue; }
      const n = Math.min(room, s.length - j); cur.utf16(s.slice(j, j + n)); j += n;
    }
  });
  if (cur.length) flush(type);
  return { records, buckets };
}

function sheetStream(wb, sh, si, styles, compile, sstOf, warnings) {
  const R = [];
  R.push(rec(0x0809, new Buf().u16(0x0600).u16(0x0010).u16(0x0dbb).u16(0x07cc).u32(0x000080c9).u32(0x00000206)));
  R.push(rec(0x000d, new Buf().u16(wb.props.calcMode === 'manual' ? 0 : 1)), rec(0x000c, new Buf().u16(wb.props.maxIter || 100)), rec(0x000f, [1, 0]), rec(0x0011, new Buf().u16(wb.props.iterate ? 1 : 0)), rec(0x0010, new Buf().f64(wb.props.maxChange || 0.001)), rec(0x005f, [1, 0]));
  // διάρθρωση
  let lr = 0; let lc = 0; for (const [, x] of sh.rows) lr = Math.max(lr, x.level || 0); for (const [, x] of sh.cols) lc = Math.max(lc, x.level || 0); lr = Math.min(7, lr); lc = Math.min(7, lc);
  R.push(rec(0x0080, new Buf().u16(lr ? 12 * (lr + 1) + 5 : 0).u16(lc ? 12 * (lc + 1) + 5 : 0).u16(lr ? lr + 1 : 0).u16(lc ? lc + 1 : 0)));
  const defH = sh.props.defRowH ? Math.round(sh.props.defRowH * 15) : 300;
  R.push(rec(0x0225, new Buf().u16(sh.props.defRowH ? 1 : 0).u16(defH)));
  R.push(rec(0x0081, new Buf().u16(0x0401 | (sh.props.summaryBelow === false ? 0 : 0x40) | (sh.props.summaryRight === false ? 0 : 0x80) | (sh.props.fitToPage ? 0x100 : 0))));
  if (sh.props.protection?.on) R.push(rec(0x0012, [1, 0]));
  const defW = sh.props.defColW || 64; R.push(rec(0x0055, new Buf().u16(Math.max(1, Math.round((defW - 5) / 7)))));
  const toU = (px) => Math.min(65535, Math.round((px * 256) / 7)); R.push(rec(0x0099, new Buf().u16(toU(defW))));
  const toUnits = (px) => Math.min(65535, Math.round((px * 256) / 7));
  // COLINFO: συνεχόμενες στήλες με ίδιες ιδιότητες σε μία εγγραφή
  const cols = [...sh.cols.entries()].filter(([c]) => c < XCOLS).sort((a, b) => a[0] - b[0]);
  for (let i = 0; i < cols.length;) {
    const [c0, x] = cols[i]; const sig = JSON.stringify(x); let j = i; while (j + 1 < cols.length && cols[j + 1][0] === cols[j][0] + 1 && JSON.stringify(cols[j + 1][1]) === sig) j++;
    const lvl = Math.min(7, x.level || 0);
    R.push(rec(0x007d, new Buf().u16(c0).u16(cols[j][0]).u16(toUnits(x.w ?? defW)).u16(styles.xf(x.s)).u16((x.hidden ? 1 : 0) | (x.w != null ? 2 : 0) | (lvl << 8) | (x.collapsed ? 0x1000 : 0)).u16(0)));
    i = j + 1;
  }
  // κελιά (και τιμές χυσίματος ως σταθερές)
  const cells = new Map(); let dropped = false;
  for (const [k, cell] of sh.cells) { const r = keyRow(k); const c = keyCol(k); if (r >= XROWS || c >= XCOLS) { dropped = true; continue; } cells.set(r * XCOLS + c, { r, c, cell }); }
  for (const [k] of sh.spill || []) { const r = keyRow(k); const c = keyCol(k); if (r >= XROWS || c >= XCOLS || cells.has(r * XCOLS + c)) continue; cells.set(r * XCOLS + c, { r, c, cell: { v: wb.getValue(si, r, c) } }); }
  if (dropped) warnings.add('Κελιά πέρα από τα όρια του .xls δεν αποθηκεύτηκαν.');
  const list = [...cells.values()].sort((a, b) => a.r - b.r || a.c - b.c);
  let r1 = 0; let r2 = 0; let c1 = 0; let c2 = 0; if (list.length) { r1 = list[0].r; r2 = list[list.length - 1].r + 1; c1 = Math.min(...list.map((x) => x.c)); c2 = Math.max(...list.map((x) => x.c)) + 1; }
  R.push(rec(0x0200, new Buf().u32(r1).u32(r2).u16(c1).u16(c2).u16(0)));
  // ROW
  const rowSet = new Set(list.map((x) => x.r)); for (const [r, x] of sh.rows) if (r < XROWS && (x.h != null || x.hidden || x.s || x.level || x.collapsed)) rowSet.add(r);
  for (const r of [...rowSet].sort((a, b) => a - b)) {
    const x = sh.rows.get(r) || {}; const inRow = list.filter((y) => y.r === r); const mn = inRow.length ? inRow[0].c : 0; const mx = inRow.length ? inRow[inRow.length - 1].c + 1 : 0;
    const h = x.h != null ? Math.round(x.h * 15) : defH; const lvl = Math.min(7, x.level || 0);
    R.push(rec(0x0208, new Buf().u16(r).u16(mn).u16(mx).u16(h & 0x7fff).u16(0).u16(0).u16(lvl | (x.collapsed ? 0x10 : 0) | (x.hidden ? 0x20 : 0) | (x.h != null ? 0x40 : 0) | (x.s ? 0x80 : 0) | 0x100).u16(x.s ? styles.xf(x.s) : 15)));
  }
  let badF = 0;
  for (const { r, c, cell } of list) {
    const xf = styles.xf(cell.s);
    if (cell.f != null && cell.ast && !cell.dt) {
      let f = null; try { f = compile(cell.ast, si); } catch { badF++; }
      if (f) {
        const v0 = cell.v; const v = isArr(v0) ? v0.get(0, 0) : v0; const b = new Buf().u16(r).u16(c).u16(xf); let str = null;
        if (typeof v === 'number' && Number.isFinite(v)) b.f64(v);
        else if (typeof v === 'string') { if (v === '') b.bytes([3, 0, 0, 0, 0, 0, 0xff, 0xff]); else { b.bytes([0, 0, 0, 0, 0, 0, 0xff, 0xff]); str = v; } }
        else if (typeof v === 'boolean') b.bytes([1, 0, v ? 1 : 0, 0, 0, 0, 0xff, 0xff]);
        else if (isErr(v)) b.bytes([2, 0, errCode(v), 0, 0, 0, 0xff, 0xff]);
        else b.bytes([3, 0, 0, 0, 0, 0, 0xff, 0xff]);
        b.u16(0x0002).u32(0).u16(f.rgce.length).bytes(f.rgce).bytes(f.extra);
        R.push(rec(0x0006, b)); if (str != null) R.push(rec(0x0207, new Buf().lstr(str)));
        continue;
      }
    }
    let v = cell.f != null ? cell.v : cell.v; if (isArr(v)) v = v.get(0, 0);
    if (v == null || v === '') { if (cell.s) R.push(rec(0x0201, new Buf().u16(r).u16(c).u16(xf))); continue; }
    if (typeof v === 'number') R.push(rec(0x0203, new Buf().u16(r).u16(c).u16(xf).f64(Number.isFinite(v) ? v : 0)));
    else if (typeof v === 'boolean') R.push(rec(0x0205, new Buf().u16(r).u16(c).u16(xf).u8(v ? 1 : 0).u8(0)));
    else if (isErr(v)) R.push(rec(0x0205, new Buf().u16(r).u16(c).u16(xf).u8(errCode(v)).u8(1)));
    else { const s = String(v); if (s.length > 32767) warnings.add('Κείμενα μεγαλύτερα από 32.767 χαρακτήρες περικόπηκαν.'); R.push(rec(0x00fd, new Buf().u16(r).u16(c).u16(xf).u32(sstOf(s.slice(0, 32767))))); }
  }
  if (badF) warnings.add(`${badF} τύποι δεν εκφράζονται σε .xls (π.χ. δυναμικοί πίνακες, LAMBDA, αναφορές πέρα από τα όρια)· αποθηκεύτηκαν ως τιμές.`);
  // παράθυρο
  const fr = sh.props.freeze; const frozen = !!(fr && (fr.r || fr.c)); const active = si === Math.min(wb.active || 0, wb.sheets.length - 1);
  const g = (sh.props.formulas ? 1 : 0) | (sh.props.showGrid === false ? 0 : 2) | (sh.props.showHead === false ? 0 : 4) | (frozen ? 8 : 0) | (sh.props.showZeros === false ? 0 : 0x10) | 0x20 | (sh.props.rtl ? 0x40 : 0) | 0x80 | (frozen ? 0x100 : 0) | (active ? 0x600 : 0);
  R.push(rec(0x023e, new Buf().u16(g).u16(0).u16(0).u16(64).u16(0).u16(0).u16(0).u16(0).u16(0)));
  if (sh.props.zoom && sh.props.zoom !== 1) R.push(rec(0x00a0, new Buf().u16(Math.round(sh.props.zoom * 100)).u16(100)));
  if (frozen) R.push(rec(0x0041, new Buf().u16(fr.c || 0).u16(fr.r || 0).u16(fr.r || 0).u16(fr.c || 0).u8(fr.r && fr.c ? 0 : fr.r ? 2 : 1).u8(0)));
  // συγχωνεύσεις
  const merges = (sh.merges || []).filter((m) => m.r1 < XROWS && m.c1 < XCOLS);
  for (let i = 0; i < merges.length; i += 1026) { const part = merges.slice(i, i + 1026); const b = new Buf().u16(part.length); for (const m of part) b.u16(m.r1).u16(Math.min(m.r2, XROWS - 1)).u16(m.c1).u16(Math.min(m.c2, XCOLS - 1)); R.push(rec(0x00e5, b)); }
  R.push(rec(0x000a, []));
  return concat(R.map((x) => Uint8Array.from(x)));
}
