// Στοιχεία ελέγχου ActiveX των Microsoft Forms 2.0 (όπως τα αποθηκεύει το Word): ανάγνωση και εγγραφή της
// δυαδικής μορφής τους (MS-OFORMS: MorphData, CommandButton, Label) μέσα στο αρχείο activeX*.bin (CFB).
// Δεν εκτελείται κανένας ξένος κώδικας: τα στοιχεία σχεδιάζονται και λειτουργούν από το ίδιο το DOC.
import { writeCfb } from '../vba/ovba.js';

export const CLSID = {
  '8BD21D40-EC42-11CE-9E0D-00AA006002F3': 'checkbox', '8BD21D10-EC42-11CE-9E0D-00AA006002F3': 'textbox', '8BD21D50-EC42-11CE-9E0D-00AA006002F3': 'option',
  '8BD21D60-EC42-11CE-9E0D-00AA006002F3': 'toggle', '8BD21D30-EC42-11CE-9E0D-00AA006002F3': 'combobox', '8BD21D20-EC42-11CE-9E0D-00AA006002F3': 'listbox',
  'D7053240-CE69-11CD-A777-00DD01143C57': 'button', '978C9E23-D4B0-11CE-BF2D-00AA003F40D0': 'label', '4C599241-6926-101B-9992-00000B65C6F9': 'image',
  '79176FB0-B7F2-11CE-97EF-00AA006D2776': 'spin', 'DFD181E0-5E2F-11CE-A449-00AA004A803D': 'scrollbar',
};
export const KIND_CLSID = Object.fromEntries(Object.entries(CLSID).map(([k, v]) => [v, k]));
export const KIND_NAME = { checkbox: 'CheckBox', textbox: 'TextBox', option: 'OptionButton', toggle: 'ToggleButton', combobox: 'ComboBox', listbox: 'ListBox', button: 'CommandButton', label: 'Label', image: 'Image', spin: 'SpinButton', scrollbar: 'ScrollBar' };
const MORPH = ['checkbox', 'textbox', 'option', 'toggle', 'combobox', 'listbox'];

// Πεδία του DataBlock με τη σειρά των bit της μάσκας: [bit, μέγεθος, όνομα]· 'S' = μετρητής συμβολοσειράς (στο ExtraDataBlock)
const MORPH_FIELDS = [[0, 4, 'bits'], [1, 4, 'backColor'], [2, 4, 'foreColor'], [3, 4, 'maxLength'], [4, 1, 'borderStyle'], [5, 1, 'scrollBars'], [6, 1, 'displayStyle'], [7, 1, 'mousePointer'], [9, 2, 'passwordChar'], [10, 4, 'listWidth'], [11, 2, 'boundColumn'], [12, 2, 'textColumn'], [13, 2, 'columnCount'], [14, 2, 'listRows'], [15, 2, 'cColumnInfo'], [16, 1, 'matchEntry'], [17, 1, 'listStyle'], [18, 1, 'showDropButtonWhen'], [20, 1, 'dropButtonStyle'], [21, 1, 'multiSelect'], [22, 'S', 'value'], [23, 'S', 'caption'], [24, 4, 'picturePosition'], [25, 4, 'borderColor'], [26, 4, 'specialEffect'], [27, 2, 'mouseIcon'], [28, 2, 'picture'], [29, 2, 'accelerator'], [32, 'S', 'groupName']];
const MORPH_EXTRA = [[8, 'size'], [22, 'value'], [23, 'caption'], [32, 'groupName']];
const BTN_FIELDS = [[0, 4, 'foreColor'], [1, 4, 'backColor'], [2, 4, 'bits'], [3, 'S', 'caption'], [4, 4, 'picturePosition'], [6, 1, 'mousePointer'], [7, 2, 'picture'], [8, 2, 'accelerator'], [10, 2, 'mouseIcon']];
const BTN_EXTRA = [[3, 'caption'], [5, 'size']];
const LBL_FIELDS = [[0, 4, 'foreColor'], [1, 4, 'backColor'], [2, 4, 'bits'], [3, 'S', 'caption'], [4, 4, 'picturePosition'], [6, 1, 'mousePointer'], [7, 4, 'borderColor'], [8, 2, 'borderStyle'], [9, 2, 'specialEffect'], [10, 2, 'picture'], [11, 2, 'accelerator'], [12, 2, 'mouseIcon']];
const LBL_EXTRA = [[3, 'caption'], [5, 'size']];
const SCHEMA = { morph: [MORPH_FIELDS, MORPH_EXTRA, 8], button: [BTN_FIELDS, BTN_EXTRA, 4], label: [LBL_FIELDS, LBL_EXTRA, 4] };
const schemaOf = (kind) => (MORPH.includes(kind) ? 'morph' : kind === 'button' ? 'button' : kind === 'label' ? 'label' : null);
const has = (mask, bit) => (bit < 32 ? (mask[0] >>> bit) & 1 : (mask[1] >>> (bit - 32)) & 1) === 1;

/** Ανάγνωση του stream «contents». */
export function parseContents(kind, buf) {
  const sch = schemaOf(kind); if (!sch || !buf || buf.length < 8) return null;
  const [FIELDS, EXTRA, maskLen] = SCHEMA[sch];
  const dv = new DataView(buf.buffer, buf.byteOffset, buf.byteLength);
  const cb = dv.getUint16(2, true); const mask = [dv.getUint32(4, true), maskLen === 8 ? dv.getUint32(8, true) : 0];
  const start = 4 + maskLen; let o = start; const p = {}; const counts = {};
  const align = (n) => { while ((o - start) % n) o++; };
  for (const [bit, size, name] of FIELDS) {
    if (!has(mask, bit)) continue;
    if (size === 'S') { align(4); counts[name] = dv.getUint32(o, true); o += 4; continue; }
    align(size); p[name] = size === 1 ? dv.getUint8(o) : size === 2 ? dv.getUint16(o, true) : dv.getUint32(o, true); o += size;
  }
  align(4);
  const dec = (c) => { const comp = !!(c & 0x80000000); const n = c & 0x7fffffff; const bytes = buf.subarray(o, o + n); o += n; align(4); return comp ? String.fromCharCode(...bytes) : new TextDecoder('utf-16le').decode(bytes); };
  for (const [bit, name] of EXTRA) {
    if (!has(mask, bit)) continue;
    if (name === 'size') { p.width = dv.getInt32(o, true); p.height = dv.getInt32(o + 4, true); o += 8; continue; }
    if (counts[name] != null) p[name] = dec(counts[name]);
  }
  p.tail = Array.from(buf.subarray(4 + cb)); // StreamData (γραμματοσειρά, εικόνες) αυτούσια
  p.mask = mask;
  return p;
}
/** Εγγραφή του stream «contents» (ίδια μάσκα + ό,τι χρειάζεται για τιμή/λεζάντα/μέγεθος). */
export function buildContents(kind, p) {
  const sch = schemaOf(kind); if (!sch) return null;
  const [FIELDS, EXTRA, maskLen] = SCHEMA[sch];
  const mask = [...(p.mask || [0, 0])];
  const set = (bit) => { if (bit < 32) mask[0] |= 1 << bit; else mask[1] |= 1 << (bit - 32); mask[0] >>>= 0; mask[1] >>>= 0; };
  const clr = (bit) => { if (bit < 32) mask[0] &= ~(1 << bit); else mask[1] &= ~(1 << (bit - 32)); mask[0] >>>= 0; mask[1] >>>= 0; };
  for (const [bit, size, name] of FIELDS) if (size === 'S') { if (p[name] != null && p[name] !== '') set(bit); else clr(bit); }
  if (p.width != null) set(EXTRA.find((x) => x[1] === 'size')[0]);
  if (sch === 'morph') { set(31); if (p.displayStyle != null) set(6); }
  const out = []; const start = 4 + maskLen; const push8 = (v) => out.push(v & 255); const push16 = (v) => { push8(v); push8(v >>> 8); }; const push32 = (v) => { push16(v & 0xffff); push16((v >>> 16) & 0xffff); };
  const align = (n) => { while (out.length % n) out.push(0); }; void start;
  const enc = (s) => { const ascii = /^[\x00-\xff]*$/.test(s); const bytes = ascii ? Array.from(s, (c) => c.charCodeAt(0)) : Array.from(new Uint8Array(new Uint16Array(Array.from(s, (c) => c.charCodeAt(0))).buffer)); return { count: (bytes.length | (ascii ? 0x80000000 : 0)) >>> 0, bytes }; };
  const strs = {};
  for (const [bit, size, name] of FIELDS) {
    if (!has(mask, bit)) continue;
    if (size === 'S') { align(4); strs[name] = enc(String(p[name])); push32(strs[name].count); continue; }
    align(size); const v = p[name] ?? 0; if (size === 1) push8(v); else if (size === 2) push16(v); else push32(v >>> 0);
  }
  align(4);
  for (const [bit, name] of EXTRA) {
    if (!has(mask, bit)) continue;
    if (name === 'size') { push32((p.width | 0) >>> 0); push32((p.height | 0) >>> 0); continue; }
    if (strs[name]) { out.push(...strs[name].bytes); align(4); }
  }
  const body = [...(maskLen === 8 ? [mask[0], mask[1]] : [mask[0]]).flatMap((m) => [m & 255, (m >>> 8) & 255, (m >>> 16) & 255, (m >>> 24) & 255]), ...out];
  const head = [0, 2, body.length & 255, (body.length >>> 8) & 255];
  return Uint8Array.from([...head, ...body, ...(p.tail || [])]);
}

const guidBytes = (g) => { const h = g.replace(/[{}-]/g, ''); const b = new Uint8Array(16); const le = (s, n, o) => { for (let i = 0; i < n; i++) b[o + i] = parseInt(s.substr((n - 1 - i) * 2, 2), 16); }; le(h.slice(0, 8), 4, 0); le(h.slice(8, 12), 2, 4); le(h.slice(12, 16), 2, 6); for (let i = 0; i < 8; i++) b[8 + i] = parseInt(h.substr(16 + i * 2, 2), 16); return b; };
const DEFAULT_TEXTPROPS = [0, 2, 12, 0, 6, 0, 0, 0, 0, 0, 0, 0, 165, 0, 0, 0];
function compObj(kind) {
  const name = KIND_NAME[kind]; const out = [0x01, 0x00, 0xfe, 0xff, 0x03, 0x0a, 0x00, 0x00, 0xff, 0xff, 0xff, 0xff, ...guidBytes(KIND_CLSID[kind])];
  const ls = (t) => { const b = [...Array.from(t, (c) => c.charCodeAt(0)), 0]; out.push(b.length & 255, (b.length >> 8) & 255, 0, 0, ...b); };
  ls(`Microsoft Forms 2.0 ${name}`); ls('Embedded Object'); ls(`Forms.${name}.1`); out.push(0xf4, 0x39, 0xb2, 0x71, ...new Array(12).fill(0));
  return Uint8Array.from(out);
}
/** Δημιουργία του activeX.bin (CFB): «contents» + όνομα, με το CLSID του στοιχείου στη ρίζα. */
export function buildBin(ctl, keep = []) {
  const contents = buildContents(ctl.kind, { ...ctl.props, tail: ctl.props.tail || DEFAULT_TEXTPROPS });
  const streams = keep.filter((s) => s.name !== 'contents').map((s) => ({ name: s.name, data: s.data }));
  if (!streams.some((s) => s.name === '\u0001CompObj') && KIND_CLSID[ctl.kind]) streams.push({ name: '\u0001CompObj', data: compObj(ctl.kind) });
  const bin = writeCfb([{ name: 'contents', data: contents }, ...streams]);
  // CLSID της ρίζας
  const dv = new DataView(bin.buffer); const dirStart = dv.getUint32(0x30, true); const rootOff = 512 * (1 + dirStart);
  bin.set(guidBytes(KIND_CLSID[ctl.kind] || ctl.clsid), rootOff + 0x50);
  return bin;
}

/** Από το activeX*.xml και το .bin → περιγραφή στοιχείου. */
export async function readControl(xml, bin, name) {
  const cls = (xml.match(/classid="\{([0-9A-F-]+)\}"/i) || [])[1]?.toUpperCase() || '';
  const kind = CLSID[cls] || 'unknown';
  const ctl = { kind, clsid: cls, name: name || KIND_NAME[kind] || 'Control', props: {} };
  // ιδιότητες σε μορφή property bag (λίγα στοιχεία)
  for (const m of xml.matchAll(/<ax:ocxPr\s+ax:name="([^"]+)"\s+ax:value="([^"]*)"/g)) ctl.props[m[1].charAt(0).toLowerCase() + m[1].slice(1)] = m[2];
  if (bin) {
    try {
      const { readCFB } = await import('./doc-import.js');
      const get = readCFB(bin.buffer.slice(bin.byteOffset, bin.byteOffset + bin.byteLength));
      const c = get('contents'); if (c) Object.assign(ctl.props, parseContents(kind, new Uint8Array(c)) || {});
      ctl.keep = (get.entries || []).filter((e) => e.type === 2 && e.name !== 'contents').map((e) => ({ name: e.name, data: Array.from(get(e.name) || []) }));
    } catch (e) { console.warn('activex', e); }
  }
  if (ctl.props.displayStyle && MORPH.includes(kind)) { const ds = { 1: 'textbox', 2: 'listbox', 3: 'combobox', 4: 'checkbox', 5: 'option', 6: 'toggle', 7: 'combobox' }[ctl.props.displayStyle]; if (ds) ctl.kind = ds; }
  return ctl;
}
// HIMETRIC (0,01 mm) ↔ px
export const himToPx = (v) => Math.round((v / 2540) * 96);
export const pxToHim = (v) => Math.round((v / 96) * 2540);
