// Ανάγνωση/εγγραφή έργων VBA (vbaProject.bin) σύμφωνα με την ανοιχτή προδιαγραφή [MS-OVBA].
import { readCFB } from '../io/doc-import.js';

/* ---------- συμπίεση (MS-OVBA 2.4.1) ---------- */
export function decompress(buf, start = 0) {
  if (buf[start] !== 1) throw new Error('Μη έγκυρο συμπιεσμένο περιεχόμενο VBA.');
  const out = []; let p = start + 1;
  while (p + 2 <= buf.length) {
    const h = buf[p] | (buf[p + 1] << 8); const size = (h & 0x0fff) + 3; const compressed = (h >> 15) & 1; const end = Math.min(buf.length, p + size); p += 2;
    const chunkStart = out.length;
    if (!compressed) { for (let i = 0; i < 4096 && p < end; i++) out.push(buf[p++]); p = end; continue; }
    while (p < end) {
      const flags = buf[p++];
      for (let bit = 0; bit < 8 && p < end; bit++) {
        if (!((flags >> bit) & 1)) { out.push(buf[p++]); continue; }
        const tok = buf[p] | (buf[p + 1] << 8); p += 2;
        const diff = out.length - chunkStart; const bc = Math.max(Math.ceil(Math.log2(diff || 1)), 4);
        const lenMask = 0xffff >> bc; const len = (tok & lenMask) + 3; const off = (tok >> (16 - bc)) + 1;
        const from = out.length - off; for (let k = 0; k < len; k++) out.push(out[from + k]);
      }
    }
  }
  return Uint8Array.from(out);
}
/** Συμπίεση μόνο με «κυριολεκτικά» σύμβολα: έγκυρη κατά MS-OVBA και αρκετή για μικρά κείμενα κώδικα. */
export function compress(data) {
  const out = [1];
  for (let c = 0; c < data.length || (c === 0 && data.length === 0); c += 4096) {
    const chunk = data.subarray(c, Math.min(data.length, c + 4096)); const body = [];
    for (let i = 0; i < chunk.length; i += 8) { body.push(0); for (let k = i; k < Math.min(chunk.length, i + 8); k++) body.push(chunk[k]); }
    const h = 0x8000 | 0x3000 | ((body.length + 2 - 3) & 0x0fff); out.push(h & 255, h >> 8, ...body);
    if (data.length === 0) break;
  }
  return Uint8Array.from(out);
}

/* ---------- εξαγωγή μονάδων κώδικα ---------- */
export function extractVba(bin) {
  const get = readCFB(bin.buffer.slice(bin.byteOffset, bin.byteOffset + bin.byteLength));
  const dir = decompress(get('dir'));
  const dv = new DataView(dir.buffer); let p = 0; let codepage = 1252; const mods = []; let cur = null;
  while (p + 6 <= dir.length) {
    const id = dv.getUint16(p, true); let size = dv.getUint32(p + 2, true); p += 6;
    if (id === 0x0009) size = 6; // PROJECTVERSION: το πεδίο μεγέθους είναι πάντα 4, τα δεδομένα 6
    const data = dir.subarray(p, p + size); p += size;
    if (id === 0x0003) codepage = data[0] | (data[1] << 8);
    else if (id === 0x0019) { cur = { name: new TextDecoder('latin1').decode(data), type: 'module' }; mods.push(cur); }
    else if (id === 0x0047 && cur) cur.name = new TextDecoder('utf-16le').decode(data);
    else if (id === 0x001a && cur) cur.stream = new TextDecoder('latin1').decode(data);
    else if (id === 0x0032 && cur) cur.stream = new TextDecoder('utf-16le').decode(data);
    else if (id === 0x0031 && cur) cur.offset = data[0] | (data[1] << 8) | (data[2] << 16) | (data[3] << 24);
    else if (id === 0x0022 && cur) cur.type = 'class';
  }
  let dec; try { dec = new TextDecoder('windows-' + codepage); } catch { dec = new TextDecoder('windows-1252'); }
  for (const m of mods) {
    try { const s = get(m.stream || m.name); m.code = s ? dec.decode(decompress(s, m.offset || 0)) : ''; } catch { m.code = ''; }
    if (/^ThisDocument$/i.test(m.name)) m.type = 'document';
    m.source = m.code; m.code = m.code.split(/\r?\n/).filter((l) => !/^Attribute\s/i.test(l)).join('\n');
  }
  return { codepage, modules: mods };
}

/* ---------- εγγραφή έργου VBA (MS-OVBA) ---------- */
function u16(n) { return [n & 255, (n >> 8) & 255]; }
function u32(n) { return [n & 255, (n >>> 8) & 255, (n >>> 16) & 255, (n >>> 24) & 255]; }
function rec(id, data) { return [...u16(id), ...u32(data.length), ...data]; }
const ascii = (s, cp) => Array.from(encodeCp(s, cp));
const utf16 = (s) => { const o = []; for (let i = 0; i < s.length; i++) o.push(...u16(s.charCodeAt(i))); return o; };
const GREEK_1253 = (() => { const m = new Map(); try { const d = new TextDecoder('windows-1253'); for (let b = 128; b < 256; b++) { const ch = d.decode(Uint8Array.of(b)); if (ch !== '\ufffd') m.set(ch, b); } } catch { /* */ } return m; })();
const LATIN_1252 = (() => { const m = new Map(); try { const d = new TextDecoder('windows-1252'); for (let b = 128; b < 256; b++) { const ch = d.decode(Uint8Array.of(b)); if (ch !== '\ufffd') m.set(ch, b); } } catch { /* */ } return m; })();
function encodeCp(s, cp) { const map = cp === 1253 ? GREEK_1253 : LATIN_1252; const out = []; for (const ch of s) { const c = ch.charCodeAt(0); if (c < 128) out.push(c); else out.push(map.get(ch) ?? 63); } return Uint8Array.from(out); }
/** Κρυπτογράφηση δεδομένων προστασίας του PROJECT (MS-OVBA 2.4.3). */
function protEncrypt(projectId, data) {
  const seed = Math.floor(Math.random() * 256); const version = 2; const projKey = [...projectId].reduce((a, c) => (a + c.charCodeAt(0)) & 255, 0);
  const out = [seed, seed ^ version, seed ^ projKey]; let unenc1 = projKey; let enc1 = seed ^ projKey; let enc2 = seed ^ version;
  const push = (b) => { const e = b ^ ((enc2 + unenc1) & 255); out.push(e); enc2 = enc1; enc1 = e; unenc1 = b; };
  const ignored = (seed & 6) / 2; for (let i = 0; i < ignored; i++) push(Math.floor(Math.random() * 256));
  for (const b of u32(data.length)) push(b); for (const b of data) push(b);
  return out.map((b) => b.toString(16).padStart(2, '0')).join('').toUpperCase();
}
export function buildVbaBin(modules) {
  const hasGreek = modules.some((m) => /[\u0370-\u03ff]/.test(m.code || '')); const cp = hasGreek ? 1253 : 1252;
  const mods = modules.map((m) => ({ ...m, stream: m.name, kind: /^ThisDocument$/i.test(m.name) ? 'document' : m.type === 'class' ? 'class' : 'module' }));
  if (!mods.some((m) => m.kind === 'document')) mods.unshift({ name: 'ThisDocument', stream: 'ThisDocument', code: '', kind: 'document' });
  const src = (m) => {
    const head = m.kind === 'document'
      ? `Attribute VB_Name = "${m.name}"\r\nAttribute VB_Base = "1Normal.ThisDocument"\r\nAttribute VB_GlobalNameSpace = False\r\nAttribute VB_Creatable = False\r\nAttribute VB_PredeclaredId = True\r\nAttribute VB_Exposed = True\r\nAttribute VB_TemplateDerived = True\r\nAttribute VB_Customizable = True\r\n`
      : m.kind === 'class' ? `Attribute VB_Name = "${m.name}"\r\nAttribute VB_GlobalNameSpace = False\r\nAttribute VB_Creatable = False\r\nAttribute VB_PredeclaredId = False\r\nAttribute VB_Exposed = False\r\n` : `Attribute VB_Name = "${m.name}"\r\n`;
    return head + String(m.code || '').replace(/\r?\n/g, '\r\n').replace(/^\s*Attribute VB_Name.*\r\n/i, '');
  };
  // dir
  const d = [];
  d.push(...rec(0x0001, u32(1)), ...rec(0x0002, u32(0x409)), ...rec(0x0014, u32(0x409)), ...rec(0x0003, u16(cp)), ...rec(0x0004, ascii('Project', cp)));
  d.push(...rec(0x0005, []), ...rec(0x0040, []), ...rec(0x0006, []), ...rec(0x003d, []), ...rec(0x0007, u32(0)), ...rec(0x0008, u32(0)));
  d.push(...u16(0x0009), ...u32(4), ...u32(1), ...u16(0)); // PROJECTVERSION
  d.push(...rec(0x000c, []), ...rec(0x003c, []));
  { const libid = '*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\\Windows\\System32\\stdole2.tlb#OLE Automation'; const lb = ascii(libid, 1252); d.push(...rec(0x0016, ascii('stdole', 1252)), ...rec(0x003e, utf16('stdole')), ...rec(0x000d, [...u32(lb.length), ...lb, ...u32(0), ...u16(0)])); }
  d.push(...rec(0x000f, u16(mods.length)), ...rec(0x0013, u16(0xffff)));
  for (const m of mods) {
    d.push(...rec(0x0019, ascii(m.name, cp)), ...rec(0x0047, utf16(m.name)), ...rec(0x001a, ascii(m.stream, cp)), ...rec(0x0032, utf16(m.stream)));
    d.push(...rec(0x001c, []), ...rec(0x0048, []), ...rec(0x0031, u32(0)), ...rec(0x001e, u32(0)), ...rec(0x002c, u16(0xffff)), ...rec(m.kind === 'module' ? 0x0021 : 0x0022, []), ...rec(0x002b, []));
  }
  d.push(...u16(0x0010), ...u32(0));
  const projectId = '{' + 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, (c) => { const r = Math.floor(Math.random() * 16); return (c === 'x' ? r : (r & 3) | 8).toString(16).toUpperCase(); }) + '}';
  const projectTxt = [`ID="${projectId}"`, ...mods.map((m) => (m.kind === 'document' ? `Document=${m.name}/&H00000000` : m.kind === 'class' ? `Class=${m.name}` : `Module=${m.name}`)), 'Name="Project"', 'HelpContextID="0"', 'VersionCompatible32="393222000"',
    `CMG="${protEncrypt(projectId, u32(0))}"`, `DPB="${protEncrypt(projectId, [0])}"`, `GC="${protEncrypt(projectId, [0xff])}"`, '', '[Host Extender Info]', '&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000', '', '[Workspace]', ...mods.map((m) => `${m.name}=0, 0, 0, 0, C`), ''].join('\r\n');
  const wm = []; for (const m of mods) wm.push(...ascii(m.name, cp), 0, ...utf16(m.name), 0, 0); wm.push(0, 0);
  const vbaProject = Uint8Array.from([0xcc, 0x61, 0xff, 0xff, 0x00, 0x00, 0x00]);
  const children = [{ name: '_VBA_PROJECT', data: vbaProject }, { name: 'dir', data: compress(Uint8Array.from(d)) }, ...mods.map((m) => ({ name: m.stream, data: compress(encodeCp(src(m), cp)) }))];
  return writeCfb([{ name: 'PROJECT', data: encodeCp(projectTxt, cp) }, { name: 'PROJECTwm', data: Uint8Array.from(wm) }, { name: 'VBA', storage: children }]);
}
/** CFB v3 με αποθήκες ενός επιπέδου· οι ροές κάτω από 4096 B μπαίνουν στο mini stream (όπως ορίζει το MS-CFB). */
export function writeCfb(top) {
  const S = 512; const MS = 64; const ENDC = 0xfffffffe; const FREE = 0xffffffff; const FATSECT = 0xfffffffd;
  const entries = [{ name: 'Root Entry', type: 5, kids: [] }];
  const add = (list, parent) => { for (const it of list) { const e = { name: it.name, type: it.storage ? 1 : 2, data: it.data, kids: [] }; entries.push(e); parent.kids.push(e); if (it.storage) add(it.storage, e); } };
  add(top, entries[0]);
  // mini stream
  const mini = []; const miniFat = [];
  for (const e of entries) if (e.type === 2) { e.size = e.data.length; if (e.size < 4096) { e.mini = true; const n = Math.max(1, Math.ceil(e.size / MS)); e.start = mini.length / MS; for (let i = 0; i < n; i++) { miniFat.push(i === n - 1 ? ENDC : e.start + i + 1); const chunk = new Uint8Array(MS); chunk.set(e.data.subarray(i * MS, (i + 1) * MS)); mini.push(...chunk); } if (!e.size) { miniFat.pop(); mini.length -= MS; e.start = ENDC; } } }
  const miniBytes = Uint8Array.from(mini); const miniFatBytes = new Uint8Array(Math.ceil((miniFat.length * 4) / S) * S).fill(0xff); { const dv0 = new DataView(miniFatBytes.buffer); miniFat.forEach((v, i) => dv0.setUint32(i * 4, v, true)); }
  const big = entries.filter((e) => e.type === 2 && !e.mini);
  const secsOf = (n) => Math.ceil(n / S);
  const dirSecs = Math.ceil((entries.length * 128) / S); const miniFatSecs = secsOf(miniFatBytes.length); const miniSecs = secsOf(miniBytes.length);
  const dataSecs = big.reduce((a, e) => a + secsOf(e.data.length), 0) + miniFatSecs + miniSecs;
  let fatSecs = 1; while (dataSecs + dirSecs + fatSecs > fatSecs * 128) fatSecs++;
  const fat = new Uint32Array(fatSecs * 128).fill(FREE); for (let i = 0; i < fatSecs; i++) fat[i] = FATSECT;
  let sec = fatSecs; const chainOf = (n) => { const st = sec; for (let i = 0; i < n; i++) { fat[sec] = i === n - 1 ? ENDC : sec + 1; sec++; } return n ? st : ENDC; };
  const dirStart = chainOf(dirSecs); const miniFatStart = chainOf(miniFatSecs); const miniStart = chainOf(miniSecs);
  for (const e of big) e.start = chainOf(secsOf(e.data.length));
  const out = new Uint8Array(S * (1 + sec)); const dv = new DataView(out.buffer);
  out.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]); dv.setUint16(0x18, 0x3e, true); dv.setUint16(0x1a, 3, true); dv.setUint16(0x1c, 0xfffe, true); dv.setUint16(0x1e, 9, true); dv.setUint16(0x20, 6, true);
  dv.setUint32(0x2c, fatSecs, true); dv.setUint32(0x30, dirStart, true); dv.setUint32(0x38, 4096, true); dv.setUint32(0x3c, miniFatSecs ? miniFatStart : ENDC, true); dv.setUint32(0x40, miniFatSecs, true); dv.setUint32(0x44, ENDC, true);
  for (let i = 0; i < 109; i++) dv.setUint32(0x4c + i * 4, i < fatSecs ? i : FREE, true);
  const at = (s) => S * (1 + s);
  for (let i = 0; i < fat.length; i++) dv.setUint32(at(0) + i * 4, fat[i], true);
  entries.forEach((e, i) => { e.idx = i; });
  const cmp = (a, b) => a.name.length - b.name.length || (a.name.toUpperCase() < b.name.toUpperCase() ? -1 : a.name.toUpperCase() > b.name.toUpperCase() ? 1 : 0);
  for (const e of entries) { const ks = [...e.kids].sort(cmp); e.child = ks.length ? ks[0].idx : FREE; ks.forEach((k, j) => { k.right = j + 1 < ks.length ? ks[j + 1].idx : FREE; k.left = FREE; }); }
  for (let k = 0; k < dirSecs * 4; k++) {
    const o = at(dirStart) + k * 128; const e = entries[k];
    if (!e) { dv.setUint32(o + 68, FREE, true); dv.setUint32(o + 72, FREE, true); dv.setUint32(o + 76, FREE, true); continue; }
    for (let c = 0; c < e.name.length; c++) dv.setUint16(o + c * 2, e.name.charCodeAt(c), true);
    dv.setUint16(o + 64, (e.name.length + 1) * 2, true); out[o + 66] = e.type; out[o + 67] = 1;
    dv.setUint32(o + 68, e.left ?? FREE, true); dv.setUint32(o + 72, e.right ?? FREE, true); dv.setUint32(o + 76, e.child, true);
    const start = e.type === 5 ? (miniSecs ? miniStart : ENDC) : e.type === 2 ? e.start : 0; const size = e.type === 5 ? miniBytes.length : e.type === 2 ? e.size : 0;
    dv.setUint32(o + 116, start, true); dv.setUint32(o + 120, size, true);
  }
  if (miniFatSecs) out.set(miniFatBytes, at(miniFatStart));
  if (miniSecs) out.set(miniBytes, at(miniStart));
  for (const e of big) out.set(e.data, at(e.start));
  return out;
}
