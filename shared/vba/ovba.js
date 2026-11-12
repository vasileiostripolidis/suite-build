// Ανάγνωση/εγγραφή έργων VBA (vbaProject.bin) σύμφωνα με την ανοιχτή προδιαγραφή [MS-OVBA].
import { writeCfb } from '../io/cfb.js';
export { writeCfb };

/**
 * Εργαλεία VBA για μία εφαρμογή. cfg: { readCfb(bin) → (όνομα ροής) → bytes, docRe: ποια modules είναι «έγγραφα»,
 * docs: έγγραφα που υπάρχουν πάντα, docBase(όνομα) → VB_Base, templateDerived }.
 */
export function vbaTools(CFG) {
  return { extractVba: (bin) => extractVba(bin, CFG), buildVbaBin: (modules, docs = CFG.docs) => buildVbaBin(modules, docs, CFG) };
}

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
function extractVba(bin, CFG) {
  const get = CFG.readCfb(bin);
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
    if (CFG.docRe.test(m.name)) m.type = 'document';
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
/** modules: [{name, type:'module'|'class'|'document', code}] · docs: ονόματα κώδικα (ThisDocument / ThisWorkbook, Sheet1…) που πρέπει να υπάρχουν */
function buildVbaBin(modules, docs, CFG) {
  const hasGreek = modules.some((m) => /[\u0370-\u03ff]/.test(m.code || '')); const cp = hasGreek ? 1253 : 1252;
  const mods = modules.map((m) => ({ ...m, stream: m.name, kind: m.type === 'document' || docs.some((d) => d.toLowerCase() === m.name.toLowerCase()) ? 'document' : m.type === 'class' ? 'class' : 'module' }));
  for (const d of [...docs].reverse()) if (!mods.some((m) => m.name.toLowerCase() === d.toLowerCase())) mods.unshift({ name: d, stream: d, code: '', kind: 'document' });
  const src = (m) => {
    const head = m.kind === 'document'
      ? `Attribute VB_Name = "${m.name}"\r\nAttribute VB_Base = "${CFG.docBase(m.name)}"\r\nAttribute VB_GlobalNameSpace = False\r\nAttribute VB_Creatable = False\r\nAttribute VB_PredeclaredId = True\r\nAttribute VB_Exposed = True\r\nAttribute VB_TemplateDerived = ${CFG.templateDerived ? 'True' : 'False'}\r\nAttribute VB_Customizable = True\r\n`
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
