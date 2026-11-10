// Ανάγνωση παλιών αρχείων Word 97–2003 (.doc): κείμενο, παράγραφοι, πίνακες, επικεφαλίδες και μορφοποίηση χαρακτήρων/παραγράφων.
// Υλοποίηση των ανοιχτών προδιαγραφών [MS-CFB] και [MS-DOC].

export function readCFB(buf) {
  const dv = new DataView(buf);
  const sig = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
  const u8 = new Uint8Array(buf);
  if (!sig.every((b, i) => u8[i] === b)) throw new Error('Το αρχείο δεν είναι έγγραφο Word 97–2003.');
  const secSize = 1 << dv.getUint16(0x1e, true);
  const miniSize = 1 << dv.getUint16(0x20, true);
  const firstDir = dv.getUint32(0x30, true);
  const cutoff = dv.getUint32(0x38, true);
  const firstMiniFat = dv.getUint32(0x3c, true);
  let difatSec = dv.getUint32(0x44, true);
  const secOff = (s) => (s + 1) * secSize;

  // DIFAT → λίστα τομέων FAT
  const fatSecs = [];
  for (let i = 0; i < 109; i++) { const s = dv.getUint32(0x4c + i * 4, true); if (s < 0xfffffffa) fatSecs.push(s); }
  let guard = 0;
  while (difatSec < 0xfffffffa && guard++ < 10000) {
    const o = secOff(difatSec);
    const n = secSize / 4 - 1;
    for (let i = 0; i < n; i++) { const s = dv.getUint32(o + i * 4, true); if (s < 0xfffffffa) fatSecs.push(s); }
    difatSec = dv.getUint32(o + n * 4, true);
  }
  const fat = [];
  for (const s of fatSecs) { const o = secOff(s); for (let i = 0; i < secSize / 4; i++) fat.push(dv.getUint32(o + i * 4, true)); }

  const chain = (start) => {
    const out = []; let s = start; let g = 0;
    while (s < 0xfffffffa && g++ < 1e6) { out.push(s); s = fat[s]; }
    return out;
  };
  const readChain = (start, size) => {
    const secs = chain(start);
    const out = new Uint8Array(secs.length * secSize);
    secs.forEach((s, i) => out.set(u8.subarray(secOff(s), secOff(s) + secSize), i * secSize));
    return size != null ? out.subarray(0, size) : out;
  };

  // κατάλογος
  const dirData = readChain(firstDir);
  const ddv = new DataView(dirData.buffer, dirData.byteOffset, dirData.byteLength);
  const entries = [];
  for (let o = 0; o + 128 <= dirData.length; o += 128) {
    const nameLen = ddv.getUint16(o + 0x40, true);
    let name = '';
    for (let i = 0; i < nameLen / 2 - 1; i++) name += String.fromCharCode(ddv.getUint16(o + i * 2, true));
    entries.push({ name, type: dirData[o + 0x42], start: ddv.getUint32(o + 0x74, true), size: ddv.getUint32(o + 0x78, true) });
  }
  const root = entries[0];
  const miniStream = readChain(root.start, root.size);
  const miniFatData = firstMiniFat < 0xfffffffa ? readChain(firstMiniFat) : new Uint8Array(0);
  const mdv = new DataView(miniFatData.buffer, miniFatData.byteOffset, miniFatData.byteLength);
  const miniFat = []; for (let i = 0; i + 4 <= miniFatData.length; i += 4) miniFat.push(mdv.getUint32(i, true));

  const get = (name) => {
    const e = entries.find((x) => x.name === name && x.type === 2);
    if (!e) return null;
    if (e.size >= cutoff) return readChain(e.start, e.size);
    const out = new Uint8Array(e.size);
    let s = e.start; let p = 0; let g = 0;
    while (s < 0xfffffffa && p < e.size && g++ < 1e6) {
      const n = Math.min(miniSize, e.size - p);
      out.set(miniStream.subarray(s * miniSize, s * miniSize + n), p);
      p += n; s = miniFat[s];
    }
    return out;
  };
  get.entries = entries;
  return get;
}

const CP1252 = { 0x80: '€', 0x82: '‚', 0x83: 'ƒ', 0x84: '„', 0x85: '…', 0x86: '†', 0x87: '‡', 0x88: 'ˆ', 0x89: '‰', 0x8a: 'Š', 0x8b: '‹', 0x8c: 'Œ', 0x8e: 'Ž', 0x91: '‘', 0x92: '’', 0x93: '“', 0x94: '”', 0x95: '•', 0x96: '–', 0x97: '—', 0x98: '˜', 0x99: '™', 0x9a: 'š', 0x9b: '›', 0x9c: 'œ', 0x9e: 'ž', 0x9f: 'Ÿ' };

function extractText(buf) {
  const getStream = readCFB(buf);
  const wd = getStream('WordDocument');
  if (!wd) throw new Error('Δεν βρέθηκε περιεχόμενο Word στο αρχείο.');
  const dv = new DataView(wd.buffer, wd.byteOffset, wd.byteLength);
  if (dv.getUint16(0, true) !== 0xa5ec) throw new Error('Μη υποστηριζόμενη έκδοση αρχείου .doc (πολύ παλιό ή κρυπτογραφημένο).');
  const flags = dv.getUint16(0x0a, true);
  if (flags & 0x0100) throw new Error('Το αρχείο .doc είναι κρυπτογραφημένο με κωδικό.');
  const table = getStream(flags & 0x0200 ? '1Table' : '0Table');
  if (!table) throw new Error('Το αρχείο .doc είναι κατεστραμμένο.');
  let o = 32;
  const csw = dv.getUint16(o, true); o += 2 + csw * 2;
  const cslw = dv.getUint16(o, true); const lwOff = o + 2; o += 2 + cslw * 4;
  const lw = (i) => dv.getInt32(lwOff + i * 4, true);
  const ccpText = lw(3); const ccp = { text: ccpText, ftn: lw(4), hdd: lw(5), atn: lw(7), edn: lw(8), txbx: lw(9), hdrTxbx: lw(10) };
  const ccpAll = ccpText + ccp.ftn + ccp.hdd + ccp.atn + ccp.edn + ccp.txbx + ccp.hdrTxbx + (ccp.ftn + ccp.hdd + ccp.atn + ccp.edn + ccp.txbx + ccp.hdrTxbx ? 1 : 0);
  o += 2; // cbRgFcLcb
  const fcClx = dv.getUint32(o + 33 * 8, true);
  const lcbClx = dv.getUint32(o + 33 * 8 + 4, true);
  const tdv = new DataView(table.buffer, table.byteOffset, table.byteLength);

  // Clx → PlcPcd
  let p = fcClx; const end = fcClx + lcbClx;
  while (p < end && table[p] === 0x01) p += 3 + tdv.getUint16(p + 1, true);
  if (table[p] !== 0x02) throw new Error('Δεν ήταν δυνατή η ανάγνωση του κειμένου (.doc).');
  const lcb = tdv.getUint32(p + 1, true); p += 5;
  const n = (lcb - 4) / 12;
  const cps = []; for (let i = 0; i <= n; i++) cps.push(tdv.getUint32(p + i * 4, true));
  let text = ''; const fcs = [];
  for (let i = 0; i < n && text.length < ccpAll; i++) {
    const pcd = p + (n + 1) * 4 + i * 8;
    let fc = tdv.getUint32(pcd + 2, true);
    const compressed = (fc & 0x40000000) !== 0;
    fc &= 0x3fffffff;
    const len = cps[i + 1] - cps[i];
    if (compressed) {
      const start = fc / 2;
      for (let k = 0; k < len; k++) { const b = wd[start + k]; text += CP1252[b] || String.fromCharCode(b); fcs.push(start + k); }
    } else {
      for (let k = 0; k < len; k++) { text += String.fromCharCode(dv.getUint16(fc + k * 2, true)); fcs.push(fc + k * 2); }
    }
  }
  const fcLcb = (i) => [dv.getUint32(o + i * 8, true), dv.getUint32(o + i * 8 + 4, true)];
  return { text: text.slice(0, ccpText), all: text, fcs, wd, table, fcLcb, ccp, data: getStream('Data'), get: getStream };
}

/* ---------- μορφοποίηση (FKP, στυλ, γραμματοσειρές) ---------- */
function sprms(g, from = 0, to = g.length) {
  const out = []; const dv = new DataView(g.buffer, g.byteOffset, g.byteLength); let p = from;
  while (p + 2 <= to) {
    const op = dv.getUint16(p, true); p += 2; const spra = op >> 13; let len;
    if (spra === 6) { if (op === 0xd608 || op === 0xd606) { len = dv.getUint16(p, true) - 1; p += 2; } else if (op === 0xc615) { len = g[p]; p += 1; if (len === 255) break; } else { len = g[p]; p += 1; } }
    else len = [1, 1, 2, 4, 2, 2, 0, 3][spra];
    if (p + len > to) break;
    out.push([op, g.subarray(p, p + len)]); p += len;
  }
  return out;
}
const u16 = (b, o = 0) => b[o] | (b[o + 1] << 8);
function charProps(list, base = {}) {
  const c = { ...base };
  const tog = (v, cur) => (v === 0 ? false : v === 1 ? true : v === 0x81 ? !cur : v === 0x80 ? cur : cur);
  for (const [op, v] of list) {
    if (op === 0x0835) c.b = tog(v[0], c.b); else if (op === 0x0836) c.i = tog(v[0], c.i); else if (op === 0x0837) c.s = tog(v[0], c.s);
    else if (op === 0x2a3e) c.u = v[0] !== 0; else if (op === 0x4a43) c.sz = u16(v) / 2; else if (op === 0x2a48) c.va = v[0] === 1 ? 'sup' : v[0] === 2 ? 'sub' : null;
    else if (op === 0x6870) c.col = v[3] === 0xff ? null : '#' + [v[0], v[1], v[2]].map((x) => x.toString(16).padStart(2, '0')).join('');
    else if (op === 0x2a42) c.col = v[0] ? ['#000000', '#0000ff', '#00ffff', '#00ff00', '#ff00ff', '#ff0000', '#ffff00', '#ffffff', '#000080', '#008080', '#008000', '#800080', '#800000', '#808000', '#808080', '#c0c0c0'][v[0] - 1] : null;
    else if (op === 0x2a0c) c.hl = v[0] ? ['#000000', '#0000ff', '#00ffff', '#00ff00', '#ff00ff', '#ff0000', '#ffff00', '#ffffff', '#000080', '#008080', '#008000', '#800080', '#800000', '#808000', '#808080', '#c0c0c0'][v[0] - 1] : null;
    else if (op === 0x4a4f) c.f = u16(v); else if (op === 0x083b) c.caps = tog(v[0], c.caps);
    else if (op === 0x6a03) c.pic = (v[0] | (v[1] << 8) | (v[2] << 16) | (v[3] << 24)) >>> 0; else if (op === 0x0855) c.spec = v[0] !== 0; else if (op === 0x0806) c.fData = v[0] !== 0;
    else if (op === 0x0801) c.rIns = v[0] !== 0; else if (op === 0x0800) c.rDel = v[0] !== 0; else if (op === 0x4804) c.rAuth = u16(v); else if (op === 0x4863) c.rAuthDel = u16(v); else if (op === 0x6864) c.rDttmDel = (v[0] | (v[1] << 8) | (v[2] << 16) | (v[3] << 24)) >>> 0; else if (op === 0x6805) c.rDttm = (v[0] | (v[1] << 8) | (v[2] << 16) | (v[3] << 24)) >>> 0;
  }
  return c;
}
function paraProps(list, base = {}) {
  const p = { ...base };
  for (const [op, v] of list) {
    if (op === 0x2403 || op === 0x2461) p.jc = ['', 'center', 'right', 'justify', 'justify'][v[0]] || '';
    else if (op === 0x840f || op === 0x845e) p.left = (u16(v) << 16) >> 16; else if (op === 0x8411 || op === 0x8460) p.first = (u16(v) << 16) >> 16;
    else if (op === 0xa413) p.before = u16(v); else if (op === 0xa414) p.after = u16(v); else if (op === 0x2640) p.outLvl = v[0];
    else if (op === 0x460b) p.ilfo = u16(v); else if (op === 0x260a) p.ilvl = v[0];
  }
  return p;
}
function readFormatting(x) {
  const { wd, table, fcLcb } = x; const tdv = new DataView(table.buffer, table.byteOffset, table.byteLength);
  // στυλ
  const styles = []; try {
    const [fc, lcb] = fcLcb(1); if (lcb) {
      const cbStshi = tdv.getUint16(fc, true); const cstd = tdv.getUint16(fc + 2, true); const cbBase = tdv.getUint16(fc + 4, true); let p = fc + 2 + cbStshi;
      for (let i = 0; i < cstd && p < fc + lcb; i++) {
        const cb = tdv.getUint16(p, true); p += 2; if (!cb) { styles.push(null); continue; }
        const st = p; const sti = tdv.getUint16(st, true) & 0x0fff; const stk = tdv.getUint16(st + 2, true) & 0xf; const base = tdv.getUint16(st + 2, true) >> 4; const cupx = tdv.getUint16(st + 4, true) & 0xf;
        let q = st + cbBase; const cch = tdv.getUint16(q, true); let name = ''; for (let k = 0; k < cch; k++) name += String.fromCharCode(tdv.getUint16(q + 2 + k * 2, true)); q += 2 + cch * 2 + 2;
        const upx = []; for (let k = 0; k < cupx && q < st + cb; k++) { if ((q - st) & 1) q++; const l = tdv.getUint16(q, true); upx.push(table.subarray(q + 2, q + 2 + l)); q += 2 + l; }
        styles.push({ sti, stk, base, name, papx: stk === 1 ? upx[0] : null, chpx: stk === 1 ? upx[1] : upx[0] });
        p = st + cb;
      }
    }
  } catch { /* */ }
  const styleChp = (istd, d = 0) => { const s = styles[istd]; if (!s || d > 10) return {}; const b = s.base !== 0xfff ? styleChp(s.base, d + 1) : {}; return s.chpx ? charProps(sprms(s.chpx), b) : b; };
  const stylePap = (istd, d = 0) => { const s = styles[istd]; if (!s || d > 10) return {}; const b = s.base !== 0xfff ? stylePap(s.base, d + 1) : {}; return s.papx && s.papx.length > 2 ? paraProps(sprms(s.papx, 2), b) : b; };
  // γραμματοσειρές
  const fonts = []; try {
    const [fc, lcb] = fcLcb(15); if (lcb) { const n = tdv.getUint16(fc, true); let p = fc + 4; for (let i = 0; i < n; i++) { const cb = table[p] + 1; let q = p + 40; let name = ''; while (q < p + cb - 1) { const ch = tdv.getUint16(q, true); if (!ch) break; name += String.fromCharCode(ch); q += 2; } fonts.push(name); p += cb; } }
  } catch { /* */ }
  // λίστες: PlfLst (+ LVL) και PlfLfo → είδος (κουκκίδα/αρίθμηση) ανά (ilfo, επίπεδο)
  const listKind = {}; try {
    const [fl, ll] = fcLcb(73); const [ff, lf] = fcLcb(74);
    if (ll && lf) {
      const n = tdv.getInt16(fl, true); const lsts = []; for (let i = 0; i < n; i++) { const o = fl + 2 + i * 28; lsts.push({ lsid: tdv.getInt32(o, true), simple: table[o + 26] & 1 }); }
      let q = fl + 2 + n * 28;
      for (const L of lsts) { L.nfc = []; const cnt = L.simple ? 1 : 9; for (let k = 0; k < cnt; k++) { const nfc = table[q + 4]; const cbC = table[q + 24]; const cbP = table[q + 25]; L.nfc.push(nfc); q += 28 + cbP + cbC; const cch = tdv.getUint16(q, true); q += 2 + cch * 2; } }
      const nl = tdv.getInt32(ff, true); for (let i = 0; i < nl; i++) { const lsid = tdv.getInt32(ff + 4 + i * 16, true); const L = lsts.find((x) => x.lsid === lsid); if (L) listKind[i + 1] = L.nfc; }
    }
  } catch { /* */ }
  const wdv = new DataView(wd.buffer, wd.byteOffset, wd.byteLength);
  const plc = (idx) => { const [fc, lcb] = fcLcb(idx); const n = (lcb - 4) / 8; const pns = []; for (let i = 0; i < n; i++) pns.push(tdv.getUint32(fc + (n + 1) * 4 + i * 4, true) & 0x3fffff); return pns; };
  const chp = []; for (const pn of plc(12)) { const b = pn * 512; const crun = wd[b + 511]; for (let i = 0; i < crun; i++) { const s0 = wdv.getUint32(b + i * 4, true); const e0 = wdv.getUint32(b + (i + 1) * 4, true); const off = wd[b + (crun + 1) * 4 + i] * 2; chp.push([s0, e0, off ? sprms(wd, b + off + 1, b + off + 1 + wd[b + off]) : []]); } }
  const pap = []; for (const pn of plc(13)) { const b = pn * 512; const n = wd[b + 511]; for (let i = 0; i < n; i++) { const s0 = wdv.getUint32(b + i * 4, true); const e0 = wdv.getUint32(b + (i + 1) * 4, true); const off = wd[b + (n + 1) * 4 + i * 13] * 2; if (!off) { pap.push([s0, e0, 0, []]); continue; } let q = b + off; let len = wd[q] * 2 - 1; q += 1; if (!wd[b + off]) { len = wd[q] * 2; q += 1; } pap.push([s0, e0, wdv.getUint16(q, true), sprms(wd, q + 2, q + len)]); } }
  const find = (arr, fc) => { let lo = 0; let hi = arr.length - 1; while (lo <= hi) { const m = (lo + hi) >> 1; if (fc < arr[m][0]) hi = m - 1; else if (fc >= arr[m][1]) lo = m + 1; else return arr[m]; } return null; };
  return {
    charAt: (fc, istd) => { const r = find(chp, fc); const base = styleChp(istd); return r ? charProps(r[2], base) : base; },
    paraAt: (fc) => { const r = find(pap, fc); if (!r) return { istd: 0 }; return { ...paraProps(r[3], stylePap(r[2])), istd: r[2], sti: styles[r[2]]?.sti }; },
    fontName: (i) => fonts[i] || null,
    listOf: (ilfo, ilvl) => { const k = listKind[ilfo]; if (!k) return null; const nfc = k[Math.min(ilvl || 0, k.length - 1)]; return nfc === 23 ? 'ul' : 'ol'; },
  };
}

const esc = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

const css = (c, fmt) => {
  const st = []; if (c.sz) st.push(`font-size:${c.sz}pt`); if (c.col && c.col !== '#000000') st.push(`color:${c.col}`); if (c.f != null && fmt.fontName(c.f)) st.push(`font-family:'${fmt.fontName(c.f).replace(/'/g, '')}'`); if (c.caps) st.push('text-transform:uppercase');
  return st.join(';');
};
/** DTTM του Word → ISO. */
function dttm(v) { if (!v) return ''; const mint = v & 63; const hr = (v >> 6) & 31; const dom = (v >> 11) & 31; const mon = (v >> 16) & 15; const yr = 1900 + ((v >> 20) & 511); if (!mon || !dom) return ''; return new Date(Date.UTC(yr, mon - 1, dom, hr, mint)).toISOString().replace(/\.\d+Z$/, 'Z'); }
/** Πίνακας συμβολοσειρών (Sttb) σε UTF-16. */
function sttb(t, fc, lcb) {
  if (!lcb) return []; const out = []; let o = fc; let n = u16at(t, o); o += 2; let ext = false; if (n === 0xffff) { ext = true; n = u16at(t, o); o += 2; } const cbExtra = u16at(t, o); o += 2;
  for (let i = 0; i < n && o < fc + lcb; i++) { const cch = ext ? u16at(t, o) : t[o]; o += ext ? 2 : 1; let str = ''; for (let k = 0; k < cch; k++) str += String.fromCharCode(ext ? u16at(t, o + k * 2) : t[o + k]); o += ext ? cch * 2 : cch; o += cbExtra; out.push(str); }
  return out;
}
/** Σχόλια (annotations): θέση αναφοράς → { author, initials, text }. */
function annotations(X, atnAt) {
  const [fr, lr] = X.fcLcb(4); const [ft, lt] = X.fcLcb(5); if (!lr || !lt || !X.ccp.atn) return;
  const t = X.table; const n = (lr - 4) / 34; const base = X.ccp.text + X.ccp.ftn + X.ccp.hdd;
  const [fo, lo] = X.fcLcb(36); const owners = []; for (let o = fo; o < fo + lo;) { const cch = u16at(t, o); o += 2; let s = ''; for (let k = 0; k < cch; k++) s += String.fromCharCode(u16at(t, o + k * 2)); o += cch * 2; owners.push(s); }
  for (let i = 0; i < n; i++) {
    const cp = u32at(t, fr + i * 4); const atrd = fr + (n + 1) * 4 + i * 30;
    const icch = u16at(t, atrd); let ini = ''; for (let k = 0; k < Math.min(9, icch); k++) ini += String.fromCharCode(u16at(t, atrd + 2 + k * 2));
    const ibst = u16at(t, atrd + 20);
    const a = u32at(t, ft + i * 4); const b = u32at(t, ft + (i + 1) * 4);
    const txt = cleanStory(X.all.slice(base + a, base + b)).replace(/^[\s\x05]*/, '').replace(/[\r\x07]+/g, '\n').trim();
    atnAt.set(cp, { author: owners[ibst] || ini || 'Συντάκτης', initials: ini, text: txt });
  }
}
function wrapRun(t, c, fmt, heading) {
  let h = esc(t).replace(/\x0b/g, '<br>').replace(/\t/g, '\t');
  if (!h) return '';
  const st = css(heading ? { ...c, sz: null, b: false } : c, fmt); if (st) h = `<span style="${st}">${h}</span>`;
  if (c.hl) h = `<mark data-color="${c.hl}" style="background-color:${c.hl}">${h}</mark>`;
  if (c.va === 'sup') h = `<sup>${h}</sup>`; else if (c.va === 'sub') h = `<sub>${h}</sub>`;
  if (c.s) h = `<s>${h}</s>`; if (c.u) h = `<u>${h}</u>`; if (c.i) h = `<em>${h}</em>`; if (c.b && !heading) h = `<strong>${h}</strong>`;
  // αναθεωρήσεις (παρακολούθηση αλλαγών)
  if (c.rIns || c.rDel) { const a = `data-track data-author="${esc(fmt?.rmAuthors?.[c.rDel ? (c.rAuthDel ?? c.rAuth) : c.rAuth] || '')}" data-date="${esc(dttm(c.rDel ? (c.rDttmDel ?? c.rDttm) : c.rDttm))}"`; h = c.rDel ? `<del ${a}>${h}</del>` : `<ins ${a}>${h}</ins>`; }
  return h;
}
export async function docToHtml(arrayBuffer) { return (await docToDoc(arrayBuffer)).html; }
export async function docToDoc(arrayBuffer) {
  const X = extractText(arrayBuffer); let fmt = null;
  try { fmt = readFormatting(X); } catch { fmt = null; }
  const jobs = []; const fnAt = new Map(); let page = null; const sectEnds = new Set();
  try { footnotes(X, fnAt); } catch (e) { console.warn('doc footnotes', e); }
  const atnAt = new Map(); try { annotations(X, atnAt); } catch (e) { console.warn('doc annotations', e); }
  try { const [fr, lr] = X.fcLcb(51); if (fmt && lr) fmt.rmAuthors = sttb(X.table, fr, lr); } catch { /* */ }
  try { page = sections(X, fmt, sectEnds); } catch (e) { console.warn('doc sections', e); }
  // κείμενο με μορφοποίηση ανά χαρακτήρα, και ιδιότητες ανά παράγραφο
  const raw = X.text; const keep = []; // δείκτες χαρακτήρων που μένουν μετά την αφαίρεση των πεδίων
  { const stack = []; for (let i = 0; i < raw.length; i++) { const ch = raw[i]; if (ch === '\x13') { stack.push('code'); continue; } if (ch === '\x14') { if (stack.length) stack[stack.length - 1] = 'result'; continue; } if (ch === '\x15') { stack.pop(); continue; } if (stack.length && stack.some((x) => x === 'code')) continue; if (/[\x05\x1f]/.test(ch) && !(ch === '\x05' && atnAt.has(i))) continue; keep.push(i); } }
  const out = []; let row = []; let rows = []; let lastWasCell = false; let seg = [];
  const pAttrs = (endIdx) => {
    if (!fmt) return { tag: 'p', attr: '' };
    const pp = fmt.paraAt(X.fcs[endIdx]); const st = []; const lvl = pp.sti >= 1 && pp.sti <= 9 ? pp.sti : pp.outLvl != null && pp.outLvl < 9 && pp.sti !== 0 ? pp.outLvl + 1 : 0;
    if (pp.jc) st.push(`text-align:${pp.jc}`); if (pp.left) st.push(`margin-left:${(pp.left / 20).toFixed(1)}pt`); if (pp.first) st.push(`text-indent:${(pp.first / 20).toFixed(1)}pt`);
    if (pp.before != null) st.push(`margin-top:${(pp.before / 20).toFixed(1)}pt`); if (pp.after != null) st.push(`margin-bottom:${(pp.after / 20).toFixed(1)}pt`);
    const list = pp.ilfo ? fmt.listOf(pp.ilfo, pp.ilvl) : null;
    if (list) { const i = st.findIndex((x) => x.startsWith('margin-left')); if (i >= 0) st.splice(i, 1); const j = st.findIndex((x) => x.startsWith('text-indent')); if (j >= 0) st.splice(j, 1); }
    return { tag: lvl ? 'h' + Math.min(6, lvl) : 'p', attr: st.length ? ` style="${st.join(';')}"` : '', istd: pp.istd, heading: !!lvl, list, ilvl: pp.ilvl || 0 };
  };
  const runsHtml = (idxs, pa) => {
    if (!fmt) return esc(idxs.map((i) => raw[i]).join('').replace(/[\x01\x02\x08]/g, '')).replace(/\x0b/g, '<br>').replace(/\x1e/g, '‑');
    let h = ''; let cur = null; let buf = '';
    for (const i of idxs) {
      const ch = raw[i];
      if (ch === '\x05' && atnAt.has(i)) { if (cur) { h += wrapRun(buf, cur.c, fmt, pa.heading); buf = ''; cur = null; } const a = atnAt.get(i); h += `<span data-comment-id="d${i}" data-comment-author="${esc(a.author)}" data-comment-date="" data-comment-text="${esc(a.text)}">\u200b</span>`; continue; }
      if (ch === '\x01' || ch === '\x08' || ch === '\x02') {
        const c0 = fmt.charAt(X.fcs[i], pa.istd || 0);
        if (cur) { h += wrapRun(buf, cur.c, fmt, pa.heading); buf = ''; cur = null; }
        if (ch === '\x01' && c0.pic != null && !c0.fData) h += `\u0000P${jobs.push({ kind: 'pic', off: c0.pic }) - 1}\u0000`;
        else if (ch === '\x08') h += `\u0000P${jobs.push({ kind: 'spa', cp: i }) - 1}\u0000`;
        else if (ch === '\x02' && fnAt.has(i)) h += `<sup data-footnote="" data-text="${esc(fnAt.get(i))}"></sup>`;
        continue;
      }
      const c = fmt.charAt(X.fcs[i], pa.istd || 0); const k = JSON.stringify(c); if (cur !== null && k !== cur.k) { h += wrapRun(buf, cur.c, fmt, pa.heading); buf = ''; } cur = { k, c }; buf += raw[i] === '\x1e' ? '‑' : raw[i] === '\r' ? '\x0b' : raw[i]; }
    if (cur) h += wrapRun(buf, cur.c, fmt, pa.heading);
    return h;
  };
  const para = (idxs, endIdx) => {
    // αλλαγές σελίδας μέσα στην παράγραφο
    const parts = [[]]; for (const i of idxs) { if (raw[i] === '\x0c') parts.push([]); else parts[parts.length - 1].push(i); }
    const pa = pAttrs(endIdx);
    const html = parts.map((pt, k) => (k ? '<div class="page-break"></div>' : '') + `<${pa.tag}${pa.attr}>${runsHtml(pt, pa)}</${pa.tag}>`).join('');
    return pa.list ? { li: html, list: pa.list, lvl: pa.ilvl } : html;
  };
  const cellHtml = (idxs, endIdx) => { const pa = pAttrs(endIdx); return `<td><p${pa.attr}>${runsHtml(idxs, pa)}</p></td>`; };
  const flushTable = () => { if (rows.length) { out.push('<table><tbody>' + rows.map((r) => '<tr>' + r.join('') + '</tr>').join('') + '</tbody></table>'); rows = []; } };
  for (const i of keep) {
    const ch = raw[i];
    if (ch === '\x07') {
      if (lastWasCell && seg.length === 0) { rows.push(row); row = []; lastWasCell = false; continue; }
      row.push(cellHtml(seg, i)); seg = []; lastWasCell = true;
    } else if (ch === '\r') {
      if (row.length) { seg.push(i); continue; }
      lastWasCell = false; flushTable(); out.push(para(seg, i)); seg = []; if (sectEnds.has(i)) out.push('<div class="page-break"></div>');
    } else seg.push(i);
  }
  if (row.length) rows.push(row);
  flushTable();
  if (seg.length) out.push(para(seg, seg[seg.length - 1]));
  // συνεχόμενα στοιχεία λίστας → <ul>/<ol> (με εμφώλευση κατά επίπεδο)
  const html = []; let stack = [];
  const close = (to) => { while (stack.length > to) html.push(`</li></${stack.pop()}>`); };
  for (const x of out) {
    if (typeof x === 'string') { close(0); html.push(x); continue; }
    const lvl = Math.min(8, x.lvl || 0);
    if (stack.length > lvl + 1) close(lvl + 1);
    if (stack.length === lvl + 1) { if (stack[lvl] !== x.list) { close(lvl); } else { html.push('</li><li>' + x.li); continue; } }
    while (stack.length < lvl + 1) { html.push(`<${x.list}><li>`); stack.push(x.list); if (stack.length < lvl + 1) html.push(''); }
    html.push(x.li);
  }
  close(0);
  let result = html.join('');
  if (jobs.length) {
    const art = (() => { try { return drawingInfo(X); } catch (e) { console.warn('doc drawings', e); return null; } })();
    const done = await Promise.all(jobs.map((j) => (j.kind === 'pic' ? picture(X, j.off) : floating(X, art, j.cp)).catch(() => '')));
    result = result.replace(/\u0000P(\d+)\u0000/g, (_, n) => done[+n] || '');
  }
  return { html: result, page };
}

/* ---------- εικόνες (PICF / OfficeArt), υποσημειώσεις, κεφαλίδες, ενότητες ---------- */
function u32at(b, o) { return (b[o] | (b[o + 1] << 8) | (b[o + 2] << 16) | (b[o + 3] << 24)) >>> 0; }
function u16at(b, o) { return b[o] | (b[o + 1] << 8); }
const b64of = (u8) => { let s = ''; for (let i = 0; i < u8.length; i += 0x8000) s += String.fromCharCode(...u8.subarray(i, i + 0x8000)); return btoa(s); };
async function inflate(u8) { const ds = new DecompressionStream('deflate'); const out = await new Response(new Blob([u8]).stream().pipeThrough(ds)).arrayBuffer(); return new Uint8Array(out); }
/** Διαβάζει μια εγγραφή BLIP και επιστρέφει data URL. */
async function blipSrc(b, o) {
  const ver = u16at(b, o); const inst = ver >> 4; const type = u16at(b, o + 2); const len = u32at(b, o + 4); const body = o + 8; const two = inst & 1 ? 32 : 16;
  if (type === 0xf01a || type === 0xf01b || type === 0xf01c) {
    const mh = body + two; const cbSave = u32at(b, mh + 28); const comp = b[mh + 32]; let data = b.subarray(mh + 34, mh + 34 + cbSave);
    if (comp === 0) data = await inflate(data);
    if (type === 0xf01c) return null;
    const { metafileToSvg } = await import('./metafile.js'); const r = await metafileToSvg(data, type === 0xf01a ? 'emf' : 'wmf'); return r && r.src;
  }
  const data = b.subarray(body + two + 1, body + len);
  if (type === 0xf01d || type === 0xf02a) return 'data:image/jpeg;base64,' + b64of(data);
  if (type === 0xf01e) return 'data:image/png;base64,' + b64of(data);
  if (type === 0xf01f) { const dib = data; const size = 14 + dib.length; const hdrSize = u32at(dib, 0); const bpp = u16at(dib, 14); const clr = u32at(dib, 32) || (bpp <= 8 ? 1 << bpp : 0); const off = 14 + hdrSize + clr * 4; const f = new Uint8Array(size); f.set([0x42, 0x4d, size & 255, (size >> 8) & 255, (size >> 16) & 255, size >>> 24, 0, 0, 0, 0, off & 255, (off >> 8) & 255, 0, 0]); f.set(dib, 14); return 'data:image/bmp;base64,' + b64of(f); }
  return null;
}
/** Βρίσκει την πρώτη BLIP μέσα σε εγγραφές OfficeArt. */
function findBlip(b, o, end, wd) {
  while (o + 8 <= end) {
    const ver = u16at(b, o); const type = u16at(b, o + 2); const len = u32at(b, o + 4);
    if (type >= 0xf018 && type <= 0xf117) return { b, o };
    if (type === 0xf007) { if (len > 36) return { b, o: o + 8 + 36 }; const fo = u32at(b, o + 8 + 28); if (wd && fo < wd.length) return { b: wd, o: fo }; }
    if ((ver & 0xf) === 0xf) { const r = findBlip(b, o + 8, o + 8 + len, wd); if (r) return r; }
    o += 8 + len;
  }
  return null;
}
async function picture(X, off) {
  const d = X.data; if (!d || off + 68 > d.length) return '';
  const lcb = u32at(d, off); const cbHeader = u16at(d, off + 4); const mm = u16at(d, off + 6);
  const dxa = (u16at(d, off + 28) << 16) >> 16; const dya = (u16at(d, off + 30) << 16) >> 16; const mx = u16at(d, off + 32) || 1000; const my = u16at(d, off + 34) || 1000;
  const w = Math.round((dxa * mx) / 1000 / 15); const h = Math.round((dya * my) / 1000 / 15);
  let start = off + cbHeader; if (mm === 0x66) start += 1 + d[start];
  let src = null;
  if (mm === 0x64 || mm === 0x66) { const r = findBlip(d, start, off + lcb, X.wd); if (r) src = await blipSrc(r.b, r.o); }
  else { const { metafileToSvg } = await import('./metafile.js'); const r = await metafileToSvg(d.subarray(start, off + lcb), 'wmf'); src = r && r.src; }
  return src ? `<img src="${src}"${w > 0 ? ` width="${w}"` : ''}${h > 0 ? ` height="${h}"` : ''}>` : '';
}
/** Πλωτά σχήματα/εικόνες: PlcfSpaMom (θέση/μέγεθος) + OfficeArt (spid → pib → BLIP). */
function drawingInfo(X) {
  const { table, fcLcb } = X; const [fs, ls] = fcLcb(40); const [fd, ld] = fcLcb(50); if (!ls || !ld) return null;
  const n = (ls - 4) / 30; const spa = []; for (let i = 0; i < n; i++) { const cp = u32at(table, fs + i * 4); const o = fs + (n + 1) * 4 + i * 26; spa.push({ cp, spid: u32at(table, o), l: u32at(table, o + 4) | 0, t: u32at(table, o + 8) | 0, r: u32at(table, o + 12) | 0, b: u32at(table, o + 16) | 0 }); }
  // DggContainer: BStore (λίστα FBSE)
  const blips = []; let p = fd; const dggLen = u32at(table, p + 4); const dggEnd = p + 8 + dggLen;
  const scanB = (o, end) => { while (o + 8 <= end) { const ver = u16at(table, o); const type = u16at(table, o + 2); const len = u32at(table, o + 4); if (type === 0xf007) blips.push(o); else if ((ver & 0xf) === 0xf) scanB(o + 8, o + 8 + len); o += 8 + len; } };
  scanB(p + 8, dggEnd);
  // σχέδια: dgglbl + DgContainer
  const pibOf = new Map(); p = dggEnd;
  while (p < fd + ld) {
    const lbl = table[p]; p += 1; const len = u32at(table, p + 4); const end = p + 8 + len;
    const scan = (o, e) => { while (o + 8 <= e) { const ver = u16at(table, o); const type = u16at(table, o + 2); const l = u32at(table, o + 4); if (type === 0xf004) { let spid = null; let pib = null; let q = o + 8; while (q + 8 <= o + 8 + l) { const t2 = u16at(table, q + 2); const l2 = u32at(table, q + 4); if (t2 === 0xf00a) spid = u32at(table, q + 8); if (t2 === 0xf00b) { const cnt = u16at(table, q) >> 4; for (let k = 0; k < cnt; k++) { const op = u16at(table, q + 8 + k * 6); if ((op & 0x3fff) === 0x0104) pib = u32at(table, q + 8 + k * 6 + 2); } } q += 8 + l2; } if (spid != null && pib) pibOf.set(spid, pib); } if ((ver & 0xf) === 0xf) scan(o + 8, o + 8 + l); o += 8 + l; } };
    if (lbl === 0) scan(p + 8, end); p = end;
  }
  return { spa, blips, pibOf };
}
async function floating(X, art, cp) {
  if (!art) return ''; const s = art.spa.find((x) => x.cp === cp); if (!s) return '';
  const pib = art.pibOf.get(s.spid); if (!pib) return ''; const fo = art.blips[pib - 1]; if (fo == null) return '';
  const r = findBlip(X.table, fo, fo + 8 + u32at(X.table, fo + 4), X.wd); if (!r) return '';
  const src = await blipSrc(r.b, r.o); if (!src) return '';
  const w = Math.round((s.r - s.l) / 15); const h = Math.round((s.b - s.t) / 15);
  return `<img src="${src}"${w > 0 ? ` width="${w}"` : ''}${h > 0 ? ` height="${h}"` : ''}>`;
}
function cleanStory(t) {
  let out = ''; const st = []; let code = '';
  for (const ch of t) {
    if (ch === '\x13') { st.push({ code: '' }); continue; }
    if (ch === '\x14') { if (st.length) { const f = st[st.length - 1]; f.result = true; const c = f.code.trim().toUpperCase(); if (/^PAGE\b/.test(c)) { out += '{page}'; f.skip = true; } else if (/^(NUMPAGES|SECTIONPAGES)\b/.test(c)) { out += '{total}'; f.skip = true; } } continue; }
    if (ch === '\x15') { st.pop(); continue; }
    if (st.length) { const f = st[st.length - 1]; if (!f.result) { f.code += ch; continue; } if (f.skip) continue; }
    out += ch;
  }
  void code; return out.replace(/[\x01-\x08]/g, '');
}
function footnotes(X, fnAt) {
  const [fr, lr] = X.fcLcb(2); const [ft, lt] = X.fcLcb(3); if (!lr || !lt || !X.ccp.ftn) return;
  const n = (lr - 4) / 6; const t = X.table; const base = X.ccp.text;
  for (let i = 0; i < n; i++) {
    const cp = u32at(t, fr + i * 4); const a = u32at(t, ft + i * 4); const b = u32at(t, ft + (i + 1) * 4);
    const txt = cleanStory(X.all.slice(base + a, base + b)).replace(/^\s*/, '').replace(/[\r\x07]+/g, ' ').trim();
    fnAt.set(cp, txt);
  }
}
function sections(X, fmt, sectEnds) {
  const { table, wd, fcLcb, ccp } = X; const [fs, ls] = fcLcb(6); const page = {};
  if (ls) {
    const n = (ls - 4) / 16; const secs = [];
    for (let i = 0; i < n; i++) {
      const cpEnd = u32at(table, fs + (i + 1) * 4); const fcSepx = u32at(table, fs + (n + 1) * 4 + i * 12 + 2);
      const props = { bkc: 2, cpEnd };
      if (fcSepx !== 0xffffffff && fcSepx + 2 < wd.length) {
        const cb = u16at(wd, fcSepx); for (const [op, v] of sprms(wd, fcSepx + 2, fcSepx + 2 + cb)) {
          const val = v.length >= 2 ? u16at(v, 0) : v[0];
          if (op === 0x3009) props.bkc = v[0]; else if (op === 0xb01f) props.w = val; else if (op === 0xb020) props.h = val; else if (op === 0xb021) props.l = val; else if (op === 0xb022) props.r = val; else if (op === 0x9023) props.t = (val << 16) >> 16; else if (op === 0x9024) props.b = (val << 16) >> 16; else if (op === 0x301d) props.landscape = v[0] === 2; else if (op === 0x300a) props.titlePg = v[0] !== 0;
        }
      }
      secs.push(props);
    }
    const s0 = secs[0];
    if (s0) { if (s0.w) page.w = s0.w; if (s0.h) page.h = s0.h; page.landscape = !!s0.landscape; if (s0.t != null || s0.l != null) page.margins = { t: Math.abs(s0.t ?? 1440), b: Math.abs(s0.b ?? 1440), l: s0.l ?? 1800, r: s0.r ?? 1800 }; page.first = { firstDiff: !!s0.titlePg }; }
    // αλλαγή σελίδας στο τέλος κάθε ενότητας, αν η επόμενη δεν είναι «συνεχής»
    for (let i = 0; i < secs.length - 1; i++) { if (secs[i + 1].bkc === 0) continue; let k = secs[i].cpEnd - 1; while (k > 0 && X.text[k] !== '\r') k--; sectEnds.add(k); }
  }
  // κεφαλίδες / υποσέλιδα (πρώτη ενότητα)
  const [fh, lh] = fcLcb(11);
  if (lh && ccp.hdd) {
    const cnt = lh / 4; const cps = []; for (let i = 0; i < cnt; i++) cps.push(u32at(table, fh + i * 4)); const base = ccp.text + ccp.ftn;
    const story = (k) => { if (k + 1 >= cps.length) return null; const a = base + cps[k]; const b = base + cps[k + 1]; if (b <= a) return null; return { a, b, t: X.all.slice(a, b) }; };
    const toHF = (st) => {
      if (!st) return null; const text = cleanStory(st.t).replace(/[\r\x07]+$/, ''); if (!text.trim()) return null;
      const lines = text.split('\r'); const parts = lines.map((l) => l.split('\t'));
      let jc = ''; try { const endIdx = st.a + st.t.lastIndexOf('\r'); jc = fmt?.paraAt(X.fcs[endIdx])?.jc || ''; } catch { /* */ }
      const escT = (x) => x.replace(/[&<>]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c]));
      if (parts.some((p) => p.length >= 2)) { const L = []; const C = []; const R = []; for (const p0 of parts) { const p = p0.length > 3 ? p0.filter((x, i) => x.trim() || i === 0) : p0; if (p.length >= 3) { L.push(p[0]); C.push(p[1]); R.push(p.slice(2).join(' ')); } else if (p.length === 2) { L.push(p[0]); R.push(p[1]); } else L.push(p[0]); } return { left: L.filter(Boolean).map(escT).join('<br>'), center: C.filter(Boolean).map(escT).join('<br>'), right: R.filter(Boolean).map(escT).join('<br>') }; }
      const body = lines.map(escT).join('<br>');
      return jc === 'center' ? { left: '', center: body, right: '' } : jc === 'right' ? { left: '', right: body } : { left: body, right: '' };
    };
    const h = toHF(story(7)) || toHF(story(6)); const f = toHF(story(9)) || toHF(story(8));
    if (h) page.header = h; if (f) page.footer = f;
    if (page.first?.firstDiff) { const hf = { headerFirst: toHF(story(10)) || { left: '', right: '' }, footerFirst: toHF(story(11)) || { left: '', right: '' } }; page.first.hf = hf; }
  }
  return Object.keys(page).length ? page : null;
}
