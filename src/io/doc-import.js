// Ανάγνωση παλιών αρχείων Word 97–2003 (.doc). Εξάγει κείμενο, παραγράφους και πίνακες (χωρίς μορφοποίηση).
// Υλοποίηση των ανοιχτών προδιαγραφών [MS-CFB] και [MS-DOC].

function readCFB(buf) {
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

  return (name) => {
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
  const ccpText = dv.getInt32(lwOff + 12, true);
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
  let text = '';
  for (let i = 0; i < n && text.length < ccpText; i++) {
    const pcd = p + (n + 1) * 4 + i * 8;
    let fc = tdv.getUint32(pcd + 2, true);
    const compressed = (fc & 0x40000000) !== 0;
    fc &= 0x3fffffff;
    const len = cps[i + 1] - cps[i];
    if (compressed) {
      const start = fc / 2;
      for (let k = 0; k < len; k++) { const b = wd[start + k]; text += CP1252[b] || String.fromCharCode(b); }
    } else {
      for (let k = 0; k < len; k++) text += String.fromCharCode(dv.getUint16(fc + k * 2, true));
    }
  }
  return text.slice(0, ccpText);
}

const esc = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

export function docToHtml(arrayBuffer) {
  let t = extractText(arrayBuffer);
  // πεδία: κρατάμε μόνο το αποτέλεσμα (ανάμεσα σε \x14 και \x15)
  for (let g = 0; g < 50 && /\x13/.test(t); g++) t = t.replace(/\x13[^\x13\x14\x15]*(?:\x14([^\x13\x15]*))?\x15/g, (_, r) => r || '');
  t = t.replace(/[\x01\x02\x05\x08]/g, '').replace(/\x1e/g, '‑').replace(/\x1f/g, '');
  const out = [];
  let buf = ''; let row = []; let rows = []; let lastWasCell = false;
  const para = (s) => s.split('\x0c').map((x, i) => (i ? '<div class="page-break"></div>' : '') + `<p>${esc(x).replace(/\x0b/g, '<br>').replace(/\t/g, '&emsp;')}</p>`).join('');
  const flushTable = () => {
    if (rows.length) {
      out.push('<table><tbody>' + rows.map((r) => '<tr>' + r.map((c) => `<td><p>${esc(c).replace(/\x0b/g, '<br>')}</p></td>`).join('') + '</tr>').join('') + '</tbody></table>');
      rows = [];
    }
  };
  for (const ch of t) {
    if (ch === '\x07') {
      if (lastWasCell && buf === '') { rows.push(row); row = []; lastWasCell = false; continue; }
      row.push(buf); buf = ''; lastWasCell = true;
    } else if (ch === '\r') {
      if (row.length || (lastWasCell && rows.length && false)) { buf += '\x0b'; continue; }
      lastWasCell = false;
      flushTable();
      out.push(para(buf)); buf = '';
    } else {
      if (lastWasCell && !row.length && rows.length && ch !== '\x07') { /* συνέχεια πίνακα */ }
      buf += ch;
    }
  }
  if (row.length) rows.push(row);
  flushTable();
  if (buf) out.push(para(buf));
  return out.join('');
}
