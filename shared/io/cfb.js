// Εγγραφή αρχείων Compound File Binary [MS-CFB], κοινή για όλες τις εφαρμογές (vbaProject.bin, ActiveX, .xls, αρχεία με κωδικό).
/** CFB v3 με αποθήκες (και εμφωλευμένες)· οι ροές κάτω από 4096 B μπαίνουν στο mini stream (όπως ορίζει το MS-CFB). */
export function writeCfb(top, { tooBig = 'Το αρχείο είναι πολύ μεγάλο για τη μορφή Compound File (όριο περίπου 7 MB).' } = {}) {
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
  if (fatSecs > 109) throw new Error(tooBig); // χωρίς DIFAT: έως 109 τομείς FAT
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
