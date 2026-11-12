// CSV / TSV: ανίχνευση κωδικοποίησης (UTF-8, UTF-16, Windows-1253 για παλιά ελληνικά αρχεία), διαχωριστικού και
// ελληνικής/αγγλικής μορφής αριθμών. Εξαγωγή όπως το Excel: οι τιμές όπως εμφανίζονται.
import { Workbook } from '../engine/workbook.js';
import { parseNumberText, dateSerial, isErr } from '../engine/values.js';
import { format } from '../engine/numfmt.js';
import { intern } from '../core/styles.js';

/** bytes → κείμενο, με ανίχνευση κωδικοποίησης. */
export function decodeText(bytes) {
  const b = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  if (b[0] === 0xef && b[1] === 0xbb && b[2] === 0xbf) return { text: new TextDecoder('utf-8').decode(b.subarray(3)), encoding: 'UTF-8 (BOM)' };
  if (b[0] === 0xff && b[1] === 0xfe) return { text: new TextDecoder('utf-16le').decode(b.subarray(2)), encoding: 'UTF-16' };
  if (b[0] === 0xfe && b[1] === 0xff) return { text: new TextDecoder('utf-16be').decode(b.subarray(2)), encoding: 'UTF-16BE' };
  try { return { text: new TextDecoder('utf-8', { fatal: true }).decode(b), encoding: 'UTF-8' }; } catch { /* όχι UTF-8 */ }
  // παλιά αρχεία Excel/Windows στα ελληνικά
  try { return { text: new TextDecoder('windows-1253').decode(b), encoding: 'Windows-1253 (Ελληνικά)' }; } catch { return { text: new TextDecoder('latin1').decode(b), encoding: 'Latin-1' }; }
}
/** Ανάλυση CSV με δεδομένο διαχωριστικό (εισαγωγικά, νέες γραμμές μέσα σε πεδία). */
export function parseCSV(text, sep) {
  const rows = []; let row = []; let cur = ''; let q = false; let quoted = false; const L = text.length;
  for (let i = 0; i < L; i++) {
    const ch = text[i];
    if (q) { if (ch === '"') { if (text[i + 1] === '"') { cur += '"'; i++; } else q = false; } else cur += ch; continue; }
    if (ch === '"' && cur === '') { q = true; quoted = true; continue; }
    if (ch === sep) { row.push(quoted ? { q: cur } : cur); cur = ''; quoted = false; continue; }
    if (ch === '\r') { if (text[i + 1] === '\n') i++; row.push(quoted ? { q: cur } : cur); rows.push(row); row = []; cur = ''; quoted = false; continue; }
    if (ch === '\n') { row.push(quoted ? { q: cur } : cur); rows.push(row); row = []; cur = ''; quoted = false; continue; }
    cur += ch;
  }
  if (cur !== '' || row.length || quoted) { row.push(quoted ? { q: cur } : cur); rows.push(row); }
  return rows;
}
/** Ποιο διαχωριστικό ταιριάζει καλύτερα (σταθερό πλήθος πεδίων σε πολλές γραμμές). */
export function detectSeparator(text) {
  const sample = text.slice(0, 20000); const cands = ['\t', ';', ',', '|'];
  let best = ','; let bestScore = -1;
  for (const s of cands) {
    const rows = parseCSV(sample, s).slice(0, 50).filter((r) => r.length > 0); if (!rows.length) continue;
    const counts = rows.map((r) => r.length); const mode = counts.sort((a, b) => counts.filter((x) => x === a).length - counts.filter((x) => x === b).length).pop();
    if (mode < 2) continue; const consistent = rows.filter((r) => r.length === mode).length / rows.length; const score = consistent * 10 + Math.min(mode, 20) / 20;
    if (score > bestScore) { bestScore = score; best = s; }
  }
  return best;
}
/** Ελληνική μορφή αριθμών; (1.234,56 / 3,5) — εκτιμάται από τα ίδια τα δεδομένα. */
export function detectDecimalComma(rows, sep) {
  if (sep === ',') return false;
  let comma = 0; let dot = 0;
  for (const r of rows.slice(0, 200)) for (const v of r) { if (typeof v !== 'string') continue; const t = v.trim(); if (/^[-+]?\d{1,3}(\.\d{3})+(,\d+)?$/.test(t) || /^[-+]?\d+,\d+$/.test(t)) comma++; else if (/^[-+]?\d{1,3}(,\d{3})+(\.\d+)?$/.test(t) || /^[-+]?\d+\.\d+$/.test(t)) dot++; }
  return comma > dot;
}
/** Τιμή κειμένου → αριθμός/ημερομηνία/λογική ή κείμενο. */
export function convertField(s, { decimalComma, dayFirst = true }) {
  const t = s.trim(); if (t === '') return { v: null };
  if (decimalComma && /^[-+]?(\d{1,3}(\.\d{3})+|\d+)(,\d+)?%?$/.test(t)) { const pct = t.endsWith('%'); const n = +t.replace(/%$/, '').replace(/\./g, '').replace(',', '.'); return { v: pct ? n / 100 : n, fmt: pct ? '0%' : null }; }
  // ημερομηνίες d/m/yyyy (ελληνικά) ή m/d/yyyy
  let m = /^(\d{1,2})[/.-](\d{1,2})[/.-](\d{4}|\d{2})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/.exec(t);
  if (m) { let [d, mo] = dayFirst ? [+m[1], +m[2]] : [+m[2], +m[1]]; if (mo > 12 && d <= 12) [d, mo] = [mo, d]; let y = +m[3]; if (y < 100) y += y < 30 ? 2000 : 1900; if (mo >= 1 && mo <= 12 && d >= 1 && d <= 31) { const time = m[4] ? (+m[4] * 3600 + +m[5] * 60 + +(m[6] || 0)) / 86400 : 0; return { v: dateSerial(y, mo, d) + time, fmt: m[4] ? 'd/m/yyyy h:mm' : 'd/m/yyyy' }; } }
  if (!decimalComma || !/,/.test(t)) { const n = parseNumberText(t); if (n != null) return { v: n, fmt: /%$/.test(t) ? '0%' : /^\d{4}-\d\d-\d\d/.test(t) ? (t.length > 10 ? 'yyyy-mm-dd hh:mm' : 'yyyy-mm-dd') : null }; }
  if (/^(true|false|αληθές|ψευδές)$/i.test(t)) return { v: /^(true|αληθές)$/i.test(t) };
  return { v: s };
}
/** CSV/TSV bytes → βιβλίο. opts: { sep, encoding, decimalComma, name } */
export function readCSV(bytes, opts = {}) {
  const { text, encoding } = opts.text != null ? { text: opts.text, encoding: 'UTF-8' } : decodeText(bytes);
  const sep = opts.sep || detectSeparator(text); const rows = parseCSV(text, sep);
  const decimalComma = opts.decimalComma ?? detectDecimalComma(rows, sep);
  const wb = new Workbook(); wb.addSheet(opts.name || 'Φύλλο1'); const sh = wb.sheets[0]; const fmtIdx = new Map();
  wb.transact(() => rows.forEach((row, r) => row.forEach((f, c) => {
    if (typeof f === 'object') { if (f.q !== '') sh.cells.set(r * 16384 + c, { v: f.q, f: null }); return; } // σε εισαγωγικά: κείμενο όπως είναι
    const { v, fmt } = convertField(f, { decimalComma });
    if (v == null) return; const cell = { v, f: null };
    if (fmt) { if (!fmtIdx.has(fmt)) fmtIdx.set(fmt, intern(wb, { numFmt: fmt })); cell.s = fmtIdx.get(fmt); }
    // τύποι σε CSV (=A1+B1) μένουν κείμενο για ασφάλεια
    sh.cells.set(r * 16384 + c, cell);
  })));
  // ανάλογα πλάτη στηλών για να διαβάζεται αμέσως
  const widths = new Map(); for (const row of rows.slice(0, 300)) row.forEach((f, c) => { const t = typeof f === 'object' ? f.q : f; widths.set(c, Math.max(widths.get(c) || 0, Math.min(60, String(t).length))); });
  for (const [c, n] of widths) if (n > 9) sh.cols.set(c, { w: Math.round(n * 7 + 10) });
  wb.reindexAll(); wb.recalcAll();
  return { wb, info: { encoding, sep, decimalComma, rows: rows.length } };
}
/** Φύλλο → CSV/TSV. sep: ',' ';' '\t'. bom: true για να το αναγνωρίζει σωστά το Excel. Οι τιμές όπως εμφανίζονται. */
export function writeCSV(wb, si, { sep = ',', bom = true, decimalComma = false, displayed = true } = {}) {
  const sh = wb.sheets[si]; const u = sh.usedRange(); if (!u) return new Uint8Array(bom ? [0xef, 0xbb, 0xbf] : []);
  const lines = [];
  for (let r = 0; r <= u.r2; r++) {
    const row = [];
    for (let c = 0; c <= u.c2; c++) {
      const v = wb.getValue(si, r, c); let t = '';
      if (v == null) t = ''; else if (isErr(v)) t = v.code; else if (typeof v === 'boolean') t = v ? 'TRUE' : 'FALSE';
      else if (typeof v === 'number') { const cell = sh.cells.get(r * 16384 + c); const fmt = wb.styles[cell?.s || 0]?.numFmt; t = displayed && fmt ? format(v, fmt, { width: 255 }).text : String(+v.toPrecision(15)); if (decimalComma) t = swapSeparators(t); }
      else t = String(v);
      if (t.includes(sep) || /["\r\n]/.test(t) || /^\s|\s$/.test(t)) t = '"' + t.replace(/"/g, '""') + '"';
      row.push(t);
    }
    lines.push(row.join(sep));
  }
  const body = new TextEncoder().encode(lines.join('\r\n') + '\r\n');
  if (!bom) return body; const out = new Uint8Array(body.length + 3); out.set([0xef, 0xbb, 0xbf]); out.set(body, 3); return out;
}
const swapSeparators = (t) => t.replace(/[.,]/g, (c) => (c === '.' ? ',' : '.'));
