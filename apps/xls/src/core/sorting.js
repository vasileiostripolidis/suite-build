// Ταξινόμηση και φιλτράρισμα δεδομένων (χωρίς DOM· οι αλλαγές περνούν από το Doc για αναίρεση).
import { key, MAX_COLS } from '../engine/address.js';
import { isErr, numberToText } from '../engine/values.js';
import { offsetRefs } from '../engine/refedit.js';
import { styleIndexAt } from './styles.js';

const coll = new Intl.Collator('el', { sensitivity: 'base', numeric: false });
const collCase = new Intl.Collator('el', { sensitivity: 'case', caseFirst: 'lower' });
const rank = (v) => (typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : typeof v === 'boolean' ? 2 : isErr(v) ? 3 : 4);
/** Σύγκριση όπως η ταξινόμηση του Excel: αριθμοί < κείμενο < λογικές < σφάλματα. Τα κενά δεν περνούν από εδώ. */
export function compareValues(a, b, caseSensitive = false) {
  const ra = rank(a); const rb = rank(b); if (ra !== rb) return ra - rb;
  if (ra === 0) return a - b;
  if (ra === 1) return (caseSensitive ? collCase : coll).compare(a, b);
  if (ra === 2) return (a ? 1 : 0) - (b ? 1 : 0);
  return 0;
}
const blank = (v) => v == null || v === '';

/**
 * Ταξινόμηση περιοχής. keys: [{ index (στήλη ή γραμμή, απόλυτη), desc, by: 'value'|'fill'|'font', color, list:[...] }]
 * opts: { header, caseSensitive, byCols (αριστερά→δεξιά) }. Οι τύποι μετακινούνται όπως στην αντιγραφή (σχετικές αναφορές).
 */
export function sortRange(doc, wb, si, g, keys, opts = {}) {
  const sh = wb.sheets[si]; const byCols = !!opts.byCols;
  const start = (byCols ? g.c1 : g.r1) + (opts.header ? 1 : 0); const end = byCols ? g.c2 : g.r2;
  if (end <= start) return false;
  const a1 = byCols ? g.r1 : g.c1; const a2 = byCols ? g.r2 : g.c2; // κάθετη διάσταση (τα κελιά κάθε «εγγραφής»)
  const at = (line, x) => (byCols ? [x, line] : [line, x]);
  const lines = [];
  for (let i = start; i <= end; i++) {
    const vals = keys.map((k) => {
      const [r, c] = at(i, k.index);
      if (k.by === 'fill' || k.by === 'font') { const st = wb.styles[styleIndexAt(sh, r, c)] || {}; const col = k.by === 'fill' ? st.fill?.color : st.font?.color; return (col || '').toLowerCase() === (k.color || '').toLowerCase() ? 0 : 1; }
      return wb.getValue(si, r, c);
    });
    lines.push({ i, vals });
  }
  const cmp = (x, y) => {
    for (let n = 0; n < keys.length; n++) {
      const k = keys[n]; const a = x.vals[n]; const b = y.vals[n];
      if (k.by === 'fill' || k.by === 'font') { if (a !== b) return k.desc ? b - a : a - b; continue; }
      const ba = blank(a); const bb = blank(b); if (ba || bb) { if (ba && bb) continue; return ba ? 1 : -1; } // τα κενά πάντα στο τέλος
      let d;
      if (k.list?.length) { const ia = k.list.findIndex((t) => String(t).toLowerCase() === String(a).toLowerCase()); const ib = k.list.findIndex((t) => String(t).toLowerCase() === String(b).toLowerCase()); d = (ia < 0 ? 1e9 : ia) - (ib < 0 ? 1e9 : ib) || (ia < 0 && ib < 0 ? compareValues(a, b, opts.caseSensitive) : 0); }
      else d = compareValues(a, b, opts.caseSensitive);
      if (d) return k.desc ? -d : d;
    }
    return x.i - y.i; // σταθερή ταξινόμηση
  };
  const sorted = [...lines].sort(cmp);
  if (sorted.every((l, n) => l.i === lines[n].i)) return true;
  // στιγμιότυπο όλων των κελιών των εγγραφών και επανεγγραφή στη νέα θέση
  const snap = new Map();
  for (const l of lines) { const row = []; for (let x = a1; x <= a2; x++) { const [r, c] = at(l.i, x); const cell = sh.cells.get(key(r, c)); row.push(cell ? { v: cell.v, f: cell.f, s: cell.s, q: cell.q } : null); } snap.set(l.i, row); }
  // ύψη γραμμών / πλάτη στηλών ακολουθούν (όχι οι κρυφές από φίλτρο)
  const lineMap = byCols ? sh.cols : sh.rows; const lineSnap = new Map(lines.map((l) => [l.i, lineMap.get(l.i) ? { ...lineMap.get(l.i) } : null]));
  doc.change('Ταξινόμηση', () => {
    sorted.forEach((l, n) => {
      const dest = start + n; if (dest === l.i) return; const row = snap.get(l.i);
      for (let x = a1; x <= a2; x++) {
        const d = row[x - a1]; const [r, c] = at(dest, x);
        if (!d) { doc.put(si, r, c, null); continue; }
        const nd = { ...d }; if (nd.f != null) nd.f = byCols ? offsetRefs(nd.f, 0, dest - l.i) : offsetRefs(nd.f, dest - l.i, 0);
        doc.put(si, r, c, nd);
      }
      const ls = lineSnap.get(l.i); const keep = { hidden: lineMap.get(dest)?.hidden, filtered: lineMap.get(dest)?.filtered };
      doc.setLine(si, byCols ? 'col' : 'row', dest, { h: undefined, w: undefined, s: undefined, ...(ls ? { h: ls.h, w: ls.w, s: ls.s } : { h: null, w: null, s: null }), ...keep });
    });
  });
  return true;
}

/* ======================= Φίλτρα ======================= */
/** Κείμενο τιμής όπως εμφανίζεται στη λίστα του φίλτρου. */
export function filterText(wb, si, r, c, fmt) {
  const v = wb.getValue(si, r, c); if (v == null || v === '') return '';
  if (typeof v === 'number') return fmt ? fmt(v, r, c) : numberToText(v);
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (isErr(v)) return v.code; return String(v);
}
const wild = (p) => new RegExp('^' + String(p).replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/~\*/g, '\u0001').replace(/~\?/g, '\u0002').replace(/\*/g, '[\\s\\S]*').replace(/\?/g, '[\\s\\S]').replace(/\u0001/g, '\\*').replace(/\u0002/g, '\\?') + '$', 'i');
/** Συνθήκη προσαρμοσμένου φίλτρου: op ∈ equal, notEqual, greaterThan, greaterThanOrEqual, lessThan, lessThanOrEqual, beginsWith, endsWith, contains, notContains */
export function testCond(v, text, cond) {
  const val = cond.val ?? ''; const num = typeof val === 'number' ? val : val !== '' && Number.isFinite(Number(val)) ? Number(val) : null;
  const t = text.toLowerCase(); const q = String(val).toLowerCase();
  switch (cond.op) {
    case 'equal': return num != null && typeof v === 'number' ? v === num : wild(val).test(text);
    case 'notEqual': return !(num != null && typeof v === 'number' ? v === num : wild(val).test(text));
    case 'greaterThan': return num != null ? typeof v === 'number' && v > num : t > q;
    case 'greaterThanOrEqual': return num != null ? typeof v === 'number' && v >= num : t >= q;
    case 'lessThan': return num != null ? typeof v === 'number' && v < num : text !== '' && t < q;
    case 'lessThanOrEqual': return num != null ? typeof v === 'number' && v <= num : text !== '' && t <= q;
    case 'beginsWith': return t.startsWith(q); case 'endsWith': return t.endsWith(q);
    case 'contains': return t.includes(q); case 'notContains': return !t.includes(q);
  }
  return true;
}
/**
 * Εφαρμογή αυτόματου φίλτρου: κρύβει τις γραμμές που δεν ταιριάζουν (σημαία filtered) και επανεμφανίζει τις υπόλοιπες.
 * af: { r1,c1,r2,c2, cols: { [στήλη-απόλυτη]: κριτήριο } }
 * κριτήριο: { values: [κείμενα] } | { custom: { and, conds:[{op,val}] } } | { top10: { top, percent, val } } | { dynamic: 'aboveAverage'|'belowAverage' } | { color: { fill|font: '#rrggbb' } }
 */
export function applyFilter(doc, wb, si, af, fmt) {
  const sh = wb.sheets[si];
  const crit = Object.entries(af.cols || {}).filter(([, c]) => c && Object.keys(c).length);
  // προϋπολογισμοί (πρώτα 10, μέσος όρος)
  const pre = new Map();
  for (const [c, k] of crit) {
    if (k.top10 || k.dynamic) { const nums = []; for (let r = af.r1 + 1; r <= af.r2; r++) { const v = wb.getValue(si, r, +c); if (typeof v === 'number') nums.push(v); } nums.sort((a, b) => a - b);
      if (k.top10) { let n = k.top10.percent ? Math.floor((nums.length * k.top10.val) / 100) : k.top10.val; n = Math.max(1, Math.min(nums.length, n)); pre.set(c, k.top10.top !== false ? nums[nums.length - n] : nums[n - 1]); }
      else pre.set(c, nums.reduce((s, x) => s + x, 0) / (nums.length || 1)); }
  }
  const pass = (r) => crit.every(([c, k]) => {
    const v = wb.getValue(si, r, +c); const text = filterText(wb, si, r, +c, fmt);
    if (k.values) return k.values.includes(text);
    if (k.custom) { const res = k.custom.conds.filter((x) => x && x.op).map((x) => testCond(v, text, x)); return !res.length ? true : k.custom.and ? res.every(Boolean) : res.some(Boolean); }
    if (k.top10) return typeof v === 'number' && (k.top10.top !== false ? v >= pre.get(c) : v <= pre.get(c));
    if (k.dynamic) return typeof v === 'number' && (k.dynamic === 'aboveAverage' ? v > pre.get(c) : v < pre.get(c));
    if (k.color) { const st = wb.styles[styleIndexAt(sh, r, +c)] || {}; return k.color.fill != null ? (st.fill?.color || '').toLowerCase() === k.color.fill.toLowerCase() : (st.font?.color || '#000000').toLowerCase() === k.color.font.toLowerCase(); }
    return true;
  });
  let shown = 0; let total = 0;
  for (let r = af.r1 + 1; r <= af.r2; r++) {
    total++; const ok = pass(r); const cur = sh.rows.get(r) || {};
    if (ok) { shown++; if (cur.filtered) doc.setLine(si, 'row', r, { hidden: null, filtered: null }); }
    else if (!cur.hidden || !cur.filtered) doc.setLine(si, 'row', r, { hidden: true, filtered: true });
  }
  return { shown, total };
}
/** Αφαίρεση φίλτρου: επανεμφάνιση των γραμμών που είχε κρύψει. */
export function unfilterRows(doc, wb, si, r1 = 0, r2 = Infinity) {
  const sh = wb.sheets[si]; for (const [r, o] of [...sh.rows]) if (o.filtered && r >= r1 && r <= r2) doc.setLine(si, 'row', r, { hidden: null, filtered: null });
}

/** Κατάργηση διπλοτύπων: κρατά την πρώτη εμφάνιση κάθε συνδυασμού στις στήλες cols. Επιστρέφει { removed, kept }. */
export function removeDuplicates(doc, wb, si, g, cols, header) {
  const sh = wb.sheets[si]; const seen = new Set(); const keep = []; const start = g.r1 + (header ? 1 : 0);
  const norm = (v) => (v == null ? '' : typeof v === 'string' ? 's' + v.toLowerCase() : typeof v === 'number' ? 'n' + v : String(v));
  for (let r = start; r <= g.r2; r++) { const k = cols.map((c) => norm(wb.getValue(si, r, c))).join('\u0001'); if (seen.has(k)) continue; seen.add(k); keep.push(r); }
  const removed = g.r2 - start + 1 - keep.length; if (!removed) return { removed: 0, kept: keep.length };
  const snap = keep.map((r) => { const row = []; for (let c = g.c1; c <= g.c2; c++) { const x = sh.cells.get(key(r, c)); row.push(x ? { v: x.v, f: x.f, s: x.s, q: x.q } : null); } return { r, row }; });
  doc.change('Κατάργηση διπλοτύπων', () => {
    snap.forEach(({ r, row }, n) => { const dest = start + n; if (dest === r) return; row.forEach((d, i) => { const nd = d && d.f != null ? { ...d, f: offsetRefs(d.f, dest - r, 0) } : d; doc.put(si, dest, g.c1 + i, nd); }); });
    for (let r = start + keep.length; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) { const x = sh.cells.get(key(r, c)); doc.put(si, r, c, x?.s ? { v: null, s: x.s } : null); }
  });
  return { removed, kept: keep.length };
}
export { MAX_COLS };
