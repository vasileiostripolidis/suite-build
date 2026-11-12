// Διευθύνσεις κελιών: στήλες (A…XFD), αναφορές A1, περιοχές, κλειδιά αποθήκευσης.
export const MAX_ROWS = 1048576;
export const MAX_COLS = 16384;

/** Δείκτης στήλης (0-based) → γράμματα. */
export function colName(c) {
  let s = ''; c += 1;
  while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); }
  return s;
}
/** Γράμματα → δείκτης στήλης (0-based), ή -1. */
export function colIndex(s) {
  let n = 0; s = s.toUpperCase();
  for (let i = 0; i < s.length; i++) { const k = s.charCodeAt(i) - 64; if (k < 1 || k > 26) return -1; n = n * 26 + k; }
  return n - 1;
}
/** Κλειδί κελιού για αποθήκευση (γραμμή, στήλη 0-based). */
export const key = (r, c) => r * MAX_COLS + c;
export const keyRow = (k) => Math.floor(k / MAX_COLS);
export const keyCol = (k) => k % MAX_COLS;

/** «A1» (με προαιρετικά $) → {r, c, absR, absC} ή null. */
export function parseA1(s) {
  const m = /^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})$/.exec(s);
  if (!m) return null;
  const c = colIndex(m[2]); const r = +m[4] - 1;
  if (c < 0 || c >= MAX_COLS || r < 0 || r >= MAX_ROWS) return null;
  return { r, c, absC: !!m[1], absR: !!m[3] };
}
export function a1(r, c, absR = false, absC = false) { return `${absC ? '$' : ''}${colName(c)}${absR ? '$' : ''}${r + 1}`; }

/** Όνομα φύλλου όπως γράφεται σε τύπο (με εισαγωγικά αν χρειάζεται). */
export function quoteSheet(name) {
  return /^[A-Za-z_Ͱ-Ͽἀ-῿][\w.Ͱ-Ͽἀ-῿]*$/.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name) && !/^(R|C|RC)\d*$/i.test(name) ? name : `'${name.replace(/'/g, "''")}'`;
}
/** «A1:B5», «A:A», «1:3», «A1» → {r1,c1,r2,c2} ή null. */
export function parseRange(s) {
  const p = s.split(':');
  if (p.length === 1) { const a = parseA1(p[0]); return a && { r1: a.r, c1: a.c, r2: a.r, c2: a.c }; }
  if (p.length !== 2) return null;
  const a = parseA1(p[0]); const b = parseA1(p[1]);
  if (a && b) return norm({ r1: a.r, c1: a.c, r2: b.r, c2: b.c });
  const ca = /^\$?([A-Za-z]{1,3})$/.exec(p[0]); const cb = /^\$?([A-Za-z]{1,3})$/.exec(p[1]);
  if (ca && cb) return norm({ r1: 0, c1: colIndex(ca[1]), r2: MAX_ROWS - 1, c2: colIndex(cb[1]) });
  const ra = /^\$?(\d+)$/.exec(p[0]); const rb = /^\$?(\d+)$/.exec(p[1]);
  if (ra && rb) return norm({ r1: +ra[1] - 1, c1: 0, r2: +rb[1] - 1, c2: MAX_COLS - 1 });
  return null;
}
export function norm(g) { return { r1: Math.min(g.r1, g.r2), c1: Math.min(g.c1, g.c2), r2: Math.max(g.r1, g.r2), c2: Math.max(g.c1, g.c2) }; }
export function rangeA1(g) {
  if (g.r1 === 0 && g.r2 === MAX_ROWS - 1) return `${colName(g.c1)}:${colName(g.c2)}`;
  if (g.c1 === 0 && g.c2 === MAX_COLS - 1) return `${g.r1 + 1}:${g.r2 + 1}`;
  return g.r1 === g.r2 && g.c1 === g.c2 ? a1(g.r1, g.c1) : `${a1(g.r1, g.c1)}:${a1(g.r2, g.c2)}`;
}
export const inRange = (g, r, c) => r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2;
