// Τιμές του υπολογιστικού πυρήνα: αριθμοί, κείμενα, λογικές τιμές, κενό (null), σφάλματα, πίνακες (2Δ) και αναφορές.
export class XErr {
  constructor(code) { this.code = code; }
  toString() { return this.code; }
}
const E = (c) => Object.freeze(new XErr(c));
export const ERR = {
  NULL: E('#NULL!'), DIV0: E('#DIV/0!'), VALUE: E('#VALUE!'), REF: E('#REF!'), NAME: E('#NAME?'), NUM: E('#NUM!'), NA: E('#N/A'),
  GETTING: E('#GETTING_DATA'), SPILL: E('#SPILL!'), CALC: E('#CALC!'), CIRC: E('#CIRC!'), BUSY: E('#BUSY!'),
};
export const ERR_BY_CODE = Object.fromEntries(Object.values(ERR).map((e) => [e.code, e]));
export const isErr = (v) => v instanceof XErr;

/** Πίνακας τιμών (dynamic array): rows × cols. */
export class XArray {
  constructor(data) { this.data = data; this.rows = data.length; this.cols = data[0]?.length || 0; }
  get(r, c) { return this.data[r]?.[c] ?? null; }
  static from2D(d) { return new XArray(d); }
  map(fn) { return new XArray(this.data.map((row, r) => row.map((v, c) => fn(v, r, c)))); }
}
export const isArr = (v) => v instanceof XArray;

/** Αναφορά σε περιοχή (χωρίς τιμές· φορτώνονται όταν χρειαστούν). */
export class XRef {
  constructor(sheet, r1, c1, r2 = r1, c2 = c1) { this.sheet = sheet; this.r1 = r1; this.c1 = c1; this.r2 = r2; this.c2 = c2; }
  get rows() { return this.r2 - this.r1 + 1; }
  get cols() { return this.c2 - this.c1 + 1; }
  get single() { return this.r1 === this.r2 && this.c1 === this.c2; }
}
export const isRef = (v) => v instanceof XRef;
/** Ένωση περιοχών (A1:B2,C3). */
export class XUnion { constructor(refs) { this.refs = refs; } }

/** Λάμδα (LAMBDA). */
export class XLambda { constructor(params, body, scope) { this.params = params; this.body = body; this.scope = scope; } }

/* ---------- μετατροπές όπως στο Excel ---------- */
export function toNumber(v) {
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (v == null || v === '') return 0;
  if (isErr(v)) return v;
  if (typeof v === 'string') { const n = parseNumberText(v); return n == null ? ERR.VALUE : n; }
  return ERR.VALUE;
}
/** Κείμενο → αριθμός (όπως το Excel: 1,234.5 · 50% · 1e3 · ημερομηνίες ISO). */
export function parseNumberText(s) {
  const t = s.trim(); if (!t) return null;
  let m = /^([+-]?)(\d{1,3}(?:,\d{3})+|\d*)(\.\d*)?(?:[eE]([+-]?\d+))?(%?)$/.exec(t);
  if (m && (m[2] || m[3]) && m[3] !== '.') { let n = +(m[1] + m[2].replace(/,/g, '') + (m[3] || '') + (m[4] ? 'e' + m[4] : '')); if (m[5]) n /= 100; return Number.isFinite(n) ? n : null; }
  m = /^([+-]?)[$€£](\d[\d,]*(?:\.\d+)?)$/.exec(t); if (m) return +(m[1] + m[2].replace(/,/g, ''));
  m = /^(\d{4})-(\d{1,2})-(\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?$/.exec(t);
  if (m) return dateSerial(+m[1], +m[2], +m[3]) + timeFrac(+(m[4] || 0), +(m[5] || 0), +(m[6] || 0));
  m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(t); if (m) return dateSerial(+m[3], +m[1], +m[2]);
  m = /^(\d{1,2}):(\d{2})(?::(\d{2}(?:\.\d+)?))?\s*(AM|PM)?$/i.exec(t);
  if (m) { let h = +m[1]; if (m[4]) { h %= 12; if (/pm/i.test(m[4])) h += 12; } return timeFrac(h, +m[2], +(m[3] || 0)); }
  if (/^true$/i.test(t) || /^false$/i.test(t)) return null;
  return null;
}
export function toText(v) {
  if (v == null) return '';
  if (typeof v === 'string') return v;
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (typeof v === 'number') return numberToText(v);
  if (isErr(v)) return v;
  return String(v);
}
/** Αριθμός → κείμενο «General» (έως 15 σημαντικά ψηφία, όπως το Excel). */
export function numberToText(n) {
  if (!Number.isFinite(n)) return '#NUM!';
  if (n === 0) return '0';
  const a = Math.abs(n);
  if (a >= 1e21 || a < 1e-9) { const s = n.toExponential(14).replace(/\.?0+e/, 'e'); return s.replace(/e([+-])(\d)$/, 'E$10$2').replace('e', 'E'); }
  let s = String(+n.toPrecision(15));
  if (/e/.test(s)) s = n.toFixed(20).replace(/\.?0+$/, '');
  return s;
}
export function toBool(v) {
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v !== 0;
  if (v == null) return false;
  if (isErr(v)) return v;
  if (typeof v === 'string') { if (/^true$/i.test(v)) return true; if (/^false$/i.test(v)) return false; return ERR.VALUE; }
  return ERR.VALUE;
}

/* ---------- ημερομηνίες (σύστημα 1900 του Excel, με το «29/2/1900») ---------- */
const EPOCH = Date.UTC(1899, 11, 30);
export function dateSerial(y, m, d) {
  if (y < 1900) y += 1900;
  const t = Date.UTC(y, m - 1, d); let s = Math.round((t - EPOCH) / 86400000);
  if (s < 61) s -= 1; // το Excel θεωρεί υπαρκτή την 29/2/1900
  if (s === 0 && y === 1900 && m === 1 && d === 0) return 0;
  return s;
}
export const timeFrac = (h, mi, s) => (h * 3600 + mi * 60 + s) / 86400;
/** Σειριακός αριθμός → {y,m,d,h,mi,s,ms,dow}. */
export function fromSerial(n) {
  let whole = Math.floor(n); let frac = n - whole;
  let ms = Math.round(frac * 86400000); if (ms >= 86400000) { whole += 1; ms -= 86400000; }
  if (whole === 60) return { y: 1900, m: 2, d: 29, ...hms(ms), dow: 3 };
  if (whole === 0) return { y: 1900, m: 1, d: 0, ...hms(ms), dow: 6 };
  const adj = whole < 60 ? whole + 1 : whole;
  const dt = new Date(EPOCH + adj * 86400000);
  return { y: dt.getUTCFullYear(), m: dt.getUTCMonth() + 1, d: dt.getUTCDate(), ...hms(ms), dow: dt.getUTCDay() };
}
function hms(ms) { const s = Math.floor(ms / 1000); return { h: Math.floor(s / 3600), mi: Math.floor((s % 3600) / 60), s: s % 60, ms: ms % 1000 }; }
export function nowSerial(date = new Date()) { return dateSerial(date.getFullYear(), date.getMonth() + 1, date.getDate()) + timeFrac(date.getHours(), date.getMinutes(), date.getSeconds() + date.getMilliseconds() / 1000); }

/** Σύγκριση όπως στο Excel (για =, <, ταξινόμηση): αριθμοί < κείμενα < λογικές· κείμενα χωρίς διάκριση πεζών. */
export function compare(a, b) {
  const rank = (v) => (v == null ? 0 : typeof v === 'number' ? 1 : typeof v === 'string' ? 2 : typeof v === 'boolean' ? 3 : 4);
  if (a == null && b != null) a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0;
  if (b == null && a != null) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0;
  const ra = rank(a); const rb = rank(b);
  if (ra !== rb) return ra - rb;
  if (typeof a === 'string') { const x = a.toLowerCase(); const y = b.toLowerCase(); return x < y ? -1 : x > y ? 1 : 0; }
  if (typeof a === 'boolean') return (a ? 1 : 0) - (b ? 1 : 0);
  return a < b ? -1 : a > b ? 1 : 0;
}

/** Παράλειψη ορίσματος: =F(1,,3). */
export const MISSING = Object.freeze({ missing: true, toString: () => '' });
