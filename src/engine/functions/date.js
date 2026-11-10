// Συναρτήσεις ημερομηνίας και ώρας (σύστημα 1900 του Excel).
import { ERR, isErr, MISSING, num, int, str, scalar, flat, nums } from './util.js';
import { dateSerial, fromSerial, nowSerial, timeFrac, parseNumberText } from '../values.js';
import { parseValue } from './text.js';

export default function (ev) {
  const d = ev.def.bind(ev);
  const cat = 'date';
  const L = { lift: true, cat };
  /** Τιμή ημερομηνίας από όρισμα (αριθμός ή κείμενο ημερομηνίας). */
  const dv = (ctx, v, def) => {
    if (v === MISSING && def !== undefined) return def;
    const s = scalar(ctx, v);
    if (typeof s === 'string') { const n = parseValue(s); if (n == null) throw ERR.VALUE; return Math.floor(n); }
    const n = num(ctx, s); if (n < 0) throw ERR.NUM; if (n > 2958465.99999) throw ERR.NUM; return Math.floor(n);
  };
  const ymd = (s) => fromSerial(s);
  d('DATE', (ctx, y, m, dd) => {
    let Y = int(ctx, y); const M = int(ctx, m); const D = int(ctx, dd);
    if (Y < 0 || Y >= 10000) throw ERR.NUM; if (Y < 1900) Y += 1900;
    // ο μήνας/η ημέρα μπορούν να υπερχειλίζουν (DATE(2024,14,1)) — μόνο μετά από το 1900 τηρείται το σφάλμα του Excel
    const base = new Date(Date.UTC(Y, M - 1, 1)); base.setUTCDate(D);
    const s = dateSerial(base.getUTCFullYear(), base.getUTCMonth() + 1, base.getUTCDate());
    if (Y === 1900 && M === 2 && D === 29) return 60;
    if (s < 0) throw ERR.NUM; return s;
  }, { min: 3, max: 3, ...L });
  d('TIME', (ctx, h, m, s) => { const t = timeFrac(int(ctx, h), int(ctx, m), int(ctx, s)); if (t < 0) throw ERR.NUM; return t - Math.floor(t); }, { min: 3, max: 3, ...L });
  d('DATEVALUE', (ctx, t) => { const s = str(ctx, t); const n = parseValue(s); if (n == null) throw ERR.VALUE; return Math.floor(n); }, { min: 1, max: 1, ...L });
  d('TIMEVALUE', (ctx, t) => { const s = str(ctx, t); const n = parseValue(s) ?? parseNumberText(s); if (n == null) throw ERR.VALUE; return n - Math.floor(n); }, { min: 1, max: 1, ...L });
  d('YEAR', (ctx, v) => ymd(dv(ctx, v)).y, { min: 1, max: 1, ...L });
  d('MONTH', (ctx, v) => ymd(dv(ctx, v)).m, { min: 1, max: 1, ...L });
  d('DAY', (ctx, v) => ymd(dv(ctx, v)).d, { min: 1, max: 1, ...L });
  const tv = (ctx, v) => { const s = scalar(ctx, v); let n = typeof s === 'string' ? parseValue(s) ?? parseNumberText(s) : num(ctx, s); if (n == null) throw ERR.VALUE; if (n < 0) throw ERR.NUM; return fromSerial(n); };
  d('HOUR', (ctx, v) => tv(ctx, v).h, { min: 1, max: 1, ...L });
  d('MINUTE', (ctx, v) => tv(ctx, v).mi, { min: 1, max: 1, ...L });
  d('SECOND', (ctx, v) => { const p = tv(ctx, v); return p.ms >= 500 ? (p.s + 1) % 60 : p.s; }, { min: 1, max: 1, ...L });
  d('NOW', () => nowSerial(), { cat, volatile: true });
  d('TODAY', () => Math.floor(nowSerial()), { cat, volatile: true });
  d('WEEKDAY', (ctx, v, t) => {
    const s = dv(ctx, v); const type = int(ctx, t, 1); const w = ymd(s).dow; // 0=Κυριακή
    switch (type) { case 1: case 17: return w + 1; case 2: case 11: return ((w + 6) % 7) + 1; case 3: return (w + 6) % 7; case 12: return ((w + 5) % 7) + 1; case 13: return ((w + 4) % 7) + 1; case 14: return ((w + 3) % 7) + 1; case 15: return ((w + 2) % 7) + 1; case 16: return ((w + 1) % 7) + 1; default: throw ERR.NUM; }
  }, { min: 1, max: 2, ...L });
  const isoWeek = (s) => { const p = ymd(s); const dt = new Date(Date.UTC(p.y, p.m - 1, p.d)); const day = (dt.getUTCDay() + 6) % 7; dt.setUTCDate(dt.getUTCDate() - day + 3); const first = new Date(Date.UTC(dt.getUTCFullYear(), 0, 4)); return 1 + Math.round(((dt - first) / 86400000 - 3 + ((first.getUTCDay() + 6) % 7)) / 7); };
  d('ISOWEEKNUM', (ctx, v) => isoWeek(dv(ctx, v)), { min: 1, max: 1, ...L });
  d('WEEKNUM', (ctx, v, t) => {
    const s = dv(ctx, v); const type = int(ctx, t, 1); if (type === 21) return isoWeek(s);
    const startMap = { 1: 0, 17: 0, 2: 1, 11: 1, 12: 2, 13: 3, 14: 4, 15: 5, 16: 6 }; const st = startMap[type]; if (st == null) throw ERR.NUM;
    const p = ymd(s); const jan1 = dateSerial(p.y, 1, 1); const w1 = ymd(jan1).dow; const off = (w1 - st + 7) % 7;
    return Math.floor((s - jan1 + off) / 7) + 1;
  }, { min: 1, max: 2, ...L });
  const addMonths = (s, k) => { const p = ymd(s); const t = p.m - 1 + k; const y = p.y + Math.floor(t / 12); const m = ((t % 12) + 12) % 12 + 1; const last = new Date(Date.UTC(y, m, 0)).getUTCDate(); return { y, m, d: Math.min(p.d, last), last }; };
  d('EDATE', (ctx, v, k) => { const r = addMonths(dv(ctx, v), int(ctx, k)); const s = dateSerial(r.y, r.m, r.d); if (s < 0) throw ERR.NUM; return s; }, { min: 2, max: 2, ...L });
  d('EOMONTH', (ctx, v, k) => { const r = addMonths(dv(ctx, v), int(ctx, k)); const s = dateSerial(r.y, r.m, r.last); if (s < 0) throw ERR.NUM; return s; }, { min: 2, max: 2, ...L });
  d('DAYS', (ctx, e, s) => dv(ctx, e) - dv(ctx, s), { min: 2, max: 2, ...L });
  d('DAYS360', (ctx, s, e, m) => {
    const a = ymd(dv(ctx, s)); const b = ymd(dv(ctx, e)); const eu = !!(m !== undefined && m !== MISSING && num(ctx, m));
    let d1 = a.d; let d2 = b.d;
    if (eu) { if (d1 === 31) d1 = 30; if (d2 === 31) d2 = 30; }
    else { const lastFeb = (p) => p.m === 2 && p.d === new Date(Date.UTC(p.y, 2, 0)).getUTCDate(); if (lastFeb(a)) { d1 = 30; } if (d1 === 31) d1 = 30; if (d2 === 31 && d1 >= 30) d2 = 30; }
    return (b.y - a.y) * 360 + (b.m - a.m) * 30 + (d2 - d1);
  }, { min: 2, max: 3, ...L });
  d('DATEDIF', (ctx, s, e, u) => {
    const a = dv(ctx, s); const b = dv(ctx, e); if (a > b) throw ERR.NUM; const unit = str(ctx, u).toUpperCase(); const p = ymd(a); const q = ymd(b);
    let months = (q.y - p.y) * 12 + (q.m - p.m); if (q.d < p.d) months--;
    switch (unit) {
      case 'D': return b - a; case 'M': return months; case 'Y': return Math.floor(months / 12);
      case 'YM': return months % 12;
      case 'MD': { let dd = q.d - p.d; if (dd < 0) { const prev = new Date(Date.UTC(q.y, q.m - 1, 0)).getUTCDate(); dd += prev; } return dd; }
      case 'YD': { let y = q.y; let st = dateSerial(y, p.m, p.d); if (st > b) st = dateSerial(y - 1, p.m, p.d); return b - st; }
      default: throw ERR.NUM;
    }
  }, { min: 3, max: 3, ...L });
  d('YEARFRAC', (ctx, s, e, b) => yearfrac(dv(ctx, s), dv(ctx, e), int(ctx, b, 0)), { min: 2, max: 3, ...L });

  /* ---------- εργάσιμες ---------- */
  const weekendMask = (ctx, w) => {
    if (w === undefined || w === MISSING) return [true, false, false, false, false, false, true]; // Κυρ..Σαβ
    const s = scalar(ctx, w);
    if (typeof s === 'string') { if (!/^[01]{7}$/.test(s) || s === '1111111') throw ERR.VALUE; const m = s.split('').map((c) => c === '1'); return [m[6], ...m.slice(0, 6)]; }
    const k = Math.trunc(num(ctx, s));
    const two = { 1: [6, 0], 2: [0, 1], 3: [1, 2], 4: [2, 3], 5: [3, 4], 6: [4, 5], 7: [5, 6] }; const one = { 11: 0, 12: 1, 13: 2, 14: 3, 15: 4, 16: 5, 17: 6 };
    const m = new Array(7).fill(false);
    if (two[k]) { for (const i of two[k]) m[i] = true; } else if (one[k] != null) m[one[k]] = true; else throw ERR.NUM;
    return m;
  };
  const holidays = (ctx, h) => (h === undefined || h === MISSING ? new Set() : new Set(nums(ctx, [h]).map(Math.floor)));
  const networkdays = (a, b, wk, hol) => {
    const sign = a <= b ? 1 : -1; if (sign < 0) [a, b] = [b, a];
    let n = 0; const full = Math.floor((b - a + 1) / 7); const workPerWeek = wk.filter((x) => !x).length; n = full * workPerWeek;
    for (let s = a + full * 7; s <= b; s++) if (!wk[ymd(s).dow]) n++;
    for (const h of hol) if (h >= a && h <= b && !wk[ymd(h).dow]) n--;
    return sign * n;
  };
  d('NETWORKDAYS', (ctx, s, e, h) => networkdays(dv(ctx, s), dv(ctx, e), weekendMask(ctx, MISSING), holidays(ctx, h)), { min: 2, max: 3, lift: [0, 1], cat });
  d('NETWORKDAYS.INTL', (ctx, s, e, w, h) => networkdays(dv(ctx, s), dv(ctx, e), weekendMask(ctx, w), holidays(ctx, h)), { min: 2, max: 4, lift: [0, 1], cat });
  const workday = (start, k, wk, hol) => {
    if (wk.every(Boolean)) throw ERR.VALUE;
    let s = start; const step = k >= 0 ? 1 : -1; let left = Math.abs(k);
    while (left > 0) { s += step; if (!wk[ymd(s).dow] && !hol.has(s)) left--; if (s < 0) throw ERR.NUM; }
    return s;
  };
  d('WORKDAY', (ctx, s, k, h) => workday(dv(ctx, s), int(ctx, k), weekendMask(ctx, MISSING), holidays(ctx, h)), { min: 2, max: 3, lift: [0, 1], cat });
  d('WORKDAY.INTL', (ctx, s, k, w, h) => workday(dv(ctx, s), int(ctx, k), weekendMask(ctx, w), holidays(ctx, h)), { min: 2, max: 4, lift: [0, 1], cat });
  void isErr; void flat;
}

/** YEARFRAC με τις 5 βάσεις μέτρησης ημερών (όπως το Excel). */
export function yearfrac(a, b, basis) {
  if (a > b) [a, b] = [b, a];
  const p = fromSerial(a); const q = fromSerial(b);
  const leap = (y) => (y % 4 === 0 && y % 100 !== 0) || y % 400 === 0;
  switch (basis) {
    case 0: { let d1 = p.d; let d2 = q.d; const lastFeb = (x) => x.m === 2 && x.d === new Date(Date.UTC(x.y, 2, 0)).getUTCDate(); if (d1 === 31 && d2 === 31) { d1 = 30; d2 = 30; } else if (d1 === 31) d1 = 30; else if (d1 === 30 && d2 === 31) d2 = 30; else if (lastFeb(p) && lastFeb(q)) { d1 = 30; d2 = 30; } else if (lastFeb(p)) d1 = 30; return ((q.y - p.y) * 360 + (q.m - p.m) * 30 + (d2 - d1)) / 360; }
    case 1: {
      const days = b - a;
      if (p.y === q.y || (q.y === p.y + 1 && (p.m > q.m || (p.m === q.m && p.d >= q.d)))) {
        let len = 365;
        if (p.y === q.y) len = leap(p.y) ? 366 : 365;
        else { const feb29 = (y) => dateSerial(y, 2, 29); if ((leap(p.y) && a <= feb29(p.y)) || (leap(q.y) && b >= feb29(q.y))) len = 366; }
        return days / len;
      }
      let tot = 0; for (let y = p.y; y <= q.y; y++) tot += leap(y) ? 366 : 365;
      return days / (tot / (q.y - p.y + 1));
    }
    case 2: return (b - a) / 360;
    case 3: return (b - a) / 365;
    case 4: { const d1 = Math.min(p.d, 30); const d2 = Math.min(q.d, 30); return ((q.y - p.y) * 360 + (q.m - p.m) * 30 + (d2 - d1)) / 360; }
    default: throw ERR.NUM;
  }
}
